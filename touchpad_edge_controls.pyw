"""4-Edge Touchpad Controls for ASUS Precision Touchpad (Windows 11).

- Left edge   (X <= 12%, vertical):   System Volume (native Windows 11 OSD).
- Right edge  (X >= 88%, vertical):   Screen Brightness (instant WMI + Windows 11 Fluent OSD).
- Top edge    (Y <= 14%, horizontal): Switch Apps (holds Alt + Tab / Shift+Tab with live switcher).
- Bottom edge (Y >= 86%, horizontal): Switch Browser Tabs (Ctrl+Tab / Ctrl+Shift+Tab in browsers).
- Freezes cursor only while actively sliding along an edge, with a 0.35s watchdog fail-safe.
- Single-instance, DPI-aware, event-driven Win32 Raw Input (WM_INPUT, RIDEV_INPUTSINK) — 0% idle CPU.
"""

import ctypes
import os
import sys
import tempfile
import threading
import time
import traceback
import winreg
from ctypes import wintypes

import pythoncom
import win32com.client

user32 = ctypes.windll.user32
kernel32 = ctypes.windll.kernel32
gdi32 = ctypes.windll.gdi32
dwmapi = ctypes.windll.dwmapi
hid = ctypes.windll.hid

# Win32 Constants
WM_PAINT = 0x000F
WM_INPUT = 0x00FF
WM_TIMER = 0x0113
WM_APP_OSD = 0x8001

RID_INPUT = 0x10000003
RIDI_PREPARSEDDATA = 0x20000005
RIDEV_INPUTSINK = 0x00000100
RIM_TYPEHID = 2

WH_MOUSE_LL = 14
WM_MOUSEMOVE = 0x0200
LLMHF_INJECTED = 0x00000001

VK_TAB = 0x09
VK_LSHIFT = 0xA0
VK_LCONTROL = 0xA2
VK_LMENU = 0xA4
VK_VOLUME_DOWN = 0xAE
VK_VOLUME_UP = 0xAF
KEYEVENTF_KEYUP = 0x0002

WS_POPUP = 0x80000000
WS_EX_TOPMOST = 0x00000008
WS_EX_TRANSPARENT = 0x00000020
WS_EX_TOOLWINDOW = 0x00000080
WS_EX_LAYERED = 0x00080000
WS_EX_NOACTIVATE = 0x08000000
LWA_ALPHA = 0x02
SW_SHOWNOACTIVATE = 4
SW_HIDE = 0
SPI_GETWORKAREA = 0x0030
DWMWA_WINDOW_CORNER_PREFERENCE = 33
DWMWCP_ROUND = 2
DWMWA_BORDER_COLOR = 34

HIDP_STATUS_SUCCESS = 0x00110000
ERROR_ALREADY_EXISTS = 183
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000

BROWSER_EXES = {
    "chrome.exe",
    "msedge.exe",
    "opera.exe",
    "firefox.exe",
    "brave.exe",
    "vivaldi.exe",
    "ulaa.exe",
    "arc.exe",
}

# Gesture Tuning
LEFT_START_RATIO = 0.12
LEFT_KEEP_RATIO = 0.18
RIGHT_START_RATIO = 0.88
RIGHT_KEEP_RATIO = 0.82
TOP_START_RATIO = 0.14
TOP_KEEP_RATIO = 0.22
BOTTOM_START_RATIO = 0.86
BOTTOM_KEEP_RATIO = 0.78

DEADZONE_Y_RATIO = 0.035
STEP_Y_RATIO = 0.028
DEADZONE_X_RATIO = 0.045
STEP_X_TAB_RATIO = 0.085
STEP_X_APP_RATIO = 0.085

BRIGHTNESS_STEP = 4
EDGE_TIMEOUT_SEC = 0.35

LOG_PATH = os.path.join(tempfile.gettempdir(), "touchpad_edge_controls.log")


# --- Explicit 64-bit Win32 Structures ---
class RAWINPUTDEVICE(ctypes.Structure):
    _fields_ = [
        ("usUsagePage", wintypes.USHORT),
        ("usUsage", wintypes.USHORT),
        ("dwFlags", wintypes.DWORD),
        ("hwndTarget", wintypes.HWND),
    ]


class RAWINPUTHEADER(ctypes.Structure):
    _fields_ = [
        ("dwType", wintypes.DWORD),
        ("dwSize", wintypes.DWORD),
        ("hDevice", wintypes.HANDLE),
        ("wParam", wintypes.WPARAM),
    ]


class RAWHID_PREFIX(ctypes.Structure):
    _fields_ = [
        ("header", RAWINPUTHEADER),
        ("dwSizeHid", wintypes.DWORD),
        ("dwCount", wintypes.DWORD),
    ]


class MSLLHOOKSTRUCT(ctypes.Structure):
    _fields_ = [
        ("pt", wintypes.POINT),
        ("mouseData", wintypes.DWORD),
        ("flags", wintypes.DWORD),
        ("time", wintypes.DWORD),
        ("dwExtraInfo", ctypes.c_size_t),
    ]


class HIDP_CAPS(ctypes.Structure):
    _fields_ = [
        ("Usage", wintypes.USHORT), ("UsagePage", wintypes.USHORT),
        ("InputReportByteLength", wintypes.USHORT), ("OutputReportByteLength", wintypes.USHORT),
        ("FeatureReportByteLength", wintypes.USHORT), ("Reserved", wintypes.USHORT * 17),
        ("NumberLinkCollectionNodes", wintypes.USHORT), ("NumberInputButtonCaps", wintypes.USHORT),
        ("NumberInputValueCaps", wintypes.USHORT), ("NumberInputDataIndices", wintypes.USHORT),
        ("NumberOutputButtonCaps", wintypes.USHORT), ("NumberOutputValueCaps", wintypes.USHORT),
        ("NumberOutputDataIndices", wintypes.USHORT), ("NumberFeatureButtonCaps", wintypes.USHORT),
        ("NumberFeatureValueCaps", wintypes.USHORT), ("NumberFeatureDataIndices", wintypes.USHORT),
    ]


class HIDP_VALUE_CAPS(ctypes.Structure):
    _fields_ = [
        ("UsagePage", wintypes.USHORT), ("ReportID", ctypes.c_ubyte), ("IsAlias", ctypes.c_ubyte),
        ("BitField", wintypes.USHORT), ("LinkCollection", wintypes.USHORT), ("LinkUsage", wintypes.USHORT),
        ("LinkUsagePage", wintypes.USHORT), ("IsRange", ctypes.c_ubyte), ("IsStringRange", ctypes.c_ubyte),
        ("IsDesignatorRange", ctypes.c_ubyte), ("IsAbsolute", ctypes.c_ubyte), ("HasNull", ctypes.c_ubyte),
        ("Reserved", ctypes.c_ubyte), ("BitSize", wintypes.USHORT), ("ReportCount", wintypes.USHORT),
        ("Reserved2", wintypes.USHORT * 5), ("UnitsExp", wintypes.ULONG), ("Units", wintypes.ULONG),
        ("LogicalMin", ctypes.c_long), ("LogicalMax", ctypes.c_long),
        ("PhysicalMin", ctypes.c_long), ("PhysicalMax", ctypes.c_long),
        ("UsageMin", wintypes.USHORT), ("UsageMax", wintypes.USHORT),
        ("StringMin", wintypes.USHORT), ("StringMax", wintypes.USHORT),
        ("DesignatorMin", wintypes.USHORT), ("DesignatorMax", wintypes.USHORT),
        ("DataIndexMin", wintypes.USHORT), ("DataIndexMax", wintypes.USHORT),
    ]


class PAINTSTRUCT(ctypes.Structure):
    _fields_ = [
        ("hdc", wintypes.HDC),
        ("fErase", wintypes.BOOL),
        ("rcPaint", wintypes.RECT),
        ("fRestore", wintypes.BOOL),
        ("fIncUpdate", wintypes.BOOL),
        ("rgbReserved", ctypes.c_byte * 32),
    ]


WNDPROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)
HOOKPROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, ctypes.c_int, wintypes.WPARAM, wintypes.LPARAM)


class WNDCLASSEXW(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.UINT),
        ("style", wintypes.UINT),
        ("lpfnWndProc", WNDPROC),
        ("cbClsExtra", ctypes.c_int),
        ("cbWndExtra", ctypes.c_int),
        ("hInstance", wintypes.HINSTANCE),
        ("hIcon", wintypes.HANDLE),
        ("hCursor", wintypes.HANDLE),
        ("hbrBackground", wintypes.HANDLE),
        ("lpszMenuName", wintypes.LPCWSTR),
        ("lpszClassName", wintypes.LPCWSTR),
        ("hIconSm", wintypes.HANDLE),
    ]


# --- Explicit 64-bit Function Prototypes ---
kernel32.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
kernel32.GetModuleHandleW.restype = wintypes.HMODULE
kernel32.GetLastError.argtypes = []
kernel32.GetLastError.restype = wintypes.DWORD
kernel32.CreateMutexW.argtypes = [ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR]
kernel32.CreateMutexW.restype = wintypes.HANDLE
kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
kernel32.QueryFullProcessImageNameW.restype = wintypes.BOOL
kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
kernel32.CloseHandle.restype = wintypes.BOOL

user32.SetProcessDpiAwarenessContext.argtypes = [ctypes.c_void_p]
user32.SetProcessDpiAwarenessContext.restype = wintypes.BOOL
user32.GetDpiForSystem.argtypes = []
user32.GetDpiForSystem.restype = wintypes.UINT
user32.SystemParametersInfoW.argtypes = [wintypes.UINT, wintypes.UINT, ctypes.c_void_p, wintypes.UINT]
user32.SystemParametersInfoW.restype = wintypes.BOOL
user32.GetForegroundWindow.argtypes = []
user32.GetForegroundWindow.restype = wintypes.HWND
user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
user32.GetWindowThreadProcessId.restype = wintypes.DWORD
user32.RegisterClassExW.argtypes = [ctypes.POINTER(WNDCLASSEXW)]
user32.RegisterClassExW.restype = wintypes.ATOM
user32.CreateWindowExW.argtypes = [
    wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD,
    ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
    wintypes.HWND, wintypes.HMENU, wintypes.HINSTANCE, wintypes.LPVOID,
]
user32.CreateWindowExW.restype = wintypes.HWND
user32.DefWindowProcW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.DefWindowProcW.restype = ctypes.c_ssize_t
user32.GetMessageW.argtypes = [ctypes.POINTER(wintypes.MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT]
user32.GetMessageW.restype = wintypes.BOOL
user32.TranslateMessage.argtypes = [ctypes.POINTER(wintypes.MSG)]
user32.TranslateMessage.restype = wintypes.BOOL
user32.DispatchMessageW.argtypes = [ctypes.POINTER(wintypes.MSG)]
user32.DispatchMessageW.restype = ctypes.c_ssize_t
user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.PostMessageW.restype = wintypes.BOOL
user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
user32.ShowWindow.restype = wintypes.BOOL
user32.SetLayeredWindowAttributes.argtypes = [wintypes.HWND, wintypes.COLORREF, ctypes.c_ubyte, wintypes.DWORD]
user32.SetLayeredWindowAttributes.restype = wintypes.BOOL
user32.InvalidateRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT), wintypes.BOOL]
user32.InvalidateRect.restype = wintypes.BOOL
user32.SetTimer.argtypes = [wintypes.HWND, ctypes.c_size_t, wintypes.UINT, ctypes.c_void_p]
user32.SetTimer.restype = ctypes.c_size_t
user32.KillTimer.argtypes = [wintypes.HWND, ctypes.c_size_t]
user32.KillTimer.restype = wintypes.BOOL
user32.BeginPaint.argtypes = [wintypes.HWND, ctypes.POINTER(PAINTSTRUCT)]
user32.BeginPaint.restype = wintypes.HDC
user32.EndPaint.argtypes = [wintypes.HWND, ctypes.POINTER(PAINTSTRUCT)]
user32.EndPaint.restype = wintypes.BOOL
user32.FillRect.argtypes = [wintypes.HDC, ctypes.POINTER(wintypes.RECT), wintypes.HBRUSH]
user32.FillRect.restype = ctypes.c_int
user32.DrawTextW.argtypes = [wintypes.HDC, wintypes.LPCWSTR, ctypes.c_int, ctypes.POINTER(wintypes.RECT), wintypes.UINT]
user32.DrawTextW.restype = ctypes.c_int
user32.RegisterRawInputDevices.argtypes = [ctypes.POINTER(RAWINPUTDEVICE), wintypes.UINT, wintypes.UINT]
user32.RegisterRawInputDevices.restype = wintypes.BOOL
user32.GetRawInputData.argtypes = [wintypes.HANDLE, wintypes.UINT, ctypes.c_void_p, ctypes.POINTER(wintypes.UINT), wintypes.UINT]
user32.GetRawInputData.restype = wintypes.UINT
user32.GetRawInputDeviceInfoW.argtypes = [wintypes.HANDLE, wintypes.UINT, ctypes.c_void_p, ctypes.POINTER(wintypes.UINT)]
user32.GetRawInputDeviceInfoW.restype = wintypes.UINT
user32.keybd_event.argtypes = [wintypes.BYTE, wintypes.BYTE, wintypes.DWORD, ctypes.c_size_t]
user32.keybd_event.restype = None
user32.SetWindowsHookExW.argtypes = [ctypes.c_int, HOOKPROC, wintypes.HINSTANCE, wintypes.DWORD]
user32.SetWindowsHookExW.restype = wintypes.HHOOK
user32.UnhookWindowsHookEx.argtypes = [wintypes.HHOOK]
user32.UnhookWindowsHookEx.restype = wintypes.BOOL
user32.CallNextHookEx.argtypes = [wintypes.HHOOK, ctypes.c_int, wintypes.WPARAM, wintypes.LPARAM]
user32.CallNextHookEx.restype = ctypes.c_ssize_t

dwmapi.DwmSetWindowAttribute.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
dwmapi.DwmSetWindowAttribute.restype = wintypes.LONG

gdi32.CreateSolidBrush.argtypes = [wintypes.COLORREF]
gdi32.CreateSolidBrush.restype = wintypes.HBRUSH
gdi32.CreatePen.argtypes = [ctypes.c_int, ctypes.c_int, wintypes.COLORREF]
gdi32.CreatePen.restype = wintypes.HPEN
gdi32.RoundRect.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int]
gdi32.RoundRect.restype = wintypes.BOOL
gdi32.CreateFontW.argtypes = [
    ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
    wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD,
    wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, wintypes.LPCWSTR,
]
gdi32.CreateFontW.restype = wintypes.HFONT
gdi32.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
gdi32.SelectObject.restype = wintypes.HGDIOBJ
gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
gdi32.DeleteObject.restype = wintypes.BOOL
gdi32.SetBkMode.argtypes = [wintypes.HDC, ctypes.c_int]
gdi32.SetBkMode.restype = ctypes.c_int
gdi32.SetTextColor.argtypes = [wintypes.HDC, wintypes.COLORREF]
gdi32.SetTextColor.restype = wintypes.COLORREF

hid.HidP_GetCaps.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
hid.HidP_GetCaps.restype = wintypes.LONG
hid.HidP_GetValueCaps.argtypes = [ctypes.c_int, ctypes.c_void_p, ctypes.POINTER(wintypes.USHORT), ctypes.c_void_p]
hid.HidP_GetValueCaps.restype = wintypes.LONG
hid.HidP_GetUsageValue.argtypes = [
    ctypes.c_int, wintypes.USHORT, wintypes.USHORT, wintypes.USHORT,
    ctypes.POINTER(wintypes.ULONG), ctypes.c_void_p, ctypes.c_void_p, wintypes.ULONG,
]
hid.HidP_GetUsageValue.restype = wintypes.LONG
hid.HidP_GetUsages.argtypes = [
    ctypes.c_int, wintypes.USHORT, wintypes.USHORT,
    ctypes.POINTER(wintypes.USHORT), ctypes.POINTER(wintypes.ULONG),
    ctypes.c_void_p, ctypes.c_void_p, wintypes.ULONG,
]
hid.HidP_GetUsages.restype = wintypes.LONG


def log(msg: str) -> None:
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as fp:
            fp.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n")
    except OSError:
        pass


def get_foreground_exe_name() -> str:
    """Return lowercase executable basename of the currently focused window."""
    hwnd = user32.GetForegroundWindow()
    if not hwnd:
        return ""
    pid = wintypes.DWORD(0)
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    if not pid.value:
        return ""
    h = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid.value)
    if not h:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(1024)
        sz = wintypes.DWORD(len(buf))
        if kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(sz)):
            return os.path.basename(buf.value).lower()
        return ""
    finally:
        kernel32.CloseHandle(h)


def get_windows_theme_colors() -> tuple[int, int, int, int, int]:
    """Return (bg, border, track, accent, text) COLORREF (0x00BBGGRR) matching Win11 theme."""
    is_light = True
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as k:
            val, _ = winreg.QueryValueEx(k, "SystemUsesLightTheme")
            is_light = bool(val)
    except OSError:
        pass

    accent = 0x00C06700 if is_light else 0x00FFCD60
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\DWM") as k:
            abgr, _ = winreg.QueryValueEx(k, "AccentColor")
            accent = int(abgr) & 0x00FFFFFF
    except OSError:
        pass

    if is_light:
        return (0x00F9F9F9, 0x00DCDCDC, 0x00D0D0D0, accent, 0x001A1A1A)
    return (0x002C2C2C, 0x00454545, 0x005A5A5A, accent, 0x00FFFFFF)


def send_volume_steps(steps: int) -> None:
    if steps == 0:
        return
    vk = VK_VOLUME_UP if steps > 0 else VK_VOLUME_DOWN
    for _ in range(abs(steps)):
        user32.keybd_event(vk, 0, 0, 0)
        user32.keybd_event(vk, 0, KEYEVENTF_KEYUP, 0)


def send_browser_tab_steps(steps: int) -> None:
    """Switch browser tabs: positive = next tab (Ctrl+Tab), negative = prev tab (Ctrl+Shift+Tab)."""
    if steps == 0:
        return
    reverse = steps < 0
    user32.keybd_event(VK_LCONTROL, 0, 0, 0)
    if reverse:
        user32.keybd_event(VK_LSHIFT, 0, 0, 0)
    for _ in range(abs(steps)):
        user32.keybd_event(VK_TAB, 0, 0, 0)
        user32.keybd_event(VK_TAB, 0, KEYEVENTF_KEYUP, 0)
    if reverse:
        user32.keybd_event(VK_LSHIFT, 0, KEYEVENTF_KEYUP, 0)
    user32.keybd_event(VK_LCONTROL, 0, KEYEVENTF_KEYUP, 0)


def send_alt_tab_step(steps: int) -> None:
    """While Alt is already held, step forward (Tab) or backward (Shift+Tab) in Task Switcher."""
    if steps == 0:
        return
    reverse = steps < 0
    if reverse:
        user32.keybd_event(VK_LSHIFT, 0, 0, 0)
    for _ in range(abs(steps)):
        user32.keybd_event(VK_TAB, 0, 0, 0)
        user32.keybd_event(VK_TAB, 0, KEYEVENTF_KEYUP, 0)
    if reverse:
        user32.keybd_event(VK_LSHIFT, 0, KEYEVENTF_KEYUP, 0)


class BrightnessController:
    """Thread-safe instant WMI laptop screen brightness controller."""

    def __init__(self, on_change) -> None:
        self._on_change = on_change
        self._lock = threading.Lock()
        self._pending_steps = 0
        self._event = threading.Event()
        self._ready = threading.Event()
        self._init_ok = False
        self._thread = threading.Thread(target=self._worker, daemon=True)
        self._thread.start()
        self._ready.wait(timeout=3.0)

    @property
    def is_ready(self) -> bool:
        return self._init_ok

    def add_steps(self, steps: int) -> None:
        if steps == 0:
            return
        with self._lock:
            self._pending_steps += steps
        self._event.set()

    def _connect_wmi(self):
        """Connect to WMI brightness interfaces and return (wmi, methods, cur)."""
        wmi = win32com.client.GetObject("winmgmts:root/wmi")
        methods = wmi.ExecQuery("SELECT * FROM WmiMonitorBrightnessMethods")[0]
        cur = int(wmi.ExecQuery("SELECT CurrentBrightness FROM WmiMonitorBrightness")[0].CurrentBrightness)
        return wmi, methods, cur

    def _worker(self) -> None:
        pythoncom.CoInitialize()
        try:
            wmi = methods = None
            cur = 100
            for attempt in range(1, 21):
                try:
                    wmi, methods, cur = self._connect_wmi()
                    self._init_ok = True
                    self._ready.set()
                    log(f"WMI BrightnessController ready (current={cur}%, attempt={attempt})")
                    break
                except Exception as exc:
                    if attempt == 1:
                        self._ready.set()
                    log(f"WMI BrightnessController init retry {attempt}/20: {exc}")
                    time.sleep(1.5)
            else:
                log("WMI BrightnessController init failed after 20 attempts")
                return

            last_sync = time.monotonic()
            while True:
                self._event.wait()
                self._event.clear()
                with self._lock:
                    delta_steps = self._pending_steps
                    self._pending_steps = 0
                if delta_steps == 0:
                    continue
                try:
                    now = time.monotonic()
                    if now - last_sync > 1.5:
                        cur = int(wmi.ExecQuery("SELECT CurrentBrightness FROM WmiMonitorBrightness")[0].CurrentBrightness)
                    target = max(0, min(100, cur + delta_steps * BRIGHTNESS_STEP))
                    if target != cur:
                        in_p = methods.Methods_("WmiSetBrightness").InParameters.SpawnInstance_()
                        in_p.Brightness = target
                        in_p.Timeout = 0
                        methods.ExecMethod_("WmiSetBrightness", in_p)
                        cur = target
                        last_sync = now
                    self._on_change(cur)
                except Exception as exc:
                    log(f"Brightness WMI error (reconnecting): {exc}")
                    try:
                        wmi, methods, cur = self._connect_wmi()
                        self._on_change(cur)
                    except Exception as exc2:
                        log(f"Brightness WMI reconnect failed: {exc2}")
        finally:
            pythoncom.CoUninitialize()


class TouchpadEdgeDetector:
    """Tracks single-finger 4-edge slides on Precision Touchpad HID reports."""

    def __init__(self, brightness: BrightnessController) -> None:
        self._brightness = brightness
        self._preparsed_cache: dict[int, tuple[ctypes.Array, int, int, int]] = {}
        self._active_edge: str | None = None
        self._activated = False
        self._anchor_x = 0
        self._anchor_y = 0
        self._step_accum_x = 0
        self._step_accum_y = 0
        self._touch_active = False
        self._active_contact_id: int | None = None
        self._frame_contacts = 0
        self._last_edge_ts = 0.0
        self._alt_held = False
        self._logged_first_touch = False

    def _release_alt(self) -> None:
        if self._alt_held:
            user32.keybd_event(VK_LMENU, 0, KEYEVENTF_KEYUP, 0)
            self._alt_held = False

    def check_timeout(self) -> None:
        """Called by WM_TIMER watchdog to guarantee Alt & mouse lock always release."""
        if (self._active_edge or self._alt_held) and (time.monotonic() - self._last_edge_ts > EDGE_TIMEOUT_SEC):
            self._reset()

    @property
    def is_suppressing_mouse(self) -> bool:
        if not self._active_edge:
            return False
        if time.monotonic() - self._last_edge_ts > EDGE_TIMEOUT_SEC:
            self._reset()
            return False
        return True

    def _get_device_caps(self, hdevice: int) -> tuple[ctypes.Array, int, int, int] | None:
        if hdevice in self._preparsed_cache:
            return self._preparsed_cache[hdevice]

        sz = wintypes.UINT(0)
        user32.GetRawInputDeviceInfoW(hdevice, RIDI_PREPARSEDDATA, None, ctypes.byref(sz))
        if sz.value == 0:
            return None
        pbuf = ctypes.create_string_buffer(sz.value)
        user32.GetRawInputDeviceInfoW(hdevice, RIDI_PREPARSEDDATA, pbuf, ctypes.byref(sz))

        caps = HIDP_CAPS()
        if hid.HidP_GetCaps(pbuf, ctypes.byref(caps)) != HIDP_STATUS_SUCCESS:
            return None

        vc_len = wintypes.USHORT(caps.NumberInputValueCaps)
        vcs = (HIDP_VALUE_CAPS * vc_len.value)()
        hid.HidP_GetValueCaps(0, vcs, ctypes.byref(vc_len), pbuf)

        max_x, max_y, link = 3204, 1833, 1
        for vc in vcs:
            if vc.UsagePage == 0x01 and vc.UsageMin == 0x30:
                max_x = max(1, int(vc.LogicalMax))
                link = int(vc.LinkCollection)
            elif vc.UsagePage == 0x01 and vc.UsageMin == 0x31:
                max_y = max(1, int(vc.LogicalMax))

        entry = (pbuf, max_x, max_y, link)
        self._preparsed_cache[hdevice] = entry
        log(f"Touchpad HID cached: MaxX={max_x}, MaxY={max_y}, Link={link}")
        return entry

    def _reset(self) -> None:
        self._release_alt()
        self._active_edge = None
        self._activated = False
        self._anchor_x = 0
        self._anchor_y = 0
        self._step_accum_x = 0
        self._step_accum_y = 0
        self._touch_active = False
        self._active_contact_id = None

    def process_raw_input(self, hraw: int) -> None:
        sz = wintypes.UINT(0)
        user32.GetRawInputData(hraw, RID_INPUT, None, ctypes.byref(sz), ctypes.sizeof(RAWINPUTHEADER))
        if sz.value < ctypes.sizeof(RAWHID_PREFIX):
            return
        buf = ctypes.create_string_buffer(sz.value)
        if user32.GetRawInputData(hraw, RID_INPUT, buf, ctypes.byref(sz), ctypes.sizeof(RAWINPUTHEADER)) != sz.value:
            return

        prefix = ctypes.cast(buf, ctypes.POINTER(RAWHID_PREFIX)).contents
        if prefix.header.dwType != RIM_TYPEHID or prefix.dwCount == 0 or prefix.dwSizeHid == 0:
            return

        dev_info = self._get_device_caps(prefix.header.hDevice)
        if not dev_info:
            return
        pbuf, max_x, max_y, link = dev_info

        offset = ctypes.sizeof(RAWHID_PREFIX)
        for i in range(prefix.dwCount):
            rep_ptr = ctypes.byref(buf, offset + i * prefix.dwSizeHid)

            contact_cnt = wintypes.ULONG(0)
            contact_id = wintypes.ULONG(0)
            x_val = wintypes.ULONG(0)
            y_val = wintypes.ULONG(0)
            rc_cnt = hid.HidP_GetUsageValue(0, 0x0D, 0, 0x54, ctypes.byref(contact_cnt), pbuf, rep_ptr, prefix.dwSizeHid)
            hid.HidP_GetUsageValue(0, 0x0D, link, 0x51, ctypes.byref(contact_id), pbuf, rep_ptr, prefix.dwSizeHid)
            rc_x = hid.HidP_GetUsageValue(0, 0x01, link, 0x30, ctypes.byref(x_val), pbuf, rep_ptr, prefix.dwSizeHid)
            rc_y = hid.HidP_GetUsageValue(0, 0x01, link, 0x31, ctypes.byref(y_val), pbuf, rep_ptr, prefix.dwSizeHid)

            if rc_cnt != HIDP_STATUS_SUCCESS or rc_x != HIDP_STATUS_SUCCESS or rc_y != HIDP_STATUS_SUCCESS:
                continue

            if contact_cnt.value > 0:
                self._frame_contacts = int(contact_cnt.value)

            usages = (wintypes.USHORT * 8)()
            u_len = wintypes.ULONG(8)
            tip = False
            if hid.HidP_GetUsages(0, 0x0D, link, usages, ctypes.byref(u_len), pbuf, rep_ptr, prefix.dwSizeHid) == HIDP_STATUS_SUCCESS:
                tip = 0x42 in usages[: u_len.value]

            btn_usages = (wintypes.USHORT * 4)()
            btn_len = wintypes.ULONG(4)
            clicked = False
            if hid.HidP_GetUsages(0, 0x09, 0, btn_usages, ctypes.byref(btn_len), pbuf, rep_ptr, prefix.dwSizeHid) == HIDP_STATUS_SUCCESS:
                clicked = 0x01 in btn_usages[: btn_len.value]

            if not self._logged_first_touch:
                self._logged_first_touch = True
                log(f"First touch report received: cnt={self._frame_contacts} id={contact_id.value} tip={tip} x={x_val.value}/{max_x} y={y_val.value}/{max_y}")

            if clicked or not tip or self._frame_contacts != 1:
                self._reset()
                continue

            x = int(x_val.value)
            y = int(y_val.value)
            cid = int(contact_id.value)
            rx = x / max_x
            ry = y / max_y

            if not self._touch_active:
                self._touch_active = True
                self._active_contact_id = cid
                if rx <= LEFT_START_RATIO:
                    self._active_edge = "left"
                elif rx >= RIGHT_START_RATIO:
                    self._active_edge = "right"
                elif ry <= TOP_START_RATIO:
                    self._active_edge = "top"
                elif ry >= BOTTOM_START_RATIO and get_foreground_exe_name() in BROWSER_EXES:
                    self._active_edge = "bottom"
                else:
                    self._active_edge = None

                if self._active_edge:
                    self._last_edge_ts = time.monotonic()
                self._activated = False
                self._anchor_x = x
                self._anchor_y = y
                self._step_accum_x = x
                self._step_accum_y = y
                continue

            if not self._active_edge or cid != self._active_contact_id:
                continue

            self._last_edge_ts = time.monotonic()

            # Vertical edge controls (Left = Volume, Right = Brightness)
            if self._active_edge in ("left", "right"):
                if (self._active_edge == "left" and rx > LEFT_KEEP_RATIO) or (
                    self._active_edge == "right" and rx < RIGHT_KEEP_RATIO
                ):
                    self._active_edge = None
                    continue

                if not self._activated:
                    if abs(y - self._anchor_y) >= int(max_y * DEADZONE_Y_RATIO):
                        self._activated = True
                        self._step_accum_y = y
                    continue

                step_px = max(12, int(max_y * STEP_Y_RATIO))
                dy = self._step_accum_y - y  # positive = moving UP
                steps = int(dy / step_px)
                if steps != 0:
                    self._step_accum_y -= steps * step_px
                    if self._active_edge == "left":
                        send_volume_steps(steps)
                    else:
                        self._brightness.add_steps(steps)
                continue

            # Horizontal edge controls (Top = Switch Apps, Bottom = Switch Browser Tabs)
            if self._active_edge == "top":
                if ry > TOP_KEEP_RATIO:
                    self._release_alt()
                    self._active_edge = None
                    continue

                if not self._activated:
                    dx_init = x - self._anchor_x
                    if abs(dx_init) >= int(max_x * DEADZONE_X_RATIO):
                        self._activated = True
                        self._step_accum_x = x
                        if not self._alt_held:
                            user32.keybd_event(VK_LMENU, 0, 0, 0)
                            self._alt_held = True
                        send_alt_tab_step(1 if dx_init > 0 else -1)
                    continue

                step_px = max(24, int(max_x * STEP_X_APP_RATIO))
                dx = x - self._step_accum_x  # positive = moving RIGHT
                steps = int(dx / step_px)
                if steps != 0:
                    self._step_accum_x += steps * step_px
                    send_alt_tab_step(steps)
                continue

            if self._active_edge == "bottom":
                if ry < BOTTOM_KEEP_RATIO:
                    self._active_edge = None
                    continue

                if not self._activated:
                    dx_init = x - self._anchor_x
                    if abs(dx_init) >= int(max_x * DEADZONE_X_RATIO):
                        self._activated = True
                        self._step_accum_x = x
                        send_browser_tab_steps(1 if dx_init > 0 else -1)
                    continue

                step_px = max(24, int(max_x * STEP_X_TAB_RATIO))
                dx = x - self._step_accum_x  # positive = moving RIGHT
                steps = int(dx / step_px)
                if steps != 0:
                    self._step_accum_x += steps * step_px
                    send_browser_tab_steps(steps)


def main() -> None:
    self_test = "--self-test" in sys.argv[1:]

    _mutex = None
    if not self_test:
        _mutex = kernel32.CreateMutexW(None, False, "Local\\SiddhiTouchpadEdgeControls_v1")
        if kernel32.GetLastError() == ERROR_ALREADY_EXISTS:
            return

    try:
        user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
    except Exception:
        pass

    try:
        with open(LOG_PATH, "w", encoding="utf-8") as fp:
            fp.write("")
    except OSError:
        pass

    dpi = user32.GetDpiForSystem() or 96
    scale = dpi / 96.0
    s = lambda px: int(round(px * scale))

    OSD_W = s(212)
    OSD_H = s(52)
    work_rc = wintypes.RECT()
    user32.SystemParametersInfoW(SPI_GETWORKAREA, 0, ctypes.byref(work_rc), 0)
    osd_x = work_rc.left + ((work_rc.right - work_rc.left) - OSD_W) // 2
    osd_y = work_rc.bottom - OSD_H - s(14)

    osd_state = {"level": 100}
    osd_hwnd_ref = [None]
    hinst = kernel32.GetModuleHandleW(None)

    def osd_wnd_proc(hwnd: int, msg: int, wparam: int, lparam: int) -> int:
        try:
            if msg == WM_APP_OSD:
                osd_state["level"] = int(wparam)
                rc_now = wintypes.RECT()
                if user32.SystemParametersInfoW(SPI_GETWORKAREA, 0, ctypes.byref(rc_now), 0):
                    nx = rc_now.left + ((rc_now.right - rc_now.left) - OSD_W) // 2
                    ny = rc_now.bottom - OSD_H - s(14)
                else:
                    nx, ny = osd_x, osd_y
                # HWND_TOPMOST=-1, SWP_NOACTIVATE=0x0010 | SWP_SHOWWINDOW=0x0040
                user32.SetWindowPos(hwnd, -1, nx, ny, OSD_W, OSD_H, 0x0010 | 0x0040)
                user32.InvalidateRect(hwnd, None, True)
                user32.UpdateWindow(hwnd)
                user32.SetTimer(hwnd, 1, 1400, None)
                return 0
            if msg == WM_TIMER:
                user32.KillTimer(hwnd, 1)
                user32.ShowWindow(hwnd, SW_HIDE)
                return 0
            if msg == WM_PAINT:
                bg_col, border_col, track_col, accent_col, txt_col = get_windows_theme_colors()
                border_dw = wintypes.DWORD(border_col)
                dwmapi.DwmSetWindowAttribute(hwnd, DWMWA_BORDER_COLOR, ctypes.byref(border_dw), ctypes.sizeof(border_dw))

                ps = PAINTSTRUCT()
                hdc = user32.BeginPaint(hwnd, ctypes.byref(ps))

                bg_brush = gdi32.CreateSolidBrush(bg_col)
                rc_bg = wintypes.RECT(0, 0, OSD_W, OSD_H)
                user32.FillRect(hdc, ctypes.byref(rc_bg), bg_brush)

                icon_font = gdi32.CreateFontW(-s(18), 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, "Segoe Fluent Icons")
                old_font = gdi32.SelectObject(hdc, icon_font)
                gdi32.SetBkMode(hdc, 1)
                gdi32.SetTextColor(hdc, txt_col)
                rc_icon = wintypes.RECT(s(14), 0, s(40), OSD_H)
                user32.DrawTextW(hdc, "\uE706", -1, ctypes.byref(rc_icon), 0x00000025)

                bar_x = s(46)
                bar_r = s(170)
                bar_w = bar_r - bar_x
                bar_h = max(3, s(4))
                bar_y = (OSD_H - bar_h) // 2

                track_brush = gdi32.CreateSolidBrush(track_col)
                track_pen = gdi32.CreatePen(0, 1, track_col)
                old_b = gdi32.SelectObject(hdc, track_brush)
                old_p = gdi32.SelectObject(hdc, track_pen)
                gdi32.RoundRect(hdc, bar_x, bar_y, bar_r, bar_y + bar_h, bar_h, bar_h)

                lvl = max(0, min(100, osd_state["level"]))
                fill_w = int(round(bar_w * lvl / 100.0))
                if fill_w > 0:
                    acc_brush = gdi32.CreateSolidBrush(accent_col)
                    acc_pen = gdi32.CreatePen(0, 1, accent_col)
                    gdi32.SelectObject(hdc, acc_brush)
                    gdi32.SelectObject(hdc, acc_pen)
                    gdi32.RoundRect(hdc, bar_x, bar_y, bar_x + max(bar_h, fill_w), bar_y + bar_h, bar_h, bar_h)
                    gdi32.SelectObject(hdc, old_b)
                    gdi32.SelectObject(hdc, old_p)
                    gdi32.DeleteObject(acc_brush)
                    gdi32.DeleteObject(acc_pen)
                else:
                    gdi32.SelectObject(hdc, old_b)
                    gdi32.SelectObject(hdc, old_p)

                num_font = gdi32.CreateFontW(-s(13), 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, "Segoe UI Variable Text")
                gdi32.SelectObject(hdc, num_font)
                rc_num = wintypes.RECT(s(174), 0, OSD_W - s(10), OSD_H)
                user32.DrawTextW(hdc, str(lvl), -1, ctypes.byref(rc_num), 0x00000025)

                gdi32.SelectObject(hdc, old_font)
                gdi32.DeleteObject(icon_font)
                gdi32.DeleteObject(num_font)
                gdi32.DeleteObject(track_brush)
                gdi32.DeleteObject(track_pen)
                gdi32.DeleteObject(bg_brush)
                user32.EndPaint(hwnd, ctypes.byref(ps))
                return 0
        except Exception:
            log(f"OSD error:\n{traceback.format_exc()}")
        return user32.DefWindowProcW(hwnd, msg, wparam, lparam)

    osd_cb = WNDPROC(osd_wnd_proc)
    osd_cls = "SiddhiWin11BrightnessOSD"
    wc_osd = WNDCLASSEXW()
    wc_osd.cbSize = ctypes.sizeof(WNDCLASSEXW)
    wc_osd.lpfnWndProc = osd_cb
    wc_osd.hInstance = hinst
    wc_osd.lpszClassName = osd_cls
    user32.RegisterClassExW(ctypes.byref(wc_osd))

    osd_hwnd = user32.CreateWindowExW(
        WS_EX_TOPMOST | WS_EX_TRANSPARENT | WS_EX_TOOLWINDOW | WS_EX_LAYERED | WS_EX_NOACTIVATE,
        osd_cls, osd_cls, WS_POPUP,
        osd_x, osd_y, OSD_W, OSD_H,
        None, None, hinst, None,
    )
    if osd_hwnd:
        corner_pref = wintypes.DWORD(DWMWCP_ROUND)
        dwmapi.DwmSetWindowAttribute(osd_hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, ctypes.byref(corner_pref), ctypes.sizeof(corner_pref))
        user32.SetLayeredWindowAttributes(osd_hwnd, 0, 246, LWA_ALPHA)
        osd_hwnd_ref[0] = osd_hwnd

    def notify_brightness(level: int) -> None:
        if osd_hwnd_ref[0]:
            user32.PostMessageW(osd_hwnd_ref[0], WM_APP_OSD, level, 0)

    brightness = BrightnessController(on_change=notify_brightness)
    detector = TouchpadEdgeDetector(brightness)

    def raw_wnd_proc(hwnd: int, msg: int, wparam: int, lparam: int) -> int:
        if msg == WM_INPUT:
            try:
                detector.process_raw_input(lparam)
            except Exception:
                log(f"process_raw_input error:\n{traceback.format_exc()}")
            return 0
        if msg == WM_TIMER:
            detector.check_timeout()
            return 0
        return user32.DefWindowProcW(hwnd, msg, wparam, lparam)

    raw_cb = WNDPROC(raw_wnd_proc)
    raw_cls = "SiddhiTouchpadEdgeWnd"
    wc_raw = WNDCLASSEXW()
    wc_raw.cbSize = ctypes.sizeof(WNDCLASSEXW)
    wc_raw.lpfnWndProc = raw_cb
    wc_raw.hInstance = hinst
    wc_raw.lpszClassName = raw_cls
    user32.RegisterClassExW(ctypes.byref(wc_raw))

    raw_hwnd = user32.CreateWindowExW(0, raw_cls, raw_cls, 0, 0, 0, 0, 0, None, None, hinst, None)
    if not raw_hwnd:
        log(f"CreateWindowExW failed: {kernel32.GetLastError()}")
        return

    rid = RAWINPUTDEVICE(0x0D, 0x05, RIDEV_INPUTSINK, raw_hwnd)
    if not user32.RegisterRawInputDevices(ctypes.byref(rid), 1, ctypes.sizeof(RAWINPUTDEVICE)):
        log(f"RegisterRawInputDevices failed: {kernel32.GetLastError()}")
        return

    # 150ms watchdog timer guarantees Alt key & mouse freeze always release cleanly
    user32.SetTimer(raw_hwnd, 2, 150, None)

    def mouse_ll_proc(nCode: int, wParam: int, lParam: int) -> int:
        if nCode >= 0 and wParam == WM_MOUSEMOVE:
            ms = ctypes.cast(lParam, ctypes.POINTER(MSLLHOOKSTRUCT)).contents
            if not (ms.flags & LLMHF_INJECTED) and detector.is_suppressing_mouse:
                return 1
        return user32.CallNextHookEx(None, nCode, wParam, lParam)

    mouse_cb = HOOKPROC(mouse_ll_proc)
    hhook = user32.SetWindowsHookExW(WH_MOUSE_LL, mouse_cb, None, 0)
    log(
        f"4-Edge Touchpad Controls started: dpi={dpi} raw_hwnd={hex(raw_hwnd)} osd_hwnd={hex(osd_hwnd or 0)} "
        f"mouse_hook={'OK' if hhook else 'FAIL'} brightness_ready={brightness.is_ready}"
    )

    if self_test:
        if hhook:
            user32.UnhookWindowsHookEx(hhook)
        print("SELF_TEST_OK", f"fg={get_foreground_exe_name()}", f"dpi={dpi}", f"mouse_hook={bool(hhook)}", f"brightness={brightness.is_ready}")
        return

    try:
        msg = wintypes.MSG()
        while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) != 0:
            user32.TranslateMessage(ctypes.byref(msg))
            user32.DispatchMessageW(ctypes.byref(msg))
    finally:
        detector._release_alt()
        if hhook:
            user32.UnhookWindowsHookEx(hhook)


if __name__ == "__main__":
    main()
