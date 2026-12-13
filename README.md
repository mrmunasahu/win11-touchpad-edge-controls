# Win11 Touchpad Edge Controls

A lightweight, event-driven Windows 11 Precision Touchpad utility that adds **4-edge slide gestures** to any Windows 11 laptop with a Precision Touchpad — inspired by ASUS ScreenXpert Smart Gestures, built purely with Python + Win32 Raw Input (`WM_INPUT`, `0%` idle CPU).

## 4-Edge Gesture Map

| Touchpad Edge | Slide Direction | Action |
| --- | --- | --- |
| **Left Edge** (`<= 12%`) | Up / Down | **System Volume** (triggers native Windows 11 Volume OSD) |
| **Right Edge** (`>= 88%`) | Up / Down | **Screen Brightness** (instant WMI brightness + Windows 11 Fluent OSD) |
| **Top Edge** (`<= 14%`, middle zone) | Left / Right | **Switch Apps** (`Alt + Tab` / `Shift + Tab` with live Task Switcher preview; switches on finger lift) |
| **Bottom Edge** (`>= 86%`, middle zone) | Left / Right | **Switch Browser Tabs** (`Ctrl + Tab` / `Ctrl + Shift + Tab` in Chrome, Edge, Opera, Firefox, Brave, Vivaldi, Arc, Ulaa) |

## Features

- **Zero CPU Polling:** Uses Win32 Raw Input (`RegisterRawInputDevices` with `RIDEV_INPUTSINK`) and `GetMessageW` blocking loop.
- **Native-Style Windows 11 Brightness OSD:** Auto-syncs with Windows 11 Light/Dark theme, live Accent Color, Per-Monitor DPI v2 scaling, DWM rounded corners, and `Segoe Fluent Icons` (`\uE706`).
- **Smart Cursor Lock:** Freezes mouse pointer movement *only* while sliding along an active edge, with a `150ms` watchdog timer (`0.35s` timeout) guaranteeing both cursor movement and the `Alt` key always release cleanly.
- **Corner & Click Protection:** Ignores physical clickpad presses and multi-finger touches so normal Precision Touchpad gestures remain unaffected.
- **Single-Instance Guard:** Uses a Win32 Mutex so duplicate background processes cannot spawn.

## Requirements

- Windows 11 with a **Windows Precision Touchpad** (HID Usage Page `0x0D`, Usage `0x05`)
- Python 3.10+
- `pywin32` (for instant WMI laptop display brightness control)

```powershell
pip install -r requirements.txt
```

## Quick Start

Run directly in the background (no console window):

```powershell
pythonw .\touchpad_edge_controls.pyw
```

Run a quick self-test to confirm Raw Input, cursor hook, DPI scaling, and WMI brightness initialization:

```powershell
python .\touchpad_edge_controls.pyw --self-test
```

## Run Automatically at Windows Login

Enable auto-start (registers in `HKCU:\Software\Microsoft\Windows\CurrentVersion\Run` and starts immediately):

```powershell
powershell -ExecutionPolicy Bypass -File .\install_startup.ps1
```

Disable auto-start and stop the running background process:

```powershell
powershell -ExecutionPolicy Bypass -File .\uninstall_startup.ps1
```

## Customization

Edit the tuning constants near the top of `touchpad_edge_controls.pyw` to adjust edge strip width, vertical/horizontal sensitivity, or brightness step size (`LEFT_START_RATIO`, `RIGHT_START_RATIO`, `TOP_START_RATIO`, `BOTTOM_START_RATIO`, `STEP_Y_RATIO`, `STEP_X_TAB_RATIO`, `BRIGHTNESS_STEP`).

## License

MIT License — see [LICENSE](LICENSE).
