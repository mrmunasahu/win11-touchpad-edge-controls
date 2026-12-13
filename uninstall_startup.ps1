$ErrorActionPreference = "SilentlyContinue"

Remove-ItemProperty -Path "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run" -Name "SiddhiTouchpadEdgeControls" -ErrorAction SilentlyContinue

Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' AND CommandLine LIKE '%touchpad_edge_controls%'" |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

Write-Host "Removed auto-start entry and stopped Win11 Touchpad Edge Controls."
