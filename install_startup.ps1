$ErrorActionPreference = "Stop"

$pyw = (Get-Command pythonw.exe -ErrorAction SilentlyContinue).Source
if (-not $pyw) {
    throw "pythonw.exe was not found in PATH. Install Python 3.10+ first."
}

$scriptPath = Join-Path $PSScriptRoot "touchpad_edge_controls.pyw"
$runValue = "`"$pyw`" `"$scriptPath`""

Set-ItemProperty -Path "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run" -Name "SiddhiTouchpadEdgeControls" -Value $runValue

Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' AND CommandLine LIKE '%touchpad_edge_controls%'" |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep -Milliseconds 300
Start-Process $pyw -ArgumentList "`"$scriptPath`""

Write-Host "Installed auto-start entry and started Win11 Touchpad Edge Controls."
