# Add video-to-text to Windows "Send To" right-click menu
# Run this script once to set up. Requires Python to be installed.

$ErrorActionPreference = "Stop"
$sendTo = [Environment]::GetFolderPath("SendTo")
$pythonPath = (Get-Command python -ErrorAction Stop).Source

# Find skill's transcribe.py
$skillDir = Split-Path -Parent $PSScriptRoot
$transcribePy = Join-Path $skillDir "scripts\transcribe.py"

if (-not (Test-Path $transcribePy)) {
    Write-Error "找不到 transcribe.py: $transcribePy"
    exit 1
}

# Remove old shortcuts
Remove-Item "$sendTo\视频转文字.lnk" -Force -ErrorAction SilentlyContinue
Remove-Item "$sendTo\视频转文字.bat" -Force -ErrorAction SilentlyContinue

# Create SendTo shortcut: python.exe transcribe.py <selected file/folder>
$WshShell = New-Object -ComObject WScript.Shell
$Shortcut = $WshShell.CreateShortcut("$sendTo\视频转文字.lnk")
$Shortcut.TargetPath = $pythonPath
$Shortcut.Arguments = "`"$transcribePy`""
$Shortcut.WorkingDirectory = $skillDir
$Shortcut.Save()

Write-Host "Done! 右键任意视频文件或文件夹 -> 发送到 -> 视频转文字"
