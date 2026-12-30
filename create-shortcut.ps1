# Creates a desktop shortcut "File tool" that opens the tool without a console window.
# Usage: powershell -ExecutionPolicy Bypass -File .\create-shortcut.ps1 -Root "C:\Path\To\Your\Folder"
param(
    [Parameter(Mandatory = $true)][string]$Root
)
$ErrorActionPreference = 'Stop'
$tool = Join-Path $PSScriptRoot 'file-tool.ps1'
if (-not (Test-Path -LiteralPath $tool)) { throw "file-tool.ps1 was not found next to this script." }
$Root = (Resolve-Path -LiteralPath $Root).ProviderPath
if ($Root.Length -gt 3) { $Root = $Root.TrimEnd('\', '/') }
if ($Root -match '[\\/]$') { throw 'Use a folder inside the drive, not a drive root such as D:\ .' }
$desktop = [Environment]::GetFolderPath('Desktop')
$shortcut = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $desktop 'File tool.lnk'))
$shortcut.TargetPath = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$shortcut.Arguments = '-ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $tool + '" -Root "' + $Root + '"'
$shortcut.WorkingDirectory = $PSScriptRoot
$shortcut.Save()
Write-Host "Shortcut created on the desktop: File tool.lnk"
