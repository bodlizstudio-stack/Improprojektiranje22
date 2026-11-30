$ErrorActionPreference = "Stop"

$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..\..")).Path
$VbsPath = Join-Path $PSScriptRoot "start-inpro22.vbs"
$IconPath = Join-Path $ProjectRoot "public\icons\inpro22.ico"
$DesktopPath = [Environment]::GetFolderPath("Desktop")
$ShortcutPath = Join-Path $DesktopPath "INPRO GROUP Dokumenti.lnk"

if (-not (Test-Path $VbsPath)) {
  throw "Manjka zagonska skripta: $VbsPath"
}

$WshShell = New-Object -ComObject WScript.Shell
$Shortcut = $WshShell.CreateShortcut($ShortcutPath)
$Shortcut.TargetPath = "$env:SystemRoot\System32\wscript.exe"
$Shortcut.Arguments = "`"$VbsPath`""
$Shortcut.WorkingDirectory = $ProjectRoot
$Shortcut.Description = "INPRO GROUP d.o.o. - Dokumentni center"
if (Test-Path $IconPath) {
  $Shortcut.IconLocation = "$IconPath,0"
}
$Shortcut.Save()

Write-Host "Bliznjica je bila uspesno ustvarjena na namizju: $ShortcutPath" -ForegroundColor Green
