@echo off
set "REPO=%~dp0.."
set "VBS=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\Myriad-AutoCAD-Bridge.vbs"
(
  echo Set WshShell = CreateObject("WScript.Shell"^)
  echo WshShell.CurrentDirectory = "%REPO%"
  echo WshShell.Run "cmd /c node scripts\acad-bridge.mjs", 0, False
) > "%VBS%"
cscript //nologo "%VBS%"
echo Installed silent AutoCAD 2024 Bridge into Windows Startup and started it now!
echo From now on, the website ".DWG" button will always work automatically.
pause
