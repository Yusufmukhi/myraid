@echo off
set "REPO=%~dp0.."
for /f "delims=" %%N in ('where node') do set "NODE_EXE=%%N"
if not defined NODE_EXE set "NODE_EXE=node"
set "VBS=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\Myriad-AutoCAD-Bridge.vbs"
(
  echo Set WshShell = CreateObject("WScript.Shell"^)
  echo WshShell.CurrentDirectory = "%REPO%"
  echo WshShell.Run "cmd /c ""%NODE_EXE%"" scripts\acad-bridge.mjs > ""%TEMP%\myriad-acad-bridge.log"" 2>&1", 0, False
) > "%VBS%"
cscript //nologo "%VBS%"
echo Installed silent AutoCAD 2024 Bridge into Windows Startup and started it now!
echo From now on, the website ".DWG" button will always work automatically.
echo Log file: %TEMP%\myriad-acad-bridge.log
pause
