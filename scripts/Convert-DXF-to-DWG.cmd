@echo off
setlocal
if "%~1"=="" (
  echo Drag and drop a .dxf file onto this script to convert to AutoCAD 2024 .DWG and .PDF.
  pause
  exit /b 1
)
set "INFILE=%~f1"
set "OUTDWG=%~dpn1.dwg"
set "OUTPDF=%~dpn1.pdf"
set "SCR=%TEMP%\myriad_convert_%RANDOM%.scr"
set "ACAD=C:\Program Files\Autodesk\AutoCAD 2024\accoreconsole.exe"
if not exist "%ACAD%" (
  echo AutoCAD 2024 accoreconsole.exe not found at "%ACAD%".
  pause
  exit /b 1
)
(
  echo _FILEDIA 0
  echo _ZOOM _E
  echo _SAVEAS
  echo 2018
  echo "%OUTDWG%"
  echo _-PLOT
  echo Y
  echo Model
  echo DWG To PDF.pc3
  echo ISO full bleed A3 (420.00 x 297.00 MM^)
  echo Millimeters
  echo Landscape
  echo No
  echo Extents
  echo Fit
  echo Center
  echo Yes
  echo acad.ctb
  echo Yes
  echo A
  echo "%OUTPDF%"
  echo N
  echo Y
  echo _QUIT
  echo Y
) > "%SCR%"
"%ACAD%" /i "%INFILE%" /s "%SCR%" /l en-US
del "%SCR%" >nul 2>&1
echo Done:
echo   DWG: %OUTDWG%
echo   PDF: %OUTPDF%
pause
