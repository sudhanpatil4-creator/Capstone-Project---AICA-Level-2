@echo off
setlocal
REM Installs GST2Tally on this PC and puts a GST2Tally icon on the desktop.
pushd "%~dp0"
if not exist GST2Tally.exe (
  echo GST2Tally.exe not found here. Run Build_EXE.bat first and use the GST2Tally_Setup folder.
  popd
  pause
  exit /b 1
)
echo.
echo   1 = Install on this PC  [C:\GST2Tally]
echo   2 = Run from this shared folder - only make a desktop icon
echo       [all staff then share one set of client settings and one log]
echo.
set "CH="
set /p CH="Choice [1]: "
set "SRC=%~dp0"
if "%SRC:~-1%"=="\" set "SRC=%SRC:~0,-1%"
if "%CH%"=="2" (
  set "TARGET=%SRC%"
  goto shortcut
)
set "TARGET=C:\GST2Tally"
if not exist "%TARGET%" mkdir "%TARGET%"
copy /y GST2Tally.exe "%TARGET%\" >nul
copy /y README.md "%TARGET%\" >nul
copy /y Purchase_Template.xlsx "%TARGET%\" >nul
if not exist "%TARGET%\Default_Settings.json" copy Default_Settings.json "%TARGET%\" >nul
REM Never overwrite settings already on this PC (safe to re-run for updates)
if not exist "%TARGET%\party_map.csv" copy party_map.csv "%TARGET%\" >nul
robocopy clients "%TARGET%\clients" /E /XC /XN /XO >nul

:shortcut
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\GST2Tally.lnk'); $s.TargetPath='%TARGET%\GST2Tally.exe'; $s.WorkingDirectory='%TARGET%'; $s.Description='GSTR-2B/2A to Tally'; $s.Save()"
echo.
echo Installed in: %TARGET%
echo A GST2Tally icon is on the desktop. Drag a GSTR-2B file onto it, or double-click it.
popd
pause
