@echo off
REM Run this ONCE on your own PC (needs Python and internet).
REM It makes GST2Tally.exe, so staff PCs do not need Python.
pushd "%~dp0"
echo Step 1 of 3: installing build tools...
python -m pip install --upgrade pyinstaller openpyxl
if errorlevel 1 goto err
echo.
echo Step 2 of 3: building GST2Tally.exe (takes a minute)...
python -m PyInstaller --onefile --console --clean --noconfirm --name GST2Tally gst2tally.py
if errorlevel 1 goto err
echo.
echo Step 3 of 3: making the GST2Tally_Setup folder...
if exist GST2Tally_Setup rmdir /s /q GST2Tally_Setup
mkdir GST2Tally_Setup
copy /y dist\GST2Tally.exe GST2Tally_Setup\ >nul
copy /y Install.bat GST2Tally_Setup\ >nul
copy /y Default_Settings.json GST2Tally_Setup\ >nul
copy /y party_map.csv GST2Tally_Setup\ >nul
copy /y Purchase_Template.xlsx GST2Tally_Setup\ >nul
copy /y README.md GST2Tally_Setup\ >nul
xcopy /e /i /y clients GST2Tally_Setup\clients >nul
echo.
echo DONE. Copy the GST2Tally_Setup folder to each staff PC (pen drive or network)
echo and run Install.bat there.
popd
pause
exit /b 0
:err
echo.
echo BUILD FAILED - see the messages above.
popd
pause
exit /b 1
