@echo off
rem Rebuild the browserless window version. Needs Python with openpyxl and PyInstaller (no download is done here).
rem Run test_parity.py and test_app.py first.
cd /d "%~dp0"
py -m PyInstaller --noconfirm --clean --onefile --windowed --name SemiQuantApp --hidden-import import_window --exclude-module numpy --exclude-module pandas --exclude-module PIL --exclude-module matplotlib --exclude-module scipy --exclude-module lxml --distpath dist --workpath "%TEMP%\sqa_build" --specpath "%TEMP%\sqa_build" viewer_app.py
if errorlevel 1 goto end
if /I not "%1"=="nopack" py package.py --app
:end
if /I not "%1"=="nopack" pause
