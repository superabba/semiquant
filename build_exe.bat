@echo off
rem Rebuild the offline exe. Needs Python with openpyxl and PyInstaller (no download is done here).
cd /d "%~dp0"
py -m PyInstaller --noconfirm --clean --onefile --windowed --name SemiQuantViewer --add-data "%~dp0viewer_template.html;." --add-data "%~dp0import_template.html;." --exclude-module numpy --exclude-module pandas --exclude-module PIL --exclude-module matplotlib --exclude-module scipy --exclude-module lxml --distpath dist --workpath "%TEMP%\sqv_build" --specpath "%TEMP%\sqv_build" viewer_server.py
if /I not "%1"=="nopack" py package.py
pause
