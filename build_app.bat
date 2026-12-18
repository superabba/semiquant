@echo off
rem Build the browserless window version as a versioned onedir folder + zip + SHA256 (see build_release.py).
rem Needs Python with openpyxl and PyInstaller (no download is done here). Run test_parity.py and test_app.py first.
cd /d "%~dp0"
py build_release.py
pause
