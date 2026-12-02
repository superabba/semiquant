# -*- coding: utf-8 -*-
"""빌드한 exe를 배포 폴더로 옮긴다.
build_exe.bat: dist\\SemiQuantViewer.exe → 검량선뷰어_폐쇄망\\검량선뷰어.exe (브라우저 화면)
build_app.bat: dist\\SemiQuantApp.exe    → 검량선뷰어_전용창\\검량선뷰어_전용창.exe (--app)"""
import os, sys
from pathlib import Path

app = "--app" in sys.argv
exe, folder_name, target = (("SemiQuantApp.exe", "검량선뷰어_전용창", "검량선뷰어_전용창.exe") if app
                            else ("SemiQuantViewer.exe", "검량선뷰어_폐쇄망", "검량선뷰어.exe"))
built = Path(__file__).resolve().parent / "dist" / exe
folder = built.parent / folder_name
if not built.exists():
    sys.exit(f"build failed: dist\\{exe} not found")
if "--no-package" in sys.argv:
    sys.exit(0)
if not folder.is_dir():
    print(f"NOT packaged: distribution folder not found. The new exe is dist\\{exe}")
    sys.exit(0)
try:
    os.replace(built, folder / target)
    print("packaged into the distribution folder")
except PermissionError:
    sys.exit("The viewer is running. Close it and run the build again.")
