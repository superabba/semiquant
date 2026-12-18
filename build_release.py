# -*- coding: utf-8 -*-
"""전용 창을 폴더형(onedir)으로 빌드하고, 버전이 붙은 배포 폴더·zip·SHA256 파일을 만든다.
사용: py build_release.py        (PyInstaller와 openpyxl이 필요하다. 내려받는 것은 없다)
결과: dist\\검량선뷰어_전용창_v{버전}\\ , dist\\검량선뷰어_전용창_v{버전}.zip , dist\\검량선뷰어_전용창_v{버전}.zip.sha256"""
import hashlib, shutil, subprocess, sys, tempfile, zipfile
from pathlib import Path
from version import __version__

ROOT = Path(__file__).resolve().parent
DIST = ROOT / "dist"
NAME = f"검량선뷰어_전용창_v{__version__}"
FOLDER = DIST / NAME
EXE = "검량선뷰어_전용창.exe"
EXCLUDE = ("numpy", "pandas", "PIL", "matplotlib", "scipy", "lxml")


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def main():
    if f"v{__version__} " not in (ROOT / "release_files" / "CHANGELOG.txt").read_text(encoding="utf-8"):
        sys.exit(f"release_files\\CHANGELOG.txt에 v{__version__} 항목이 없습니다. 먼저 적으십시오.")
    work = Path(tempfile.gettempdir()) / "sqa_build"
    out = work / "out"
    if work.exists():
        shutil.rmtree(work)
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onedir", "--windowed",
           "--name", "검량선뷰어_전용창", "--hidden-import", "import_window",
           "--distpath", str(out), "--workpath", str(work / "work"), "--specpath", str(work)]
    for m in EXCLUDE:
        cmd += ["--exclude-module", m]
    subprocess.run(cmd + [str(ROOT / "viewer_app.py")], check=True, cwd=ROOT)
    built = out / "검량선뷰어_전용창"
    if not (built / EXE).exists():
        sys.exit("빌드 실패: exe가 없습니다.")
    if FOLDER.exists():
        shutil.rmtree(FOLDER)
    shutil.copytree(built, FOLDER)
    # 프로그램 폴더 안의 바꿔 넣을 수 있는 파일(exe 밖)
    shutil.copy2(ROOT / "Antipsychotics_GJ_SemiQuant_MODI.xlsx", FOLDER)
    for name in ("CHANGELOG.txt", "사용법.txt"):
        shutil.copy2(ROOT / "release_files" / name, FOLDER)
    zip_path = DIST / f"{NAME}.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(FOLDER.rglob("*")):
            z.write(f, Path(NAME) / f.relative_to(FOLDER))
    digest = sha256(zip_path)
    (DIST / f"{zip_path.name}.sha256").write_bytes(f"{digest} *{zip_path.name}\n".encode("utf-8"))
    print(f"폴더: {FOLDER}\nzip : {zip_path}\nSHA256: {digest}")


if __name__ == "__main__":
    main()
