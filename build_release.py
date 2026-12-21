# -*- coding: utf-8 -*-
"""전용 창을 폴더형(onedir)으로 빌드하고, 버전이 붙은 배포 폴더·zip·SHA256 파일을 만든다.
사용: py build_release.py        (PyInstaller와 openpyxl이 필요하다. 내려받는 것은 없다)
결과: dist\\검량선뷰어_전용창_v{버전}\\ , dist\\검량선뷰어_전용창_v{버전}.zip , dist\\검량선뷰어_전용창_v{버전}.zip.sha256"""
import hashlib, re, shutil, subprocess, sys, tempfile, zipfile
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
    inputs = [ROOT / "Antipsychotics_GJ_SemiQuant_MODI.xlsx", ROOT / "release_files" / "CHANGELOG.txt",
              ROOT / "release_files" / "사용법.txt"]
    for f in inputs:
        if not f.is_file():
            sys.exit(f"필요한 파일이 없습니다: {f}")
    import excel_source  # 프로그램이 인식하는 이름 규칙과 같은 기준으로 시작 데이터를 고른다
    start_data = sorted((f for f in (ROOT / "release_files").iterdir() if f.is_file() and (excel_source.version_key(f) or ("",))[0]),
                        key=excel_source.version_key)
    if len(start_data) > 1 and excel_source.version_key(start_data[-1]) == excel_source.version_key(start_data[-2]):
        sys.exit(f"가장 최신 시작 데이터가 둘 이상입니다(날짜·번호가 같음): {start_data[-2].name}, {start_data[-1].name}")
    if not start_data:  # 시작 데이터(가져오기로 저장한 최신 엑셀)가 없으면 양식만 있는 140개 약물 상태로 시작하게 된다
        sys.exit("release_files에 시작 데이터(Antipsychotics_GJ_SemiQuant_MODI_날짜_시각.xlsx 또는 .xlsm)가 없습니다.")
    changelog = inputs[1].read_text(encoding="utf-8-sig")
    if not re.search(rf"^v{re.escape(__version__)}\b", changelog, re.MULTILINE):
        sys.exit(f"release_files\\CHANGELOG.txt에 v{__version__} 항목(줄 처음이 v{__version__})이 없습니다. 먼저 적으십시오.")
    work = Path(tempfile.mkdtemp(prefix="sqa_build_"))  # 빌드마다 따로 쓴다
    try:
        out = work / "out"
        cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onedir", "--windowed",
               "--name", "검량선뷰어_전용창", "--hidden-import", "import_window",
               "--distpath", str(out), "--workpath", str(work / "work"), "--specpath", str(work)]
        for m in EXCLUDE:
            cmd += ["--exclude-module", m]
        subprocess.run(cmd + [str(ROOT / "viewer_app.py")], check=True, cwd=ROOT)
        built = out / "검량선뷰어_전용창"
        if not (built / EXE).exists():
            sys.exit("빌드 실패: exe가 없습니다.")
        # 폴더·zip·해시를 임시 위치에 모두 완성한 뒤 한꺼번에 바꾼다
        stage = work / "stage" / NAME
        shutil.copytree(built, stage)
        shutil.copy2(inputs[0], stage)
        shutil.copy2(start_data[-1], stage)  # 가장 최신 시작 데이터. 프로그램은 이름의 날짜가 가장 늦은 파일을 읽는다
        for f in inputs[1:]:
            shutil.copy2(f, stage)
        zip_stage = work / f"{NAME}.zip"
        with zipfile.ZipFile(zip_stage, "w", zipfile.ZIP_DEFLATED) as z:
            for f in sorted(stage.rglob("*")):
                z.write(f, Path(NAME) / f.relative_to(stage))
        with zipfile.ZipFile(zip_stage) as z:
            if z.testzip() is not None:
                sys.exit("zip 검사 실패")
        digest = sha256(zip_stage)
        DIST.mkdir(exist_ok=True)
        zip_path = DIST / zip_stage.name
        for old in (FOLDER,):
            if old.exists():
                shutil.rmtree(old)
        shutil.move(str(stage), FOLDER)
        shutil.move(str(zip_stage), zip_path)
        (DIST / f"{zip_path.name}.sha256").write_bytes(f"{digest} *{zip_path.name}\n".encode("utf-8"))
        print(f"폴더: {FOLDER}\nzip : {zip_path}\nSHA256: {digest}")
    finally:
        shutil.rmtree(work, ignore_errors=True)


if __name__ == "__main__":
    main()
