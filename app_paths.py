# -*- coding: utf-8 -*-
"""전용 창의 폴더 구분. 프로그램 폴더(exe가 있는 곳)는 새 버전으로 통째로 바꿔도 되는 곳이고,
데이터 폴더(로그·마지막 엑셀 기억·가져오기로 저장한 엑셀)는 프로그램 폴더 밖에 둔다.
- 프로그램 폴더: exe, _internal, 정량 엑셀 양식, 사용법.txt, CHANGELOG.txt (엑셀 양식은 exe를 다시 빌드하지 않고 바꿔 넣을 수 있다)
- 데이터 폴더: 기본 '문서\\검량선뷰어_데이터'. 환경변수 SEMIQUANT_DATA로 바꿀 수 있다.
소스로 실행할 때(py viewer_app.py)는 예전처럼 소스 폴더를 그대로 쓴다."""
import datetime, os, sys
from pathlib import Path
from version import __version__

FROZEN = getattr(sys, "frozen", False)
DATA_NAME = "검량선뷰어_데이터"


def data_dir():
    """None이면 프로그램 폴더를 그대로 쓴다(소스 실행)."""
    env = os.environ.get("SEMIQUANT_DATA", "").strip()
    if env:
        return Path(env)
    return Path.home() / "Documents" / DATA_NAME if FROZEN else None


def log_dir(data):
    return Path(data) / "logs"


def log(data, text):
    """실행 기록. 기록하지 못해도 프로그램은 계속한다."""
    if not data:
        return
    try:
        folder = log_dir(data)
        folder.mkdir(parents=True, exist_ok=True)
        with open(folder / "viewer.log", "a", encoding="utf-8") as f:
            f.write(f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S} v{__version__} {text}\n")
    except OSError:
        pass


def setup(program_dir):
    """데이터 폴더를 만들고 저장 위치를 그리로 돌린다. 데이터 폴더를 못 만들면 None(프로그램 폴더 사용)."""
    data = data_dir()
    if data is None:
        return None
    try:
        data.mkdir(parents=True, exist_ok=True)
        (data / "logs").mkdir(exist_ok=True)
    except OSError:
        return None
    import excel_source, importer
    excel_source.DATA = data
    excel_source.LAST = data / "마지막_엑셀.txt"
    importer.OUT_DIR = data
    importer.PROGRAM_DIR = Path(program_dir)
    return data
