# -*- coding: utf-8 -*-
"""전용 창의 폴더 구분. 프로그램 폴더(exe가 있는 곳)는 새 버전으로 통째로 바꿔도 되는 곳이고,
데이터 폴더(로그·마지막 엑셀 기억·가져오기로 저장한 엑셀)는 프로그램 폴더 밖에 둔다.
- 프로그램 폴더: exe, _internal, 정량 엑셀 양식, 사용법.txt, CHANGELOG.txt (엑셀 양식은 exe를 다시 빌드하지 않고 바꿔 넣을 수 있다)
- 데이터 폴더: 기본 '문서\\검량선뷰어_데이터'. 환경변수 SEMIQUANT_DATA로 바꿀 수 있다.
소스로 실행할 때(py viewer_app.py)는 예전처럼 소스 폴더를 그대로 쓴다."""
import datetime, os, shutil, sys, time
from pathlib import Path
from version import __version__

FROZEN = getattr(sys, "frozen", False)
DATA_NAME = "검량선뷰어_데이터"


def documents_dir():
    """윈도우에 등록된 '문서' 폴더(D: 드라이브나 OneDrive로 옮겨졌어도 따라간다). 못 찾으면 홈\\Documents."""
    try:
        import ctypes
        folder_id = (ctypes.c_ubyte * 16)(*bytes.fromhex("D0 9A D3 FD 8F 23 AF 46 AD B4 6C 85 48 03 69 C7".replace(" ", "")))
        buf = ctypes.c_wchar_p()
        if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(folder_id), 0, None, ctypes.byref(buf)) == 0 and buf.value:
            path = Path(buf.value)
            ctypes.windll.ole32.CoTaskMemFree(buf)
            return path
    except Exception:
        pass
    return Path.home() / "Documents"


def data_dir(program_dir=None):
    """None이면 프로그램 폴더를 그대로 쓴다(소스 실행). 상대 경로의 SEMIQUANT_DATA는 프로그램 폴더 기준이다."""
    if not FROZEN:
        return None
    env = os.environ.get("SEMIQUANT_DATA", "").strip().strip('"').strip()
    if env:
        path = Path(os.path.expandvars(env)).expanduser()
        return path if path.is_absolute() or program_dir is None else Path(program_dir) / path
    return documents_dir() / DATA_NAME


def log_dir(data):
    return Path(data) / "logs"


def log(data, text):
    """실행 기록. 기록하지 못해도 프로그램은 계속한다."""
    if not data:
        return
    try:
        folder = log_dir(data)
        folder.mkdir(parents=True, exist_ok=True)
        with open(folder / "viewer.log", "a", encoding="utf-8", errors="backslashreplace") as f:
            f.write(f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S} v{__version__} {text}\n")
    except Exception:
        pass


def seed(program_dir, data):
    """데이터 폴더에 날짜가 붙은 엑셀이 하나도 없으면, 프로그램 폴더에 함께 들어 있는 가장 최신 시작 데이터를 복사한다.
    이미 있으면 아무것도 하지 않으므로 사용자가 쌓은 파일을 덮어쓰지 않는다. 실패하면 화면에 알릴 문구를, 아니면 ""."""
    import excel_source
    tmp = None

    def dated(folder):
        return [f for f in Path(folder).iterdir() if f.is_file() and (excel_source.version_key(f) or ("",))[0]]
    try:
        for old in Path(data).glob("*.copying"):  # 중간에 끊겨 남은 임시 파일(한 시간이 지난 것)만 지운다
            try:
                if time.time() - old.stat().st_mtime > 3600:
                    old.unlink()
            except OSError:
                pass
        if dated(data):
            return ""
        found = dated(program_dir)
        if found:
            newest = max(found, key=excel_source.version_key)
            target = Path(data) / newest.name
            tmp = Path(data) / f"{newest.name}.{os.getpid()}.copying"  # 이름 규칙에 맞지 않는 실행별 임시 이름에 복사한 뒤 바꾼다
            shutil.copy2(newest, tmp)
            try:
                os.rename(tmp, target)  # 이미 같은 이름이 있으면 실패한다(덮어쓰지 않음)
            except FileExistsError:
                tmp.unlink()
                return ""
            log(data, f"시작 데이터를 데이터 폴더로 복사: {newest.name}")
        return ""
    except Exception as e:
        log(data, f"시작 데이터 복사 실패: {e}")
        try:
            if tmp is not None:
                tmp.unlink()
        except OSError:
            pass
        try:  # 다른 실행이 이미 복사했으면 알릴 필요가 없다
            if dated(data):
                return ""
        except OSError:
            pass
        return f"✖ 시작 데이터를 데이터 폴더({data})로 복사하지 못했습니다(원인: {e}). 복사되기 전까지는 프로그램 폴더의 엑셀이 쓰일 수 있습니다."


def setup(program_dir):
    """데이터 폴더를 만들고 저장 위치를 그리로 돌린다. 돌려주는 값은 (데이터 폴더, 알릴 문제).
    소스 실행이면 (None, ""). 데이터 폴더를 쓸 수 없으면 (None, 화면에 알릴 문구)이고 프로그램 폴더를 쓴다."""
    import excel_source, importer
    excel_source.DATA = importer.OUT_DIR = importer.PROGRAM_DIR = None
    try:
        data = data_dir(program_dir)
        if data is None:
            return None, ""
        (data / "logs").mkdir(parents=True, exist_ok=True)
        probe = data / f".write_test.{os.getpid()}"  # 폴더가 있어도 쓸 수 있는지 실제로 확인한다
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
    except Exception as e:
        where = locals().get("data")
        problem = (f"✖ 데이터 폴더({where})를 쓸 수 없어 프로그램 폴더에 저장합니다. 이 상태로는 프로그램 폴더를 새 버전으로 "
                   f"바꿀 때 가져오기 결과와 기록이 함께 사라집니다. 원인: {e}")
        try:  # 데이터 폴더가 없으므로 임시 폴더에 남긴다
            import tempfile
            log(Path(tempfile.gettempdir()) / DATA_NAME, problem)
        except Exception:
            pass
        return None, problem
    seed_problem = seed(program_dir, data)
    excel_source.DATA = data
    excel_source.LAST = data / "마지막_엑셀.txt"
    importer.OUT_DIR = data
    importer.PROGRAM_DIR = Path(program_dir)
    return data, seed_problem
