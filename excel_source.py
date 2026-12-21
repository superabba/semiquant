# -*- coding: utf-8 -*-
"""전용 창이 읽을 엑셀을 고르고, 바뀌면 다시 읽는다. 화면(tkinter)과 분리되어 있다.
파일을 고르는 규칙은 viewer_server.py와 같아야 한다(test_app.py가 대조한다). 엑셀은 읽기만 한다."""
import re, threading, time
from pathlib import Path
import build_viewer as bv

DATA = None  # 데이터 폴더(app_paths.setup이 정한다). None이면 프로그램 폴더
LAST = bv.HERE / "마지막_엑셀.txt"  # 마지막에 선택한 엑셀 경로(exe로 실행하면 데이터 폴더 안)
# 원본 이름, 또는 가져오기로 저장한 '원본이름_날짜_시각(_번호).xlsx'
VERSION_NAME = re.compile(re.escape(bv.SRC.stem) + r"(?:_(\d{8}_\d{6})(?:_(\d+))?)?\.(?:xlsx|xlsm)", re.IGNORECASE)
READING = "✖ 엑셀을 다시 읽는 중입니다. 읽기가 끝날 때까지 결과를 사용할 수 없습니다."
RETRY_SECONDS = 3


def version_key(path):
    """파일 이름의 (날짜·시각, 번호). 날짜가 없는 원본 이름은 ("", 1). 최신 파일 선택에 같이 쓴다."""
    m = VERSION_NAME.fullmatch(Path(path).name)
    return (m.group(1) or "", int(m.group(2) or 1)) if m else None


def read_last():
    try:
        return Path(LAST.read_text(encoding="utf-8").strip())
    except (OSError, UnicodeError):
        return None


def latest_excel():
    """exe 폴더와 마지막으로 쓴 엑셀의 폴더에서, 파일 이름의 저장 시각이 가장 최근인 정량 엑셀.
    수정 시각은 쓰지 않는다(예전 파일을 열어 저장하면 최신처럼 보이기 때문). 없으면 None."""
    folders = ([DATA] if DATA else []) + [bv.HERE]
    last = read_last()
    try:
        if last and last.parent.is_dir() and last.parent.resolve() not in [f.resolve() for f in folders]:
            folders.append(last.parent)
    except OSError:
        pass
    found = []
    for folder in folders:
        try:
            for f in folder.iterdir():
                m = VERSION_NAME.fullmatch(f.name)  # Excel 잠금 파일(~$...)과 임시 파일은 제외된다
                if m and f.is_file():
                    found.append(((m.group(1) or "", int(m.group(2) or 1), folder == (DATA or bv.HERE)), f))
        except OSError:
            pass
    return max(found, key=lambda x: x[0])[1] if found else None


def startup_notice():
    """이름 규칙이 달라 자동 선택에서 빠진, 마지막으로 쓴 엑셀이 있으면 알린다."""
    last = read_last()
    if last and last.is_file() and not VERSION_NAME.fullmatch(last.name):
        return (f"✖ 마지막으로 사용한 '{last.name}'은 이름 규칙이 달라 자동으로 선택하지 않았습니다. "
                "지금 읽은 파일이 맞는지 확인하고, 다르면 [엑셀 파일 선택]으로 고르십시오.")
    return ""


class Source:
    """tick()을 자주 부르면 파일 변경을 확인해 별도 스레드에서 읽는다.
    stale이 비어 있지 않으면 화면의 데이터(data)를 결과에 쓰면 안 된다."""

    def __init__(self, fixed=None):
        self.fixed = Path(fixed) if fixed else None  # 실행 인자로 지정한 파일은 기억하지 않는다
        self.path = self.fixed or latest_excel() or bv.SRC
        self.notice = "" if self.fixed else startup_notice()
        # 1) 마지막에 고른 다른 폴더의 파일이 자동 선택되면 알린다
        if not self.fixed and not self._in_program_folder():
            outside = f"✖ 프로그램 폴더가 아닌 곳의 엑셀을 자동으로 선택했습니다: {self.path} — 지금 써야 할 파일이 맞는지 확인하십시오."
            self.notice = f"{outside} {self.notice}".strip()
        self.data = None
        self.error = ""
        self.stale = ""
        self.stamp = None    # data를 읽은 시점의 파일 상태
        self.job = None      # 읽는 중인 작업
        self.retry_at = 0

    def _in_program_folder(self):
        try:
            return self.path.parent.resolve() in (bv.HERE, DATA.resolve() if DATA else bv.HERE)
        except OSError:
            return False

    def choose(self, path):
        self.path = Path(path)
        self.stamp = self.job = None  # 직접 고르면 시각·크기가 같아도 반드시 다시 읽는다
        self.retry_at = 0
        self.error = ""
        self.notice = ""  # 직접 골랐으므로 시작할 때의 선택 안내는 지운다
        if not self.fixed:
            try:
                LAST.write_text(str(self.path.resolve()), encoding="utf-8")
            except OSError:
                pass

    def newer(self):
        """지금 파일보다 최신인 저장본의 이름. 없으면 ''."""
        newest = None if self.fixed else latest_excel()
        try:
            return newest.name if newest and newest.resolve() != self.path.resolve() else ""
        except OSError:
            return ""

    def _stamp(self):
        st = self.path.stat()
        return str(self.path.resolve()), st.st_mtime_ns, st.st_size

    def _fail(self, e):
        self.error = f"{type(e).__name__}: {e}".replace(
            "장비 결과표는 뷰어 화면의 [새 검량선 가져오기]에서 선택하십시오.",
            "장비 결과표는 이 프로그램에서 읽을 수 없습니다.")  # 가져오기는 2단계
        self.stale = f"✖ 엑셀을 읽지 못해 화면은 이전 파일의 내용입니다. 파일을 확인하거나 다시 선택하십시오. ({self.error})"
        self.retry_at = time.monotonic() + RETRY_SECONDS  # Excel이 저장하는 중일 수 있으므로 다시 시도한다
        # 시각과 크기가 같은 다른 내용으로 돌아올 수 있으므로, 다시 읽기에 성공해야 차단을 푼다
        self.stamp = None

    def _start(self, stamp):
        job = dict(stamp=stamp, data=None, error=None)
        path = self.path

        def work():
            try:
                data = bv.build(path)
                if not data["items"]:  # 읽기 오류로 처리해야 결과가 차단되고 다른 파일을 고를 수 있다
                    raise ValueError("계산할 수 있는 검량선이 없습니다. Calibration_Final의 Slope·Intercept를 확인하십시오.")
                job["data"] = data
            except Exception as e:
                job["error"] = e

        job["thread"] = threading.Thread(target=work, daemon=True)
        self.job = job
        job["thread"].start()

    def tick(self):
        """새로 읽은 데이터가 있으면 True."""
        try:
            stamp = self._stamp()
        except OSError as e:
            self.job = None
            self._fail(e)
            return False
        if self.job:
            if self.job["thread"].is_alive():
                if not self.error:
                    self.stale = READING
                return False
            job, self.job = self.job, None
            if job["stamp"] == stamp:  # 읽는 동안 파일이 바뀌었거나 다른 파일을 골랐으면 버리고 다시 읽는다
                if job["error"] is not None:
                    self._fail(job["error"])
                    return False
                self.data, self.stamp, self.error, self.stale = job["data"], stamp, "", ""
                return True
        if stamp == self.stamp:
            self.error = self.stale = ""
            return False
        if not self.error and self.stale != READING:
            # 읽기를 시작하면 화면 갱신이 느려진다. 먼저 차단 상태를 알려 화면에 그리게 하고, 다음 차례에 읽는다
            self.stale = READING
            return False
        if time.monotonic() >= self.retry_at:
            self._start(stamp)
        return False
