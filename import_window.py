# -*- coding: utf-8 -*-
"""새 검량선 가져오기(전용 창). 장비 결과 엑셀(표준액 7점)을 읽어 기존 검량선과 비교하고, 선택한 대로 '새 엑셀 파일'을
저장한다. 현재 엑셀은 바꾸지 않는다. 읽기·비교·저장은 importer.py(브라우저판과 같은 코드)가 하고, 이 파일은 화면만 담당한다.
네트워크 통신을 하지 않는다."""
import math, sys, threading, zipfile
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
import build_viewer as bv
import importer
import viewer_logic as vl
from openpyxl.utils.exceptions import InvalidFileException

MAX_UPLOAD = 20 * 1024 * 1024
KINDS = (("trimi", "Trimipramine-d3"), ("desi", "Desipramine-d3"))
CRITERIA = (("r2", "R² 우선 (기존 구간 선택과 대부분 일치)"), ("acc", "역산 오차 우선 (±20% 안의 점 비율 → 평균 오차)"))
OPEN = {}  # 이미 열린 가져오기 창


def span(r):
    return f"{vl.js_str(r[0])}-{vl.js_str(r[1])}" if r else "–"


def pct(v):
    return "–" if v is None else ("+" if v > 0 else "") + vl.js_str(vl.js_round(v * 100)) + "%"


def explain(error):
    """오류를 화면에 보여줄 한국어 문구로."""
    if isinstance(error, (zipfile.BadZipFile, InvalidFileException)):
        return "엑셀(.xlsx) 파일이 아니거나 손상되었습니다."
    if isinstance(error, PermissionError):
        return f"파일을 쓸 수 없습니다. 엑셀 폴더의 권한을 확인하십시오. ({error})"
    if isinstance(error, ValueError):
        return str(error)
    return f"{type(error).__name__}: {error}"


def stamp_of(path):
    st = Path(path).stat()
    return str(Path(path).resolve()), st.st_mtime_ns, st.st_size


def open_window(app):
    """이미 열려 있으면 앞으로 가져온다."""
    window = OPEN.get(id(app))
    if window is not None and window.winfo_exists():
        window.deiconify()
        window.lift()
        return window
    window = ImportWindow(app)
    OPEN[id(app)] = window
    return window


class Progress(tk.Toplevel):
    """'작업중' 막대창. 얼마나 진행되었고 얼마나 남았는지 보여준다. 일이 끝나면 저절로 닫힌다."""

    def __init__(self, owner, text):
        super().__init__(owner)
        ui, px = owner.ui, owner.px
        self.withdraw()  # 자리를 잡기 전에 구석에서 깜빡이지 않게
        self.title("작업중")
        self.configure(bg=ui.CARD)
        self.resizable(False, False)
        self.protocol("WM_DELETE_WINDOW", lambda: None)  # 읽거나 저장하는 중에는 닫지 않는다
        tk.Label(self, text=f"작업중… {text}", bg=ui.CARD, font=ui.F_BOLD).pack(padx=24, pady=(18, 8))
        self.bar = ttk.Progressbar(self, length=int(360 * px), maximum=100, mode="determinate")
        self.bar.pack(padx=24)
        self.percent = tk.Label(self, bg=ui.CARD, fg=ui.INK2, font=ui.F)
        self.percent.pack(padx=24, pady=(8, 16))
        self.owner = owner
        self.show(0)

    def place(self):
        """가져오기 창 가운데에 띄운다. 그 창이 최소화되어 있으면 다시 보일 때까지 기다린다."""
        owner = self.owner
        if self.state() != "withdrawn" or not owner.winfo_viewable():
            return
        self.update_idletasks()
        x = owner.winfo_rootx() + (owner.winfo_width() - self.winfo_reqwidth()) // 2
        y = owner.winfo_rooty() + (owner.winfo_height() - self.winfo_reqheight()) // 3
        self.geometry(f"+{x}+{y}")  # 주 화면 왼쪽·위 모니터는 좌표가 음수다
        self.transient(owner)  # 최소화된 창에 미리 묶으면 복원한 뒤에도 안 보인다
        self.deiconify()

    def show(self, fraction):
        done = min(99, max(0, int(fraction * 100)))  # 끝나기 전에는 100%로 보이지 않게
        self.bar["value"] = done
        self.percent.config(text=f"{done}% 완료 · {100 - done}% 남음")
        self.place()


class ImportWindow(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app
        self.ui = sys.modules[type(app).__module__]  # 화면 부품과 색은 본 창과 같은 것을 쓴다
        self.px = app.px
        self.P = None            # 미리보기 결과(importer.analyze + 확인용 값)
        self.parsed = None
        self.sel, self.on, self.tab, self.manual = {}, {}, {}, {}  # 약물별 선택
        self.refs = {}           # 새 약물의 참고농도 {약물: {t, x, l, source}}
        self.linear = True
        self.busy = False
        self.asking = False     # 파일 선택 창이나 확인 창이 떠 있는 중(두 번째 누름과 창 닫기를 막는다)
        self.job = None
        self.progress = None     # '작업중' 막대창
        self.saved = False
        self.ref_vars = {}
        self.rows = []
        self.detail_name = None  # 오른쪽 상세 화면이 보여주는 약물
        self.title("새 검량선 가져오기")
        self.configure(bg=self.ui.PAGE)
        self.transient(app.root)
        self.geometry(f"{min(int(1180 * self.px), self.winfo_screenwidth() - 40)}x"
                      f"{min(int(800 * self.px), self.winfo_screenheight() - 80)}+30+30")
        self.minsize(int(860 * self.px), int(520 * self.px))
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.build()

    # ------------------------------------------------------------ 화면 구성
    def build(self):
        ui = self.ui
        top, box = ui.card(self)
        top.pack(side="top", fill="x", padx=10, pady=(10, 0))
        ui.Wrap(box, fg=ui.INK2, font=ui.F_SMALL, text=(
            "장비 결과를 붙여넣은 엑셀(전체 표 또는 정리한 표)을 고릅니다. 표준액(Standard) 행만 사용하고 검체 행은 쓰지 않습니다. "
            "Trimipramine-d3(기본)와 Desipramine-d3(D3-Desipramine 1 행)를 IS로 한 검량선을 각각 만듭니다. 농도 단위는 mg/L입니다. "
            "현재 엑셀은 수정하지 않고 새 파일로 저장합니다.")).pack(fill="x")
        row = tk.Frame(box, bg=ui.CARD)
        row.pack(fill="x", pady=(8, 0))
        self.pick_button = ui.flat_button(row, "장비 결과 엑셀 선택", self.choose)
        self.pick_button.pack(side="left")
        tk.Label(row, text="자동 선택 기준", bg=ui.CARD, fg=ui.INK2, font=ui.F_SMALL).pack(side="left", padx=(14, 4))
        self.criterion = tk.StringVar(value="r2")
        for value, text in CRITERIA:
            tk.Radiobutton(row, text=text, value=value, variable=self.criterion, bg=ui.CARD, font=ui.F,
                           activebackground=ui.CARD, command=self.on_criterion).pack(side="left", padx=(0, 10))
        self.message = tk.Frame(self, bg=ui.PAGE)
        self.message.pack(side="top", fill="x")
        self.summary = tk.Frame(self, bg=ui.PAGE)
        self.summary.pack(side="top", fill="x")

        # 아래 막대: 원자료 보관, 최신본 경고, 저장
        self.bar = tk.Frame(self, bg=ui.CARD, highlightbackground=ui.AXIS, highlightthickness=1)
        self.bar.pack(side="bottom", fill="x")
        self.keep_raw = tk.BooleanVar()
        self.allow_old = tk.BooleanVar()
        self.old_box = tk.Frame(self.bar, bg=ui.RED)
        inner = tk.Frame(self.old_box, bg=ui.CARD)
        inner.pack(fill="x", padx=3, pady=3)
        self.old_text = ui.Wrap(inner, fg=ui.RED, font=ui.F_BOLD)
        self.old_text.pack(fill="x", padx=6)
        tk.Checkbutton(inner, text="위험을 알고 있으며, 이 예전 파일을 바탕으로 저장합니다", variable=self.allow_old,
                       bg=ui.CARD, font=ui.F, activebackground=ui.CARD, command=self.update_bar).pack(anchor="w", padx=6)
        self.keep_check = tk.Checkbutton(self.bar, text="대표 검량선을 기존 유지한 약물도 새 원자료(ion 1·2)를 Raw data에 보관",
                                         variable=self.keep_raw, bg=ui.CARD, font=ui.F, activebackground=ui.CARD,
                                         command=self.update_bar)
        self.keep_check.pack(anchor="w", padx=10, pady=(6, 0))
        ui.Wrap(self.bar, fg=ui.INK2, font=ui.F_SMALL, text=(
            "새 검량선을 선택한 약물은 이 칸과 관계없이 ion 1·2의 새 원자료를 모두 저장합니다. 체크 해제한 약물은 검량선을 바꾸지 않습니다"
            "(짝 ion의 새 원자료는 함께 보관될 수 있습니다).")
                ).pack(fill="x", padx=10)
        line = tk.Frame(self.bar, bg=ui.CARD)
        line.pack(fill="x", padx=10, pady=8)
        self.save_button = ui.flat_button(line, "선택대로 새 엑셀 저장", self.save)
        self.save_button.config(font=ui.F_BOLD)
        self.save_button.pack(side="left")
        self.count = ui.Wrap(line, fg=ui.INK2, font=ui.F_SMALL)
        self.count.pack(side="left", fill="x", expand=True, padx=(12, 0))

        self.body = tk.Frame(self, bg=ui.PAGE)
        self.body.pack(side="top", fill="both", expand=True, pady=(6, 0))
        side = tk.Frame(self.body, bg=ui.CARD, width=int(280 * self.px), highlightbackground=ui.GRID,
                        highlightthickness=1)
        side.pack(side="left", fill="y")
        side.pack_propagate(False)
        tk.Label(side, text="약물 이름 검색", bg=ui.CARD, fg=ui.INK2, font=ui.F_SMALL, anchor="w").pack(
            fill="x", padx=10, pady=(8, 0))
        self.query = tk.StringVar()
        tk.Entry(side, textvariable=self.query, font=(ui.FAMILY, 11), relief="solid", bd=1).pack(fill="x", padx=10, pady=4)
        self.query.trace_add("write", lambda *a: self.on_query())
        self.list_count = ui.Wrap(side, fg=ui.INK2, font=ui.F_SMALL)
        self.list_count.pack(fill="x", padx=10)
        box = tk.Frame(side, bg=ui.CARD)
        box.pack(fill="both", expand=True, pady=(4, 0))
        self.listbox = tk.Listbox(box, font=ui.F, activestyle="none", exportselection=False, relief="flat",
                                  highlightthickness=0, selectbackground=ui.BLUE, selectforeground="white")
        bar = ttk.Scrollbar(box, orient="vertical", command=self.listbox.yview)
        self.listbox.config(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        self.listbox.pack(side="left", fill="both", expand=True)
        self.listbox.bind("<<ListboxSelect>>", self.on_list)
        self.page = ui.Scrolled(self.body)
        self.page.pack(side="left", fill="both", expand=True)
        self.page.body.columnconfigure(0, weight=1)
        self.bind("<MouseWheel>", lambda e: self.page.wheel(e.delta))
        self.cur = None  # 지금 보는 약물 이름
        self.update_bar()

    def post(self, parent, text, kind=""):
        """kind: '' 주의(노랑), 'bad' 위험(빨강), 'info' 안내(파랑)"""
        ui = self.ui
        box = tk.Frame(parent, bg={"bad": ui.RED, "info": ui.BLUE}.get(kind, ui.AMBER))
        ui.Wrap(box, text=text, bg=ui.CARD, padx=8, pady=4).pack(fill="x", padx=(5, 0), pady=1)
        box.pack(fill="x", padx=10, pady=(6, 0))

    def say(self, *notes):
        for child in self.message.winfo_children():
            child.destroy()
        for text, kind in notes:
            self.post(self.message, text, kind)

    # ------------------------------------------------------------ 파일 읽기
    def crit(self):
        return self.criterion.get()

    def set_busy(self, busy):
        self.busy = busy
        self.pick_button.config(state="disabled" if busy else "normal")
        self.update_bar()

    def run(self, work, done, text):
        """오래 걸리는 일은 따로 실행하고, 끝나면 화면에서 처리한다. 창이 멈추지 않게 한다.
        work는 진행률(0~1)을 알리는 함수를 받고, 그동안 '작업중' 막대창을 보여준다."""
        job = dict(result=None, error=None, thread=None, progress=0.0)

        def target():
            try:
                job["result"] = work(lambda fraction: job.update(progress=fraction))  # 화면은 아래 wait에서만 바꾼다
            except Exception as e:  # 화면에 그대로 알린다
                job["error"] = e
        job["thread"] = threading.Thread(target=target, daemon=True)
        self.job = job
        job["thread"].start()
        self.open_progress(text)

        def wait():
            if not self.winfo_exists() or self.job is not job:
                return
            if job["thread"].is_alive():
                self.show_progress(job["progress"])
                self.after(100, wait)
                return
            self.job = None
            self.close_progress()
            done(job["result"], job["error"])
        self.after(100, wait)

    # 막대창은 보여주기만 한다. 만들거나 그리다 실패해도 작업은 계속하고, 끝난 뒤의 처리도 그대로 한다
    def open_progress(self, text):
        self.close_progress()
        try:
            self.progress = Progress(self, text)
        except Exception:
            self.close_progress()

    def show_progress(self, fraction):
        if self.progress is None:
            return
        try:
            self.progress.show(fraction)
        except Exception:
            self.close_progress()

    def close_progress(self):
        self.progress = None
        for child in self.winfo_children():  # 만들다 만 막대창까지 닫는다
            if isinstance(child, Progress):
                child.destroy()

    def choose(self):
        if self.busy or self.asking:
            return
        app = self.app
        if app.state.stale or not app.data:
            self.say(("✖ 엑셀을 정상적으로 읽은 뒤에 가져올 수 있습니다. 본 창의 상태를 확인하십시오.", "bad"))
            return
        self.asking = True
        try:
            name = filedialog.askopenfilename(parent=self, title="장비 결과 엑셀 선택",
                                              filetypes=[("Excel 파일", "*.xlsx *.xlsm")])
        finally:
            self.asking = False
        if not name:
            return
        self.reset_view()
        self.say(("읽는 중…", "info"))
        self.set_busy(True)
        path = app.source.path
        source = Path(name)

        def work(report):
            with open(source, "rb") as f:
                content = f.read(MAX_UPLOAD + 1)  # 읽은 길이로 검사한다(읽는 동안 커진 파일도 막는다)
            if not content:
                raise ValueError("파일이 비었습니다.")
            if len(content) > MAX_UPLOAD:
                raise ValueError("파일이 20MB보다 큽니다.")
            stamp = stamp_of(path)
            parsed = importer.parse(content)
            report(0.05)
            analysis = importer.analyze(parsed, bv.build(path, lambda done: report(0.05 + 0.95 * done)))
            return parsed, analysis, stamp, path

        self.run(work, lambda result, error: self.loaded(result, error, source.name), "장비 결과를 읽는 중")

    def loaded(self, result, error, filename):
        self.set_busy(False)
        if error is not None:
            self.say((f"✖ {explain(error)}", "bad"))
            return
        parsed, analysis, stamp, path = result
        self.parsed, self.base_path, self.stamp = parsed, path, stamp
        newer = "" if self.app.source.fixed else self.app.source.newer()
        self.P = dict(analysis, source=filename, excel=str(path), newer=newer)
        self.sel, self.on, self.tab, self.manual, self.refs, self.ref_vars = {}, {}, {}, {}, {}, {}
        self.allow_old.set(False)
        self.keep_raw.set(False)
        self.say()
        self.reset_choices()
        self.render()

    def reset_view(self):
        self.P = self.parsed = None
        self.saved = False
        for frame in (self.summary,):
            for child in frame.winfo_children():
                child.destroy()
        self.cur = None
        self.rows = []
        self.listbox.delete(0, "end")
        self.list_count.config(text="")
        self.clear_detail()
        self.update_bar()

    def clear_detail(self):
        self.detail_name = None
        for child in self.page.body.winfo_children():
            child.destroy()

    # ------------------------------------------------------------ 선택 상태
    def reset_choices(self):
        """선택 기준을 바꿔도 해제한 약물과 직접 고른 값은 유지한다."""
        for d in self.P["drugs"]:
            auto = dict(trimi=d["trimi"]["pick"][self.crit()], desi=d["desi"]["pick"][self.crit()] if d["desi"] else "keep")
            self.sel[d["name"]] = {**auto, **self.manual.get(d["name"], {})}
            if d["name"] not in self.on:
                self.on[d["name"]] = not d.get("newDrug")  # 새 약물은 직접 체크해야 추가한다
            self.tab.setdefault(d["name"], "trimi")

    def on_criterion(self):
        if self.P and not self.busy:
            self.reset_choices()
            self.render()
        elif self.P:
            self.criterion.set(self.shown_criterion)  # 저장하는 중에는 기준을 바꾸지 않는다

    def remember(self, name, kind):
        self.manual.setdefault(name, {})[kind] = self.sel[name][kind]

    def choose_candidate(self, d, kind, key):
        """약물의 한 IS 검량선을 고른다(콤보 상자와 표의 줄 누르기가 같다)."""
        name = d["name"]
        if self.busy:
            self.render_detail()  # 저장하는 중에는 선택을 바꾸지 않고 화면을 원래대로
            return
        was_off = self.sel[name]["trimi"] == "keep"
        if kind == "desi" and d["isNew"] and was_off:
            return  # 새 ion 행을 추가하지 않으면 그 ion의 Desipramine-d3도 반영할 수 없다
        self.sel[name][kind] = key
        self.tab[name] = kind
        self.remember(name, kind)
        if d["isNew"] and was_off and key != "keep" and kind == "trimi" and d["desi"]:
            # 다시 켤 때는 직접 고른 Desipramine-d3 선택을 먼저 되살리고, 고른 적이 없으면 추천을 쓴다
            self.sel[name]["desi"] = self.manual.get(name, {}).get("desi", d["desi"]["pick"][self.crit()])
        self.render()

    def fresh(self, kind):
        return sum(1 for d in self.P["drugs"] if self.on.get(d["name"]) and self.sel[d["name"]][kind] != "keep")

    # ------------------------------------------------------------ 그리기
    def render(self):
        if not self.P:
            return
        self.shown_criterion = self.crit()
        for d in self.P["drugs"]:  # 새 ion 행을 추가하지 않으면 그 ion의 Desipramine-d3도 반영할 수 없다
            if d["isNew"] and self.sel[d["name"]]["trimi"] == "keep":
                self.sel[d["name"]]["desi"] = "keep"
        self.render_summary()
        self.render_list()
        self.render_detail()
        self.update_bar()

    def render_summary(self):
        """요약과 주의 사항. 많아도 약물 화면을 밀어내지 않도록 높이가 정해진 상자에 담는다."""
        P, ui = self.P, self.ui
        for child in self.summary.winfo_children():
            child.destroy()
        box = tk.Frame(self.summary, bg=ui.CARD, highlightbackground=ui.GRID, highlightthickness=1)
        box.pack(fill="x", padx=10, pady=(6, 0))
        text = tk.Text(box, height=7, wrap="word", font=ui.F_SMALL, relief="flat", bg=ui.CARD, bd=0, padx=10, pady=6,
                       cursor="arrow")
        bar = ttk.Scrollbar(box, orient="vertical", command=text.yview)
        text.config(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        text.pack(side="left", fill="x", expand=True)
        text.tag_configure("head", font=ui.F_BOLD)
        text.tag_configure("bad", foreground=ui.RED, font=ui.F_BOLD)
        text.tag_configure("warn", foreground="#8a5a00")
        text.tag_configure("info", foreground=ui.BLUE)
        text.tag_configure("dim", foreground=ui.INK2)
        lines = [(f"{P['source']} · 표준액 {P['standards']}개 · 가져올 수 있는 약물 {len(P['drugs'])}개", "head"),
                 (f"현재 엑셀: {P['excel']}", "dim"), (f"장비 데이터 파일: {', '.join(P['dataFiles'])}", "dim"),
                 (f"사용하지 않은 검체 행 {P['ignored']}개 · IS가 연결되지 않은 항목(정량 안 함) {P['noIS']}개 · "
                  f"이 파일에 없어 그대로 두는 약물 {P['missingFromFile']}개", "dim")]
        if P["outside"]:
            lines.append((f"약물명 끝에 ion 번호(1 또는 2)가 없어 반영할 수 없음: {', '.join(P['outside'])}", "dim"))
        new_names = sorted({d["drug"] for d in P["drugs"] if d.get("newDrug")})
        if new_names:
            lines.append((f"! 목록에 없는 새 약물이 있습니다: {', '.join(new_names)}. 추가하려면 그 약물의 [저장 대상] 칸을 "
                          "체크하십시오. 이름 표기가 다를 뿐인 기존 약물이 아닌지 먼저 확인하십시오.", "warn"))
        if P["renamed"]:
            lines.append(("! 표기가 달라 같은 약물로 연결했습니다. 확인하십시오: " + ", ".join(P["renamed"]), "warn"))
        if P["desiProblem"]:
            lines.append(("! " + P["desiProblem"], "warn"))
        for name, why in P["rejected"].items():
            lines.append((f"⛔ {name}: 이 약물은 가져올 수 없습니다. {why}", "bad"))
        if len(P["dataFiles"]) > 1:
            lines.append(("! 표준액이 여러 장비 파일에서 왔습니다.", "warn"))
        lines.append(("점수가 좋다고 검량선이 적합하다는 뜻은 아닙니다. 검체 분석에 쓴 IS와 조건에 맞는 검량선인지 확인하십시오. "
                      "앞·중간·뒤 구간은 검량 범위가 서로 다릅니다.", "info"))
        for line, tag in lines:
            text.insert("end", line + "\n", tag)
        text.config(state="disabled")
        self.summary_text = text

    def render_list(self):
        if not self.P:
            return
        q = self.query.get().strip().lower()
        self.rows = [d["name"] for d in self.P["drugs"] if q in d["name"].lower()]
        self.list_count.config(text=f"{len(self.rows)}개 표시 · ☑ 저장 대상")
        self.listbox.delete(0, "end")
        by_name = {d["name"]: d for d in self.P["drugs"]}
        for name in self.rows:
            d = by_name[name]
            changed = self.on[name] and any(self.sel[name][k] != "keep" for k, _ in KINDS if d[k])
            tag = " [새 약물]" if d.get("newDrug") else " [새 ion]" if d["isNew"] else ""
            self.listbox.insert("end", f"{'☑' if self.on[name] else '☐'} {name}{tag}{'  → 새 검량선' if changed else ''}")
        if self.cur not in self.rows:
            self.cur = self.rows[0] if self.rows else None
        if self.cur in self.rows:
            k = self.rows.index(self.cur)
            self.listbox.selection_clear(0, "end")
            self.listbox.selection_set(k)
            self.listbox.see(k)

    def on_query(self):
        """검색어가 바뀌면 목록뿐 아니라 상세 화면도 같은 약물로 맞춘다."""
        self.render_list()
        if self.cur != self.detail_name:
            self.render_detail()

    def on_list(self, event=None):
        chosen = self.listbox.curselection()
        if self.P and chosen and self.rows[chosen[0]] != self.detail_name:
            self.cur = self.rows[chosen[0]]
            self.render_detail()

    def drug(self, name):
        return next(d for d in self.P["drugs"] if d["name"] == name)

    def render_detail(self):
        self.clear_detail()
        if not self.P or self.cur is None:
            return
        ui, d = self.ui, self.drug(self.cur)
        name = d["name"]
        self.detail_name = name
        kind = self.tab[name] if d[self.tab[name]] else "trimi"
        part, old, chosen = d[kind], d[kind]["old"], self.sel[name][kind]
        parent = self.page.body
        row = 0

        def place(widget):
            nonlocal row
            widget.grid(row=row, column=0, sticky="ew", padx=10, pady=(0, 8))
            row += 1

        place_refs = self.ref_panel(parent, d)
        if place_refs:
            place(place_refs)
        outer, box = ui.card(parent)
        place(outer)
        head = tk.Frame(box, bg=ui.CARD)
        head.pack(fill="x")
        on = tk.BooleanVar(value=self.on[name])
        label = f"저장 대상: {name}" + (" [새 약물 추가] 체크해야 저장됩니다" if d.get("newDrug") else
                                      " [새 ion 행 추가]" if d["isNew"] else "")
        tk.Checkbutton(head, text=label, variable=on, bg=ui.CARD, font=ui.F_BOLD, activebackground=ui.CARD,
                       command=lambda: self.toggle_on(name, on.get())).pack(side="left")
        sel_row = tk.Frame(box, bg=ui.CARD)
        sel_row.pack(fill="x", pady=(6, 0))
        for k, title in KINDS:
            self.selector(sel_row, d, k, title)
        tabs = tk.Frame(box, bg=ui.CARD)
        tabs.pack(fill="x", pady=(8, 0))
        for k, title in KINDS:
            button = ui.flat_button(tabs, f"{title} 비교 보기", lambda k=k: self.show_tab(name, k),
                                    state="normal" if d[k] else "disabled")
            ui.set_pressed(button, kind == k)
            button.pack(side="left", padx=(0, 6))
        notes = tk.Frame(box, bg=ui.CARD)
        notes.pack(fill="x")
        if old["exists"] and not old["valid"]:
            self.post(notes, "기존 검량선은 평가할 수 없어 점수 비교에서 제외했습니다: " + old["why"])
        for text in part["notes"]:
            self.post(notes, "! " + text)

        # 기존·새 검량선 비교표. 줄을 누르면 그 검량선을 고른다
        heads = ("검량선 (★ 새 구간 중 최고)", "구간 mg/L", "기울기", "절편", "R²", "±20% 안", "평균 오차", "최대 오차")
        table = ttk.Treeview(box, columns=heads, show="headings", selectmode="none", height=len(part["candidates"]) + 1)
        for h, width in zip(heads, (230, 100, 90, 90, 70, 80, 80, 80)):
            table.heading(h, text=h)
            table.column(h, width=int(width * self.px), anchor="w" if h.startswith("검량선") else "e")
        table.tag_configure("chosen", background=ui.SEL, font=ui.F_BOLD)
        keys = []

        def add(key, text, v, tag):
            table.insert("", "end", tags=("chosen",) if chosen == key else (), values=(
                text + tag, span(v.get("range")), vl.fmt_plain(v.get("slope")), vl.fmt_plain(v.get("icpt")),
                "–" if v.get("r2") is None else vl.to_fixed(v["r2"], 4), f"{v['within']}/{v['n']}" if v.get("n") else "–",
                pct(v["meanErr"]).replace("+", "") if v.get("n") else "–", pct(v["maxErr"]) if v.get("n") else "–"))
            keys.append(key)

        add("keep", "기존 검량선" if old["exists"] else "기존 검량선 없음 (반영 안 함)", old,
            " ✖ 평가 불가" if old["exists"] and not old["valid"] else "")
        for c in part["candidates"]:
            add(c["key"], "새 " + c["label"], c,
                (" ★" if part["best"][self.crit()] == c["key"] else "")
                + (f" (장비 제외점 {', '.join(map(vl.js_str, c['excludedByInstrument']))} 포함)" if c["excludedByInstrument"] else ""))
        table.pack(fill="x", pady=(8, 0))

        def on_row(event):
            r = table.identify_row(event.y)
            if r:
                self.choose_candidate(d, kind, keys[table.index(r)])
            return "break"
        table.bind("<Button-1>", on_row)
        tk.Label(box, text="표의 줄을 누르면 그 검량선을 고릅니다.", bg=ui.CARD, fg=ui.INK2, font=ui.F_SMALL, anchor="w").pack(
            fill="x")

        c = next((x for x in part["candidates"] if x["key"] == chosen), None) or next(
            x for x in part["candidates"] if x["key"] == part["best"][self.crit()])
        title = f"y = {vl.fmt_plain(c['slope'])}·x {'−' if c['icpt'] < 0 else '+'} {vl.fmt_plain(abs(c['icpt']))} · " \
                f"R² {vl.to_fixed(c['r2'], 4)} · 구간 {span(c['range'])} mg/L · {dict(KINDS)[kind]} · {name}"
        bar = tk.Frame(box, bg=ui.CARD)
        bar.pack(fill="x", pady=(8, 0))
        ui.Wrap(bar, fg=ui.INK2, font=ui.F_SMALL, text=(
            f"● 새 {c['label']}    " + ("◇ 기존" if old.get("range") else "기존 검량선 없음") +
            f"  ({'선형 축: 사용 구간' if self.linear else '로그-로그 축'})")).pack(side="left", fill="x", expand=True)
        ui.flat_button(bar, "로그 축으로" if self.linear else "선형 축으로", self.toggle_scale).pack(side="right")
        ui.Wrap(box, font=ui.F_BOLD, text=title).pack(fill="x", pady=(4, 0))
        canvas = tk.Canvas(box, bg=ui.CARD, height=int(300 * self.px), highlightthickness=0)
        canvas.pack(fill="x")
        canvas.bind("<Configure>", lambda e, p=part, c=c: self.draw_chart(canvas, p, c))
        self.build_errors(box, part, c)

    def build_errors(self, box, part, c):
        ui = self.ui
        heads = ("표준 농도", "새 역산", "오차", "비고")
        table = ttk.Treeview(box, columns=heads, show="headings", selectmode="none", height=len(part["points"]))
        for h, width in zip(heads, (110, 110, 100, 260)):
            table.heading(h, text=h)
            table.column(h, width=int(width * self.px), anchor="w" if h == "비고" else "e")
        table.tag_configure("off", foreground=ui.MUTED)
        for i, p in enumerate(part["points"]):
            back = (p["ratio"] - c["icpt"]) / c["slope"]
            e = back / p["conc"] - 1
            used = c["start"] <= i < c["start"] + 5
            table.insert("", "end", tags=() if used else ("off",), values=(
                vl.js_str(p["conc"]), vl.fmt_plain(back), pct(e) + (" ▲" if used and abs(e) > .2 else ""),
                ("사용" if used else "제외") + (" · 장비 제외점" if p.get("use") == 0 else "")))
        table.pack(fill="x", pady=(8, 0))

    def selector(self, parent, d, kind, title):
        ui, part, name = self.ui, d[kind], d["name"]
        frame = tk.Frame(parent, bg=ui.CARD)
        frame.pack(side="left", padx=(0, 18), anchor="n")
        tk.Label(frame, text=title, bg=ui.CARD, fg=ui.INK, font=ui.F, anchor="w").pack(anchor="w")
        if not part:
            tk.Label(frame, text="자료 없음", bg=ui.CARD, fg=ui.INK2, font=ui.F_SMALL).pack(anchor="w")
            return
        locked = kind == "desi" and d["isNew"] and self.sel[name]["trimi"] == "keep"
        options = [("keep", "기존 유지" if part["old"]["exists"] else "행 추가 안 함" if d["isNew"] and kind == "trimi"
                    else "반영 안 함")] + [(c["key"], f"새 {c['label']} ({span(c['range'])})") for c in part["candidates"]]
        names = [text for _, text in options]
        box = ttk.Combobox(frame, values=names, state="disabled" if locked else "readonly", width=28, font=ui.F)
        box.set(dict(options)[self.sel[name][kind]])
        for event in ("<MouseWheel>", "<TouchpadScroll>") if tk.TkVersion >= 9 else ("<MouseWheel>",):
            box.bind(event, lambda e: "break")  # 휠을 굴리다가 선택이 모르게 바뀌지 않게 한다
        box.bind("<<ComboboxSelected>>", lambda e, o=options: self.choose_candidate(d, kind, o[box.current()][0]))
        box.pack(anchor="w")
        auto = part["pick"][self.crit()]
        recommend = "추천: 기존 유지" if auto == "keep" else "추천: " + next(
            c["label"] for c in part["candidates"] if c["key"] == auto)
        tk.Label(frame, text=recommend + (" (직접 변경함)" if self.sel[name][kind] != auto else ""), bg=ui.CARD,
                 fg=ui.INK2, font=ui.F_SMALL).pack(anchor="w")

    def ref_panel(self, parent, d):
        """새 약물의 참고농도 입력(약물당 한 번, ion 1·2 행에 함께 적용)."""
        first = next(x for x in self.P["drugs"] if x.get("newDrug") and x["drug"] == d["drug"]) if d.get("newDrug") else None
        if not first:
            return None  # 새 약물은 어느 ion을 보고 있어도 같은 입력칸을 보여준다(입력은 약물 단위로 공유)
        ui = self.ui
        frame = tk.Frame(parent, bg=ui.PAGE, highlightbackground=ui.AXIS, highlightthickness=1)
        tk.Label(frame, text=f"새 약물: {d['drug']}   참고 혈중농도(mg/L). 비워 두면 범위를 판정하지 않습니다. 입력하면 출처가 필요합니다.",
                 bg=ui.PAGE, font=ui.F_BOLD, anchor="w").pack(fill="x", padx=8, pady=(6, 0))
        grid = tk.Frame(frame, bg=ui.PAGE)
        grid.pack(fill="x", padx=8, pady=6)
        for col, (key, label, hint, width) in enumerate((("t", "치료농도", "예: 0.02-0.05", 16), ("x", "독성농도", "예: 0.5-1", 16),
                                                          ("l", "치사농도", "예: 1.5", 16), ("source", "출처", "문헌·자료명", 36))):
            tk.Label(grid, text=f"{label}  ({hint})", bg=ui.PAGE, fg=ui.INK2, font=ui.F_SMALL).grid(row=0, column=col,
                                                                                                  sticky="w", padx=(0, 8))
            var = self.ref_vars.get((d["drug"], key))
            if var is None:  # 다시 그려도 입력한 글자가 남도록 한 번만 만든다
                var = self.ref_vars[(d["drug"], key)] = tk.StringVar(value=self.refs.get(d["drug"], {}).get(key, ""))
                var.trace_add("write", lambda *a, drug=d["drug"], key=key, var=var:
                              self.refs.setdefault(drug, {}).__setitem__(key, var.get()))
            tk.Entry(grid, textvariable=var, width=width, font=ui.F, relief="solid", bd=1).grid(row=1, column=col, sticky="w",
                                                                                              padx=(0, 8))
        return frame

    def toggle_on(self, name, value):
        if self.busy:
            self.render_detail()
            return
        self.on[name] = value
        self.render_list()
        self.update_bar()

    def show_tab(self, name, kind):
        self.tab[name] = kind
        self.render_detail()

    def toggle_scale(self):
        self.linear = not self.linear
        self.render_detail()

    def draw_chart(self, canvas, part, c):
        ui, k, linear = self.ui, self.px, self.linear
        canvas.delete("all")
        W, H = max(canvas.winfo_width(), int(300 * k)), int(300 * k)
        L, R, T, B = 52 * k, 12 * k, 10 * k, 34 * k
        old = part["old"]
        new_pts = [p for i, p in enumerate(part["points"]) if (c["start"] <= i < c["start"] + 5 if linear else p["ratio"] > 0)]
        old_pts = [p for p in part["oldPoints"] if p["used"] and p["ratio"] is not None and p["conc"] is not None
                   and p["conc"] > 0 and (linear or p["ratio"] > 0)]
        ys = [p["ratio"] for p in new_pts + old_pts]
        ranges = [(c["slope"], c["icpt"], c["range"])] + ([(old["slope"], old["icpt"], old["range"])] if old.get("range") else [])
        if linear:
            for m, b, r in ranges:
                ys += [m * r[0] + b, m * r[1] + b]
            xs = [p["conc"] for p in new_pts + old_pts]
            xmin, xmax = 0, max(xs) * 1.06
            lo, hi = min([0] + ys), max(ys + [0]) * 1.08 or 1
        else:
            xmin, xmax = .0007, 1.5
            lo, hi = min(ys) / 2, max(ys) * 2
        if not (hi > lo and xmax > xmin and all(math.isfinite(v) for v in (lo, hi, xmax))):
            canvas.create_text(W / 2, H / 2, text="그래프를 그릴 수 없습니다.", fill=ui.INK2, font=ui.F)
            return
        X = vl.make_scale(xmin, xmax, L, W - R, not linear)
        Y = vl.make_scale(lo, hi, H - B, T, not linear)

        def nice(a, z):
            raw = (z - a) / 5
            p = 10.0 ** math.floor(math.log10(raw))
            step = next(m * p for m in (1, 2, 2.5, 5, 10) if m * p >= raw)
            out, v = [], math.ceil(a / step) * step
            while v <= z + step * 1e-6:
                out.append(float(f"{v:.10g}"))
                v += step
            return out

        def decades(a, z):
            return [10.0 ** e for e in range(math.ceil(math.log10(a)), math.floor(math.log10(z)) + 1)]

        for v in nice(xmin, xmax) if linear else (.001, .01, .1, 1):
            canvas.create_line(X(v), T, X(v), H - B, fill=ui.GRID)
            canvas.create_text(X(v), H - B + 14 * k, text=vl.fmt_plain(v), fill=ui.MUTED, font=ui.F_SMALL)
        for v in nice(lo, hi) if linear else decades(lo, hi):
            canvas.create_line(L, Y(v), W - R, Y(v), fill=ui.GRID)
            canvas.create_text(L - 6 * k, Y(v), text=vl.fmt_plain(v), anchor="e", fill=ui.MUTED, font=ui.F_SMALL)
        canvas.create_text((L + W - R) / 2, H - 10 * k, text="농도 (mg/L)", fill=ui.INK2, font=ui.F_SMALL)

        def curve(m, b, a, z, color, width, dash=None):
            if not linear and not (a > 0 and z > 0):
                return  # 로그 축에는 0 이하의 농도를 그릴 수 없다
            previous = None
            for n in range(121):
                x = a + (z - a) * n / 120 if linear else a * (z / a) ** (n / 120)
                y = m * x + b
                if y < lo or y > hi:
                    previous = None
                    continue
                here = X(x), Y(y)
                if previous and (not dash or (n // dash) % 2 == 0):
                    part_ = ui.clip_segment(*previous, *here, L, T, W - R, H - B)
                    if part_:
                        canvas.create_line(*part_, fill=color, width=width * k, capstyle="round")
                previous = here

        if old.get("range"):
            curve(old["slope"], old["icpt"], old["range"][0], old["range"][1], ui.ORANGE, 2, dash=6)
        curve(c["slope"], c["icpt"], c["range"][0], c["range"][1], ui.BLUE, 2.5)
        for p in old_pts:
            x, y, d = X(p["conc"]), Y(p["ratio"]), 5 * k
            canvas.create_polygon(x, y - d, x + d, y, x, y + d, x - d, y, fill="", outline=ui.ORANGE, width=1.5 * k)
        for i, p in enumerate(part["points"]):
            used = c["start"] <= i < c["start"] + 5
            if (not used) if linear else p["ratio"] <= 0:
                continue
            x, y, r = X(p["conc"]), Y(p["ratio"]), 4.5 * k
            if not (L - r <= x <= W - R + r and T - r <= y <= H - B + r):
                continue
            canvas.create_oval(x - r, y - r, x + r, y + r, fill=ui.BLUE if used else ui.CARD,
                               outline=ui.BLUE if used else ui.MUTED, width=2 * k)

    # ------------------------------------------------------------ 아래 막대와 저장
    def update_bar(self):
        P = self.P
        if not P:
            self.count.config(text="")
            self.save_button.config(state="disabled")
            self.old_box.pack_forget()
            return
        names = [d["name"] for d in P["drugs"] if self.on.get(d["name"])]
        fresh = lambda kind: sum(1 for n in names if self.sel[n][kind] != "keep")
        raw_only = self.keep_raw.get() and any(self.sel[n]["trimi"] == "keep" for n in names)
        self.count.config(text=f"새 검량선: Trimipramine-d3 {fresh('trimi')}개 · Desipramine-d3 {fresh('desi')}개 · "
                               f"체크 해제 {len(P['drugs']) - len(names)}개")
        if P["newer"]:
            self.old_text.config(text=f"⛔ 지금 파일은 최신 저장본이 아닙니다. 최신: {P['newer']}. "
                                      "저장하면 최신본의 변경이 빠진 파일이 새 최신본이 됩니다.")
            self.old_box.pack(fill="x", padx=10, pady=(6, 0), before=self.keep_check)
        else:
            self.old_box.pack_forget()
        blocked = (fresh("trimi") + fresh("desi") == 0 and not raw_only) or (bool(P["newer"]) and not self.allow_old.get())
        self.save_button.config(state="disabled" if blocked or self.busy else "normal")

    def ask_save(self, text):
        """저장 전 확인. 선택 내용 전체를 스크롤해 볼 수 있다."""
        ui = self.ui
        dialog = tk.Toplevel(self)
        dialog.title("새 엑셀 저장")
        dialog.configure(bg=ui.PAGE)
        dialog.transient(self)
        answer = {"ok": False}
        box = tk.Frame(dialog, bg=ui.PAGE)
        box.pack(fill="both", expand=True, padx=10, pady=(10, 0))
        view = tk.Text(box, wrap="word", font=ui.F, width=96, height=24, padx=10, pady=8, relief="solid", bd=1)
        bar = ttk.Scrollbar(box, orient="vertical", command=view.yview)
        view.config(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        view.pack(side="left", fill="both", expand=True)
        view.insert("1.0", text)
        view.config(state="disabled")
        row = tk.Frame(dialog, bg=ui.PAGE)
        row.pack(fill="x", padx=10, pady=10)

        def finish(ok):
            answer["ok"] = ok
            dialog.destroy()
        ui.flat_button(row, "저장", lambda: finish(True)).pack(side="left")
        ui.flat_button(row, "취소", lambda: finish(False)).pack(side="left", padx=(8, 0))
        dialog.protocol("WM_DELETE_WINDOW", lambda: finish(False))
        dialog.wait_visibility()
        dialog.grab_set()
        self.wait_window(dialog)
        return answer["ok"]

    def save(self):
        P, ui = self.P, self.ui
        if not P or self.busy or self.asking:
            return
        choices = {d["name"]: dict(self.sel[d["name"]]) for d in P["drugs"] if self.on[d["name"]]}
        lines = []
        for name, choice in choices.items():
            d = self.drug(name)
            added, adds = "", choice["trimi"] != "keep"
            if d.get("newDrug"):
                ref = self.refs.get(d["drug"], {})
                added = ("[새 약물 · 참고농도 " + " / ".join(ref.get(k) or "없음" for k in ("t", "x", "l")) + "] ") if adds \
                    else "[새 약물 · 행 추가 안 함] "
            elif d["isNew"]:
                added = "[새 ion 행 추가] " if adds else "[새 ion · 행 추가 안 함] "
            lines.append(f"{name}: {added}" + " / ".join(
                f"{title} " + ("반영 안 함" if choice[k] == "keep" else "새 " + next(
                    c["label"] for c in d[k]["candidates"] if c["key"] == choice[k])) for k, title in KINDS if d[k]))
        text = "다음과 같이 새 엑셀 파일을 저장합니다.\n\n" + "\n".join(lines) \
            + "\n\n새 검량선을 고른 약물은 ion 1·2의 새 원자료를 모두 Raw data에 저장합니다. 짝 ion이 체크 해제되어 있어도 "
        text += "그 짝 ion의 원자료가 함께 보관될 수 있으며, 이때 짝 ion의 검량선은 바뀌지 않습니다." \
            + (" 기존 유지 약물의 원자료도 보관합니다." if self.keep_raw.get() else "") \
            + "\n저장 후 뷰어는 새 파일을 읽습니다. 계속할까요?"
        self.asking = True  # 확인 창이 뜨기 전에 처리되는 두 번째 누름이 확인 창을 또 만들지 않게
        try:
            agreed = self.ask_save(text)
        finally:
            self.asking = False
        if not agreed or self.busy or self.P is not P:
            return
        source = self.app.source
        path = source.path
        criterion, keep_raw, allow_old = self.crit(), self.keep_raw.get(), self.allow_old.get()
        refs = {k: dict(v) for k, v in self.refs.items()}
        parsed, stamp, base_path, filename = self.parsed, self.stamp, self.base_path, P["source"]
        shown_newer = P["newer"]  # 사용자가 확인란으로 동의한 최신본
        self.set_busy(True)

        def work(report):
            if criterion not in ("r2", "acc"):
                raise ValueError("선택 기준이 올바르지 않습니다.")
            if Path(path) != Path(base_path) or stamp_of(path) != stamp:
                raise ValueError("미리보기 이후 현재 엑셀이 바뀌었습니다. 파일을 다시 선택해 비교하십시오.")
            newer = "" if source.fixed else source.newer()
            if newer and not (allow_old and newer == shown_newer):  # 동의는 사용자가 본 그 최신본에 대해서만 유효하다
                raise ValueError(f"지금 파일은 최신 저장본이 아닙니다(최신: {newer}). 이대로 저장하면 최신본의 변경이 빠진 파일이 "
                                 "새 최신본이 됩니다. [엑셀 파일 선택]으로 최신 파일을 고르거나, 아래에 나타난 확인란을 체크하십시오.")
            out = importer.save(path, parsed, P, choices, criterion, filename, keep_raw=keep_raw, refs=refs,
                                progress=report)
            if stamp_of(path) != stamp:  # 저장하는 동안 기준 엑셀이 바뀌었으면 서로 다른 시점의 내용이 섞였을 수 있다
                try:
                    Path(out).unlink()
                    removed = "새 파일은 지웠습니다"
                except OSError:
                    removed = f"새 파일을 지우지 못했습니다. 이 파일은 쓰지 말고 직접 지우십시오: {out}"
                raise ValueError(f"저장하는 동안 현재 엑셀이 바뀌어 저장을 취소했습니다({removed}). "
                                 "파일을 다시 선택해 비교하십시오.")
            return out

        self.run(work, lambda result, error: self.saved_done(result, error, path), "새 엑셀을 저장하는 중")

    def saved_done(self, out, error, previous):
        self.set_busy(False)
        source = self.app.source
        if error is not None:
            if self.P:  # 최신본 여부를 다시 계산해 확인란과 동의를 맞춘다
                self.P["newer"] = "" if source.fixed else source.newer()
                self.allow_old.set(False)
                self.update_bar()
            self.say((f"✖ {explain(error)}", "bad"))
            return
        switched = Path(source.path) == Path(previous)  # 저장하는 동안 본 창에서 다른 파일을 골랐으면 그 선택을 따른다
        notes = [(f"✓ 저장했습니다: {out}", "info"), (f"이전 파일은 그대로 있습니다: {previous}", "info")]
        if switched:
            notes.append(("본 창은 이제 새 파일을 읽습니다. 새 파일은 Excel에서 한 번 열어 확인하고 저장하십시오.", ""))
        else:
            notes.append(("저장하는 동안 본 창에서 다른 엑셀을 고르셨으므로 본 창은 그 파일을 그대로 읽습니다. "
                          "새 파일을 보려면 [엑셀 파일 선택]으로 고르십시오.", ""))
        self.say(*notes)
        self.reset_view()
        self.saved = True
        if switched:
            source.choose(out)
            self.app.poll_source()

    def close(self):
        if self.busy:  # 읽거나 저장하는 중에 닫으면 결과를 알릴 수 없다
            self.say(("작업 중입니다. 끝난 뒤에 닫으십시오.", ""))
            return
        if self.asking:  # 확인 창이 뜨는 도중에 닫으면 오류가 난다
            return
        if self.P and not self.saved and any(self.on.get(d["name"]) and any(
                self.sel[d["name"]][k] != "keep" for k, _ in KINDS if d[k]) for d in self.P["drugs"]):
            self.asking = True  # 이 물음이 떠 있는 동안 본 창이 먼저 닫히면 오류가 난다
            try:
                agreed = messagebox.askyesno("닫기", "아직 엑셀에 저장되지 않았습니다. 닫으면 선택한 내용이 사라집니다. 닫을까요?",
                                             parent=self)
            finally:
                self.asking = False
            if not agreed:
                return
        OPEN.pop(id(self.app), None)
        self.destroy()
