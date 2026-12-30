# -*- coding: utf-8 -*-
"""브라우저 없이 동작하는 검량선 뷰어(전용 창). 네트워크 통신을 하지 않는다. 조회·검량점 선택은 엑셀을 읽기만 하고,
새 검량선 가져오기(import_window.py)만 새 엑셀 파일을 저장한다.
사용:  py viewer_app.py [엑셀파일]
계산·판정은 viewer_logic.py, 파일 읽기는 excel_source.py에 있고 이 파일은 화면만 담당한다."""
import math, sys, traceback
import tkinter as tk
from tkinter import filedialog, ttk
import viewer_logic as vl
from excel_source import Source
import app_paths, build_viewer
from version import __version__

PAGE, CARD, INK, INK2, MUTED = "#f4f4f1", "#ffffff", "#0b0b0b", "#52514e", "#898781"
GRID, AXIS, BLUE, ORANGE, RED, AMBER, SEL, SHADE = ("#e1e0d9", "#c3c2b7", "#2a78d6", "#eb6834", "#c62f2f",
                                                    "#e6a100", "#e8f0fb", "#eef4fc")
REF_COLORS = ("#a9c8ee", "#7aa9e4", "#4a89da")
FAMILY = "Malgun Gothic"
F = (FAMILY, 10)
F_SMALL, F_BOLD, F_TITLE, F_BIG, F_VERDICT = (FAMILY, 9), (FAMILY, 10, "bold"), (FAMILY, 16, "bold"), \
    (FAMILY, 24, "bold"), (FAMILY, 12, "bold")
FILTERS = {"전체": "all", "확인 필요 + 주의": "flag", "확인 필요만": "bad"}
CRASH_TEXT = ("프로그램 오류가 발생했습니다.\n\n지금 화면의 어떤 내용도 결과로 사용하지 마십시오.\n"
              "프로그램을 닫고 다시 실행하십시오. 반복되면 아래 내용을 담당자에게 전달하십시오.")


def clip_segment(x0, y0, x1, y1, left, top, right, bottom):
    """선분에서 사각형 안에 있는 부분. 없으면 None."""
    dx, dy = x1 - x0, y1 - y0
    t0, t1 = 0.0, 1.0
    for p, q in ((-dx, x0 - left), (dx, right - x0), (-dy, y0 - top), (dy, bottom - y0)):
        if p == 0:
            if q < 0:
                return None
            continue
        t = q / p
        if p < 0:
            t0 = max(t0, t)
        else:
            t1 = min(t1, t)
        if t0 > t1:
            return None
    return x0 + t0 * dx, y0 + t0 * dy, x0 + t1 * dx, y0 + t1 * dy


class Wrap(tk.Label):
    """너비에 맞춰 줄을 바꾸는 글자."""

    def __init__(self, parent, **kw):
        kw.setdefault("bg", parent["bg"])
        kw.setdefault("fg", INK)
        kw.setdefault("font", F)
        super().__init__(parent, anchor="w", justify="left", **kw)
        self.bind("<Configure>", lambda e: self.config(wraplength=max(50, e.width - 6)))


def flat_button(parent, text, command, **kw):
    return tk.Button(parent, text=text, command=command, font=F, bg=CARD, fg=INK, activebackground=SEL,
                     relief="solid", bd=1, padx=10, pady=2, cursor="hand2", **kw)


def set_pressed(button, pressed):
    button.config(bg=SEL if pressed else CARD, font=F_BOLD if pressed else F)


def card(parent, edge=GRID, thickness=1):
    outer = tk.Frame(parent, bg=CARD, highlightbackground=edge, highlightcolor=edge, highlightthickness=thickness)
    inner = tk.Frame(outer, bg=CARD)
    inner.pack(fill="x", padx=14, pady=10)
    return outer, inner


def banner(parent, text, bad):
    box = tk.Frame(parent, bg=RED if bad else BLUE)
    Wrap(box, text=text, bg=CARD, padx=8, pady=4).pack(fill="x", padx=(4, 0), pady=1)
    box.pack(fill="x", padx=10, pady=(6, 0))


class Scrolled(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=PAGE)
        self.canvas = tk.Canvas(self, bg=PAGE, highlightthickness=0)
        bar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.config(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.body = tk.Frame(self.canvas, bg=PAGE)
        window = self.canvas.create_window(0, 0, window=self.body, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(window, width=e.width))
        self.body.bind("<Configure>", lambda e: self.canvas.config(scrollregion=(0, 0, e.width, e.height)))

    def wheel(self, delta):
        if self.body.winfo_height() > self.canvas.winfo_height():
            self.canvas.yview_scroll(-1 if delta > 0 else 1, "units")


class App:
    data_dir = None  # 데이터 폴더(exe로 실행할 때). 로그를 여기에 남긴다

    def __init__(self, root, source):
        self.root, self.source = root, source
        self.state = vl.State()
        self.data = None
        self.cur = 0
        self.log_scale = False
        self.model = None
        self.rows = []           # 목록에 보이는 약물 번호
        self.notices = []        # 다시 읽기 안내 [(문구, 위험)]
        self.newer = ""
        self.banner_key = None
        self.ticks = 0
        self.filling = False     # 입력칸을 프로그램이 채우는 중
        self.crashed = False
        self.px = max(1.0, root.winfo_fpixels("1i") / 96)  # 화면 배율
        root.report_callback_exception = self.crash
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.build_widgets()

    # ------------------------------------------------------------ 화면 구성
    def build_widgets(self):
        root = self.root
        root.title(f"검량선 뷰어 (전용 창) v{__version__}")
        root.configure(bg=PAGE)
        screen_w, screen_h = root.winfo_screenwidth(), root.winfo_screenheight()
        root.geometry(f"{min(int(1180 * self.px), screen_w - 40)}x{min(int(820 * self.px), screen_h - 80)}+10+10")
        root.minsize(min(int(820 * self.px), screen_w - 40), min(int(480 * self.px), screen_h - 80))
        style = ttk.Style(root)
        style.configure("Treeview", font=F, rowheight=int(22 * self.px))
        style.configure("Treeview.Heading", font=F_BOLD)

        top = tk.Frame(root, bg=CARD, highlightbackground=GRID, highlightthickness=1)
        top.pack(side="top", fill="x")
        flat_button(top, "엑셀 파일 선택", self.choose_file).pack(side="left", padx=10, pady=7)
        flat_button(top, "＋ 새 검량선 가져오기", self.open_import).pack(side="left", padx=(0, 10), pady=7)
        self.source_label = Wrap(top, fg=INK2, font=F_SMALL)
        self.source_label.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.banners = tk.Frame(root, bg=PAGE)
        self.banners.pack(side="top", fill="x")

        body = tk.Frame(root, bg=PAGE)
        body.pack(side="top", fill="both", expand=True, pady=(6, 0))
        self.build_list(body)
        self.page = Scrolled(body)  # 엑셀을 읽은 뒤에 보인다
        self.waiting = Wrap(body, bg=PAGE, font=F_VERDICT, padx=20, pady=20, text="엑셀을 읽는 중입니다...")
        self.waiting.pack(side="left", fill="both", expand=True)
        parent = self.page.body
        parent.columnconfigure(0, weight=1)
        self.build_inputs(parent)

        self.block, self.block_inner = card(parent, RED, 3)
        self.build_custom(parent)
        self.flags = tk.Frame(parent, bg=PAGE)
        self.build_verdict(parent)
        self.build_chart(parent)
        self.build_table(parent)
        for row, widget in enumerate((self.input_card, self.block, self.custom_box, self.flags, self.verdict_card,
                                      self.chart_card, self.table_card)):
            widget.grid(row=row, column=0, sticky="ew", padx=10, pady=(0, 10))
        root.bind_all("<MouseWheel>", self.on_wheel)
        self.bind_touchpad()

    def build_list(self, parent):
        side = tk.Frame(parent, bg=CARD, width=int(270 * self.px), highlightbackground=GRID, highlightthickness=1)
        side.pack(side="left", fill="y")
        side.pack_propagate(False)
        tk.Label(side, text="약물 이름 검색 (Enter: 첫 항목)", bg=CARD, fg=INK2, font=F_SMALL, anchor="w").pack(
            fill="x", padx=10, pady=(8, 0))
        self.query = tk.StringVar()
        search_row = tk.Frame(side, bg=CARD)
        search_row.pack(fill="x", padx=10, pady=4)
        self.search = tk.Entry(search_row, textvariable=self.query, font=(FAMILY, 11), relief="solid", bd=1)
        # 검색어를 지우고 새 약물 이름을 바로 칠 수 있게 하는 ✕
        self.search_clear = tk.Button(search_row, text="✕", command=self.clear_search, font=F_BOLD, bg=CARD, fg=INK,
                                      activebackground=SEL, relief="solid", bd=1, padx=7, cursor="hand2", takefocus=0)
        self.search_clear.pack(side="right", padx=(4, 0))
        self.search.pack(side="left", fill="x", expand=True)
        self.search.bind("<Return>", self.pick_first)
        self.filter = ttk.Combobox(side, values=list(FILTERS), state="readonly", font=F)
        self.filter.current(0)
        self.filter.pack(fill="x", padx=10, pady=2)
        self.filter.bind("<<ComboboxSelected>>", lambda e: self.render_list())
        # 휠을 굴리다가 필터가 모르게 바뀌어 목록이 달라지지 않게 한다
        for event in ("<MouseWheel>", "<TouchpadScroll>") if tk.TkVersion >= 9 else ("<MouseWheel>",):
            self.filter.bind(event, lambda e: "break")
        self.count = Wrap(side, fg=INK2, font=F_SMALL)
        self.count.pack(fill="x", padx=10)
        box = tk.Frame(side, bg=CARD)
        box.pack(fill="both", expand=True, pady=(4, 0))
        self.listbox = tk.Listbox(box, font=F, activestyle="none", exportselection=False, relief="flat",
                                  highlightthickness=0, selectbackground=BLUE, selectforeground="white")
        bar = ttk.Scrollbar(box, orient="vertical", command=self.listbox.yview)
        self.listbox.config(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        self.listbox.pack(side="left", fill="both", expand=True)
        self.listbox.bind("<<ListboxSelect>>", self.on_list)
        self.query.trace_add("write", lambda *a: self.render_list())

    def build_inputs(self, parent):
        self.input_card, box = card(parent)
        self.name = Wrap(box, font=F_TITLE)
        self.name.pack(fill="x")
        self.meta = Wrap(box, fg=INK2, font=F_SMALL)
        self.meta.pack(fill="x")
        bar = tk.Frame(box, bg=CARD)
        bar.pack(fill="x", pady=(8, 0))
        tk.Label(bar, text="검량선 IS", bg=CARD, fg=INK2, font=F).pack(side="left", padx=(0, 6))
        self.is_buttons = {}
        for kind, text in (("trimi", "Trimipramine-d3 (기본)"), ("desi", "Desipramine-d3")):
            self.is_buttons[kind] = flat_button(bar, text, lambda k=kind: self.set_is(k))
            self.is_buttons[kind].pack(side="left", padx=(0, 6))
        self.is_note = Wrap(bar, fg=INK2, font=F_SMALL)
        self.is_note.pack(side="left", fill="x", expand=True)
        self.is_status = Wrap(box, fg=INK, font=F_SMALL)  # 이 약물의 검량선이 어떤 IS로 만든 것인지
        self.is_status.pack(fill="x", pady=(4, 0))

        row = tk.Frame(box, bg=CARD)
        row.pack(fill="x", pady=(10, 0))
        row.columnconfigure(0, minsize=int(235 * self.px))  # IS 표기에 따라 제목 길이가 달라도 칸이 움직이지 않게
        self.is_label = tk.Label(row, bg=CARD, fg=INK2, font=F_SMALL, anchor="w")
        self.is_label.grid(row=0, column=0, sticky="w")
        tk.Label(row, text="Peak Area (이 약물)", bg=CARD, fg=INK2, font=F_SMALL).grid(row=0, column=1, sticky="w",
                                                                                  padx=(10, 0))
        self.is_text, self.area_text = tk.StringVar(), tk.StringVar()
        self.dilution_text = tk.StringVar(value=vl.DEFAULT_DILUTION)
        entry = dict(font=(FAMILY, 13), width=16, relief="flat", bd=3, highlightthickness=2)
        self.is_entry = tk.Entry(row, textvariable=self.is_text, **entry)
        area_box = tk.Frame(row, bg=CARD)
        self.area_entry = tk.Entry(area_box, textvariable=self.area_text, **entry)
        # 지금 약물의 Peak Area만 비우고 바로 새 값을 입력할 수 있게 하는 ✕
        self.area_clear = tk.Button(area_box, text="✕", command=self.clear_area, font=F_BOLD, bg=CARD, fg=INK,
                                    activebackground=SEL, relief="solid", bd=1, padx=7, cursor="hand2", takefocus=0)
        self.area_entry.pack(side="left")
        self.area_clear.pack(side="left", padx=(4, 0))
        self.is_entry.grid(row=1, column=0, sticky="w")
        area_box.grid(row=1, column=1, sticky="w", padx=(10, 0))
        # 좁은 창에서도 잘리지 않도록 입력칸 아래의 독립된 줄에 둔다
        dilution_box = tk.Frame(row, bg=CARD)
        dilution_box.grid(row=2, column=0, columnspan=3, sticky="w", pady=(6, 0))
        tk.Label(dilution_box, text="희석배수 (×)", bg=CARD, fg=INK2, font=F_SMALL).pack(side="left")
        self.dilution_entry = tk.Entry(dilution_box, textvariable=self.dilution_text, **dict(entry, width=7))
        self.dilution_entry.pack(side="left", padx=(6, 6))
        tk.Label(dilution_box, text="기본 2 · 희석 안 했으면 1", bg=CARD, fg=INK2, font=F_SMALL).pack(side="left")
        # 오른쪽에 두면 좁은 창에서 잘리므로 입력칸 아래에 둔다
        self.clear_button = flat_button(row, "입력값 모두 지우기", self.clear_inputs)
        self.clear_button.grid(row=3, column=0, sticky="w", pady=(6, 0))
        self.is_before = ""  # 이번에 IS 칸을 고치기 전의 값
        for event in ("<FocusIn>", "<FocusOut>", "<Return>"):  # 한 번의 입력이 끝나거나 새로 시작하는 때
            self.is_entry.bind(event, lambda e: self.remember_is())
        self.is_text.trace_add("write", lambda *a: self.on_input("is"))
        self.area_text.trace_add("write", lambda *a: self.on_input("area"))
        self.dilution_text.trace_add("write", lambda *a: self.on_input("dilution"))
        result = tk.Frame(box, bg=CARD)
        result.pack(fill="x", pady=(8, 0))
        self.result = tk.Label(result, bg=CARD, fg=INK, font=F_BIG, anchor="w")
        self.result.pack(side="left")
        self.unit = tk.Label(result, text="mg/L", bg=CARD, fg=INK2, font=F)
        # 검량점 바깥일 때만 보이는 둘째 줄(좁은 창에서도 잘리지 않게 줄바꿈): '⛔ 검량점 바깥' + 설명
        self.result2 = tk.Frame(box, bg=CARD)
        self.tag = tk.Label(self.result2, text="⛔ 검량점 바깥", bg=CARD, fg=RED, font=F_VERDICT)
        self.tag.pack(side="left", anchor="n")
        self.outside_note = Wrap(self.result2, fg=INK2, font=F_SMALL)
        self.outside_note.pack(side="left", fill="x", expand=True, padx=(10, 0))
        self.result_note = Wrap(result, fg=INK2, font=F_SMALL)
        self.result_note.pack(side="right", fill="x", expand=True, padx=(12, 0))
        self.cleared_box = tk.Frame(box, bg=AMBER)  # Peak Area를 지웠을 때만 보인다
        self.cleared_label = Wrap(self.cleared_box, bg=CARD, padx=8, pady=4)
        self.cleared_label.pack(fill="x", padx=(5, 0), pady=1)

    def build_custom(self, parent):
        """검량점 선택을 바꾼 상태에서만 보이는 안내."""
        self.custom_box = tk.Frame(parent, bg=AMBER)
        inner = tk.Frame(self.custom_box, bg=CARD)
        inner.pack(fill="x", padx=(5, 0), pady=1)
        tk.Label(inner, text="⚠ 임시 검량선: 검량점 선택을 바꾼 상태입니다. 엑셀에 저장되지 않은 검량선입니다.", bg=CARD,
                 fg=INK, font=F_BOLD, anchor="w").pack(fill="x", padx=8, pady=(4, 0))
        self.custom_text = Wrap(inner, fg=INK2, font=F_SMALL, padx=8)
        self.custom_text.pack(fill="x")
        flat_button(inner, "원래 선택으로 되돌리기", self.reset_points).pack(anchor="w", padx=8, pady=(4, 6))

    def build_verdict(self, parent):
        self.verdict_card, box = card(parent)
        tk.Label(box, text="판정: 검량선 위치와 참고 혈중농도 범위", bg=CARD, fg=INK, font=F_BOLD, anchor="w").pack(fill="x")
        self.verdict = Wrap(box, font=F_VERDICT)
        self.verdict.pack(fill="x", pady=(4, 0))
        self.position = Wrap(box, fg=INK2)
        self.position.pack(fill="x")
        row = tk.Frame(box, bg=CARD)
        row.pack(fill="x", pady=8)
        self.tiles = []
        for i in range(3):
            row.columnconfigure(i, weight=1, uniform="tile")
            tile = tk.Frame(row, highlightthickness=2)
            tile.grid(row=0, column=i, sticky="nsew", padx=(0, 8))
            title, state = Wrap(tile, fg=INK2, font=F_SMALL), Wrap(tile, font=F_VERDICT)
            title.pack(fill="x", padx=8, pady=(4, 0))
            state.pack(fill="x", padx=8, pady=(0, 4))
            self.tiles.append((tile, title, state))
        self.ref_canvas = tk.Canvas(box, bg=CARD, height=int(146 * self.px), highlightthickness=0)
        self.ref_canvas.pack(fill="x")
        self.ref_source = Wrap(box, fg=INK2, font=F_SMALL)
        self.ref_source.pack(fill="x")
        Wrap(box, fg=INK2, font=F_SMALL, text=(
            "범위는 Calibration_Final의 참고용 혈중농도(mg/L)이며 경계값은 범위에 포함합니다. '사용 불가'인 결과(입력 문제, "
            "확인 필요 검량선, IS 불일치, 읽기 오류)와 '검량점 바깥'(판정 구간 밖)인 결과는 판정하지 않습니다. 판정 구간은 Cal Range 표기와 계수의 "
            "표준점 구간이 겹치는 부분입니다. 판정은 반정량 계산값을 숫자로 비교한 것입니다.")).pack(fill="x")
        self.ref_canvas.bind("<Configure>", lambda e: self.draw_ref())

    def build_chart(self, parent):
        self.chart_card, box = card(parent)
        bar = tk.Frame(box, bg=CARD)
        bar.pack(fill="x")
        self.axis_buttons = {}
        for log, text in ((True, "로그 축"), (False, "선형 축")):
            self.axis_buttons[log] = flat_button(bar, text, lambda v=log: self.set_log(v))
            self.axis_buttons[log].pack(side="right", padx=(6, 0))
        self.legend = Wrap(bar, fg=INK2, font=F_SMALL)
        self.legend.pack(side="left", fill="x", expand=True)
        self.equation = Wrap(box, font=F_BOLD)
        self.equation.pack(fill="x", pady=(4, 4))
        self.chips = tk.Frame(box, bg=CARD)  # 검량점 선택 버튼
        self.chips.pack(fill="x", pady=(0, 4))
        self.chart = tk.Canvas(box, bg=CARD, height=int(420 * self.px), highlightthickness=0)
        self.chart.pack(fill="x")
        self.chart.bind("<Configure>", lambda e: self.draw_chart())
        self.chart.bind("<Button-1>", self.on_chart_click)
        self.point_hits = []  # 그래프에서 누를 수 있는 점 [(x, y, 번호)]

    def build_table(self, parent):
        self.table_card, box = card(parent)
        tk.Label(box, text="검량점 역산 확인", bg=CARD, fg=INK, font=F_BOLD, anchor="w").pack(fill="x")
        heads = ("사용", "표준 농도", "Peak Ratio", "역산농도", "오차 (%)", "비고")
        self.table = ttk.Treeview(box, columns=heads, show="headings", selectmode="none")
        for head, width in zip(heads, (50, 90, 100, 100, 80, 200)):
            self.table.heading(head, text=head)
            self.table.column(head, width=int(width * self.px), anchor="w" if head == "비고" else "e",
                              stretch=head == "비고")
        self.table.tag_configure("off", foreground=MUTED)
        self.table.pack(fill="x", pady=(4, 0))
        self.table.bind("<Button-1>", self.on_table_click)
        Wrap(box, fg=INK2, font=F_SMALL, text=(
            "역산농도 = (Peak Ratio − 절편) ÷ 기울기. 오차 ±20% 초과는 ▲로 표시합니다. 이 기준은 화면 표시용이며, "
            "실험실의 판정 기준을 따르십시오. '사용' 칸을 누르면 그 점을 검량선에서 쓰거나 뺄 수 있습니다(임시, 저장 안 됨).")
             ).pack(fill="x", pady=(4, 0))

    # ------------------------------------------------------------ 오류
    def crash(self, kind, value, trace):
        """창 모드에서는 오류가 보이지 않고 이전 값이 남을 수 있으므로, 화면 전체를 덮는다."""
        self.crashed = True
        app_paths.log(self.data_dir, "오류:\n" + "".join(traceback.format_exception(kind, value, trace)))
        cover = tk.Frame(self.root, bg="white", highlightbackground=RED, highlightthickness=6)
        cover.place(x=0, y=0, relwidth=1, relheight=1)
        Wrap(cover, text=CRASH_TEXT, bg="white", fg=RED, font=F_VERDICT).pack(fill="x", padx=30, pady=(30, 10))
        detail = "".join(traceback.format_exception(kind, value, trace))[-1500:]
        Wrap(cover, text=detail, bg="white", font=F_SMALL).pack(fill="x", padx=30)
        flat_button(cover, "프로그램 종료", self.root.destroy).pack(anchor="w", padx=30, pady=20)
        cover.lift()
        cover.focus_set()

    # ------------------------------------------------------------ 엑셀
    def choose_file(self):
        folder = self.source.path.parent
        name = filedialog.askopenfilename(parent=self.root, title="정량에 사용할 엑셀 선택",
                                          initialdir=str(folder if folder.is_dir() else "."),
                                          filetypes=[("Excel 파일", "*.xlsx *.xlsm")])
        if name:
            self.source.choose(name)
            self.poll_source()

    def start(self):
        if not self.source.path.exists():
            self.choose_file()
        self.loop()

    def loop(self):
        if self.crashed:
            return
        self.root.after(500, self.loop)  # 아래에서 오류가 나도 반복은 먼저 예약해 둔다
        self.poll_source()

    def poll_source(self):
        loaded = self.source.tick()
        stale_changed = self.state.stale != self.source.stale
        self.state.stale = self.source.stale
        if self.ticks % 4 == 0:
            self.newer = self.source.newer()
        self.ticks += 1
        if loaded:
            self.apply_data(self.source.data)
        elif stale_changed and self.data:
            self.refresh()
        self.render_banners()
        if not self.data:
            self.show_waiting(f"엑셀을 읽지 못했습니다.\n{self.source.path}\n{self.source.error}\n\n"
                              "[엑셀 파일 선택]으로 정량용 엑셀을 고르십시오."
                              if self.source.error else f"엑셀을 읽는 중입니다...\n{self.source.path}")
        if stale_changed:
            self.root.update_idletasks()  # 다음 읽기가 시작되기 전에 차단 화면을 먼저 그린다

    def show_waiting(self, text):
        self.page.pack_forget()
        self.waiting.config(text=text)
        self.waiting.pack(side="left", fill="both", expand=True)

    def apply_data(self, data):
        old, first = self.data, self.data is None
        name = None if first else old["items"][self.cur]["name"]
        self.notices = []
        if data["skipped"]:
            self.notices.append((f"✖ 기울기·절편이 숫자가 아니어서 빠진 항목: {', '.join(data['skipped'])}", True))
        if not first:
            # 다시 읽으면 IS 일치 확인은 해제한다. 엑셀에 저장된 면적이 바뀌면 입력값도 지운다
            self.state.confirmed, self.state.both_confirmed = set(), None
            if self.state.picks:  # 검량점 번호는 새 파일의 점과 맞지 않을 수 있으므로 원래 선택으로 돌린다
                self.state.picks = {}
                self.notices.append(("! 엑셀을 다시 읽어, 임시로 바꾼 검량점 선택을 원래대로 되돌렸습니다.", False))
            changed = vl.changed_names(old, data)
            text = (f"달라진 약물 {len(changed)}개: {', '.join(changed[:8])}{' 외' if len(changed) > 8 else ''}"
                    if changed else "검량선과 참고농도는 달라지지 않았습니다.")
            self.notices.append((f"{data['built']} 엑셀을 다시 읽었습니다. {text}", False))
            if vl.is_layout(old) != vl.is_layout(data):
                self.discard_inputs()
                self.leave_inputs()
                self.notices.append(("✖ 약물의 IS 표기나 IS 검량선 구성이 바뀌어 입력값을 모두 지웠습니다. "
                                     "현재 검체의 값을 다시 입력하고 검량선 IS와 희석배수(기본값으로 되돌림)도 확인하십시오.", True))
            elif vl.excel_key(old) != vl.excel_key(data):
                self.discard_inputs()
                self.leave_inputs()
                self.notices.append(("✖ 엑셀 파일 또는 엑셀에 저장된 IS·Peak Area가 바뀌어 입력값을 모두 지웠습니다. "
                                     "현재 검체의 값을 다시 입력하고 검량선 IS와 희석배수(기본값으로 되돌림)도 확인하십시오.", True))
        self.data = data
        self.cur = next((i for i, it in enumerate(data["items"]) if it["name"] == name), 0)
        self.source_label.config(text=f"원본: {data['sourceId']}  ·  읽은 시각 {data['built']}  ·  "
                                      "엑셀을 저장하면 자동으로 다시 읽습니다")
        self.waiting.pack_forget()
        self.page.pack(side="left", fill="both", expand=True)
        self.render_list()
        self.render_one()

    def render_banners(self):
        lines = list(self.notices)
        if self.source.notice:
            lines.append((self.source.notice, True))
        if self.source.stale:
            lines.append((self.source.stale, True))
        if self.newer:
            lines.append((f"✖ 지금 파일은 최신 저장본이 아닙니다. 최신: {self.newer}", True))
        if lines == self.banner_key:
            return
        self.banner_key = lines
        for child in self.banners.winfo_children():
            child.destroy()
        for text, bad in lines:
            banner(self.banners, text, bad)
        if not lines:
            self.banners.config(height=1)

    # ------------------------------------------------------------ 목록
    def clear_search(self):
        """검색어를 지우고 목록을 처음으로 돌려, 새 약물 이름을 바로 칠 수 있게 한다."""
        self.query.set("")
        self.search.focus_set()

    def clear_area(self):
        """지금 약물의 Peak Area만 비운다. IS Area와 희석배수, 다른 약물의 값은 그대로 둔다."""
        if self.data:
            self.area_text.set("")
            self.area_entry.focus_set()

    def render_list(self):
        if not self.data:
            return
        rows = vl.shown(self.data["items"], self.query.get(), FILTERS[self.filter.get()])
        self.rows = [i for i, _, _ in rows]
        self.count.config(text=f"{len(rows)}개 표시 · ✖ 확인 필요 · ! 주의\n[T] Trimipramine-d3  [D] Desipramine-d3  "
                               "[T?] 엑셀에 IS 표기 없음(또는 알 수 없는 표기)")
        self.listbox.delete(0, "end")
        for i, mark, name in rows:
            self.listbox.insert("end", {"bad": " ✖  ", "warn": "  !   ", "": "       "}[mark] + name
                                + f"  [{vl.is_tag(self.data['items'][i])}]")
            if mark == "bad":
                self.listbox.itemconfig("end", fg=RED)
        self.mark_current()

    def mark_current(self):
        self.listbox.selection_clear(0, "end")
        if self.cur in self.rows:
            k = self.rows.index(self.cur)
            self.listbox.selection_set(k)
            self.listbox.see(k)

    def on_list(self, event=None):
        chosen = self.listbox.curselection()
        if chosen and self.rows[chosen[0]] != self.cur:
            self.select(self.rows[chosen[0]])

    def pick_first(self, event=None):
        if self.data and self.rows:
            self.select(self.rows[0])
            self.area_entry.focus_set()
            self.area_entry.icursor("end")
            self.area_entry.select_range(0, "end")  # 바로 입력하면 이전 값에 이어 붙지 않고 바뀐다

    def select(self, index):
        if index != self.cur:  # 다른 약물로 옮기면 IS 일치 확인과 임시 검량점 선택은 해제한다.
            # IS 버튼 선택은 같은 검체의 선택이므로 유지한다. 새 약물에 그 IS의 검량선이 없으면 선택은 그대로 두고
            # '검량선이 없어 다른 IS의 검량선이 표시되어 있다'는 사유로 사용 불가가 된다(다른 IS로 조용히 계산하지 않는다)
            self.state.confirmed = set()
            self.state.picks = {}
        self.cur = index
        self.mark_current()
        self.render_one()
        self.page.canvas.yview_moveto(0)

    # ------------------------------------------------------------ 입력
    def set_is(self, kind):
        self.state.is_pref = kind
        self.state.is_kept_note = False  # 사용자가 IS 버튼을 눌러 확인했다
        if self.data:
            self.render_one()

    def set_log(self, value):
        self.log_scale = value
        if self.data:
            self.render_one()

    def on_input(self, which):
        if self.filling or not self.data:
            return
        name = self.data["items"][self.cur]["name"]
        if which == "dilution":  # 검체 하나에 하나인 입력. 약물을 옮겨도 유지한다
            self.state.dilution = self.dilution_text.get()
            self.state.dilution_touched = True  # 사용자가 직접 입력했으므로 기본값이 아니라 확인한 값이다
            self.state.dilution_reset = False   # 되돌렸다는 안내는 사용자가 희석배수를 직접 입력해야 끝난다
            self.refresh()
            return
        if which == "is":
            had_picks = bool(self.state.picks)
            vl.change_is(self.state, vl.is_key(self.model["curve"]), self.is_text.get(), self.is_before)
            if had_picks and not self.state.picks:  # 임시 선택이 지워졌으므로 선택 버튼·표·식도 다시 그린다
                self.render_one()
                return
            if self.area_text.get() != self.state.areas.get(name, "") or self.dilution_text.get() != self.state.dilution:
                self.filling = True  # 지운 값이 입력칸에 남지 않게 한다
                self.area_text.set(self.state.areas.get(name, ""))
                self.dilution_text.set(self.state.dilution)
                self.filling = False
        else:
            self.state.areas[name] = self.area_text.get()
            if self.area_text.get().strip():
                self.state.cleared.discard(name)
                self.state.picks_removed = False
        self.refresh()

    def remember_is(self):
        self.is_before = self.is_text.get()

    def discard_inputs(self):
        st = self.state
        st.areas, st.is_map, st.cleared, st.removed_is, st.both_confirmed = {}, {}, set(), set(), None
        st.picks, st.picks_removed = {}, False  # 새 검체는 저장된 검량선으로 시작한다
        st.dilution, st.dilution_reset, st.dilution_touched = vl.DEFAULT_DILUTION, False, False  # 희석배수도 기본값으로
        st.is_pref, st.is_kept_note = "trimi", False  # 입력이 지워지는 새 검체에서는 IS 선택도 기본으로(이전 검체의 IS 선택이 남지 않게)

    def toggle_point(self, index):
        if self.data:
            vl.toggle_point(self.state, self.data["items"][self.cur], index)
            self.render_one()

    def reset_points(self):
        if self.data:
            vl.reset_points(self.state, self.data["items"][self.cur])
            self.render_one()

    def on_chart_click(self, event):
        top = self.chart.find_overlapping(event.x, event.y, event.x, event.y)
        if top and "sample" in self.chart.gettags(top[-1]):
            return  # 검체 표시를 눌러서는 검량점이 바뀌지 않는다
        r = 5.5 * self.px
        under = [h for h in self.point_hits if (h[0] - event.x) ** 2 + (h[1] - event.y) ** 2 <= r * r]
        if under:  # 겹친 점은 맨 위에 그려진 점(말풍선이 가리키는 점)을 고른다
            self.toggle_point(under[-1][2])
            return
        near = min(self.point_hits, key=lambda h: (h[0] - event.x) ** 2 + (h[1] - event.y) ** 2, default=None)
        if near and (near[0] - event.x) ** 2 + (near[1] - event.y) ** 2 <= (13 * self.px) ** 2:
            self.toggle_point(near[2])

    def on_table_click(self, event):
        row = self.table.identify_row(event.y)
        if row and self.table.identify_column(event.x) == "#1":
            self.toggle_point(self.table.index(row))
        return "break"  # 목록 안의 선택 표시는 쓰지 않는다

    def on_close(self):
        """가져오기가 읽거나 저장하는 중에 본 창을 닫으면 결과를 알릴 수 없고 불완전한 파일이 남을 수 있다."""
        module = sys.modules.get("import_window")
        for win in list(getattr(module, "OPEN", {}).values()) if module else []:
            if win.winfo_exists() and win.busy:
                win.deiconify()
                win.lift()
                win.say(("읽거나 저장하는 중에는 프로그램을 닫을 수 없습니다. 끝난 뒤에 닫으십시오.", "bad"))
                return
            if win.winfo_exists() and win.asking:
                win.deiconify()
                win.lift()
                win.say(("열려 있는 파일 선택 창이나 확인 창을 먼저 닫으십시오.", "bad"))
                return
        self.root.destroy()

    def open_import(self):
        import import_window  # 가져오기를 쓸 때만 불러온다
        import_window.open_window(self)

    def leave_inputs(self):
        """사용자가 치는 도중에 입력을 지웠을 때, 이어 치는 글자가 새 값이 되지 않게 한다.
        창이 뒤에 있어도, 돌아왔을 때 입력칸이 키를 받지 않아야 한다."""
        if self.root.focus_lastfor() in (self.is_entry, self.area_entry, self.dilution_entry):
            self.root.focus_set()

    def clear_inputs(self):
        self.discard_inputs()
        self.state.confirmed = set()
        self.state.is_pref = "trimi"  # 새 검체는 기본 IS에서 시작한다
        if self.data:
            self.render_one()

    def confirm_both(self):
        if vl.can_confirm_both(self.state):
            self.state.both_confirmed = vl.both_is(self.state)
            self.render_one()

    def confirm_is(self):
        if self.state.stale:  # 읽는 중이거나 읽지 못한 상태에서는 확인을 받지 않는다
            return
        self.state.confirmed.add(vl.confirm_key(self.model["curve"]))
        self.render_one()

    def on_wheel(self, event):
        widget = str(event.widget)
        if widget.startswith(str(self.page)):
            self.page.wheel(event.delta)

    def bind_touchpad(self):
        """Tk 9는 터치패드·정밀 휠을 별도 이벤트로 보낸다."""
        if tk.TkVersion >= 9:
            command = self.root.register(self.on_touchpad)
            self.root.tk.call("bind", "all", "<TouchpadScroll>", f"+{command} %W %D")

    def on_touchpad(self, widget, delta):
        if str(widget).startswith(str(self.page)):
            _, dy = map(int, self.root.tk.splitlist(self.root.tk.call("tk::PreciseScrollDeltas", delta)))
            height = self.page.body.winfo_height()
            if dy and height > self.page.canvas.winfo_height():
                self.page.canvas.yview_moveto(self.page.canvas.yview()[0] - dy / height)

    # ------------------------------------------------------------ 그리기
    def render_one(self):
        """약물·IS를 바꿨을 때: 고정 내용을 모두 다시 그린다."""
        drug = self.data["items"][self.cur]
        m = vl.view_model(self.state, drug)
        it = m["curve"]
        for kind, button in self.is_buttons.items():
            button.config(state="normal" if m["buttons"][kind]["enabled"] else "disabled")
            set_pressed(button, m["buttons"][kind]["pressed"])
        for log, button in self.axis_buttons.items():
            set_pressed(button, log == self.log_scale)
        self.is_note.config(text=m["isNote"])
        self.is_status.config(text=m["isStatus"])
        self.name.config(text=m["name"])
        self.meta.config(text=m["meta"])
        self.equation.config(text=m["meta"])
        self.is_label.config(text=m["isLabel"])
        self.filling = True
        self.is_text.set(self.state.is_map.get(vl.is_key(it), ""))
        self.area_text.set(self.state.areas.get(it["name"], ""))
        self.dilution_text.set(self.state.dilution)
        self.filling = False
        self.remember_is()

        for child in self.flags.winfo_children():
            child.destroy()
        tk.Frame(self.flags, bg=PAGE, height=1).pack(fill="x")  # 비었을 때 높이를 줄인다
        for label, text, kind in m["flags"]:
            box = tk.Frame(self.flags, bg=RED if kind == "bad" else AMBER)
            Wrap(box, text=f"{label}   {text}", bg=CARD, padx=8, pady=4).pack(fill="x", padx=(5, 0), pady=1)
            box.pack(fill="x", pady=(0, 6))
        if m["otherNote"]:
            title, sub, texts = m["otherNote"]
            box = tk.Frame(self.flags, bg=BLUE)
            Wrap(box, text="\n".join([f"{title} {sub}"] + [f"• {t}" for t in texts]), bg=CARD, padx=8, pady=4).pack(
                fill="x", padx=(5, 0), pady=1)
            box.pack(fill="x")

        self.table.delete(*self.table.get_children())
        for used, *cells in m["table"]:
            self.table.insert("", "end", values=("✔" if used else "", *cells), tags=() if used else ("off",))
        self.table.config(height=max(1, len(m["table"])))

        # 검량점 선택: 누르면 그 점을 검량선에서 쓰거나 뺀다(임시, 저장 안 됨)
        for child in self.chips.winfo_children():
            child.destroy()
        tk.Label(self.chips, text="검량점 선택 (mg/L):", bg=CARD, fg=INK2, font=F_SMALL).pack(side="left", padx=(0, 6))
        for chip in m["chips"]:
            button = flat_button(self.chips, chip["label"], lambda i=chip["index"]: self.toggle_point(i),
                                 state="normal" if chip["enabled"] else "disabled")
            set_pressed(button, chip["pressed"])
            button.pack(side="left", padx=(0, 4), pady=2)
        if m["custom"]:
            flat_button(self.chips, "원래 선택으로", self.reset_points).pack(side="left", padx=(8, 0), pady=2)
            self.custom_text.config(text=f"{m['customOriginal']}\n{m['customSelected']}")
            self.custom_box.grid()
        else:
            self.custom_box.grid_remove()

        keys = ["● 사용한 검량점", "○ 제외한 점", "━ 검량선 (점선: 구간 밖 연장)", "◆ 검체"]
        if m["custom"]:
            keys.append("┅ 원래 검량선")
        if it["alt"]:
            keys.append(f"┅ {it['alt']['label']}")
        if self.log_scale and any(p["ratio"] is not None and p["ratio"] <= 0 for p in it["points"]):
            keys.append("비율 0 이하인 점은 로그 축에서 생략")
        self.legend.config(text="      ".join(keys))
        self.refresh()

    def refresh(self):
        """입력이나 읽기 상태가 바뀌었을 때: 결과, 사용 불가, 판정, 그래프를 다시 그린다."""
        m = self.model = vl.view_model(self.state, self.data["items"][self.cur])
        bad = m["problems"]
        dilution_bad = vl.dilution_of(self.state)[1] is not None
        for entry, invalid in ((self.is_entry, m["isInvalid"]), (self.area_entry, m["areaInvalid"]),
                               (self.dilution_entry, dilution_bad)):
            entry.config(highlightbackground=RED if invalid else AXIS, highlightcolor=RED if invalid else BLUE)
        # 확인하지 않은 기본값이거나 되돌린 직후이면 희석배수 칸을 눈에 띄게 한다
        self.dilution_entry.config(bg="#fff1c2" if m["dilutionDefault"] or self.state.dilution_reset else "white")
        out = m["outside"]
        if out:  # 검량점 바깥: 참고 농도를 줄 맨 앞에 결과 글씨 그대로, 빨간색으로 보여준다
            self.result.config(text=f"참고용 {out['value']}", fg=RED)
            self.unit.config(fg=RED)
            self.unit.pack(side="left", padx=(6, 0), after=self.result)
            self.result_note.config(text="")
            self.outside_note.config(text=out["note"])
            self.result2.pack(fill="x", pady=(2, 0), after=self.result.master)
        else:
            self.result.config(text=m["result"], fg=RED if bad else ORANGE if m["custom"] else INK)
            self.unit.config(fg=INK2)
            self.result2.pack_forget()
            if bad:
                self.unit.pack_forget()
            else:
                self.unit.pack(side="left", padx=(6, 0), after=self.result)
            self.result_note.config(text=m["resultNote"])
        note = vl.cleared_note(self.state, m["name"])
        if note:
            self.cleared_label.config(text=note)
            self.cleared_box.pack(fill="x", pady=(6, 0))
        else:
            self.cleared_box.pack_forget()

        for child in self.block_inner.winfo_children():
            child.destroy()
        if bad:
            tk.Label(self.block_inner, text="⛔ 검량점 바깥입니다. 참고용 값이며 사용하지 마십시오" if out
                     else "⛔ 이 결과는 사용하지 마십시오", bg=CARD, fg=RED, font=(FAMILY, 14, "bold"),
                     anchor="w").pack(fill="x")
            for text in bad:
                Wrap(self.block_inner, text=f"• {text}").pack(fill="x")
            if m["needsBothConfirm"]:
                flat_button(self.block_inner, "두 IS 값이 모두 이 검체의 것임을 확인했습니다", self.confirm_both).pack(
                    anchor="w", pady=(8, 0))
            if m["needsConfirm"] and not self.state.stale:
                flat_button(self.block_inner, "검량선과 검체의 IS가 같은 것을 확인했습니다", self.confirm_is).pack(
                    anchor="w", pady=(8, 0))
            if m["blockCalc"]:
                Wrap(self.block_inner, text=m["blockCalc"], fg=INK2, font=F_SMALL).pack(fill="x", pady=(6, 0))
            self.block.grid()
        else:
            self.block.grid_remove()

        self.verdict.config(text=m["verdict"], fg=RED if bad else INK)
        self.position.config(text=m["position"])
        for (frame, title, state), tile in zip(self.tiles, m["tiles"]):
            edge = {"in": BLUE, "over": RED, "": GRID}[tile["kind"]]
            fill = SEL if tile["kind"] == "in" else CARD
            frame.config(bg=fill, highlightbackground=edge, highlightcolor=edge)
            title.config(text=tile["title"], bg=fill)
            state.config(text=tile["state"], bg=fill)
        self.ref_source.config(text=m["refSource"])
        self.draw_ref()
        self.draw_chart()

    def draw_ref(self):
        canvas = self.ref_canvas
        canvas.delete("all")
        if not self.model:
            return
        it, c, k = self.model["curve"], self.model["concForRef"], self.px
        parsed = [vl.parse_ref(t) for t in it["ref"]]
        parsed = [r if r and 1e-300 <= min(r) and max(r) <= 1e300 else None for r in parsed]  # 그릴 수 없는 크기
        values = [v for r in parsed if r for v in r]
        if not values:
            canvas.config(height=1)
            return
        canvas.config(height=int(146 * k))
        if c:
            values.append(c)
        try:
            low_exp, high_exp = math.floor(math.log10(min(values))), math.ceil(math.log10(max(values) * 1.05))
        except (ValueError, OverflowError):
            low_exp = high_exp = None
        if low_exp is None or not (-300 <= low_exp and high_exp <= 300):  # 눈금을 정할 수 없는 크기는 그리지 않는다
            canvas.config(height=1)
            return
        low, high = 10.0 ** low_exp, 10.0 ** high_exp
        if not high > low:
            high = low * 10
        width = max(canvas.winfo_width(), int(400 * k))
        X = vl.make_scale(low, high, 60 * k, width - 30 * k, True)
        top = 18 * k
        for t in vl.ticks(low, high, True):
            canvas.create_line(X(t), top + 6 * k, X(t), top + 104 * k, fill=GRID)
            canvas.create_text(X(t), top + 116 * k, text=vl.fmt(t), fill=MUTED, font=F_SMALL)
        for i, r in enumerate(parsed):
            y = top + (20 + i * 32) * k
            canvas.create_text(48 * k, y, text=vl.REF_NAMES[i], anchor="e", fill=INK2, font=F_SMALL)
            if r and r[0] <= r[1]:
                x0 = X(r[0]) - 2 * k
                canvas.create_rectangle(x0, y - 8 * k, x0 + max(4 * k, X(r[1]) - X(r[0]) + 4 * k), y + 8 * k,
                                        fill=REF_COLORS[i], width=0)
        if c:
            canvas.create_line(X(c), top + 4 * k, X(c), top + 106 * k, fill=ORANGE, width=2.5 * k)
            label = canvas.create_text(X(c), 9 * k, text=f"검체 {vl.fmt(c)}", fill=INK, font=F_SMALL)
            x0, _, x1, _ = canvas.bbox(label)
            if x1 > width - 4 or x0 < 4:  # 끝에서 숫자가 잘리면 다른 값으로 읽힐 수 있다
                canvas.move(label, (width - 4 - x1) if x1 > width - 4 else 4 - x0, 0)

    def hover(self, item, text):
        """그래프의 점에 마우스를 올리면 설명을 보여준다."""
        canvas = self.chart

        def show(event):
            canvas.delete("tip")
            label = canvas.create_text(event.x + 14, event.y + 14, text=text, anchor="nw", font=F_SMALL, tags="tip")
            x0, y0, x1, y1 = canvas.bbox(label)
            dx = min(0, canvas.winfo_width() - x1 - 8)
            dy = min(0, canvas.winfo_height() - y1 - 6)
            canvas.move(label, dx, dy)
            box = canvas.create_rectangle(x0 + dx - 5, y0 + dy - 3, x1 + dx + 5, y1 + dy + 3, fill=CARD,
                                          outline=AXIS, tags="tip")
            canvas.tag_lower(box, label)

        canvas.tag_bind(item, "<Enter>", show)
        canvas.tag_bind(item, "<Leave>", lambda e: canvas.delete("tip"))

    def draw_chart(self):
        canvas = self.chart
        canvas.delete("all")
        if not self.model:
            return
        it, s, k, log = self.model["curve"], self.model["sample"], self.px, self.log_scale
        W, H = max(canvas.winfo_width(), int(300 * k)), int(420 * k)
        L, R, T, B = 70 * k, 24 * k, 14 * k, 46 * k
        dom = vl.domain(it)
        finite_dom = len(dom) >= 2 and all(math.isfinite(v) for v in dom)
        self.point_hits = []
        indexed = [(i, p) for i, p in enumerate(it["points"]) if vl.can_pick(p) and (not log or p["ratio"] > 0)]
        points = [p for _, p in indexed]
        drawn = math.isfinite(it["slope"]) and finite_dom
        xs = [p["conc"] for p in points] + (list(dom[:2]) if drawn else [])
        ys = [p["ratio"] for p in points] + ([it["slope"] * x + it["icpt"] for x in dom[:2]] if drawn else [])
        if s and s["conc"] > 0:
            xs.append(min(max(s["conc"], 1e-4), 10))
        if s:
            ys.append(s["ratio"])
        xs = [v for v in xs if math.isfinite(v) and (not log or v > 0)]
        ys = [v for v in ys if math.isfinite(v) and (not log or v > 0)]
        if not xs or not ys or not max(xs) > 0:
            canvas.create_text(W / 2, H / 2, text="그래프를 그릴 수 없습니다.", fill=INK2, font=F)
            return
        if log:
            xmin, xmax = 10.0 ** math.floor(math.log10(min(xs))), max(xs) * 1.4
            ymin, ymax = min(ys) / 2, max(ys) * 2
        else:
            xmin, xmax = 0, max(xs) * 1.06
            ymin, ymax = min([0] + ys), max(ys + [0]) * 1.08 or 1
        if not ymax > ymin:
            ymax = ymin + 1
        limits = (xmin, xmax, ymin, ymax)
        if not all(math.isfinite(v) for v in limits) or (log and not min(limits) > 0) or not xmax > xmin \
                or max(abs(v) for v in limits) > 1e300:  # 입력값이 지나치게 크거나 작으면 눈금을 정할 수 없다
            canvas.create_text(W / 2, H / 2, text="그래프를 그릴 수 없습니다. 입력한 면적을 확인하십시오.", fill=INK2, font=F)
            return
        X = vl.make_scale(xmin, xmax, L, W - R, log)
        Y = vl.make_scale(ymin, ymax, H - B, T, log)

        if finite_dom and (not log or min(dom[:2]) > 0):
            x0, x1 = sorted((X(dom[0]), X(dom[1])))
            if x1 > L and x0 < W - R:
                canvas.create_rectangle(max(L, x0), T, min(W - R, x1), H - B, fill=SHADE, width=0)
        for v in vl.ticks(ymin, ymax, log):
            canvas.create_line(L, Y(v), W - R, Y(v), fill=GRID)
            canvas.create_text(L - 8 * k, Y(v), text=vl.fmt(v), anchor="e", fill=MUTED, font=F_SMALL)
        for v in vl.ticks(xmin, xmax, log):
            canvas.create_line(X(v), T, X(v), H - B, fill=GRID)
            canvas.create_text(X(v), H - B + 14 * k, text=vl.fmt(v), fill=MUTED, font=F_SMALL)
        canvas.create_line(L, H - B, W - R, H - B, fill=AXIS)
        canvas.create_text((L + W - R) / 2, H - 10 * k, text="농도 (mg/L)", fill=INK2, font=F_SMALL)
        canvas.create_text(12 * k, (T + H - B) / 2, text="Peak Ratio (분석물 / IS)", angle=90, fill=INK2, font=F_SMALL)

        def line(slope, icpt, start, end, color, width, dash=None):
            if log and not (start > 0 and end > 0):
                return
            previous = None
            for n in range(161):
                x = start * (end / start) ** (n / 160) if log else start + (end - start) * n / 160
                y = slope * x + icpt
                if (log and (y <= 0 or y < ymin)) or not math.isfinite(y):
                    previous = None
                    continue
                here = X(x), Y(y)
                if previous and (not dash or (n // dash) % 2 == 0):  # 점선은 조각을 건너뛰어 만든다
                    part = clip_segment(*previous, *here, L, T, W - R, H - B)
                    if part:
                        canvas.create_line(*part, fill=color, width=width * k, capstyle="round")
                previous = here

        if it.get("custom"):  # 선택을 바꾸기 전의 검량선
            old = it["original"]
            old_dom = vl.domain(old)
            if len(old_dom) >= 2 and all(math.isfinite(v) for v in old_dom) and math.isfinite(old["slope"]):
                line(old["slope"], old["icpt"], old_dom[0], old_dom[1], MUTED, 2, dash=7)
        if drawn:
            line(it["slope"], it["icpt"], xmin if log else 0, xmax, BLUE, 1.2, dash=2)
            line(it["slope"], it["icpt"], dom[0], dom[1], BLUE, 2.5)
        if it["alt"]:
            line(it["alt"]["slope"], it["alt"]["icpt"], .001, .1, INK2, 2, dash=4)

        inside = lambda y: ymin * (.999 if log else 1) <= y <= ymax
        r = 5 * k
        for index, p in indexed:
            if not inside(p["ratio"]) or p["conc"] > xmax:
                continue
            x, y = X(p["conc"]), Y(p["ratio"])
            self.point_hits.append((x, y, index))
            tag = f"p{id(p)}"
            if p["noArea"]:
                for sx in (1, -1):
                    canvas.create_line(x - 6 * k * sx, y - 6 * k, x + 6 * k * sx, y + 6 * k, fill=RED, width=2.5 * k,
                                       tags=tag)
            else:
                canvas.create_oval(x - r, y - r, x + r, y + r, fill=BLUE if p["used"] else CARD,
                                   outline=CARD if p["used"] else MUTED, width=2 * k, tags=tag)
            state = ("회귀에 사용 (누르면 해제)" if p["used"] else "면적·비율이 0이라 선택할 수 없음" if vl.is_zero_point(p)
                     else "회귀에서 제외 (누르면 선택)")
            self.hover(tag, f"검량점 {vl.js_str(p['conc'])} mg/L\nPeak Ratio {vl.fmt(p['ratio'])}\n"
                            f"{state}{chr(10) + 'Peak Area 없음' if p['noArea'] else ''}")

        if s and math.isfinite(s["ratio"]) and (not log or s["ratio"] > 0) and inside(s["ratio"]):
            y = Y(s["ratio"])
            on = math.isfinite(s["conc"]) and xmin <= s["conc"] <= xmax and s["conc"] > 0
            x = X(s["conc"]) if on else (L if s["conc"] <= xmin else W - R)
            unusable = bool(self.model["problems"])
            outside = self.model["outside"] is not None
            ink = RED if unusable else ORANGE
            canvas.create_line(*([L, y, x, y] + ([x, H - B] if on else [])), fill=ink, width=2 * k, dash=(6, 4))
            if on:
                d = 8 * k
                dil = self.model["dilution"]  # 그래프의 점은 검량선에서 구한 측정 농도이고, 최종 농도는 글자에 덧붙인다
                out = self.model["outside"]  # 검량점 바깥이면 결과 줄과 같은 서식(소수점 3자리)으로 적는다
                final_text = out["value"] if out else vl.fmt(s["final"])
                conc_text = vl.ref_fmt(s["conc"]) if out else vl.fmt(s["conc"])
                diluted = (f" (희석배수 ×{vl.js_str(dil)}{'(기본값)' if self.model['dilutionDefault'] else ''} → "
                           f"{final_text} mg/L)") if dil not in (None, 1) and s["final"] is not None else ""
                mark = canvas.create_polygon(x, y - d, x + d, y, x, y + d, x - d, y, fill=ink, outline=CARD,
                                             width=2 * k, tags="sample")
                label = canvas.create_text(x + 12 * k, y + 18 * k, anchor="w", font=F_BOLD, fill=INK,
                                           text=f"{('⛔ 검량점 바깥 ' if outside else '⛔ 사용 불가 ') if unusable else ''}{'⚠ 임시 ' if it.get('custom') else ''}"
                                                f"{conc_text} mg/L{diluted}")
                x0, y0, x1, y1 = canvas.bbox(label)
                if x1 > W - 4:  # 오른쪽 끝에서는 글자를 왼쪽에 둔다
                    canvas.move(label, (x - 12 * k) - x1, 0)
                self.hover("sample", f"검체{(' (검량점 바깥)' if outside else ' (사용 불가)') if unusable else ''}{' (임시 검량선)' if it.get('custom') else ''}\n"
                                     f"Peak Ratio {vl.fmt(s['ratio'])}\n"
                                     f"{'측정 ' if diluted else ''}계산 농도 {conc_text} mg/L{diluted}")


def main():
    try:  # 배율이 큰 화면에서 글자가 흐려지지 않게 한다
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    data, problem = app_paths.setup(build_viewer.HERE)
    app_paths.log(data, f"시작 (프로그램 폴더 {build_viewer.HERE})")
    root = tk.Tk()
    App.data_dir = data
    source = Source(sys.argv[1] if len(sys.argv) > 1 else None)
    if problem:
        source.notice = f"{problem} {source.notice}".strip()
    app = App(root, source)
    root.after(100, app.start)
    root.mainloop()


if __name__ == "__main__":
    main()
