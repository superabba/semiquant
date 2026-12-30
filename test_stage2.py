# -*- coding: utf-8 -*-
"""2단계(검량점 선택, 새 검량선 가져오기)를 전용 창에서 실제로 조작해 확인한다.
사용:  py test_stage2.py   (개발 PC에서만. 엑셀은 임시 폴더에 복사해 시험하며 원본은 바꾸지 않는다.
가져오기 시험에는 이 폴더의 '1-full quant.xlsx'(장비 결과 시험 파일)가 필요하다)"""
import copy, hashlib, os, shutil, sys, tempfile, threading, time
from pathlib import Path
import tkinter as tk
import openpyxl
import build_viewer as bv
import excel_source
import import_window
import viewer_app
import viewer_logic as vl

HERE = Path(__file__).resolve().parent
INSTRUMENT = HERE / "1-full quant.xlsx"
failures = []


def check(name, ok):
    print(("  통과  " if ok else "  실패  ") + name)
    if not ok:
        failures.append(name)


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def main():
    source_file = max(HERE.glob("dist/*/Antipsychotics_GJ_SemiQuant_MODI_*.xlsx"), key=lambda p: p.name, default=bv.SRC)
    tmp = Path(tempfile.mkdtemp(prefix="sqv_s2_"))
    work = tmp / source_file.name
    shutil.copy2(source_file, work)
    work_digest, source_digest = digest(work), digest(source_file)
    excel_source.RETRY_SECONDS = 0.5
    root = tk.Tk()
    app = viewer_app.App(root, excel_source.Source(work))

    def pump(sec):
        end = time.time() + sec
        while time.time() < end:
            root.update()
            time.sleep(0.02)

    def wait(condition, limit=120):
        end = time.time() + limit
        while time.time() < end:
            pump(0.1)
            if condition():
                return True
        return False

    def texts(widget):
        out = []
        for child in widget.winfo_children():
            if isinstance(child, (tk.Label, tk.Button)):
                out.append(str(child.cget("text")))
            out += texts(child)
        return out

    app.start()
    check("엑셀을 읽어 화면 표시", wait(lambda: app.data is not None and not app.source.stale))

    # ------------------------------------------------------------ 검량점 선택
    def usable_drug():
        for i, drug in enumerate(app.data["items"]):
            c = vl.curve_of(drug)
            r = vl.judge_range(c)
            if c["kind"] == "trimi" and c["istd"] and r and vl.level(c) == "" and len(vl.used_indexes(c)) >= 5 \
                    and vl.parse_ref(c["ref"][0]):
                return i
        raise SystemExit("시험할 약물을 찾지 못했습니다")

    target = usable_drug()
    app.select(target)
    c = app.model["curve"]
    r = vl.judge_range(c)
    app.is_text.set("1000000")
    app.area_text.set(repr((c["icpt"] + c["slope"] * sum(r) / 2) * 1e6))
    pump(0.3)
    value = app.result.cget("text")
    check("정상 입력은 농도를 표시", value != "⛔ 사용 불가" and "임시" not in app.result_note.cget("text"))
    check("선택을 바꾸지 않으면 임시 검량선 안내가 없음", not app.custom_box.winfo_ismapped())
    buttons = [w for w in app.chips.winfo_children() if isinstance(w, tk.Button)]
    check("검량점마다 선택 버튼이 있음", len(buttons) == len(c["points"]))

    used = vl.used_indexes(c)
    middle = used[len(used) // 2]  # 양 끝이 아닌 점을 뺀다
    root.update()
    hit = next(h for h in app.point_hits if h[2] == middle)
    app.chart.event_generate("<Button-1>", x=int(hit[0]), y=int(hit[1]))
    pump(0.3)
    key = vl.pick_key(app.model["curve"].get("original") or app.model["curve"])
    check("그래프의 점을 누르면 그 점이 빠지고 임시 검량선이 됨", app.state.picks.get(key) == [i for i in used if i != middle]
          and app.model["custom"] and app.custom_box.winfo_ismapped())
    check("임시 검량선 결과임을 곳곳에 표시", app.result_note.cget("text").startswith("⚠ 임시 검량선(저장 안 됨)")
          and app.verdict.cget("text").startswith("⚠ 임시 검량선 결과")
          and "임시 검량선" in app.equation.cget("text") and "임시 검량선" in app.meta.cget("text"))
    check("임시 검량선의 결과는 눈에 띄는 색", str(app.result.cget("fg")) == viewer_app.ORANGE)
    check("선택한 점 수에 맞게 식과 점이 바뀜", f"점 {len(used) - 1}개" in app.custom_text.cget("text")
          and sum(1 for row in app.model["table"] if row[0]) == len(used) - 1)
    check("원래 검량선을 점선으로 함께 그림", any(app.chart.itemcget(i, "fill") == viewer_app.MUTED
                                          for i in app.chart.find_all() if app.chart.type(i) == "line"))
    app.reset_points()
    pump(0.3)
    check("[원래 선택으로]를 누르면 원래 결과로 돌아감", app.result.cget("text") == value and not app.state.picks
          and not app.custom_box.winfo_ismapped())

    # 표의 '사용' 칸 누르기
    row = app.table.get_children()[middle]
    x, y, w, h = app.table.bbox(row, "#1")
    app.table.event_generate("<Button-1>", x=x + w // 2, y=y + h // 2)
    pump(0.3)
    check("표의 '사용' 칸을 누르면 그 점이 빠짐", key in app.state.picks and middle not in app.state.picks[key])
    app.reset_points()

    # 점을 너무 많이 빼면 사용 불가
    for index in used[2:]:
        app.toggle_point(index)
    pump(0.3)
    check("검량점이 3개 미만이면 사용 불가", app.result.cget("text") == "⛔ 사용 불가"
          and any("3개 이상 선택해야" in t for t in texts(app.block)) and "임시" not in app.verdict.cget("text"))
    for index in used:  # 모두 해제
        if index in app.state.picks[key]:
            app.toggle_point(index)
    pump(0.3)
    check("모두 해제해도 오류 없이 사용 불가", not app.crashed and app.result.cget("text") == "⛔ 사용 불가")
    app.reset_points()

    # 다른 약물로 가거나 모두 지우거나 다시 읽으면 원래 선택으로
    app.toggle_point(middle)
    other = (target + 3) % len(app.data["items"])
    app.select(other)
    app.select(target)
    check("다른 약물로 갔다 오면 원래 선택으로", not app.state.picks and not app.custom_box.winfo_ismapped())
    app.toggle_point(middle)
    app.clear_inputs()
    check("[입력값 모두 지우기]는 임시 선택도 되돌림", not app.state.picks and not app.custom_box.winfo_ismapped())
    app.toggle_point(middle)
    wb = openpyxl.load_workbook(work)
    wb.save(work)
    resaved = digest(work)  # 이 시험이 직접 저장한 파일. 이후 선택 조작으로 바뀌면 안 된다
    check("엑셀을 다시 읽으면 임시 선택을 되돌리고 알림", wait(lambda: app.source.stale != "", 10) and wait(
        lambda: not app.source.stale) and not app.state.picks and any("되돌렸습니다" in t for t in texts(app.banners)))

    # 0인 점은 선택할 수 없고, 선택할 수 없는 점은 눌러도 바뀌지 않는다
    zero = copy.deepcopy(app.data["items"][target])
    zero["points"][0]["area"], zero["points"][0]["ratio"], zero["points"][0]["used"] = 0, 0.0, False
    state = vl.State()
    vl.toggle_point(state, zero, 0)
    check("면적이 0인 점은 선택할 수 없음", not state.picks)
    zero["points"][1]["ratio"] = None
    vl.toggle_point(state, zero, 1)
    check("비율이 없는 점은 선택할 수 없음", not state.picks)
    vl.toggle_point(state, zero, 99)
    check("없는 번호를 눌러도 오류 없음", not state.picks)
    check("엑셀은 바뀌지 않음(검량점 선택은 저장하지 않음)", digest(work) == resaved)

    # 값이 있던 IS Area를 고쳐 다른 입력이 지워지면, 이전 검체의 임시 검량점 선택도 함께 되돌린다
    app.clear_inputs()
    app.select(target)
    app.is_text.set("1000000")
    app.remember_is()
    app.toggle_point(middle)
    app.area_text.set("5000")
    pump(0.3)
    check("임시 선택 중에 값이 입력됨", bool(app.state.picks) and app.custom_box.winfo_ismapped())
    app.is_text.set("2000000")
    pump(0.3)
    check("IS Area를 고치면 임시 검량점 선택과 Peak Area가 함께 지워지고 화면도 원래대로",
          not app.state.picks and not app.state.areas and not app.custom_box.winfo_ismapped()
          and "임시" not in app.equation.cget("text") and sum(1 for r in app.model["table"] if r[0]) == len(used)
          and any("임시로 바꿨던 검량점 선택도" in t for t in texts(app.cleared_box)))
    app.area_text.set("5000")
    pump(0.3)
    check("다시 입력하면 안내가 사라지고 저장된 검량선으로 계산", not app.cleared_box.winfo_ismapped()
          and "임시" not in app.verdict.cget("text"))
    app.clear_inputs()

    # 임시 선택을 원래대로 돌리면 임시 선택이 아니고, 되돌렸다는 안내는 한 번만
    state = vl.State()
    item = app.data["items"][target]
    vl.toggle_point(state, item, middle)
    vl.toggle_point(state, item, middle)
    check("점을 뺐다가 다시 넣어 원래와 같아지면 임시 선택이 남지 않음", not state.picks)
    vl.toggle_point(state, item, middle)
    vl.change_is(state, "IS(trimi)", "1", "2")
    check("IS를 고쳐 임시 선택이 지워지면 안내 표시", state.picks_removed and not state.picks)
    state.picks_removed = False  # 새 Peak Area를 입력하면 안내가 끝난다(viewer_app.on_input)
    vl.change_is(state, "IS(trimi)", "3", "1")
    check("임시 선택이 없을 때 IS를 고치면 되돌렸다는 안내를 다시 띄우지 않음", not state.picks_removed)

    # [원래 선택으로]는 보고 있지 않은 IS의 임시 선택도 되돌린다
    two = next((i for i, d in enumerate(app.data["items"]) if d["desi"] and vl.curve_of(d)["kind"] == "trimi"
                and len(vl.used_indexes(vl.curve_of(d))) >= 5 and len(vl.used_indexes(vl.curve_of(d, "desi"))) >= 5), None)
    if two is not None:
        app.select(two)
        app.toggle_point(vl.used_indexes(app.model["curve"])[1])
        app.set_is("desi")
        app.toggle_point(vl.used_indexes(app.model["curve"])[1])
        app.set_is("trimi")
        app.reset_points()
        check("[원래 선택으로]는 두 IS의 임시 선택을 모두 되돌림", not app.state.picks)
        app.select(target)

    # 점이 겹친 곳을 누르면 맨 위(말풍선이 가리키는) 점이 바뀐다
    app.select(target)
    used = vl.used_indexes(app.model["curve"])
    app.point_hits = [(120, 120, used[1]), (122, 120, used[2])]
    app.chart.event_generate("<Button-1>", x=121, y=120)
    pump(0.2)
    now = app.state.picks.get(vl.pick_key(app.model["curve"].get("original") or app.model["curve"]))
    check("겹친 점은 맨 위에 그려진 점이 눌림", now is not None and used[2] not in now and used[1] in now)
    app.reset_points()

    # ------------------------------------------------------------ ✕ 버튼과 IS 현황
    ui_tests(app, root, pump, texts, target)

    # ------------------------------------------------------------ 희석배수
    dilution_tests(app, root, pump, texts, target)

    # ------------------------------------------------------------ 새 검량선 가져오기
    app.clear_inputs()
    if not INSTRUMENT.exists():
        check("가져오기 시험 파일(1-full quant.xlsx)이 있음", False)
    else:
        import_tests(app, root, tmp, work, pump, wait, texts)

    importer_tests(tmp, work, wait)
    root.destroy()
    check("원본 엑셀은 바뀌지 않음", digest(source_file) == source_digest)
    shutil.rmtree(tmp, ignore_errors=True)
    if failures:
        sys.exit(f"실패 {len(failures)}건")
    print("모두 통과")


def import_tests(app, root, tmp, work, pump, wait, texts):
    real_dialog, real_ask = import_window.filedialog.askopenfilename, import_window.messagebox.askyesno
    answers = []
    dialog = {"path": str(INSTRUMENT)}
    import_window.filedialog.askopenfilename = lambda **kw: dialog["path"]
    real_ask_save = import_window.ImportWindow.ask_save
    original_show, original_save = import_window.Progress.show, import_window.importer.save  # 중간에 실패해도 되돌린다
    import_window.ImportWindow.ask_save = lambda self, text: answers.append(text) or True
    import_window.messagebox.askyesno = lambda *a, **kw: True
    try:
        app.source.stale = ""
        before_files = set(tmp.iterdir())
        app.open_import()
        win = import_window.OPEN[id(app)]
        app.open_import()
        check("가져오기 창은 하나만 열림", import_window.OPEN[id(app)] is win)
        check("엑셀을 고르기 전에는 저장할 수 없음", str(win.save_button.cget("state")) == "disabled")

        # 장비 결과가 아닌 파일
        dialog["path"] = str(work)
        win.choose()
        check("장비 결과가 아닌 엑셀은 이유를 알림", wait(lambda: not win.busy, 60) and win.P is None
              and any(t.startswith("✖ 필요한 열이 없습니다") for t in texts(win.message)))
        check("읽기가 오류로 끝나도 막대창을 닫음", win.progress is None and not progress_boxes(win))
        dialog["path"] = str(INSTRUMENT)
        real_show, shown_progress = import_window.Progress.show, []

        def spy_show(box, fraction):
            real_show(box, fraction)
            shown_progress.append((str(box.title()), texts(box), float(box.bar["value"])))
        import_window.Progress.show = spy_show
        read_reports, real_run = [], win.run

        def recording_run(work, done, text):
            real_run(lambda report: work(lambda f: read_reports.append(f) or report(f)), done, text)
        win.run = recording_run
        win.choose()
        del win.run
        box = win.progress
        win.update_idletasks()
        check("읽는 동안 '작업중' 막대창을 띄움", box is not None and box.winfo_exists() and box.winfo_viewable()
              and any(t.startswith("작업중") for t in texts(box)))
        check("장비 결과를 읽어 비교", wait(lambda: not win.busy and win.P is not None, 60) and len(win.P["drugs"]) > 0)
        values = [v for _, _, v in shown_progress]
        check("읽는 막대가 뒤로 가지 않고 100% 전에 머묾", values == sorted(values) and values[-1] <= 99)
        check("끝나면 막대창을 닫음", win.progress is None and not box.winfo_exists())
        check("읽기 진행률이 여러 단계로 끝까지 감", read_reports == sorted(read_reports)
              and len(set(read_reports)) > 10 and 0.9 <= read_reports[-1] <= 1)
        import_window.Progress.show = real_show
        progress_tests(win, pump, wait, texts)
        names = [d["name"] for d in win.P["drugs"]]
        check("약물 목록과 요약을 표시", win.listbox.size() == len(names) and "표준액" in win.summary_text.get("1.0", "end"))
        check("기존 약물은 저장 대상으로 체크됨", all(win.on[d["name"]] for d in win.P["drugs"] if not d.get("newDrug")))

        # 선택 기준과 직접 고른 값
        d = next(x for x in win.P["drugs"] if len(x["trimi"]["candidates"]) >= 2)
        other_key = next(c["key"] for c in d["trimi"]["candidates"] if c["key"] != win.sel[d["name"]]["trimi"])
        win.cur = d["name"]
        win.render()
        win.choose_candidate(d, "trimi", other_key)
        win.criterion.set("acc")
        win.on_criterion()
        check("선택 기준을 바꿔도 직접 고른 검량선은 유지", win.sel[d["name"]]["trimi"] == other_key)
        e = next(x for x in win.P["drugs"] if x["name"] != d["name"])
        check("직접 고르지 않은 약물은 새 기준의 추천으로 바뀜", win.sel[e["name"]]["trimi"] == e["trimi"]["pick"]["acc"]
              or e["name"] in win.manual)
        win.criterion.set("r2")
        win.on_criterion()

        # 표의 줄 누르기, 로그 축 전환
        win.render()
        win.toggle_scale()
        win.toggle_scale()
        check("그래프 축을 바꿔도 오류 없음", not app.crashed)

        # 약물 체크 해제
        n_on = sum(win.on.values())
        win.toggle_on(e["name"], False)
        check("체크를 해제하면 저장 대상에서 빠짐", sum(win.on.values()) == n_on - 1
              and "체크 해제 1개" in win.count.cget("text"))
        win.toggle_on(e["name"], True)

        # 검색하면 목록과 상세 화면이 같은 약물을 가리키고, 그 약물의 선택만 바뀐다
        first, second = win.rows[0], win.rows[-1]
        win.cur = first
        win.render()
        before_sel = copy.deepcopy(win.sel)
        win.query.set(second[:6])
        pump(0.3)
        check("검색하면 상세 화면도 목록의 약물로 바뀜", win.cur == win.detail_name and win.detail_name in win.rows)
        shown = win.drug(win.detail_name)
        if len(shown["trimi"]["candidates"]) >= 2:
            key = next(c["key"] for c in shown["trimi"]["candidates"] if c["key"] != win.sel[shown["name"]]["trimi"])
            win.choose_candidate(shown, "trimi", key)
            changed = [n for n in win.sel if win.sel[n] != before_sel[n]]
            check("검색 뒤 후보를 고르면 보이는 약물만 바뀜", changed == [shown["name"]])
            win.sel = before_sel
        win.query.set("")
        pump(0.3)
        win.listbox.selection_clear(0, "end")
        win.listbox.selection_set(len(win.rows) - 1)
        win.on_list()
        check("목록에서 누르면 상세 화면이 그 약물로 바뀜", win.detail_name == win.rows[-1])
        win.query.set("zzzz-없는-약물")
        pump(0.3)
        check("검색 결과가 없으면 상세 화면을 비움", win.detail_name is None and win.cur is None)
        win.query.set("")
        pump(0.3)

        # 저장하는 중에는 선택을 바꾸지 못한다
        d0 = win.drug(win.cur)
        before_sel = copy.deepcopy(win.sel)
        win.busy = True
        win.toggle_on(d0["name"], not win.on[d0["name"]])
        win.choose_candidate(d0, "trimi", "keep")
        win.busy = False
        check("저장하는 중에는 체크·후보 선택이 바뀌지 않음", win.sel == before_sel and win.on[d0["name"]] in (True, False)
              and win.on[d0["name"]] == (not d0.get("newDrug")))

        # 아무것도 선택하지 않으면 저장할 수 없음
        saved_sel = copy.deepcopy(win.sel)
        for name in win.sel:
            win.sel[name] = dict(trimi="keep", desi="keep")
        win.update_bar()
        check("새 검량선을 고른 약물이 없으면 저장할 수 없음", str(win.save_button.cget("state")) == "disabled")
        win.keep_raw.set(True)
        win.update_bar()
        check("원자료 보관만 켜도 기존 유지 약물이 있으면 저장 가능", str(win.save_button.cget("state")) == "normal")
        win.keep_raw.set(False)
        win.sel = saved_sel
        win.update_bar()

        # 최신본이 아닌 파일은 확인란을 체크해야 저장할 수 있다
        win.P["newer"] = "새파일.xlsx"
        win.update_bar()
        pump(0.3)
        blocked = str(win.save_button.cget("state")) == "disabled" and win.old_box.winfo_ismapped()
        win.allow_old.set(True)
        win.update_bar()
        check("최신본이 아니면 확인란을 체크해야 저장할 수 있음", blocked and str(win.save_button.cget("state")) == "normal")
        win.allow_old.set(False)
        win.P["newer"] = ""
        win.update_bar()

        # 동의한 최신본이 아닌 다른 최신본이 생기면 다시 동의를 받는다
        source = app.source
        real_fixed, real_newer = source.fixed, source.newer
        source.fixed, source.newer = None, lambda: "c.xlsx"
        win.P["newer"] = "b.xlsx"
        win.allow_old.set(True)
        win.save()
        check("다른 최신본이 생기면 이전 동의로 저장하지 않고 확인란을 다시 보임",
              wait(lambda: not win.busy, 60) and any("최신 저장본이 아닙니다" in t for t in texts(win.message))
              and win.P["newer"] == "c.xlsx" and not win.allow_old.get() and set(tmp.iterdir()) - before_files == set())
        source.fixed, source.newer = real_fixed, real_newer
        win.P["newer"] = ""
        win.update_bar()

        # 저장하는 동안 현재 엑셀이 바뀌면 만든 파일을 지우고 알린다
        real_save = import_window.importer.save

        def racing_save(path, *a, **kw):
            made = real_save(path, *a, **kw)
            os.utime(path, (time.time() + 5, time.time() + 5))
            return made
        reported = []

        def recorded_save(*a, **kw):
            show = kw["progress"]
            kw["progress"] = lambda fraction: reported.append(fraction) or show(fraction)
            return racing_save(*a, **kw)
        import_window.importer.save = recorded_save
        win.save()
        box = win.progress
        check("저장하는 동안 엑셀이 바뀌면 새 파일을 지우고 알림",
              wait(lambda: not win.busy, 120) and any("저장하는 동안 현재 엑셀이 바뀌어" in t for t in texts(win.message))
              and set(tmp.iterdir()) - before_files == set())
        import_window.importer.save = real_save
        check("저장 진행률이 뒤로 가지 않고 여러 단계로 끝까지 감",
              reported == sorted(reported) and len(set(reported)) > 10 and 0.8 <= reported[-1] <= 1)
        check("저장이 오류로 끝나도 막대창을 닫음", box is not None and not box.winfo_exists() and win.progress is None)

        def still_open(name):
            """두 창이 살아 있어야 한다. 닫혔으면 더 시험할 수 없으므로 실패를 적고 끝낸다."""
            try:
                alive = bool(win.winfo_exists() and root.winfo_exists())
            except tk.TclError:
                alive = False
            if not alive:
                check(name, False)
                sys.exit("시험하던 창이 닫혀 이어서 시험할 수 없습니다")
            return alive

        # 확인 창이 뜨기 전에 저장이 한 번 더 눌려도 확인 창과 저장은 하나
        asked, saves, kept, picked = [], [], [], []

        def press_twice(self, text):
            asked.append(text)
            if len(asked) == 1:
                self.save()
                self.choose()
                self.close()
                app.on_close()
                kept.append(still_open("저장 확인 창이 뜬 동안에는 가져오기 창과 본 창이 닫히지 않음"))
            return True
        previous_ask = import_window.ImportWindow.ask_save
        import_window.ImportWindow.ask_save = press_twice
        # 실제 막대창은 띄우되 저장 대신 곧바로 실패하는 일을 시킨다(파일은 만들지 않는다)
        def fail(report):
            raise ValueError("시험 중단")

        def counting_run(work, done, text):
            saves.append(text)
            real_run(fail, done, text)
        previous_pick = import_window.filedialog.askopenfilename
        import_window.filedialog.askopenfilename = lambda **kw: picked.append(1) or ""
        win.run = counting_run
        try:
            win.save()
            wait(lambda: not win.busy, 30)
        finally:
            del win.run
            import_window.ImportWindow.ask_save = previous_ask
            import_window.filedialog.askopenfilename = previous_pick
        check("저장을 두 번 눌러도 확인 창과 저장은 한 번", len(asked) == 1 and saves == ["새 엑셀을 저장하는 중"])
        check("저장 확인 창이 뜬 동안에는 파일 선택 창을 열지 않음", picked == [])
        check("저장 확인 창이 뜬 동안에는 가져오기 창과 본 창이 닫히지 않음", kept == [True])
        check("두 번 누른 뒤에도 막대창이 남지 않음", not progress_boxes(win))

        # 실제 확인 창이 뜨는 도중(다른 창을 막기 전)에 창 닫기를 눌러도 확인 창이 오류 없이 이어진다
        early, dialogs, errors = [], [], []

        def close_early():
            early.append(root.grab_current() is None)
            win.close()
            app.on_close()

        def cancel_dialog():
            found = [c for c in win.winfo_children() if isinstance(c, tk.Toplevel) and c.title() == "새 엑셀 저장"]
            dialogs.append(len(found))
            for d in found:
                next(b for b in all_widgets(d) if isinstance(b, tk.Button) and b.cget("text") == "취소").invoke()
        import_window.ImportWindow.ask_save = real_ask_save
        root.after(0, close_early)
        root.after(1000, cancel_dialog)
        try:
            win.save()
        except tk.TclError as e:
            errors.append(e)
        finally:
            import_window.ImportWindow.ask_save = previous_ask
        check("확인 창이 뜨는 도중에 창 닫기를 눌러도 오류 없이 확인 창이 유지됨", early == [True] and dialogs == [1]
              and not errors and not win.busy and not win.asking)

        pump(3)  # 본 창이 바뀐 수정 시각을 알아차려 다시 읽기 시작할 때까지
        wait(lambda: not app.source.stale and not app.state.stale, 120)

        # 파일 선택 창이 떠 있는 동안의 두 번째 누름과 창 닫기
        opened = []

        def pick_while_open(**kw):
            opened.append(1)
            if len(opened) == 1:
                win.choose()
                win.close()
                app.on_close()
                opened.append(still_open("파일 선택 창이 열린 동안에는 가져오기 창과 본 창이 닫히지 않음"))
            return ""
        import_window.filedialog.askopenfilename = pick_while_open
        try:
            win.choose()
        finally:
            import_window.filedialog.askopenfilename = previous_pick
        check("파일 선택 창은 하나만 열리고 그동안 창이 닫히지 않음", opened == [1, True] and not win.asking)
        win.reset_view()
        dialog["path"] = str(INSTRUMENT)
        win.choose()
        wait(lambda: not win.busy and win.P is not None, 60)

        # 저장이 끝났을 때 본 창이 그동안 다른 파일을 읽고 있으면 그 선택을 따른다
        keep_path = app.source.path
        wait(lambda: not app.source.stale, 120)
        win.saved_done(tmp / "가짜.xlsx", None, tmp / "다른이전.xlsx")
        check("저장하는 동안 본 창에서 다른 파일을 골랐으면 그 선택을 유지",
              app.source.path == keep_path and any("다른 엑셀을 고르셨으므로" in t for t in texts(win.message)))
        win.reset_view()
        dialog["path"] = str(INSTRUMENT)
        win.choose()
        wait(lambda: not win.busy and win.P is not None, 60)

        # 미리보기 뒤에 현재 엑셀이 바뀌면 저장하지 않는다
        wb = openpyxl.load_workbook(work)
        wb.save(work)
        win.save()
        check("미리보기 뒤에 엑셀이 바뀌면 저장하지 않고 알림", wait(lambda: not win.busy, 60)
              and any("미리보기 이후 현재 엑셀이 바뀌었습니다" in t for t in texts(win.message))
              and set(tmp.iterdir()) - before_files == set())
        wait(lambda: not app.source.stale, 60)
        win.reset_view()
        dialog["path"] = str(INSTRUMENT)
        win.choose()
        wait(lambda: not win.busy and win.P is not None, 60)

        # 저장
        before_work = digest(work)
        d = next(x for x in win.P["drugs"] if len(x["trimi"]["candidates"]) >= 2 and x["trimi"]["old"]["exists"])
        pick = next(c for c in d["trimi"]["candidates"] if c["key"] != d["trimi"]["pick"]["r2"] or d["trimi"]["pick"]["r2"] == "keep")
        win.cur = d["name"]
        win.choose_candidate(d, "trimi", pick["key"])
        old_curve = next(i for i in app.data["items"] if i["name"] == d["name"])
        old_slope = old_curve["slope"] if vl.curves_of(old_curve)["trimi"] else None
        app.select(next(i for i, x in enumerate(app.data["items"]) if x["name"] == d["name"]))
        app.is_text.set("1000000")
        app.area_text.set("5000")
        answers.clear()
        win.save()
        check("저장 전에 선택 내용을 확인받음(생략 없이 전체, 새 ion 행·짝 ion 안내 포함)",
              answers and d["name"] in answers[0] and "새 " + pick["label"] in answers[0] and "… 외" not in answers[0]
              and "짝 ion" in answers[0] and (not d["isNew"] or "[새 ion 행 추가]" in answers[0]))
        check("저장하면 새 엑셀 파일이 생기고 본 창이 그 파일을 읽음",
              wait(lambda: not win.busy and win.saved, 120) and wait(lambda: app.source.path != work and not app.source.stale, 120))
        created = sorted(set(tmp.iterdir()) - before_files)
        check("새 파일 하나만 생기고 기존 파일은 그대로", len(created) == 1 and created[0] == app.source.path
              and digest(work) == before_work and "_20" in created[0].name)
        check("저장했다는 안내와 이전 파일 경로를 표시", any("✓ 저장했습니다" in t for t in texts(win.message))
              and any(str(work) in t for t in texts(win.message)))
        new_item = next(i for i in app.data["items"] if i["name"] == d["name"])
        check("본 창이 새 검량선을 읽음", abs(new_item["slope"] - pick["slope"]) < 1e-9 * max(1, abs(pick["slope"]))
              and new_item["usedRange"] == pick["range"])
        check("새 파일을 읽으면 이전 검체의 입력값이 지워짐", not app.state.areas and not app.state.is_map
              and app.area_text.get() == "" and app.is_text.get() == "")
        check("저장 뒤에는 미리보기를 비움", win.P is None and str(win.save_button.cget("state")) == "disabled")
        _ = old_slope

        # 새 약물 추가: 참고농도와 출처 입력, 확인 전에는 사용 불가
        renamed = tmp / "new drug.xlsx"
        wb = openpyxl.load_workbook(INSTRUMENT)
        ws = wb.active
        head = next(r for r in ws.iter_rows() if any(c.value == "Analyte Peak Name" for c in r))
        col = next(c.column for c in head if c.value == "Analyte Peak Name")
        for row in ws.iter_rows(min_row=head[0].row + 1):
            cell = row[col - 1]
            if cell.value in ("Quetiapine 1", "Quetiapine 2"):
                cell.value = cell.value.replace("Quetiapine", "Zzznewdrug")
        wb.save(renamed)
        dialog["path"] = str(renamed)
        win.choose()
        check("목록에 없는 새 약물을 찾아냄", wait(lambda: not win.busy and win.P is not None, 60)
              and any(d.get("newDrug") for d in win.P["drugs"]))
        new = [d for d in win.P["drugs"] if d.get("newDrug")]
        check("새 약물은 직접 체크하기 전까지 저장 대상이 아님", not any(win.on[d["name"]] for d in new))
        win.cur = new[0]["name"]
        win.render()
        check("새 약물에는 참고농도 입력칸이 있음", any(isinstance(w, tk.Entry) for w in all_widgets(win.page.body)))
        win.cur = new[-1]["name"]
        win.render_detail()
        check("새 약물의 두 번째 ion을 봐도 참고농도 입력칸이 있음",
              len(new) < 2 or any(isinstance(w, tk.Entry) for w in all_widgets(win.page.body)))
        for d in new:
            win.toggle_on(d["name"], True)
        win.choose_candidate(new[0], "trimi", new[0]["trimi"]["best"]["r2"])
        for d in new[1:]:
            win.choose_candidate(d, "trimi", d["trimi"]["best"]["r2"])
        # 행을 추가하지 않기로 한 새 ion에는 '행 추가' 꼬리표를 붙이지 않는다
        if len(new) >= 2:
            win.sel[new[1]["name"]]["trimi"] = "keep"
            win.sel[new[1]["name"]]["desi"] = "keep"
            answers.clear()
            win.ask_save_real = import_window.ImportWindow.ask_save
            import_window.ImportWindow.ask_save = lambda self, text: answers.append(text) or False
            win.save()
            import_window.ImportWindow.ask_save = lambda self, text: answers.append(text) or True
            check("행 추가를 안 하기로 한 새 약물은 확인 창에 '행 추가 안 함'으로 표시",
                  answers and f"{new[1]['name']}: [새 약물 · 행 추가 안 함]" in answers[0]
                  and f"{new[0]['name']}: [새 약물 · 참고농도" in answers[0])
            win.choose_candidate(new[1], "trimi", new[1]["trimi"]["best"]["r2"])
        win.refs["Zzznewdrug"] = dict(t="0.02-0.05", x="abc", l="", source="")
        win.save()
        check("참고농도 형식이 틀리면 저장하지 않고 이유를 알림",
              wait(lambda: not win.busy, 60) and any("형식 오류" in t for t in texts(win.message)))
        win.refs["Zzznewdrug"] = dict(t="0.02-0.05", x="0.5-1", l="1.5", source="")
        win.save()
        check("참고농도를 쓰면 출처도 필요", wait(lambda: not win.busy, 60) and any("출처" in t for t in texts(win.message)))
        win.refs["Zzznewdrug"] = dict(t="0.02-0.05", x="0.5-1", l="1.5", source="시험 문헌")
        win.save()
        check("새 약물 저장 뒤 막대창이 남지 않음", wait(lambda: not win.busy, 120) and not progress_boxes(win))
        check("새 약물이 추가된 새 파일을 읽음", wait(lambda: not win.busy and win.saved, 120) and wait(
            lambda: not app.source.stale and any(i["name"].startswith("Zzznewdrug") for i in app.data["items"]), 120))
        item = next(i for i in app.data["items"] if i["name"].startswith("Zzznewdrug"))
        check("새 약물은 담당자가 확인하기 전까지 확인 필요(사용 불가)",
              any(f[0] == "bad" and "새 약물" in f[1] for f in item["flags"]) and item["ref"][0] == "0.02-0.05"
              and item["refSource"] == "시험 문헌")

        # 읽거나 저장하는 중에는 본 창을 닫을 수 없다
        dialog["path"] = str(INSTRUMENT)
        win.choose()
        wait(lambda: not win.busy and win.P is not None, 60)
        win.busy = True
        app.on_close()
        check("가져오기가 작업 중이면 본 창을 닫지 않고 알림", app.root.winfo_exists()
              and any("프로그램을 닫을 수 없습니다" in t for t in texts(win.message)))
        win.busy = False
        win.say()

        # 기존 검량선의 사용 구간이 0 이하여도 로그 축 그래프에서 오류가 나지 않는다
        some = win.drug(win.cur or win.rows[0])
        part = copy.deepcopy(some["trimi"])
        part["old"] = dict(part["old"], exists=True, range=[0, 0.1], slope=1.0, icpt=0.0)
        canvas = tk.Canvas(win, width=500, height=300)
        win.linear = False
        win.draw_chart(canvas, part, part["candidates"][0])
        win.linear = True
        canvas.destroy()
        check("사용 구간이 0 이하여도 로그 축 그래프에서 오류가 나지 않음", not app.crashed)

        # 창 닫기
        dialog["path"] = str(INSTRUMENT)
        win.choose()
        wait(lambda: not win.busy and win.P is not None, 60)
        answers.clear()
        questions = []

        def refuse(*a, **kw):
            questions.append(1)
            if len(questions) == 1:  # 물음이 떠 있는 동안 두 창의 닫기를 또 누른다
                win.close()
                app.on_close()
                still_open("닫기 물음이 뜬 동안에는 가져오기 창과 본 창이 닫히지 않음")
            return False
        import_window.messagebox.askyesno = refuse
        win.close()
        check("저장하지 않은 선택이 있으면 닫기 전에 한 번만 물어봄", win.winfo_exists() and root.winfo_exists()
              and len(questions) == 1 and not win.asking)
        import_window.messagebox.askyesno = lambda *a, **kw: True
        win.close()
        check("확인하면 창이 닫힘", not win.winfo_exists() and id(app) not in import_window.OPEN)
        check("가져오기 중 오류 없음", not app.crashed)
    finally:
        import_window.filedialog.askopenfilename, import_window.messagebox.askyesno = real_dialog, real_ask
        import_window.ImportWindow.ask_save = real_ask_save
        import_window.Progress.show, import_window.importer.save = original_show, original_save


def ui_tests(app, root, pump, texts, target):
    app.clear_inputs()
    items = app.data["items"]
    app.query.set("zzz-없는-약물")
    pump(0.2)
    check("검색어를 쓰면 목록이 줄어듦", app.listbox.size() < len(items))
    app.search_clear.invoke()
    pump(0.2)
    check("검색칸의 ✕를 누르면 검색어가 지워지고 목록이 처음으로 돌아감",
          app.query.get() == "" and app.listbox.size() == len(items))
    app.select(target)
    name = items[target]["name"]
    app.is_text.set("1000000")
    app.remember_is()
    app.area_text.set("5000")
    app.dilution_text.set("5")
    other = (target + 1) % len(items)
    app.state.areas[items[other]["name"]] = "777"
    app.area_clear.invoke()
    pump(0.2)
    check("Peak Area ✕는 이 약물의 Peak Area만 비우고 IS·희석배수·다른 약물은 그대로",
          app.area_text.get() == "" and app.state.areas.get(name) == "" and app.is_text.get() == "1000000"
          and app.dilution_text.get() == "5" and app.state.areas.get(items[other]["name"]) == "777"
          and not app.state.cleared)
    app.clear_inputs()
    # IS 버튼 선택은 약물을 옮겨도 유지된다. 새 약물에 그 IS의 검량선이 없으면 조용히 바꾸지 않고 사용 불가
    both_list = [i for i, d in enumerate(items) if d["istd"] == "IS(trimi)" and d["desi"]]
    if len(both_list) < 2:
        check("시험에 쓸 Trimipramine-d3+Desi_Curve 약물이 둘 이상 있음", False)
        return
    both_a, both_b = both_list[:2]
    desi_one = next(i for i, d in enumerate(items) if d["istd"] == "IS(desi)" and not d["desi"])
    trimi_one = next(i for i, d in enumerate(items) if d["istd"] == "IS(trimi)" and not d["desi"])
    app.select(both_a)
    app.set_is("desi")
    app.select(both_b)
    check("약물을 옮겨도 Desipramine-d3 버튼 선택이 유지되고 그 검량선이 표시됨",
          app.state.is_pref == "desi" and app.model["curve"]["kind"] == "desi")
    app.select(desi_one)
    check("Desipramine-d3 전용 약물로 옮겨도 버튼을 다시 누르지 않고 그 검량선으로 계산",
          app.state.is_pref == "desi" and app.model["curve"]["kind"] == "desi"
          and not any("검량선이 없어" in p for p in app.model["problems"]))
    app.select(trimi_one)
    check("그 IS의 검량선이 없는 약물에서는 선택을 바꾸지 않고 사용 불가로 알림",
          app.state.is_pref == "desi" and app.model["curve"]["kind"] == "trimi" and app.result.cget("text") == "⛔ 사용 불가"
          and any("Desipramine-d3 검량선이 없어 Trimipramine-d3" in t for t in texts(app.block)))
    app.select(both_a)
    check("다시 Desipramine-d3 검량선이 있는 약물로 오면 선택대로 표시", app.model["curve"]["kind"] == "desi")
    # 엑셀 표기가 없는 약물에서 Desipramine-d3를 고른 채라면, 그 검량선이 어떤 IS인지 확인되지 않았음을 알린다
    unmarked_only = next((i for i, d in enumerate(items) if d["istd"] is None and not d["desi"]), None)
    if unmarked_only is None:
        check("시험에 쓸 IS 표기 없는 약물이 있음", False)
    else:
        app.select(unmarked_only)
        check("Desipramine-d3 선택 상태에서 IS 표기 없는 약물은 사용 불가이고 이유(IS 표기 없음)를 알림",
              app.result.cget("text") == "⛔ 사용 불가" and any("IS 표기가 없는 검량선" in t and "아직 Desipramine-d3입니다" in t
                                                              and "다음 약물에도 유지" in t for t in texts(app.block)))
        check("선택이 맞지 않는 동안에는 IS 일치 확인 버튼을 보이지 않음", app.model["needsConfirm"] is False
              and not any(p.startswith("이 검량선은 IS 표기가 없습니다") for p in app.model["problems"]))
        app.set_is("trimi")
        check("IS 버튼을 맞춘 뒤에야 IS 일치 확인 버튼과 확인 사유가 나옴", app.model["needsConfirm"] is True
              and any(p.startswith("이 검량선은 IS 표기가 없습니다") for p in app.model["problems"]))
        app.set_is("desi")
    # 입력이 유지되는 엑셀 다시 읽기(내용이 같음)에서는 같은 검체이므로 IS 선택이 그대로 남는다
    app.select(both_a)
    app.set_is("desi")
    app.apply_data(copy.deepcopy(app.data))
    pump(0.2)
    check("내용이 같은 엑셀 다시 읽기에서는 IS 선택이 유지됨", app.state.is_pref == "desi")
    # 입력이 지워지는 엑셀 다시 읽기(새 검체로 본다)에서는 IS 선택도 기본으로 돌아간다
    app.select(both_a)
    app.set_is("desi")
    original = app.data
    changed = copy.deepcopy(original)
    changed["sourceId"] += " (다른 파일)"
    app.apply_data(changed)
    pump(0.2)
    check("입력이 지워지는 엑셀 다시 읽기에서는 IS 선택도 기본으로 돌아감",
          app.state.is_pref == "trimi" and app.model["curve"]["kind"] == "trimi")
    check("입력이 지워지는 다시 읽기 안내에 검량선 IS 초기화가 들어 있음", any("검량선 IS" in n[0] for n in app.notices))
    app.apply_data(original)
    app.select(both_a)
    # 값이 있던 IS Area를 고쳐 다른 입력이 지워질 때는 IS 선택을 유지하되 안내한다(고치는 칸이 숨겨지지 않게)
    state_note = vl.State()
    state_note.is_pref, state_note.is_map, state_note.areas = "desi", {"IS(desi)": "2"}, {"x": "5"}
    vl.change_is(state_note, "IS(desi)", "3", "2")
    check("IS Area를 고쳐 입력이 지워질 때 IS 선택은 유지하고 안내함",
          state_note.is_pref == "desi" and "IS 선택은 Desipramine-d3로 유지" in vl.cleared_note(state_note, "x"))
    # 앱 화면: Peak Area를 먼저 지운 뒤에도, 새 Peak Area를 입력한 뒤에도 IS 버튼을 누를 때까지 안내가 남는다
    app.clear_inputs()
    app.select(both_a)
    app.set_is("desi")
    app.is_text.set("2000000")
    app.remember_is()
    app.area_text.set("5000")
    app.area_clear.invoke()
    app.is_text.set("2100000")
    pump(0.3)
    check("Peak Area를 지운 뒤 IS를 고쳐도 IS 선택 유지 안내가 표시됨",
          app.cleared_box.winfo_ismapped() and any("IS 선택은 Desipramine-d3로 유지" in t for t in texts(app.cleared_box)))
    app.area_text.set("7000")
    pump(0.3)
    check("새 Peak Area를 입력해도 IS 버튼을 누를 때까지 안내가 남음",
          app.cleared_box.winfo_ismapped() and any("IS 선택은 Desipramine-d3로 유지" in t for t in texts(app.cleared_box)))
    app.set_is("desi")
    pump(0.3)
    check("IS 버튼을 눌러 확인하면 안내가 사라짐", not app.cleared_box.winfo_ismapped() and not app.state.is_kept_note)
    # 지울 입력이 없던 경우: 사실과 다른 '모두 지웠다'는 문구 없이 유지 안내만 낸다
    app.clear_inputs()
    app.select(both_a)
    app.set_is("desi")
    app.is_text.set("2000000")
    app.remember_is()
    app.is_text.set("2100000")
    pump(0.3)
    texts_now = texts(app.cleared_box)
    check("지운 입력이 없으면 '다른 입력을 모두 지웠다'는 문구 없이 IS 유지 안내만 표시",
          app.cleared_box.winfo_ismapped() and app.state.is_kept_note
          and any("IS 선택은 Desipramine-d3로 유지" in t and "[Desipramine-d3] 버튼" in t and "[Trimipramine-d3 (기본)]" not in t
                  for t in texts_now)
          and not any("모두 지웠습니다" in t for t in texts_now))
    # 희석배수 되돌림과 IS 유지 안내가 함께 필요하면 둘 다 알린다
    both_note = vl.State()
    both_note.is_pref, both_note.is_kept_note, both_note.dilution_reset = "desi", True, True
    note_text = vl.cleared_note(both_note, "x")
    check("희석배수 되돌림과 IS 유지 안내가 함께 표시됨", "희석배수" in note_text and "되돌렸습니다" in note_text and "IS 선택은 Desipramine-d3로 유지" in note_text)
    # 안내가 켜진 채로 [입력값 모두 지우기]·입력이 지워지는 다시 읽기를 하면 안내가 함께 사라진다
    app.clear_inputs()
    pump(0.3)
    check("안내가 켜진 채 [입력값 모두 지우기]를 누르면 안내와 플래그가 사라짐",
          not app.state.is_kept_note and not app.cleared_box.winfo_ismapped() and app.state.is_pref == "trimi")
    app.select(both_a)
    app.set_is("desi")
    app.is_text.set("2000000")
    app.remember_is()
    app.is_text.set("2100000")
    app.state.is_kept_note = True
    changed_kept = copy.deepcopy(app.data)
    changed_kept["sourceId"] += " (또 다른 파일)"
    app.apply_data(changed_kept)
    pump(0.3)
    check("안내가 켜진 채 입력이 지워지는 다시 읽기를 하면 플래그도 해제됨",
          not app.state.is_kept_note and app.state.is_pref == "trimi")
    app.clear_inputs()
    app.select(both_a)
    app.clear_inputs()
    check("[입력값 모두 지우기] 뒤에는 IS 선택이 기본(Trimipramine-d3)으로 돌아감",
          app.state.is_pref == "trimi" and app.model["curve"]["kind"] == "trimi")
    # 이 약물의 검량선이 어떤 IS인지
    desi_only = next(i for i, d in enumerate(items) if d["istd"] == "IS(desi)" and not d["desi"])
    both = next(i for i, d in enumerate(items) if d["istd"] == "IS(trimi)" and d["desi"])
    trimi_only = next(i for i, d in enumerate(items) if d["istd"] == "IS(trimi)" and not d["desi"])
    unmarked = next(i for i, d in enumerate(items) if d["istd"] is None and not d["desi"])
    rows = app.listbox.get(0, "end")
    for index, expect, tag in ((desi_only, ["Trimipramine-d3: 없음", "Desipramine-d3: ✔ (엑셀 IS(desi) 표기)"], "[D]"),
                               (both, ["Trimipramine-d3: ✔ (엑셀 IS(trimi) 표기)", "Desipramine-d3: ✔ (Desi_Curve 시트)"], "[T·D]"),
                               (trimi_only, ["Trimipramine-d3: ✔ (엑셀 IS(trimi) 표기)", "Desipramine-d3: 없음"], "[T]"),
                               (unmarked, ["엑셀에 IS 표기 없음", "Desipramine-d3: 없음"], "[T?]")):
        app.select(index)
        pump(0.2)
        text = app.is_status.cget("text")
        shown = items[index]["name"]
        check(f"IS 현황 표시({shown})", all(e in text for e in expect))
        check(f"약물 목록의 IS 표시({shown} → {tag})", any(shown in row and row.endswith(tag) for row in rows))
    app.clear_inputs()


def dilution_tests(app, root, pump, texts, target):
    app.clear_inputs()
    app.select(target)
    c = app.model["curve"]
    r = vl.judge_range(c)
    check("희석배수의 기본값은 2", vl.State().dilution == "2" and app.dilution_text.get() == "2" and app.state.dilution == "2")
    mid = (c["icpt"] + c["slope"] * sum(r) / 2) * 1e6
    app.is_text.set("1000000")
    app.area_text.set(repr(mid))
    pump(0.3)
    m = app.model
    s = m["sample"]
    check("결과는 측정 농도에 희석배수를 곱한 값", abs(s["final"] - 2 * s["conc"]) < 1e-12 * abs(s["final"])
          and app.result.cget("text") == vl.fmt(s["final"]) and "희석배수 2" in app.result_note.cget("text")
          and "[희석배수 ×2(기본값) 적용]" in app.verdict.cget("text") and "희석배수 2(기본값)" in app.result_note.cget("text"))
    check("참고농도 그림과 판정은 최종 농도를 씀", m["concForRef"] == s["final"])
    check("검량 범위 확인은 측정 농도로 함(최종 농도가 구간을 넘어도 사용 불가가 아님)",
          s["conc"] <= r[1] and s["final"] > s["conc"] and not m["problems"])
    chart_texts = [app.chart.itemcget(i, "text") for i in app.chart.find_all() if app.chart.type(i) == "text"]
    check("그래프의 검체 표시에 희석배수 적용 값이 덧붙음", any("희석배수 ×2" in t for t in chart_texts))

    check("희석배수를 건드리기 전에는 기본값으로 표시하고 칸을 강조", app.state.dilution_touched is False
          and str(app.dilution_entry.cget("bg")) == "#fff1c2" and "(기본값)" in app.verdict.cget("text"))
    # 사용자가 바꾼다: 1, 5, 소수
    for text, expected in (("1", 1.0), ("5", 5.0), ("2.5", 2.5)):
        app.dilution_text.set(text)
        pump(0.2)
        s = app.model["sample"]
        check(f"희석배수를 {text}로 바꾸면 결과가 바뀜",
              abs(s["final"] - expected * s["conc"]) < 1e-12 * abs(s["final"]) and not app.model["problems"]
              and (expected == 1 or f"×{text}" in app.verdict.cget("text")))
    check("값을 입력하면 기본값 표시가 사라짐", "(기본값)" not in app.verdict.cget("text") and str(app.dilution_entry.cget("bg")) == "white")
    app.dilution_text.set("1")
    pump(0.2)
    check("희석하지 않으면(×1) 희석 표시가 붙지 않음", "희석" not in app.verdict.cget("text")
          and "희석" not in app.result_note.cget("text") and app.result.cget("text") == vl.fmt(app.model["sample"]["conc"]))
    for text in ("", "0", "-1", "abc", "1e999", "2,5"):
        app.dilution_text.set(text)
        pump(0.2)
        check(f"잘못된 희석배수('{text}')는 사용 불가", app.result.cget("text") == "⛔ 사용 불가"
              and any("희석배수" in t for t in texts(app.block)))
    app.dilution_text.set("2")
    pump(0.2)

    # 약물을 옮겨도 유지하고, 새 검체를 시작하면 기본값으로 돌아간다
    app.dilution_text.set("10")
    other = (target + 3) % len(app.data["items"])
    app.select(other)
    check("약물을 옮겨도 같은 검체의 희석배수는 유지", app.dilution_text.get() == "10" and app.state.dilution == "10")
    app.select(target)
    app.clear_inputs()
    check("[입력값 모두 지우기]는 희석배수를 기본값으로", app.dilution_text.get() == "2" and app.state.dilution == "2")
    app.is_text.set("1000000")
    app.remember_is()
    app.dilution_text.set("5")
    app.is_text.set("2000000")
    pump(0.3)
    check("값이 있던 IS Area를 고치면 희석배수도 기본값으로 되돌리고 안내",
          app.state.dilution == "2" and app.dilution_text.get() == "2"
          and any("희석배수도 기본값(2)으로" in t for t in texts(app.cleared_box)))
    app.area_text.set("5000")
    pump(0.3)
    check("Peak Area를 입력해도 희석배수 안내는 직접 확인할 때까지 남고 칸이 강조됨",
          app.cleared_box.winfo_ismapped() and any("희석배수를 기본값(2)으로" in t for t in texts(app.cleared_box))
          and str(app.dilution_entry.cget("bg")) == "#fff1c2")
    app.dilution_text.set("2")
    pump(0.3)
    check("희석배수 칸에 직접 입력하면 안내와 '(기본값)' 표시가 사라짐",
          not app.cleared_box.winfo_ismapped() and "(기본값)" not in app.verdict.cget("text")
          and "(기본값)" not in app.result_note.cget("text") and str(app.dilution_entry.cget("bg")) == "white"
          and app.state.dilution_touched and not app.state.dilution_reset)
    app.dilution_text.set("2")
    app.is_text.set("2000000")  # 기본값 그대로일 때는 안내할 것이 없다
    state = vl.State()
    vl.change_is(state, "IS(trimi)", "1", "2")
    check("희석배수가 기본값이면 되돌렸다는 안내를 하지 않음", not state.dilution_reset)
    # 안내는 새 IS 값을 한 글자씩 입력하는 동안에도 유지된다
    state = vl.State()
    state.dilution = "5"
    vl.change_is(state, "IS(trimi)", "", "10")
    vl.change_is(state, "IS(trimi)", "2", "")
    vl.change_is(state, "IS(trimi)", "20", "")
    check("IS를 지우고 새 값을 한 글자씩 입력해도 희석배수 되돌림 안내가 유지됨", state.dilution_reset and state.dilution == "2")
    # 15자리 반올림은 정확한 중간값에서도 JavaScript와 같다(올림)
    tie = vl.State()
    tie.is_map, tie.areas, tie.dilution = {"IS(trimi)": "1"}, {"x": "0.5000152587890625"}, "2"
    check("15자리 반올림의 중간값은 JavaScript와 같이 올림(1.00003051757813)",
          vl.sample(tie, dict(name="x", istd="IS(trimi)", slope=1.0, icpt=0.0))["final"] == 1.00003051757813
          and vl.round15(-1.000030517578125) == -1.00003051757813)
    # 계산 농도가 유한하지 않거나 곱이 0이 되면 사용 불가
    extreme = vl.State()
    extreme.is_map, extreme.areas = {"IS(trimi)": "0.1"}, {"x": "1e308"}
    item = dict(name="x", istd="IS(trimi)", slope=1.0, icpt=0.0, kind="trimi", flags=[], points=[], ref=[None] * 3,
                usedRange=[0.001, 1.7976931348623157e308], label="0.001-1e308", fitR2=1.0, rsq=1.0, row=3, desi=None,
                alt=None, refSource=None)
    check("계산 농도가 무한대이면 사용 불가", any("유한한 수가 아닙니다" in p for p in vl.problems(extreme, item)))
    # 검량 범위는 측정 농도로 확인한다: 측정 농도는 상한 이하, 곱한 최종 농도는 상한 초과
    edge = vl.State()
    edge.is_map, edge.areas, edge.dilution = {"IS(trimi)": "1"}, {"x": "0.9"}, "2"
    edge_item = dict(item, usedRange=[0.1, 1.0], label="0.1-1")
    edge_sample = vl.sample(edge, edge_item)
    check("최종 농도가 구간 상한을 넘어도 측정 농도가 구간 안이면 사용 가능",
          edge_sample["conc"] <= 1.0 < edge_sample["final"] and not vl.problems(edge, edge_item))
    edge.areas = {"x": "1.1"}
    check("측정 농도가 구간 상한을 넘으면 사용 불가", any("판정 구간 상한" in p for p in vl.problems(edge, edge_item)))
    # 곱셈의 부동소수점 오차로 경계값 판정이 달라지지 않는다
    it = dict(name="x", istd="IS(trimi)", slope=1.0, icpt=0.0, kind="trimi")
    sample_state = vl.State()
    sample_state.is_map = {"IS(trimi)": "1"}
    results = []
    for area, dil, ref in (("0.7", "3", "2.1"), ("0.1", "3", "0.1-0.3"), ("0.3", "3", "0.9"), ("1.1", "3", "3.3"),
                           ("0.35", "2", "0.7")):
        sample_state.areas, sample_state.dilution = {"x": area}, dil
        results.append(vl.judge(ref, vl.sample(sample_state, it)["final"]))
    check("곱한 값이 경계와 같으면 경계값으로 판정(0.7×3=2.1, 0.1×3=0.3 …)",
          [r["state"] for r in results] == ["보고값 이상", "범위 안", "보고값 이상", "보고값 이상", "보고값 이상"])
    sample_state.areas, sample_state.dilution = {"x": "0.5"}, "1"
    check("희석하지 않으면(×1) 측정 농도를 그대로 씀", vl.sample(sample_state, it)["final"] == vl.sample(sample_state, it)["conc"])
    for text in ("1,500", "1,5", "0", "5e-324", "1e-7", "1000001"):
        sample_state.dilution = text
        check(f"쓸 수 없는 희석배수('{text}')는 거부", vl.dilution_of(sample_state)[0] is None
              and vl.sample(sample_state, it)["final"] is None)
    sample_state.dilution = "0.000001"
    check("허용 범위의 가장자리(0.000001)는 받아들임", vl.dilution_of(sample_state)[0] == 0.000001)
    app.clear_inputs()


def rename_instrument(target, mapping):
    """장비 결과 시험 파일의 약물 이름을 바꾼 사본."""
    import io
    wb = openpyxl.load_workbook(INSTRUMENT)
    ws = wb.active
    head = next(r for r in ws.iter_rows() if any(c.value == "Analyte Peak Name" for c in r))
    col = next(c.column for c in head if c.value == "Analyte Peak Name")
    for row in ws.iter_rows(min_row=head[0].row + 1):
        if row[col - 1].value in mapping:
            row[col - 1].value = mapping[row[col - 1].value]
    wb.save(target)
    return Path(target).read_bytes()


def progress_boxes(win):
    return [c for c in win.winfo_children() if isinstance(c, import_window.Progress)]


def progress_tests(win, pump, wait, texts):
    """'작업중' 막대창. 진행률을 시험이 직접 정해 주어 PC 속도와 관계없이 확인한다."""
    gate, step, ended = threading.Event(), {}, []

    def work(report):
        step["report"] = report
        gate.wait(60)
        return "끝"

    def start(text):
        gate.clear()
        step.clear()
        ended.clear()
        win.set_busy(True)
        win.run(work, lambda result, error: (win.set_busy(False), ended.append((result, error))), text)
        wait(lambda: "report" in step, 10)

    def finish():
        gate.set()
        return wait(lambda: bool(ended), 10) and ended[0] == ("끝", None) and not win.busy and not progress_boxes(win)

    start("시험 중")
    box = win.progress
    step["report"](0.56)
    pump(0.4)
    check("막대창의 제목·문구·퍼센트", box.title() == "작업중" and "작업중… 시험 중" in texts(box)
          and "56% 완료 · 44% 남음" in texts(box) and float(box.bar["value"]) == 56)
    box.tk.call(box.protocol("WM_DELETE_WINDOW"))
    pump(0.2)
    check("작업 중에는 막대창을 닫을 수 없음", bool(box.winfo_exists()))
    win.close()
    check("막대창이 뜬 동안에는 가져오기 창도 닫히지 않음", bool(win.winfo_exists()) and bool(box.winfo_exists()))
    step["report"](1.0)
    pump(0.4)
    check("끝나기 전에는 99%까지만 표시", float(box.bar["value"]) == 99)
    check("작업이 끝나면 막대창을 닫고 잠금을 풂", finish())

    # 막대창은 가져오기 창 가운데에 뜨고, 뜬 뒤에 최소화했다가 복원해도 다시 보인다
    start("복원")
    pump(0.4)
    box = win.progress
    off = abs((box.winfo_rootx() + box.winfo_width() / 2) - (win.winfo_rootx() + win.winfo_width() / 2))
    check("막대창은 가져오기 창 가운데에 뜸", off < 40)
    try:
        win.app.root.iconify()
        pump(0.5)
        gone = not box.winfo_viewable()
    finally:
        win.app.root.deiconify()
    check("띄운 뒤 최소화하면 숨고 복원하면 다시 보임", gone and wait(lambda: bool(box.winfo_viewable()), 10))
    finish()

    # 주 화면 왼쪽 모니터처럼 좌표가 음수인 곳
    win.winfo_rootx = lambda: -3000
    try:
        start("왼쪽 모니터")
        pump(0.4)
        check("좌표가 음수인 화면에서도 그 창 위에 뜸", win.progress.winfo_rootx() < 0)
        finish()
    finally:
        del win.winfo_rootx

    # 가져오기 창이 최소화된 동안에는 막대창만 홀로 뜨지 않고, 창이 돌아오면 뜬다
    win.app.root.iconify()
    pump(0.5)
    start("최소화")
    pump(0.4)
    hidden = not win.progress.winfo_viewable()
    win.app.root.deiconify()
    check("최소화한 동안 숨고 창이 돌아오면 보임", hidden and wait(lambda: bool(win.progress.winfo_viewable()), 10))
    finish()

    # 막대창을 만들거나 그리다 실패해도 작업은 끝까지 가고 잠금이 풀린다
    real_init, real_show = import_window.Progress.__init__, import_window.Progress.show

    def broken(self, *a):
        raise tk.TclError("시험용 오류")

    def broken_init(self, owner, text):
        tk.Toplevel.__init__(self, owner)
        raise tk.TclError("시험용 오류")
    try:
        import_window.Progress.__init__ = broken_init
        start("생성 실패")
        check("막대창을 만들지 못해도 작업은 진행", win.progress is None and not progress_boxes(win) and finish())
        import_window.Progress.__init__ = real_init
        start("그리기 실패")
        import_window.Progress.show = broken
        pump(0.4)
        check("막대를 그리다 실패하면 막대창만 닫고 작업은 진행", not progress_boxes(win) and finish())
    finally:
        import_window.Progress.__init__, import_window.Progress.show = real_init, real_show


def importer_tests(tmp, work, wait):
    """가져오기 코드(importer.py) 자체의 확인."""
    import importer, io
    got = []
    steps = importer.Steps(got.append, (1, 3))
    steps.next()(1)
    steps.next()(0.5)
    steps.next()(1)  # 비율을 덜 적은 단계
    check("진행률 단계가 모자라도 오류 없이 1을 넘지 않음", got == sorted(got) and got[-1] == 1.0 and 0.625 in got)
    importer.Steps(None, ()).next()(1)
    base = bv.build(work)
    names = {i["name"] for i in base["items"]}

    # 약물 이름 규칙
    check("공백 없이 ion 번호가 붙은 이름과 숫자로 끝나는 본체의 짝 ion",
          importer.other_ion("Tramadol2") == "Tramadol1" and importer.other_ion("Quetiapine 1") == "Quetiapine 2"
          and importer.other_ion("JWH-018 1") == "JWH-018 2" and importer.other_ion("A 12") is None
          and bv.split_ion("Tramadol1")[1] == "1")

    # 기울기·절편이 숫자가 아니어서 읽히지 않는 기존 행은 중복 행을 만들지 않는다
    wb = openpyxl.load_workbook(work)
    cal = wb["Calibration_Final"]
    row = next(r for r in range(3, cal.max_row + 1) if str(cal.cell(r, 1).value or "").strip() == "Quetiapine 1")
    cal.cell(row, 4).value = "x"
    broken = tmp / "unreadable.xlsx"
    wb.save(broken)
    parsed = importer.parse(INSTRUMENT.read_bytes())
    analysis = importer.analyze(parsed, bv.build(broken))
    check("읽히지 않는 기존 행의 약물은 새 행으로 중복 추가하지 않음",
          "Quetiapine 1" in analysis["rejected"] and "Quetiapine 1" not in [d["name"] for d in analysis["drugs"]])

    # 같은 약물로 연결되는 장비 표기가 둘이면 한쪽이 다른 쪽을 덮어쓰지 않고 가져오지 않는다
    parsed = dict(areas={"FOO1": {}, "Foo1": {}}, drugs={"FOO1": [1], "Foo1": [2]}, desi={}, rejected={})
    renamed = importer.match_names(parsed, {"Foo 1"})
    check("같은 약물로 보이는 장비 표기가 둘이면 가져오지 않음",
          not renamed and not parsed["drugs"] and set(parsed["rejected"]) == {"FOO1", "Foo1"})
    one = dict(areas={"FOO1": {}}, drugs={"FOO1": [1]}, desi={}, rejected={})
    check("표기만 다른 약물 하나는 기존처럼 연결", importer.match_names(one, {"Foo 1"}) == ["FOO1 → Foo 1"] and "Foo 1" in one["drugs"])

    # 한 표준액 주입을 농도만 바꿔 7번 적은 표
    wb = openpyxl.load_workbook(INSTRUMENT)
    ws = wb.active
    head = next(r for r in ws.iter_rows() if any(c.value == "Analyte Peak Name" for c in r))
    cols = {c.value: c.column for c in head if c.value}
    rows = [r for r in ws.iter_rows(min_row=head[0].row + 1) if r[cols["Analyte Peak Name"] - 1].value == "Quetiapine 1"
            and r[cols["Sample Type"] - 1].value == "Standard"]
    for r in rows:
        r[cols["Sample Name"] - 1].value = rows[0][cols["Sample Name"] - 1].value
    path = tmp / "repeat.xlsx"
    wb.save(path)
    bad = importer.parse(path.read_bytes())
    check("한 표준액 주입을 7번 적은 약물은 가져오지 않음", "Quetiapine 1" in bad["rejected"]
          and "주입" in bad["rejected"]["Quetiapine 1"])

    # 표준액 행의 Dilution Factor: 비었거나 1(숫자·문자열)이면 정상, 1이 아니거나 불리언이면 거부. IS 미연결 짝 ion도 같다
    def variant(edit):
        wb = openpyxl.load_workbook(INSTRUMENT)
        ws = wb.active
        head = next(r for r in ws.iter_rows() if any(c.value == "Analyte Peak Name" for c in r))
        cols = {c.value: c.column for c in head if c.value}
        edit(ws, head[0].row, cols)
        buffer = io.BytesIO()
        wb.save(buffer)
        return importer.parse(buffer.getvalue())

    def set_standard(name, value, no_is=False):
        def edit(ws, h, c):
            for r in ws.iter_rows(min_row=h + 1):
                if r[c["Sample Type"] - 1].value == "Standard" and r[c["Analyte Peak Name"] - 1].value == name:
                    r[c["Dilution Factor"] - 1].value = value
                    if no_is:
                        r[c["IS Peak Area (counts)"] - 1].value = None
        return edit

    for label, value, accepted in (("빈칸", None, True), ("1", 1, True), ("1.0", 1.0, True), ("문자열 '1'", "1", True),
                                   ("공백", " ", True), ("2", 2, False), ("4", 4, False), ("TRUE", True, False),
                                   ("글자", "abc", False)):
        parsed_variant = variant(set_standard("Quetiapine 1", value))
        check(f"표준액 희석배수 {label}은 {'받아들임' if accepted else '거부'}",
              ("Quetiapine 1" in parsed_variant["drugs"]) == accepted
              and ("Quetiapine 1" in parsed_variant["rejected"]) == (not accepted))
    # IS 참조 행(D3-)과 한 행만 잘못된 경우
    def set_one(name, value):
        def edit(ws, h, c):
            for r in ws.iter_rows(min_row=h + 1):
                if r[c["Sample Type"] - 1].value == "Standard" and r[c["Analyte Peak Name"] - 1].value == name:
                    r[c["Dilution Factor"] - 1].value = value
                    break
        return edit
    try:
        variant(set_one("D3-Trimipramine 1", 4))
        check("IS 참조 행(D3-Trimipramine 1)의 희석배수가 1이 아니면 가져오지 않음", False)
    except ValueError as e:
        check("IS 참조 행(D3-Trimipramine 1)의 희석배수가 1이 아니면 가져오지 않음", "Dilution Factor" in str(e))
    desi_variant = variant(set_one("D3-Desipramine 1", 4))
    check("D3-Desipramine 1 행의 희석배수가 1이 아니면 Desipramine-d3 검량선을 만들지 않음",
          not desi_variant["desi"] and "Dilution Factor" in desi_variant["desiProblem"] and desi_variant["drugs"])
    one_row = variant(set_one("Quetiapine 1", 4))
    check("표준액 7행 중 한 행만 희석배수가 1이 아니어도 그 약물을 가져오지 않음", "Quetiapine 1" in one_row["rejected"])
    one_partner = variant(set_one("Quetiapine 2", 4))
    check("짝 ion의 한 행만 희석배수가 1이 아니면 그 한 점만 쓰지 않음(나머지 점은 유지)",
          sum(v is None for v in one_partner["areas"].get("Quetiapine 2", {}).values()) == 1
          or "Quetiapine 2" in one_partner["rejected"])
    check("숫자가 아닌 아주 큰 정수도 오류 없이 거부", importer.standard_dilution_ok(10 ** 400) is False)
    unconnected = variant(set_standard("Quetiapine 2", 4, no_is=True))
    check("IS가 연결되지 않은 짝 ion도 표준액 희석배수가 1이 아니면 면적을 쓰지 않음",
          all(v is None for v in unconnected["areas"]["Quetiapine 2"].values()))
    ordinary = variant(set_standard("Quetiapine 2", None, no_is=True))
    check("IS가 연결되지 않은 짝 ion은 희석배수가 비었으면 면적을 그대로 씀",
          all(v is not None for v in ordinary["areas"]["Quetiapine 2"].values()))

    # 새 약물을 한쪽 ion만 먼저 추가하고, 나중에 다른 ion을 추가해도 '담당자 확인 전'이 이어진다
    first = rename_instrument(tmp / "step1.xlsx", {"Quetiapine 1": "Zzznewdrug 1", "Quetiapine 2": "D3-Zzzignored 2"})
    parsed = importer.parse(first)
    analysis = importer.analyze(parsed, base)
    new = [d for d in analysis["drugs"] if d.get("newDrug")]
    check("한쪽 ion만 있는 새 약물을 찾음", [d["name"] for d in new] == ["Zzznewdrug 1"])
    out1 = importer.save(work, parsed, analysis, {"Zzznewdrug 1": dict(trimi=new[0]["trimi"]["best"]["r2"], desi="keep")},
                         "r2", "step1", refs=dict(Zzznewdrug=dict(t="0.02-0.05", x="", l="", source="시험 문헌")))
    second = rename_instrument(tmp / "step2.xlsx", {"Quetiapine 1": "D3-Zzzignored 1", "Quetiapine 2": "Zzznewdrug 2"})
    parsed = importer.parse(second)
    analysis = importer.analyze(parsed, bv.build(out1))
    ion2 = next(d for d in analysis["drugs"] if d["name"] == "Zzznewdrug 2")
    out2 = importer.save(out1, parsed, analysis, {"Zzznewdrug 2": dict(trimi=ion2["trimi"]["best"]["r2"], desi="keep")},
                         "r2", "step2")
    item = next(i for i in bv.build(out2)["items"] if i["name"] == "Zzznewdrug 2")
    check("나중에 추가한 새 ion도 담당자가 확인하기 전까지 사용 불가",
          ion2["isNew"] and any(f[0] == "bad" and "새 약물" in f[1] for f in item["flags"]))
    check("새 ion은 짝 ion의 참고농도와 출처를 그대로 이어받음", item["ref"][0] == "0.02-0.05" and item["refSource"] == "시험 문헌")

    # IS(desi) 대표 행의 사람이 남긴 사유는 Trimipramine-d3로 바꿔도 Desi_Curve에서 차단을 유지한다
    both = next((d for d in importer.analyze(importer.parse(INSTRUMENT.read_bytes()), base)["drugs"]
                 if d["desi"] and d["desi"]["old"]["exists"] and not d["isNew"] and len(d["trimi"]["candidates"]) >= 1), None)
    if both is None:
        check("시험할 Desi_Curve 약물이 있음", False)
        return
    wb = openpyxl.load_workbook(work)
    cal = wb["Calibration_Final"]
    row = next(r for r in range(3, cal.max_row + 1) if str(cal.cell(r, 1).value or "").strip() == both["name"])
    cal.cell(row, 10).value, cal.cell(row, 14).value = "IS(desi)", "담당자 보류 사유"
    held = tmp / "held.xlsx"
    wb.save(held)
    parsed = importer.parse(INSTRUMENT.read_bytes())
    analysis = importer.analyze(parsed, bv.build(held))
    target = next(d for d in analysis["drugs"] if d["name"] == both["name"])
    key = target["trimi"]["candidates"][0]["key"]
    try:
        out3 = importer.save(held, parsed, analysis, {both["name"]: dict(trimi=key, desi="keep")}, "r2", "held")
        saved = next(i for i in bv.build(out3)["items"] if i["name"] == both["name"])
        blocked = any(f[0] == "bad" and "담당자 보류 사유" in f[1] for f in vl.curve_of(saved, "desi")["flags"])
        check("IS(desi) 행의 보류 사유를 새 Trimipramine-d3 저장 뒤에도 Desipramine-d3 검량선에서 유지", blocked)
    except ValueError as e:
        check(f"IS(desi) 행의 보류 사유가 있어도 저장이 실패하지 않음 ({e})", False)


def all_widgets(widget):
    out = []
    for child in widget.winfo_children():
        out.append(child)
        out += all_widgets(child)
    return out


if __name__ == "__main__":
    main()
