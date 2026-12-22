# -*- coding: utf-8 -*-
"""전용 창을 실제로 띄워, 사용 중에 생기는 상황에서 이전 결과가 남지 않는지 확인한다.
사용:  py test_app.py   (개발 PC에서만. 원본 엑셀은 임시 폴더에 복사해 시험하며 바꾸지 않는다)"""
import copy, hashlib, os, shutil, sys, tempfile, time
from pathlib import Path
import tkinter as tk
import openpyxl
import build_viewer as bv
import excel_source
import viewer_app
import viewer_logic as vl

HERE = Path(__file__).resolve().parent
failures = []
STATE = []  # 실패했을 때의 화면 상태를 알려주는 함수


def check(name, ok):
    print(("  통과  " if ok else "  실패  ") + name)
    if not ok:
        failures.append(name)
        if STATE:
            print("        상태:", STATE[0]())


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def selection_matches_server(tmp):
    """자동으로 고르는 파일과 안내가 브라우저판(viewer_server.py)과 같은지."""
    argv, sys.argv = sys.argv, ["viewer_server.py"]
    import viewer_server
    sys.argv = argv
    stem = bv.SRC.stem
    cases = [
        ([], [], None),
        ([f"{stem}.xlsx"], [], None),
        ([f"{stem}.xlsx", f"{stem}_20261128_100000.xlsx", f"{stem}_20261128_090000.xlsx"], [], None),
        ([f"{stem}_20261128_100000.xlsx", f"{stem}_20261128_100000_2.xlsx", f"~${stem}_20261129_100000.xlsx",
          f"{stem}_20261129_100000.tmp", f"{stem} 사본.xlsx"], [], None),
        ([f"{stem}_20261128_100000.xlsx"], [f"{stem}_20261130_100000.xlsx"], f"{stem}.xlsx"),
        ([f"{stem}_20261128_100000.xlsx"], [f"{stem}_20261128_100000.xlsx", "내 파일.xlsx"], "내 파일.xlsx"),
    ]
    keep = bv.HERE, excel_source.LAST, viewer_server.LAST
    same = True
    try:
        for n, (here_files, other_files, last) in enumerate(cases):
            here, other = tmp / f"sel{n}" / "here", tmp / f"sel{n}" / "other"
            for folder, names in ((here, here_files), (other, other_files)):
                folder.mkdir(parents=True)
                for name in names:
                    (folder / name).write_bytes(b"x")
            bv.HERE = here.resolve()
            excel_source.LAST = viewer_server.LAST = here / "마지막_엑셀.txt"
            if last:
                excel_source.LAST.write_text(str(other / last), encoding="utf-8")
            viewer_server.args.xlsx = None
            a = excel_source.latest_excel(), excel_source.startup_notice()
            b = viewer_server.latest_excel(), viewer_server.startup_notice()
            same = same and a == b
    finally:
        bv.HERE, excel_source.LAST, viewer_server.LAST = keep
    check(f"자동 파일 선택·안내가 브라우저판과 같음 ({len(cases)}가지)", same)


def main():
    source_file = max(HERE.glob("dist/*/Antipsychotics_GJ_SemiQuant_MODI_*.xlsx"), key=lambda p: p.name,
                      default=bv.SRC)
    before = digest(source_file)
    tmp = Path(tempfile.mkdtemp(prefix="sqv_test_"))
    selection_matches_server(tmp)

    work = tmp / source_file.name
    shutil.copy2(source_file, work)
    excel_source.RETRY_SECONDS = 0.5
    # 읽기를 3초 늦춰, '읽는 중' 상태를 확실하게 검사한다
    real_build, builds = bv.build, []

    def slow_build(path):
        time.sleep(3)
        return real_build(path)

    real_start = excel_source.Source._start

    def recording_start(source, stamp):
        # 읽기를 시작하는 순간 화면이 이미 차단 상태인지 기록한다
        builds.append(app.data is None or (app.result.cget("text") == "⛔ 사용 불가" and bool(app.block.winfo_ismapped())))
        real_start(source, stamp)

    excel_source.Source._start = recording_start
    excel_source.bv.build = slow_build
    root = tk.Tk()
    app = viewer_app.App(root, excel_source.Source(work))

    def pump(sec):
        end = time.time() + sec
        while time.time() < end:
            root.update()
            time.sleep(0.02)

    def wait(condition, limit=240):  # 느린 PC에서는 두 번 읽어야 복구되므로 넉넉히 기다린다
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

    def screen_blocked(reason):
        shown = (app.result.cget("text") == "⛔ 사용 불가" and app.verdict.cget("text").startswith("⛔")
                 and app.block.winfo_ismapped() and any(reason in t for t in texts(app.block))
                 and all(state.cget("text") in ("판정 보류", "자료 없음") for _, _, state in app.tiles))
        no_ref_mark = not any(app.ref_canvas.type(i) == "text" and app.ref_canvas.itemcget(i, "text").startswith("검체")
                              for i in app.ref_canvas.find_all())
        return bool(shown and no_ref_mark)

    root.update()
    app.axis_buttons[True].invoke()
    app.axis_buttons[False].invoke()
    app.is_buttons["desi"].invoke()
    app.state.is_pref = "trimi"
    check("읽기 전에는 약물 화면이 없고 버튼을 눌러도 오류 없음", not app.crashed and not app.page.winfo_ismapped())
    STATE.append(lambda: dict(stale=app.source.stale, error=app.source.error, result=app.result.cget("text"),
                              areas=dict(app.state.areas), is_map=dict(app.state.is_map), crashed=app.crashed,
                              problems=app.model and app.model["problems"]))
    app.start()
    check("읽는 동안에는 약물 화면을 보이지 않음", app.data is None and not app.page.winfo_ismapped())
    check("엑셀을 읽어 화면 표시", wait(lambda: app.data is not None) and not app.source.stale)

    # 바로 판정되는 약물을 찾는다
    target = None
    for i, drug in enumerate(app.data["items"]):
        c = vl.curve_of(drug)
        r = vl.judge_range(c)
        if c["kind"] == "trimi" and c["istd"] and r and vl.level(c) != "bad" and vl.parse_ref(c["ref"][0]):
            target = i
            break
    app.select(target)
    c = app.model["curve"]
    r = vl.judge_range(c)
    app.is_text.set("1000000")
    app.area_text.set(repr((c["icpt"] + c["slope"] * sum(r) / 2) * 1e6))
    pump(0.3)
    name, value = c["name"], app.result.cget("text")
    check("정상 입력은 농도와 판정을 표시", value != "⛔ 사용 불가" and not app.block.winfo_ismapped()
          and "mg/L →" in app.verdict.cget("text"))

    # 다른 약물로 옮기면 이전 결과가 남지 않는다
    other = (target + 3) % len(app.data["items"])
    app.select(other)
    pump(0.2)
    check("다른 약물에는 이전 Peak Area가 들어가지 않음", app.area_text.get() == "" and "mg/L →" not in app.verdict.cget("text"))
    app.select(target)
    pump(0.2)
    check("돌아오면 입력값 유지", app.result.cget("text") == value)

    # 내용은 같고 다시 저장: 읽는 동안 차단, 끝나면 입력 유지
    wb = openpyxl.load_workbook(work)
    wb.save(work)
    check("엑셀이 저장되면 읽는 동안 결과 차단",
          wait(lambda: app.source.stale == excel_source.READING, 5) and screen_blocked("다시 읽는 중"))
    check("다시 읽은 뒤 입력값 유지, 결과 복구", wait(lambda: not app.source.stale) and app.result.cget("text") == value
          and app.data["items"][app.cur]["name"] == name and any("다시 읽었습니다" in t for t in texts(app.banners)))
    good = work.read_bytes()

    # 파일이 깨짐: 이전 화면은 남기되 결과 차단
    work.write_bytes(b"broken")
    check("읽을 수 없으면 결과 차단", wait(lambda: app.source.error != "", 15) and pump(0.3) is None
          and screen_blocked("엑셀을 읽지 못해"))
    pump(2)
    check("다시 시도하는 동안에도 차단 유지", screen_blocked("엑셀을 읽지 못해"))
    work.write_bytes(good)
    check("파일이 정상으로 돌아오면 복구", wait(lambda: not app.source.stale) and app.result.cget("text") == value)

    # 계산할 수 있는 검량선이 하나도 없는 엑셀
    wb = openpyxl.load_workbook(work)
    for r in range(3, wb["Calibration_Final"].max_row + 1):
        wb["Calibration_Final"].cell(r, 4).value = "x"
    wb.save(work)
    check("검량선이 0개면 오류 화면 대신 결과 차단", wait(lambda: "검량선이 없습니다" in app.source.error, 30)
          and pump(0.3) is None and not app.crashed and screen_blocked("검량선이 없습니다"))
    work.write_bytes(good)
    check("검량선이 있는 파일로 돌아오면 복구", wait(lambda: not app.source.stale) and app.result.cget("text") == value)

    app.filter.event_generate("<MouseWheel>", delta=-120)
    pump(0.3)
    check("필터 위에서 휠을 굴려도 필터가 바뀌지 않음", app.filter.current() == 0)

    # 파일이 없어짐
    moved = tmp / "moved.bin"
    work.replace(moved)
    check("파일이 없어지면 결과 차단", wait(lambda: app.source.error != "", 10) and pump(0.3) is None
          and screen_blocked("FileNotFoundError"))
    loaded_before = app.data
    moved.replace(work)
    check("시각·크기가 같아도 새로 읽은 뒤에 복구", wait(lambda: app.data is not loaded_before and not app.source.stale))
    check("파일이 돌아오면 복구", wait(lambda: not app.source.stale) and app.result.cget("text") == value)

    # 저장된 IS 면적(H1)이 바뀌면 입력값 삭제
    wb = openpyxl.load_workbook(work)
    wb["Calibration_Final"]["H1"] = 1234567
    wb.save(work)
    check("H1이 바뀌면 입력값을 모두 지움", wait(lambda: app.source.stale != "", 5) and wait(lambda: not app.source.stale)
          and not app.state.areas and not app.state.is_map and app.area_text.get() == "" and app.is_text.get() == ""
          and any("입력값을 모두 지웠습니다" in t for t in texts(app.banners)))

    # 다른 파일 선택
    second = tmp / "second.xlsx"
    shutil.copy2(bv.SRC, second)
    app.is_text.set("1000000")
    app.area_text.set("5000")
    builds.clear()
    app.source.choose(second)
    app.poll_source()
    root.update_idletasks()
    check("다른 파일을 고른 직후 이전 파일의 결과 차단", screen_blocked("다시 읽는 중"))
    check("새 파일로 바뀌고 입력값 삭제", wait(lambda: not app.source.stale) and app.data["source"] == "second.xlsx"
          and app.area_text.get() == "")

    check("읽기 시작 시점에 이미 빨간 상자가 화면에 있음", builds and all(builds))

    # IS 일치 확인은 다시 읽으면 해제
    app.state.confirmed.add("x|trimi")
    wb = openpyxl.load_workbook(second)
    wb.save(second)
    check("다시 읽으면 IS 일치 확인 해제", wait(lambda: app.source.stale != "", 5) and wait(lambda: not app.source.stale)
          and not app.state.confirmed)

    # 같은 파일을 다시 골라도 반드시 다시 읽는다(시각·크기가 같은 파일로 바뀌었을 수 있다)
    builds.clear()
    app.source.choose(second)
    app.poll_source()
    root.update_idletasks()
    check("같은 파일을 다시 골라도 결과를 차단하고 다시 읽음",
          screen_blocked("다시 읽는 중") and wait(lambda: not app.source.stale) and len(builds) == 1)

    # 작은 화면(1024x700)에서 모든 약물·두 IS·두 축을 그려도 오류가 없는지
    root.geometry("1024x700")
    app.source.choose(work)
    wait(lambda: not app.source.stale and app.data["source"] == work.name)
    app.state.areas = {d["name"]: "50000" for d in app.data["items"]}
    drawn = 0
    for i in range(len(app.data["items"])):
        app.select(i)
        app.state.is_map[vl.is_key(app.model["curve"])] = "1000000"
        for pref in ("trimi", "desi"):
            for log in (False, True):
                if not app.model["buttons"][pref]["enabled"]:
                    continue
                app.state.is_pref, app.log_scale = pref, log
                app.render_one()
                drawn += 1
        if i % 20 == 0:
            root.update()
        if app.crashed:
            break
    check(f"모든 약물 그리기 오류 없음 ({drawn}화면)", not app.crashed and drawn > len(app.data["items"]))

    # IS Area가 바뀌면 지금 고치는 IS 값만 남기고 모두 지운다. 두 IS가 모두 있으면 확인 전까지 사용 불가
    def focus(entry):
        """키 입력은 포커스를 가진 창에만 전달된다. 얻지 못하면 프로그램 결함으로 보고하지 않고 중단한다."""
        for _ in range(20):
            root.attributes("-topmost", True)
            root.focus_force()
            app.search.focus_force()
            pump(0.1)
            entry.focus_force()
            pump(0.15)
            if root.focus_get() is entry:
                return
            pump(0.5)
        sys.exit("시험 중단: 시험 창이 키보드 포커스를 얻지 못했습니다. 시험하는 동안 PC를 조작하지 말고 다시 실행하십시오.")

    def press(entry, keys):
        for key in keys if isinstance(keys, list) else list(keys):
            if root.focus_get() is not entry:
                sys.exit("시험 중단: 입력 중에 키보드 포커스를 잃었습니다. 시험하는 동안 PC를 조작하지 말고 다시 실행하십시오.")
            entry.event_generate("<KeyPress>", keysym=key)
            pump(0.03)

    def type_into(entry, keys):
        """칸에 새로 들어가 전체를 선택하고 실제 키 입력처럼 한 글자씩 친다."""
        focus(entry)
        entry.icursor("end")
        entry.select_range(0, "end")
        press(entry, keys)

    def button(text):
        pump(0.2)
        return next((w for w in app.block_inner.winfo_children()
                     if isinstance(w, tk.Button) and text in w.cget("text")), None)

    def blocked():
        return app.result.cget("text") == "⛔ 사용 불가"

    items = app.data["items"]
    shared = [i for i, d in enumerate(items) if vl.curve_of(d)["istd"] == "IS(trimi)"][:3]
    unmarked = next(i for i, d in enumerate(items) if vl.curve_of(d)["istd"] is None and not d["desi"])
    names = [items[i]["name"] for i in shared]
    unmarked_name = items[unmarked]["name"]

    def put_area(index, value):
        app.select(index)
        type_into(app.area_entry, value)

    def fill_sample():
        """검체 하나: Trimipramine IS와 약물 3개, IS 미표기 약물 1개."""
        app.clear_inputs()
        app.select(shared[0])
        type_into(app.is_entry, "1000000")
        for index, value in ((shared[0], "5000"), (shared[1], "6000"), (shared[2], "8000"), (unmarked, "7000")):
            put_area(index, value)
        type_into(app.is_entry, "900000")  # 미표기 약물 전용 IS를 처음 입력
        app.select(shared[2])

    app.clear_inputs()
    put_area(shared[0], "5000")  # Peak Area를 먼저 넣고
    put_area(shared[1], "6000")
    app.select(shared[2])
    type_into(app.is_entry, "1000000")  # IS를 처음 입력
    check("IS를 처음 입력할 때는 먼저 넣은 Peak Area를 지우지 않음",
          [app.state.areas.get(n) for n in names[:2]] == ["5000", "6000"] and not app.state.cleared)

    fill_sample()
    app.select(shared[1])
    app.select(shared[2])
    type_into(app.is_entry, [])  # 칸에 들어갔다 나오기만 함
    check("IS를 바꾸지 않고 약물을 오가면 값 유지",
          [app.state.areas.get(n) for n in names + [unmarked_name]] == ["5000", "6000", "8000", "7000"]
          and not app.state.cleared)
    type_into(app.is_entry, "1200000")  # 새 검체의 IS
    pump(0.3)
    check("값이 있던 IS를 바꾸면 지금 약물을 포함한 모든 Peak Area를 지우고 입력칸도 비움",
          not app.state.areas and app.area_text.get() == "" and blocked())
    check("지금 고치는 IS 값만 남김", app.state.is_map == {"IS(trimi)": "1200000"} and app.is_text.get() == "1200000")
    check("지웠다는 안내와 약물 이름을 표시", bool(app.cleared_box.winfo_ismapped())
          and "이 약물의 이전 Peak Area도" in app.cleared_label.cget("text")
          and all(n in app.cleared_label.cget("text") for n in names + [unmarked_name]))
    app.select(unmarked)
    check("IS 미표기 약물의 전용 IS와 Peak Area도 지움", app.is_text.get() == "" and app.area_text.get() == "")
    type_into(app.area_entry, "7100")
    check("새 값을 입력한 약물은 안내 목록에서 빠짐", unmarked_name not in app.state.cleared)

    # 약물 하나만 보고 같은 약물에서 다음 검체를 입력
    app.clear_inputs()
    app.select(shared[0])
    type_into(app.is_entry, "1000000")
    type_into(app.area_entry, "5000")
    type_into(app.is_entry, "1200000")
    check("약물 하나만 본 경우에도 이전 Peak Area를 지우고 안내", app.area_text.get() == "" and not app.state.areas
          and "이 약물의 이전 Peak Area도" in app.cleared_label.cget("text"))

    # 처음 입력한 IS를 칸을 벗어나지 않고 고치는 경우
    for label, edit in (("전체를 선택해 다시 입력", "replace"), ("뒤에서 지우고 다시 입력", "backspace")):
        app.clear_inputs()
        put_area(shared[0], "5000")
        app.select(shared[2])
        type_into(app.is_entry, "1000000")
        if edit == "replace":
            app.is_entry.select_range(0, "end")
            press(app.is_entry, "1200000")
        else:
            app.is_entry.icursor("end")
            press(app.is_entry, ["BackSpace"] * 7 + list("1200000"))
        check(f"처음 입력한 IS를 칸에 머문 채 {label}해도 이전 Peak Area를 지움",
              app.is_text.get() == "1200000" and not app.state.areas and names[0] in app.state.cleared)

    # 이전 검체는 Trimipramine, 다음 검체는 Desipramine: 지워지지 않는 경로이므로 확인 전까지 차단
    both = next(i for i, d in enumerate(items) if d["desi"] and vl.curve_of(d)["istd"] == "IS(trimi)"
                and d["desi"]["istd"] == "IS(desi)" and vl.level(vl.curve_of(d)) != "bad"
                and vl.judge_range(vl.curve_of(d)))
    other_drug = next(i for i in shared if i != both)
    app.clear_inputs()
    app.select(both)
    type_into(app.is_entry, "1000000")
    c = app.model["curve"]
    r = vl.judge_range(c)
    type_into(app.area_entry, f"{(c['icpt'] + c['slope'] * sum(r) / 2) * 1000000:.0f}")
    check("IS가 한 가지면 두 IS 확인을 요구하지 않음", not blocked() and button("두 IS 값") is None)
    app.set_is("desi")
    type_into(app.is_entry, "900000")
    check("두 번째 IS를 입력하면 두 값을 보여주며 사용 불가", blocked() and button("두 IS 값") is not None
          and any("1000000" in t and "900000" in t for t in texts(app.block)))
    app.select(other_drug)
    app.select(both)  # 다른 약물에 갔다 와도 고른 IS 버튼(Desipramine-d3)은 유지된다
    check("약물을 옮겼다 와도 IS 선택은 유지되고, 확인 전에는 이전 값의 결과를 보여주지 않음",
          app.state.is_pref == "desi" and screen_blocked("IS Area가 두 가지 모두"))
    button("두 IS 값").invoke()
    pump(0.2)
    check("확인 버튼을 누르면 결과를 표시", not blocked() and button("두 IS 값") is None)
    app.select(other_drug)
    app.select(both)
    check("두 값이 그대로면 확인은 약물을 바꿔도 유지", not blocked())
    app.set_is("desi")
    type_into(app.is_entry, [])
    app.is_entry.selection_clear()
    app.is_entry.icursor("end")
    press(app.is_entry, "0")  # 값 뒤에 숫자를 덧붙임
    pump(0.2)
    check("한쪽 IS 값을 고치면 확인이 무효가 되고 이전 결과가 남지 않음", app.state.both_confirmed is None
          and blocked() and not app.state.areas and list(app.state.is_map) == ["IS(desi)"])
    app.state.is_map = {"IS(trimi)": "1", "IS(desi)": "2"}
    app.state.both_confirmed = ("1", "2")
    app.state.is_map["IS(desi)"] = "20"
    check("확인은 확인한 시점의 두 값에만 유효", vl.needs_both_confirm(app.state))
    app.state.both_confirmed = vl.both_is(app.state)
    app.apply_data(app.data)
    check("엑셀을 다시 읽으면 두 IS 확인 해제", vl.needs_both_confirm(app.state))

    # 한쪽 IS가 0이거나 숫자가 아니면 확인할 수 없다. 읽는 중에도 확인할 수 없다
    for bad_value in ("abc", "0", "900,"):
        app.clear_inputs()
        app.select(both)
        app.state.is_map = {"IS(trimi)": "1000000", "IS(desi)": bad_value}
        app.render_one()
        no_button = button("두 IS 값") is None
        app.confirm_both()
        check(f"한쪽 IS가 '{bad_value}'이면 두 IS 확인 불가",
              no_button and app.state.both_confirmed is None and blocked())
    app.state.is_map = {"IS(trimi)": "1000000", "IS(desi)": "900000"}
    app.render_one()
    check("두 값이 정상이면 확인 버튼 표시", button("두 IS 값") is not None)
    os.utime(app.source.path)  # 실제로 다시 읽게 만든다
    reading = wait(lambda: app.source.stale == excel_source.READING, 10)
    no_button = button("두 IS 값") is None
    app.confirm_both()
    check("엑셀을 읽는 중에는 확인 버튼이 없고 확인되지 않음",
          reading and no_button and app.state.both_confirmed is None)
    check("다시 읽은 뒤에는 확인 버튼이 다시 나옴", wait(lambda: not app.source.stale) and button("두 IS 값") is not None
          and app.state.both_confirmed is None)

    # 모두 지우면 기본 IS로 돌아간다
    app.select(both)
    app.set_is("desi")
    app.clear_inputs()
    app.select(both)
    check("[입력값 모두 지우기] 뒤에는 기본 IS(Trimipramine-d3)에서 시작",
          app.state.is_pref == "trimi" and app.is_label.cget("text").startswith("Trimipramine"))

    # 지운 값을 다시 입력하면 안내를 거둔다
    app.state.is_map, app.state.areas = {"IS(trimi)": "1000000", "IS(desi)": "900000"}, {names[0]: "5000"}
    app.select(shared[0])
    vl.change_is(app.state, "IS(trimi)", "1100000", "1000000")
    app.render_one()
    check("지운 IS의 이름을 안내에 표시", "함께 지운 IS: Desipramine-d3 IS" in app.cleared_label.cget("text"))
    type_into(app.area_entry, "5100")
    pump(0.2)
    check("지운 값을 모두 다시 입력하면 안내가 사라짐", not app.cleared_box.winfo_ismapped())
    type_into(app.area_entry, ["BackSpace"])
    pump(0.2)
    check("다시 비우면 안내가 다시 보임", bool(app.cleared_box.winfo_ismapped()))
    check("0에 아주 가까운 범위의 눈금 계산에서 오류 없음", vl.ticks(0, 2e-323, False) == [])

    app.clear_inputs()
    app.state.confirmed.add("x|trimi")
    vl.change_is(app.state, "IS(trimi)", "2", "1")
    check("값이 있던 IS를 바꾸면 IS 일치 확인 해제", not app.state.confirmed)

    # 다시 읽을 때 약물의 IS 표기가 바뀌면 입력값 삭제
    loaded_data = app.data
    changed_data = copy.deepcopy(loaded_data)
    changed_data["items"][shared[0]]["istd"] = "IS(desi)"
    app.state.areas, app.state.is_map = {names[0]: "50"}, {"IS(trimi)": "200", "IS(desi)": "500"}
    app.apply_data(changed_data)
    check("다시 읽을 때 IS 표기가 바뀌면 입력값을 모두 지움", not app.state.areas and not app.state.is_map
          and any("IS 표기나 IS 검량선 구성" in n[0] for n in app.notices))
    app.apply_data(loaded_data)

    # 값을 치는 도중에 다른 내용의 엑셀을 다 읽으면, 이어 치는 뒷자리가 새 값이 되지 않는다
    for label, entry in (("Peak Area", app.area_entry), ("IS Area", app.is_entry)):
        app.clear_inputs()
        app.select(shared[0])
        type_into(entry, "12")
        other_file = copy.deepcopy(loaded_data)
        other_file["sourceId"] += " (다른 파일)"
        app.apply_data(other_file)
        pump(0.3)
        holder = root.focus_get()
        if holder is not None:
            for key in "34":
                holder.event_generate("<KeyPress>", keysym=key)
                pump(0.05)
        check(f"{label} 입력 중에 다른 엑셀을 읽으면 뒷자리가 입력되지 않음",
              holder not in (app.area_entry, app.is_entry) and app.area_text.get() == "" and app.is_text.get() == "")
        app.apply_data(loaded_data)
    app.clear_inputs()
    app.select(shared[0])
    type_into(app.area_entry, "12")
    app.apply_data(loaded_data)
    pump(0.3)
    check("내용이 같은 엑셀을 다시 읽으면 입력과 포커스를 유지",
          root.focus_get() is app.area_entry and app.area_text.get() == "12")

    # Desi_Curve 시트만 추가돼도 검량선 구성 변경으로 본다
    one = copy.deepcopy(loaded_data)
    one["items"][shared[0]].update(istd="IS(desi)", desi=None)
    two = copy.deepcopy(one)
    two["items"][shared[0]]["desi"] = dict(two["items"][shared[0]], istd="IS(desi)", origin="Desi_Curve 시트")
    check("Desi_Curve 검량선의 추가·삭제를 구성 변경으로 판단",
          vl.is_layout(one) != vl.is_layout(two) and vl.is_layout(two) != vl.is_layout(one))
    one, two = copy.deepcopy(loaded_data), copy.deepcopy(loaded_data)
    one["isArea"], two["isArea"] = 1234567.89011, 1234567.89012
    same = copy.deepcopy(one)
    check("H1의 아주 작은 변경도 놓치지 않고, 같은 값은 같게 판단",
          vl.excel_key(one) != vl.excel_key(two) and vl.excel_key(one) == vl.excel_key(same))
    app.state.is_map = {"IS(trimi)": "1000000", "IS(desi)": "900000"}
    app.state.stale = excel_source.READING
    waiting_text = " ".join(vl.problems(app.state, vl.curve_of(loaded_data["items"][both])))
    app.state.stale = ""
    check("읽는 중에는 확인 버튼을 누르라고 안내하지 않음",
          "아래 확인 버튼" not in waiting_text and "정상적으로 읽은 뒤" in waiting_text)

    app.clear_inputs()
    pump(0.2)
    check("[입력값 모두 지우기]를 누르면 안내도 사라짐",
          not app.state.cleared and not app.state.removed_is and not app.cleared_box.winfo_ismapped())

    # 지나치게 큰 값·작은 값
    app.select(0)
    for log in (False, True):
        app.log_scale = log
        for is_v, area in (("1", "6e307"), ("1", "1.66453068e308"), ("1", "1e308"), ("1e308", "1e-308"), ("1", "1.7e308"), ("1", "5e-324"), ("1", "3e30")):
            app.state.is_map[vl.is_key(app.model["curve"])] = is_v
            app.state.areas[app.model["name"]] = area
            app.render_one()
    check("극단적인 숫자를 넣어도 오류 없이 사용 불가", not app.crashed and (app.result.cget("text") == "⛔ 사용 불가" or app.result.cget("text").startswith("참고용 ")))
    def outside_shown():  # 결과 줄 맨 앞에 참고 농도, 뒤에 '⛔ 검량점 바깥'이 보이는가
        return app.result.cget("text").startswith("참고용 ") and app.result2.winfo_manager() == "pack" \
            and app.tag.cget("text") == "⛔ 검량점 바깥"
    # 검량점 바깥: 표시가 바뀌고 희석배수(기본 ×2)를 곱한 참고 농도(소수점 3자리)가 옆에 보인다. 결과·판정은 막혀 있다
    cur = app.model["curve"]
    key, name = vl.is_key(cur), app.model["name"]
    lo, hi = vl.judge_range(cur)
    app.state.is_map[key] = "1"
    app.state.areas[name] = repr(cur["icpt"] + cur["slope"] * hi * 3)  # 상한의 3배 농도가 되는 면적
    app.render_one()
    note, m = app.outside_note.cget("text"), app.model
    final = m["sample"]["final"] if m["sample"] else None
    check("검량점 바깥(높음): 참고 농도를 결과 글씨로, 빨간색, 맨 앞(희석배수 ×2 기본값, 소수점 3자리)", outside_shown()
          and app.result.cget("text") == f"참고용 {vl.to_fixed(final, 3)}" and app.result.cget("fg") == viewer_app.RED
          and "24" in str(app.result.cget("font")) and "bold" in str(app.result.cget("font")) and app.unit.winfo_manager() == "pack"
          and m["outside"] and m["outside"]["side"] == "above" and "희석배수 2(기본값)" in note and "측정 " in note and final == vl.round15(m["sample"]["conc"] * 2)
          and m["verdict"].startswith("⛔") and bool(m["problems"]) and m["concForRef"] is None
          and all(t["state"] == "판정 보류" for t in m["tiles"] if t["state"] != "자료 없음"))
    def chart_texts():
        return [app.chart.itemcget(i, "text") for i in app.chart.find_all() if app.chart.type(i) == "text"]
    conc_ = m["sample"]["conc"]
    lab = [t for t in chart_texts() if "검량점 바깥" in t]
    check("그래프 라벨(희석배수 2): 측정값은 소수점 3자리, 희석값은 결과 줄과 같음", len(lab) == 1
          and f"{vl.ref_fmt(conc_)} mg/L" in lab[0] and f"→ {m['outside']['value']} mg/L" in lab[0])
    app.state.areas[name] = repr(cur["icpt"] + cur["slope"] * lo * 0.5)  # 하한의 절반 농도가 되는 면적
    app.render_one()
    m = app.model
    positive = cur["icpt"] + cur["slope"] * lo * 0.5 > 0
    check("검량점 바깥(낮음): 하한 미만이면 참고 농도(양수 면적일 때)", not positive or (
        m["outside"] and m["outside"]["side"] == "below" and outside_shown()))
    # 범위 밖 사유가 실제로 있으면서 다른 사유가 함께 있으면 사용 불가
    app.state.areas[name] = repr(cur["icpt"] + cur["slope"] * hi * 3)
    app.state.stale = excel_source.READING
    app.render_one()
    m = app.model
    check("다른 사유(읽는 중)가 함께 있으면 검량점 바깥이 아니라 사용 불가", any(b.startswith("판정 구간 상한") for b in m["problems"])
          and len(m["problems"]) > 1 and m["outside"] is None and app.result.cget("text") == "⛔ 사용 불가")
    app.state.stale = ""
    app.state.is_map[key] = "0"
    app.render_one()
    check("IS가 0이면 사용 불가", app.model["outside"] is None and app.result.cget("text") == "⛔ 사용 불가"
          and app.result2.winfo_manager() == "")
    app.state.dilution = "1"
    app.state.is_map[key] = "1"
    app.render_one()
    check("희석배수 1이면 배수 문구 없이 참고 농도", app.model["outside"] is not None
          and "희석배수" not in app.model["outside"]["text"] and outside_shown())
    lab1 = [t for t in chart_texts() if "검량점 바깥" in t]
    check("그래프 라벨(희석배수 1): 결과 줄과 같은 서식, 희석 문구 없음", len(lab1) == 1
          and f"{app.model['outside']['value']} mg/L" in lab1[0] and "희석배수" not in lab1[0])
    app.state.dilution = vl.DEFAULT_DILUTION
    check("참고 농도 서식: 작은 양수는 <0.001, 소수점 3자리, 큰 값은 지수 표기",
          vl.ref_fmt(0.0002) == "<0.001" and vl.ref_fmt(0.0005) == "0.001" and vl.ref_fmt(4.1276) == "4.128"
          and vl.ref_fmt(1.5e12) == "1.500e+12" and vl.ref_fmt(0) == "0.000")
    # 좁은 창에서도 '검량점 바깥'과 설명이 보인다
    app.state.is_map[key] = "1"
    app.state.areas[name] = repr(cur["icpt"] + cur["slope"] * 1e8)
    app.root.geometry(f"{int(820 * app.px)}x{int(480 * app.px)}")
    app.render_one()
    for _ in range(20):
        app.root.update()
        time.sleep(0.02)
    edge = app.page.canvas.winfo_rootx() + app.page.canvas.winfo_width()
    check("좁은 창에서도 검량점 바깥 표시와 설명이 보임", outside_shown() and app.tag.winfo_ismapped() and app.tag.winfo_width() > 40
          and app.outside_note.winfo_ismapped() and app.outside_note.winfo_width() >= 50)
    check("좁은 창에서 참고 농도·단위·태그·설명이 화면 오른쪽 끝을 넘지 않음",
          all(w.winfo_rootx() + w.winfo_width() <= edge for w in (app.result, app.unit, app.tag, app.outside_note)))
    check("참고 농도 서식: 유한하지 않은 값은 –", vl.ref_fmt(float("nan")) == "–" and vl.ref_fmt(float("inf")) == "–")
    # 시작 데이터 복사: 덮어쓰지 않고, 폴더를 읽을 수 없어도 시작을 막지 않는다
    import app_paths
    with tempfile.TemporaryDirectory() as prog_, tempfile.TemporaryDirectory() as data_:
        prog_, data_ = Path(prog_), Path(data_)
        import excel_source as es_
        name_ = f"{es_.bv.SRC.stem}_20261128_170724.xlsx"
        (prog_ / name_).write_text("start")
        (prog_ / f"{es_.bv.SRC.stem}_20250101_000000.xlsx").write_text("older")  # 더 오래된 날짜 파일
        (prog_ / f"{es_.bv.SRC.stem}.xlsx").write_text("base")  # 날짜 없는 기본 양식
        (data_ / f"{es_.bv.SRC.stem}_20250101_000000.xlsx").write_text("mine")
        r_ = app_paths.seed(prog_, data_)
        check("시작 데이터 복사: 데이터 폴더에 이미 날짜 파일이 있으면 복사하지 않음", r_ == "" and not (data_ / name_).exists())
        (data_ / f"{es_.bv.SRC.stem}_20250101_000000.xlsx").unlink()
        old_ = data_ / f"{name_}.1.copying"
        other_ = data_ / "backup.copying"
        old_.write_text("x")
        other_.write_text("x")
        real_time = app_paths.time.time
        app_paths.time.time = lambda: real_time() + 7200  # 두 시간 뒤인 것처럼 본다
        try:
            r_ = app_paths.seed(prog_, data_)
        finally:
            app_paths.time.time = real_time
        check("시작 데이터 복사: 비어 있으면 복사하고, 이 프로그램의 오래된 임시 파일만 지움(다른 .copying은 남김)",
              r_ == "" and (data_ / name_).read_text() == "start" and not old_.exists() and other_.exists()
              and sorted(f.name for f in data_.glob("*.xlsx")) == [name_])  # 최신 날짜 파일만 복사(더 오래된 것·날짜 없는 양식은 제외)
        check("시작 데이터 복사: 원본의 수정 시각을 이어받아도 방금 만든 임시 파일은 지우지 않음", (lambda f: (
            f.write_text("x"), os.utime(f, (1e9, 1e9)), app_paths.seed(prog_, data_) == "" and f.exists())[-1])(data_ / f"{name_}.2.copying"))
        for f_ in data_.glob("*.copying"):
            f_.unlink()
        (data_ / name_).unlink()
        # 읽기 전용 원본: 수정 시각은 같게 옮기되 읽기 전용 속성은 옮기지 않아 사본을 고치고 지울 수 있어야 한다
        src_ = prog_ / name_
        os.utime(src_, ns=(1_500_000_000_123_456_600, 1_500_000_000_123_456_600))  # NTFS 100ns 단위 소수 초(float 변환을 거치면 달라지는 값)
        os.chmod(src_, 0o444)
        try:
            r_ = app_paths.seed(prog_, data_)
        finally:
            os.chmod(src_, 0o666)
        copy_ = data_ / name_
        check("시작 데이터 복사: 사본의 수정 시각이 원본과 같음", r_ == "" and copy_.exists() and copy_.stat().st_mtime_ns == src_.stat().st_mtime_ns)
        try:
            copy_.write_text("edited")
            copy_.unlink()
            editable_ = True
        except OSError:
            editable_ = False
        check("시작 데이터 복사: 읽기 전용 원본의 사본도 고치고 지울 수 있음", editable_)
        if copy_.exists():  # 앞 검사가 실패해 사본이 남았어도 다음 검사가 중단되지 않게 정리한다
            os.chmod(copy_, 0o666)
            copy_.unlink()
        # 같은 이름의 폴더가 있으면 건너뛰지 않고 안내한다
        copy_.mkdir()
        r_ = app_paths.seed(prog_, data_)
        check("시작 데이터 복사: 같은 이름이 폴더이면 '파일이 아닌 항목' 안내 문구, 임시 파일은 남지 않음",
              r_.startswith("✖") and "같은 이름의 파일이 아닌 항목" in r_ and not list(data_.glob("*.copying")))
        copy_.rmdir()
        real_rename = os.rename
        def racing(src, dst):  # 복사하는 사이에 같은 이름의 파일이 생긴 경우
            Path(dst).write_text("other")
            return real_rename(src, dst)
        os.rename = racing
        try:
            ok_ = app_paths.seed(prog_, data_) == "" and (data_ / name_).read_text() == "other" \
                and not list(data_.glob("*.copying")) \
                and "같은 이름의 파일이 이미 있어 시작 데이터 복사를 건너뜀" in (data_ / "logs" / "viewer.log").read_text(encoding="utf-8")
        finally:
            os.rename = real_rename
        check("시작 데이터 복사: 그 사이 생긴 같은 이름 파일은 덮어쓰지 않음", ok_)
        (data_ / name_).unlink()
        real_iter = Path.iterdir
        def broken(self):
            if self == data_:
                raise PermissionError("목록 읽기 거부")
            return real_iter(self)
        Path.iterdir = broken
        try:
            msg_ = app_paths.seed(prog_, data_)
        except Exception:
            msg_ = None
        finally:
            Path.iterdir = real_iter
        check("시작 데이터 복사: 데이터 폴더를 읽을 수 없어도 예외 없이 안내 문구", isinstance(msg_, str) and msg_.startswith("✖"))
        log_ = data_ / "logs" / "viewer.log"
        check("시작 데이터 복사: 이번 실패(목록 읽기 거부)가 로그에 남음", log_.exists() and "목록 읽기 거부" in log_.read_text(encoding="utf-8"))
        def broken2(self):  # OSError가 아닌 예외가 나도 시작을 막지 않는다
            if self == data_:
                raise RuntimeError("예상 밖 오류")
            return real_iter(self)
        Path.iterdir = broken2
        try:
            msg2_ = app_paths.seed(prog_, data_)
        except Exception:
            msg2_ = None
        finally:
            Path.iterdir = real_iter
        check("시작 데이터 복사: OSError가 아닌 예외도 안내 문구로 처리", isinstance(msg2_, str) and "예상 밖 오류" in msg2_)
    app.log_scale = False

    # 좁은 창에서도 지우기 버튼이 보이고, Enter 뒤의 입력은 이전 값에 이어 붙지 않는다
    root.geometry("820x480")
    pump(0.8)
    right = app.clear_button.winfo_rootx() + app.clear_button.winfo_width()
    check("가장 좁은 창에서도 [입력값 모두 지우기]가 보임",
          right <= app.page.canvas.winfo_rootx() + app.page.canvas.winfo_width())
    app.area_text.set("500")
    app.query.set(app.data["items"][app.cur]["name"])
    app.pick_first()
    root.attributes("-topmost", True)
    root.focus_force()
    app.area_entry.focus_force()
    pump(0.3)
    for key in "1200":
        app.area_entry.event_generate("<KeyPress>", keysym=key)
        pump(0.05)
    check("검색 Enter 뒤에 입력하면 이전 Peak Area를 대신함", app.area_text.get() == "1200")
    app.query.set("")

    # 프로그램 내부 오류: 화면 전체를 덮는다
    keep = vl.view_model
    vl.view_model = lambda *a: 1 / 0
    app.is_text.set("2000000")
    entry_callback_ran = wait(lambda: app.crashed, 3)
    vl.view_model = keep
    pump(0.3)
    cover = root.winfo_children()[-1]
    check("내부 오류가 나면 전체 화면을 덮고 사용 금지를 표시", entry_callback_ran and cover.winfo_ismapped()
          and cover.winfo_width() >= root.winfo_width() - 2 and cover.winfo_height() >= root.winfo_height() - 2
          and any("결과로 사용하지 마십시오" in t for t in texts(cover)))

    root.destroy()
    excel_source.bv.build, excel_source.Source._start = real_build, real_start

    # 엑셀 읽기(두 버전 공용): 사람이 남긴 '확인 필요' 사유와 Desi_Curve의 빠진 값
    plain = real_build(source_file)
    target = next((d for d in plain["items"] if d["desi"]), None)
    check("시험용 Desi_Curve 약물이 있음", target is not None)
    if target:
        wb = openpyxl.load_workbook(source_file)
        cal, ws = wb["Calibration_Final"], wb[bv.DESI_SHEET]
        row = next(r for r in range(3, cal.max_row + 1) if str(cal.cell(r, 1).value or "").strip() == target["name"])
        cal.cell(row, 10).value, cal.cell(row, 14).value = "IS(desi)", "시험 사유"
        edited = tmp / "manual_note.xlsx"
        wb.save(edited)
        got = next(d for d in real_build(edited)["items"] if d["name"] == target["name"])
        for pref in ("trimi", "desi"):
            shown = vl.curve_of(got, pref)["flags"]
            check(f"IS(desi) 행의 '확인 필요' 사유는 Desi_Curve를 보여줄 때도 유지 ({pref} 선택)",
                  sum("시험 사유" in f[1] and f[0] == "bad" for f in shown) == 1)
        cal.cell(row, 10).value = "IS(trimi)"
        wb.save(edited)
        got = next(d for d in real_build(edited)["items"] if d["name"] == target["name"])
        check("IS(trimi) 행의 사유는 Desipramine-d3 검량선에 옮기지 않음",
              not any("시험 사유" in f[1] for f in got["desi"]["flags"]))

        rows = [r for r in range(2, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip() == target["name"]]
        unused = next((r for r in rows if ws.cell(r, 6).value != 1), None)
        used = [r for r in rows if ws.cell(r, 6).value == 1]
        word = "농도 또는 Peak Ratio가 비어"
        check("원래 Desi 검량선에는 빠진 값 경고가 없음", not any(word in f[1] for f in target["desi"]["flags"]))
        for label, column, value in (("Peak Ratio 빈칸", 5, None), ("농도 빈칸", 2, None), ("농도 0", 2, 0)):
            keep = ws.cell(used[-1], column).value
            ws.cell(used[-1], column).value = value
            wb.save(edited)
            got = next(d for d in real_build(edited)["items"] if d["name"] == target["name"])
            check(f"Desi_Curve의 사용 표준점에 {label}이 있으면 사용 불가",
                  any(word in f[1] and f[0] == "bad" for f in got["desi"]["flags"]))
            ws.cell(used[-1], column).value = keep
        if unused:
            ws.cell(unused, 5).value = None
            wb.save(edited)
            got = next(d for d in real_build(edited)["items"] if d["name"] == target["name"])
            check("사용하지 않는 점의 빈칸은 차단하지 않음", not any(word in f[1] for f in got["desi"]["flags"]))
    check("원본 엑셀은 바뀌지 않음", digest(source_file) == before)
    shutil.rmtree(tmp, ignore_errors=True)
    if failures:
        sys.exit(f"실패 {len(failures)}건")
    print("모두 통과")


if __name__ == "__main__":
    main()
