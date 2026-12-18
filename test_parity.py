# -*- coding: utf-8 -*-
"""전용 창의 판정(viewer_logic.py)이 브라우저 화면(viewer_template.html)과 같은지 대조한다.
사용:  py test_parity.py [엑셀파일 ...]     (Node.js 필요. 개발 PC에서만 실행한다)"""
import copy, html, json, math, random, re, subprocess, sys
from pathlib import Path
import build_viewer as bv
import viewer_logic as vl

HERE = Path(__file__).resolve().parent
random.seed(20261201)


def esc(s):
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def expected_page(vm_):
    """view_model을 브라우저 화면이 만드는 것과 같은 HTML로 조립한다."""
    it, bad = vm_["curve"], vm_["problems"]
    block = ""
    if bad:
        block = ("<h2>⛔ 이 결과는 사용하지 마십시오</h2><ul>" + "".join(f"<li>{esc(t)}</li>" for t in bad) + "</ul>"
                 + ('<button id="confirmIs" style="margin-top:8px">검량선과 검체의 IS가 같은 것을 확인했습니다</button>'
                    if vm_["needsConfirm"] else "")
                 + (f'<div class="sub" style="margin-top:6px">{vm_["blockCalc"]}</div>' if vm_["blockCalc"] else ""))
    flags = "".join(f'<div class="flag {kind}"><b>{label}</b><span>{esc(text)}</span></div>'
                    for label, text, kind in vm_["flags"])
    if vm_["otherNote"]:
        title, sub, texts = vm_["otherNote"]
        flags += (f'<div class="banner"><b>{title}</b> {sub}<ul style="margin:4px 0 0;padding-left:20px">'
                  + "".join(f"<li>{esc(t)}</li>" for t in texts) + "</ul></div>")
    tiles = "".join(f'<div class="tile {t["kind"]}"><span class="sub">{esc(t["title"])}</span><b>{t["state"]}</b></div>'
                    for t in vm_["tiles"])
    table = "<tr><th>사용</th><th>표준 농도</th><th>Peak Ratio</th><th>역산농도</th><th>오차 (%)</th><th>비고</th></tr>"
    for used, conc, ratio, back, bias, note in vm_["table"]:
        style = "" if used else "color:var(--muted)"
        table += f'<tr style="{style}"><td>{conc}</td><td>{ratio}</td><td>{back}</td><td>{bias}</td><td>{note}</td></tr>'
    b = vm_["buttons"]
    chips = '<span class="sub">검량점 선택 (mg/L):</span>'
    for c in vm_["chips"]:
        disabled = "" if c["enabled"] else "disabled"
        title = 'title="면적 또는 비율이 0인 점"' if c["title"] else ""
        chips += (f'<button data-pick="{c["index"]}" aria-pressed="{str(c["pressed"]).lower()}" {disabled} {title}>'
                  f'{c["label"]}</button>')
    if vm_["custom"]:
        chips += '<button id="resetPicks">원래 선택으로</button>'
    custom = ""
    if vm_["custom"]:
        custom = ('<b>⚠ 임시 검량선: 검량점 선택을 바꾼 상태입니다. 엑셀에 저장되지 않은 검량선입니다.</b>\n'
                  f'      <div class="sub">{vm_["customOriginal"]}<br>\n      {vm_["customSelected"]}</div>\n'
                  '      <button onclick="resetPoints()" style="margin-top:6px">원래 선택으로 되돌리기</button>')
    return dict(
        chips=chips, custom=custom, customHidden=not vm_["custom"],
        name=vm_["name"], meta=vm_["meta"], res=vm_["result"], resnote=vm_["resultNote"], unitHidden=bool(bad),
        isStatus=vm_["isStatus"], dilInvalid=str(vm_["dilutionInvalid"]).lower(), dilValue=vm_["dilutionText"],
        dilDefault=str(vm_["dilutionDefault"]).lower(),
        isInvalid=str(vm_["isInvalid"]).lower(), areaInvalid=str(vm_["areaInvalid"]).lower(),
        blockHidden=not bad, block=block, flags=flags, verdict=vm_["verdict"], verdictClass="held" if bad else "",
        position=vm_["position"], tiles=tiles, refsource=vm_["refSource"], isNote=vm_["isNote"],
        isalabel=vm_["isLabel"], tbl=table,
        trimi=[not b["trimi"]["enabled"], str(b["trimi"]["pressed"]).lower()],
        desi=[not b["desi"]["enabled"], str(b["desi"]["pressed"]).lower()])


def curve_inputs(it):
    """한 검량선에서 판정이 갈리는 농도 근처를 만드는 입력값."""
    targets = [-0.01, 0, 1e-6, 100.0]
    edges = list(vl.judge_range(it) or [])
    for text in it["ref"]:
        edges += vl.parse_ref(text) or []
    for e in edges:
        targets += [e, e * (1 - 1e-12), e * (1 + 1e-12), e * (1 - 1e-6), e * (1 + 1e-6)]
    concs = [p["conc"] for p in it["points"] if p["used"] and p["conc"]]
    if concs:
        targets += concs + [min(concs) * 0.5, max(concs) * 2]
        targets += [random.uniform(min(concs), max(concs)) for _ in range(3)]
    out = []
    for c in targets:
        area = (it["icpt"] + it["slope"] * c) * 1e6
        if area > 0 and math.isfinite(area):
            out.append(("1000000", repr(area)))
    return out


FIXED_INPUTS = [("", ""), ("1000000", ""), ("", "5000"), ("0", "5000"), ("1000000", "0"), ("0", "0"),
                ("abc", "5000"), ("1000000", "12,5"), ("2,470,000", "12,345.6"), ("-5", "5000"), ("1e6", "5e3"),
                (" 1000000 ", ".5"), ("1e999", "5"), ("1000000", "1e-999"), ("１０００", "5"), ("1_000", "5"),
                ("1e308", "1e-308"), ("1e-308", "1e308"), ("1", "1e308"), ("1", "3e30"), ("1e-20", "123456789"),
                ("Infinity", "5"), ("1000000", "NaN")]


# 희석배수: 기본값(2)이 가장 많고, 바꾼 값과 잘못된 값도 섞는다
DILUTIONS = ["2"] * 8 + ["1", "1", "5", "2.5", "10", "0.5", "1e-3", "3", " 4 ", "", "0", "-1", "abc", "1e999", "2,5", "1e308",
                          "1e300", "２", "0x2", ".5", " 2 ", "2.0", "02", "1.0", "1,500", "1,5", "3", "3", "7", "1e-7", "0.000001", "5e-324", "1e6", "1000001"]


def make_cases(data):
    cases = []
    for i, drug in enumerate(data["items"]):
        for pref in ("trimi", "desi"):
            it = vl.curve_of(drug, pref)
            inputs = curve_inputs(it)
            if pref == "trimi":
                inputs += random.sample(FIXED_INPUTS, 6) if i > 2 else FIXED_INPUTS
            else:
                inputs = random.sample(inputs, min(8, len(inputs))) + [("", "")]
            for is_v, area in inputs:
                confirmed = [vl.confirm_key(it)] if random.random() < 0.8 else []
                stale = "✖ 시험용 읽기 오류" if random.random() < 0.03 else ""
                # 비율이 무한대가 되는 입력은 원래 화면의 로그 축 눈금 계산이 끝나지 않으므로 선형 축으로만 대조한다
                # (구간을 'Cal Range 표기'에서 읽는데 0이 들어 있는 변형 데이터도 마찬가지다)
                huge = "1e308" in (is_v, area) or area == "3e30" or is_v == "1e-20"
                log = random.random() < 0.5 and not huge and bool(it["usedRange"])
                # 검량점 선택: 일부 화면은 점을 몇 개 눌러 본다(0인 점·고를 수 없는 점·모두 해제 포함)
                count = len(it["points"])
                toggles = []
                if count and random.random() < 0.4:
                    toggles = [random.randrange(count) for _ in range(random.randint(1, 4))]
                    if random.random() < 0.1:
                        toggles = list(range(count)) + toggles
                dilution = random.choice(DILUTIONS)
                cases.append(dict(drug=i, isPref=pref, isMap={vl.is_key(it): is_v}, areas={drug["name"]: area},
                                  confirmed=confirmed, stale=stale, log=log, toggles=toggles, dilution=dilution,
                                  touched=random.random() < 0.3))
    return cases


def mutated(data):
    """실제 엑셀에 없는 형태의 값으로 나머지 분기를 지난다."""
    refs = [None, "N/D", "nd", " N/D ", "0.02-0.05", "1.5", "5-2", "1-2-3", "", "0-1", "-1", "1;2", "0.5 (a)",
            "0.1*", "abc", "0x1-0x2", "1e-2-0.5", "0.05 - 0.2", "Infinity", "1_0", "10.0"]
    labels = ["0.001-0.1", "0.002 - 0.05", "abc", "0.1", "0-0.1", "0.5-0.6", "0.001-0.1-0.2", "None", ""]
    items = []
    pool = data["items"]
    for n in range(150):
        it = copy.deepcopy(random.choice(pool))
        it["name"] = f"시험 {n:03d} <\"&>"
        it["ref"] = [random.choice(refs) for _ in range(3)]
        it["istd"] = random.choice([None, "IS(trimi)", "IS(desi)", "IS(other)"])
        it["refSource"] = random.choice([None, "문헌 <A>"])
        if random.random() < 0.4:
            it["label"] = random.choice(labels)
        if random.random() < 0.1:
            it["usedRange"] = None
        if random.random() < 0.15:
            it["flags"] = []
        elif random.random() < 0.15:
            it["flags"] = [["bad", "시험용 사유 <1>"], ["warn", "시험용 주의"]]
        if random.random() < 0.05:
            it["slope"] = random.choice([0, -it["slope"]])
        if random.random() < 0.1:
            p = random.choice(it["points"]) if it["points"] else None
            if p:
                p[random.choice(["conc", "ratio"])] = None
        if random.random() < 0.1:
            for p in it["points"]:
                p["used"], p["noArea"] = random.random() < 0.3, random.random() < 0.3
        if random.random() < 0.1:
            it["fitR2"] = it["rsq"] = None
        if random.random() < 0.2:
            it["desi"] = None
        items.append(it)
    return dict(data, items=items)


def function_inputs():
    numbers = [0.0, 1.0, -1.0, 0.001, 0.1, 0.15625, 1.0005, 2.5, 1000.5, 1001.5, 999.95, 999.949999, 1234567.5,
               1e-7, 1.23456e-7, 1e-6, 123456789012.0, 1e21, 5e-324, -0.000125, 0.99995, 12.345, -12.35, 100.0, 20.0]
    numbers += [random.uniform(-1, 1) * 10 ** random.randint(-9, 9) for _ in range(4000)]
    numbers += [1e22, 1e28, 3e30, 1.7976931348623157e308, -2.5e40]
    numbers += [random.uniform(1, 10) * 10 ** random.randint(10, 300) for _ in range(500)]
    numbers += [random.randint(-100000, 100000) / 2 ** random.randint(0, 20) for _ in range(4000)]
    inputs = [a for pair in FIXED_INPUTS for a in pair] + ["1,00", "1,000,00", "01,000", "+5", "5.", ".", "1.2.3",
              " 5 ", "﻿5", "\x1c5", "5\n", "１", "1 000", "0000", "00.1", "1E+3", "e5"]
    refs = [None, "N/D", "nd", "ND ", "N/D\n", "0.02-0.05", "1.5", "5-2", "1-2-3", "", " ", "-", "0-1", "1-", "-1",
            "1;2", "(1)", "1*", "abc", "0x1-0x2", "0b1-0o7", "1e-2", "Infinity", "inf", "nan", "1_0", "10.0", ".5-1.", "+1-2"]
    concs = [None, 1e-9, 0.019999999, 0.02, 0.03, 0.05, 0.050000001, 1.5, 2, 5, 10, 100]
    ranges = [[0, 1.06, False], [0, 0.00123, False], [-0.5, 7.7, False], [0, 5e4, False], [0.001, 10, True],
              [1e-4, 1.4, True], [0.0001, 100, True]]
    ranges += [[0, random.random() * 10 ** random.randint(-4, 4), False] for _ in range(200)]
    return dict(numbers=numbers, inputs=inputs, refs=refs, concs=concs, ranges=ranges)


def check_functions(fn, got, fail):
    pairs = dict(
        fmt=[vl.fmt(v) for v in fn["numbers"]], str=[vl.js_str(v) for v in fn["numbers"]],
        # JavaScript의 toFixed는 1e21 이상에서 지수 표기를 쓰며, 화면에서는 그런 값을 쓰지 않는다
        fixed1=[vl.to_fixed(v, 1) if abs(v) < 1e21 else vl.js_str(v) for v in fn["numbers"]],
        fixed4=[vl.to_fixed(v, 4) if abs(v) < 1e21 else vl.js_str(v) for v in fn["numbers"]],
        parseNum=[vl.js_str(vl.parse_num(s)) for s in fn["inputs"]],
        judge=[[vl.judge(t, c)["state"] for c in fn["concs"]] for t in fn["refs"]],
        parseRef=["|".join(map(vl.js_str, vl.parse_ref(t))) if vl.parse_ref(t) else "null" for t in fn["refs"]],
        ticks=[[vl.js_str(v) for v in vl.ticks(*r)] for r in fn["ranges"]])
    keys = dict(fmt="numbers", str="numbers", fixed1="numbers", fixed4="numbers", parseNum="inputs",
                judge="refs", parseRef="refs", ticks="ranges")
    total = 0
    for name, mine in pairs.items():
        for source, a, b in zip(fn[keys[name]], got[name], mine):
            total += 1
            # -0 표기 차이: JavaScript의 (-0.00001).toFixed(1)은 "-0.0"
            if a != b:
                fail(f"{name}({source!r}): 화면 {a!r} / 전용 창 {b!r}")
    return total


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # 출력이 cp949 콘솔로 가도 ✕·▲ 때문에 멈추지 않게
    paths = [Path(p) for p in sys.argv[1:]]
    if not paths:
        paths = [bv.SRC] + sorted(HERE.glob("dist/*/Antipsychotics_GJ_SemiQuant_MODI_*.xlsx"))
    sets = []
    for path in paths:
        data = json.loads(json.dumps(bv.build(path), ensure_ascii=False))
        sets.append(dict(label=path.name, data=data))
    sets.append(dict(label="변형 데이터", data=mutated(sets[-1]["data"])))
    for s in sets:
        s["cases"] = make_cases(s["data"])
        names = [i["name"] for i in s["data"]["items"]]
        queries = ["", "a", "QUE", " tram ", "zzzz", random.choice(names)[:4], "2"]
        s["lists"] = [[q, f] for q in queries for f in ("all", "flag", "bad")]
    fn = function_inputs()
    job = dict(template=str(HERE / "viewer_template.html"), fn=fn,
               sets=[dict(data=s["data"], cases=s["cases"], lists=s["lists"]) for s in sets])
    run = subprocess.run(["node", str(HERE / "test_parity.js")], input=json.dumps(job, ensure_ascii=False).encode(),
                         capture_output=True)
    if run.returncode:
        sys.exit(run.stderr.decode("utf-8", "replace"))
    got = json.loads(run.stdout.decode("utf-8"))

    failures = []
    fail = failures.append
    functions = check_functions(fn, got["fn"], fail)
    seen = dict(usable=0, blocked=0, waiting=0, custom=0, states=set(), verdicts=set())
    for s, pages, lists in zip(sets, got["pages"], got["lists"]):
        for case, page in zip(s["cases"], pages):
            st = vl.State()
            st.areas, st.is_map, st.confirmed = dict(case["areas"]), dict(case["isMap"]), set(case["confirmed"])
            st.is_pref, st.stale = case["isPref"], case["stale"]
            st.dilution, st.dilution_touched = case["dilution"], case["touched"]
            for index in case["toggles"]:
                vl.toggle_point(st, s["data"]["items"][case["drug"]], index)
            model = vl.view_model(st, s["data"]["items"][case["drug"]])
            seen["custom"] += model["custom"]
            mine = expected_page(model)
            for key, value in mine.items():
                if page[key] != value:
                    fail(f"{s['label']} {model['name']} {case} [{key}]\n  화면   : {page[key]!r}\n  전용 창: {value!r}")
            # 그래프의 검체 표시 글자와 참고농도 그림의 검체 표시
            for text in map(html.unescape, page["chartMarks"]):
                prefix = ("⛔ 사용 불가 " if model["problems"] else "") + ("⚠ 임시 " if model["custom"] else "")
                dil, final = model["dilution"], model["sample"]["final"]
                tag = "(기본값)" if model["dilutionDefault"] else ""
                diluted = f" (희석배수 ×{vl.js_str(dil)}{tag} → {vl.fmt(final)} mg/L)" if dil not in (None, 1) and final is not None else ""
                if text != f"{prefix}{vl.fmt(model['sample']['conc'])} mg/L{diluted}":
                    fail(f"{s['label']} {model['name']} 그래프 검체 표시: {text}")
            c = model["concForRef"]
            vals = [v for r in map(vl.parse_ref, model["curve"]["ref"]) if r for v in r] + ([c] if c else [])
            try:  # 눈금을 정할 수 없는 크기의 값이 있으면 두 화면 모두 참고농도 그림에 검체를 그리지 않는다
                too_big = vals and not (-300 <= math.floor(math.log10(min(vals))) and math.ceil(math.log10(max(vals) * 1.05)) <= 300)
            except (ValueError, OverflowError):
                too_big = True
            if too_big:
                if not page["refHidden"] and page["refMark"] != "":
                    fail(f"{s['label']} {model['name']} 그릴 수 없는 크기인데 검체를 그렸습니다")
            elif not page["refHidden"] and page["refMark"] != (f"검체 {vl.fmt(c)}" if c else ""):
                fail(f"{s['label']} {model['name']} 참고농도 그림의 검체 표시가 다릅니다")
            if page["refHidden"] != (not any(vl.parse_ref(t) for t in model["curve"]["ref"])):
                fail(f"{s['label']} {model['name']} 참고농도 그림 표시 여부가 다릅니다")
            seen["blocked" if model["problems"] else "usable" if model["sample"] else "waiting"] += 1
            seen["states"] |= {t["state"] for t in model["tiles"]}
            seen["verdicts"].add(model["verdict"].split("→")[-1])
        for (q, f), (count, listing) in zip(s["lists"], lists):
            rows = vl.shown(s["data"]["items"], q, f)
            want = "".join(f'<button data-i="{i}" aria-current="{str(i == 0).lower()}"><span class="mark {m}">{vl.SYM[m]}'
                           f'</span><span>{esc(n)}</span><span class="tag">[{vl.is_tag(s["data"]["items"][i])}]</span></button>'
                           for i, m, n in rows)
            if listing != want or count != f"{len(rows)}개 표시 · ✖ 확인 필요 · ! 주의":
                fail(f"{s['label']} 목록 검색 {q!r}/{f}가 다릅니다")

    # 브라우저 화면의 동작: 약물을 옮겨도 IS 선택 유지, Peak Area ✕, 검색 ✕
    ui_checked = 0
    for s, ui in zip(sets, got["ui"]):
        if not ui.get("skipped"):
            required = ("clearArea", "clearSearch", "clearAll")
            for key in required + tuple(k for k in ("keepIs", "releases", "mismatch", "noConfirm", "unmarkedConfirm") if k in ui):
                ui_checked += 1
                if not ui.get(key):
                    failures.append(f"{s['label']} 브라우저 동작 {key}")
    restore = got["restore"]  # sessionStorage 복원: 같은 입력이면 IS 선택 복원, 입력이 달라지면 기본
    ui_checked += 3
    if not (restore["saved"] and restore["same"] == "desi" and restore["changed"] == "trimi"):
        failures.append(f"브라우저 상태 복원이 다릅니다: {restore}")
    template_text = (HERE / "viewer_template.html").read_text(encoding="utf-8")
    for button_id in ("qClear", "areaClear"):  # ✕ 버튼이 Tab 순서에 끼어들면 Peak Area 다음에 희석배수로 가지 못한다
        ui_checked += 1
        tag = re.search(rf'<button id="{button_id}"[^>]*>', template_text)
        if not tag or 'tabindex="-1"' not in tag.group(0) or 'type="button"' not in tag.group(0):
            failures.append(f"브라우저 ✕ 버튼({button_id})이 Tab 순서에서 빠져 있지 않습니다")
    print(f"브라우저 동작 시험(IS 선택 유지, ✕ 버튼, 지우기, Tab 순서) {ui_checked}건")
    total = sum(len(s["cases"]) for s in sets)
    for s in sets:
        print(f"  {s['label']}: 약물 {len(s['data']['items'])}개, 화면 {len(s['cases'])}건, 목록 {len(s['lists'])}건")
    print(f"화면 대조 {total}건 (판정됨 {seen['usable']}, 사용 불가 {seen['blocked']}, 입력 대기 {seen['waiting']}, "
          f"임시 검량선 {seen['custom']}), "
          f"함수 대조 {functions}건, 나온 범위 판정 {len(seen['states'])}종, 판정 문구 {len(seen['verdicts'])}종")
    print("범위 판정:", " / ".join(sorted(seen["states"])))
    if failures:
        print(f"\n불일치 {len(failures)}건. 처음 15건:")
        print("\n".join(failures[:15]))
        sys.exit(1)
    print("불일치 0건")


if __name__ == "__main__":
    main()
