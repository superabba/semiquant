# -*- coding: utf-8 -*-
"""검량선 뷰어 생성기.  사용:  py build_viewer.py [엑셀파일]
엑셀은 읽기만 하며, 같은 폴더에 '검량선_뷰어.html'을 만든다. (openpyxl 필요)"""
import difflib, io, json, sys, datetime
from pathlib import Path
import openpyxl

FROZEN = getattr(sys, "frozen", False)  # exe로 실행 중인지
HERE = Path(sys.executable if FROZEN else __file__).resolve().parent   # 엑셀을 두는 폴더
TEMPLATE = Path(getattr(sys, "_MEIPASS", HERE)) / "viewer_template.html"  # exe 안에 포함
SRC = HERE / "Antipsychotics_GJ_SemiQuant_MODI.xlsx"
OUT = HERE / "검량선_뷰어.html"


# 화면 경고 기준. 실험실의 판정 기준이 정해지면 이 값을 바꾼다
BIAS_LIMIT = 0.20   # 표준점 역산 오차 (±20%)
RT_LIMIT = 0.2      # RT와 Expected RT의 차이 (분)
RT_WARNINGS = False # RT를 반영하기 전까지 RT 관련 경고를 표시하지 않는다 (사용자 요청). 다시 켜려면 True


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def fit(pts):
    n = len(pts)
    if n < 3:
        return None
    mx = sum(x for x, _ in pts) / n
    my = sum(y for _, y in pts) / n
    sxx = sum((x - mx) ** 2 for x, _ in pts)
    syy = sum((y - my) ** 2 for _, y in pts)
    sxy = sum((x - mx) * (y - my) for x, y in pts)
    if not sxx or not syy:
        return None
    return sxy / sxx, my - sxy / sxx * mx, sxy * sxy / sxx / syy


def close(a, b):
    return abs(a - b) <= 1e-6 * max(abs(a), abs(b), 1e-9)


DESI_SHEET = "Desi_Curve"   # Desipramine-d3를 IS로 한 검량선 (가져오기로 만든다)
DESI_HEADER = ["약물", "농도 (mg/L)", "분석물 area", "D3-Desipramine 1 area", "Peak Ratio", "사용(1/0)",
               "Cal Range", "Slope", "Intercept", "RSQ", "출처", "저장 시각", "확인 필요 사유"]


def bias_flag(pairs, slope, icpt):
    """pairs: 회귀에 사용한 (농도, 비율). 역산 오차가 크면 경고 한 줄을 돌려준다."""
    errs = [((y - icpt) / slope / x - 1, x) for x, y in pairs if x]
    over = [e for e in errs if abs(e[0]) > BIAS_LIMIT + 1e-9]
    if not over:
        return None
    worst = max(over, key=lambda e: abs(e[0]))
    text = (f"사용한 표준점 {len(errs)}개 중 {len(over)}개의 역산 오차가 ±{BIAS_LIMIT:.0%}를 넘습니다 "
            f"(최대 {worst[0]:+.0%}, {worst[1]} mg/L).")
    if any(e[0] < -1 for e in errs):
        text += " 역산농도가 음수인 표준점이 있습니다."
    return ["warn", text]


def zero_calibrator(used):
    """면적이나 비율이 0 이하인 점(피크 없음)이 회귀에 들어 있으면 사용 불가."""
    bad = [str(p["conc"]) for p in used if p.get("area") == 0 or (p["ratio"] is not None and p["ratio"] <= 0)]
    if bad:
        return ["bad", f"Peak Area 또는 Peak Ratio가 0인 표준점이 검량선에 포함되어 있습니다 ({', '.join(bad)} mg/L)."]
    return None


def split_ion(name):
    """'Quetiapine 2' → ('Quetiapine', '2'), 'Tramadol2' → ('Tramadol', '2')."""
    text = str(name).strip()
    if text[-1:] in ("1", "2"):
        return text[:-1].strip(), text[-1]
    return text, ""


def read_desi(wb):
    """{약물명: 검량선}. 시트의 Slope·Intercept를 따르되, 같은 시트의 표준점으로 재현되는지 확인한다."""
    if DESI_SHEET not in wb.sheetnames:
        return {}
    ws = wb[DESI_SHEET]
    groups = {}
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value:
            groups.setdefault(str(ws.cell(r, 1).value).strip(), []).append(
                [ws.cell(r, c).value for c in range(1, 14)])
    out = {}
    for name, rows in groups.items():
        label, slope, icpt, rsq = rows[0][6:10]
        if not num(slope) or num(icpt) is None:
            continue
        flags, points = [], []
        for row in rows:
            conc, area, isa, ratio, used = num(row[1]), num(row[2]), num(row[3]), num(row[4]), row[5] == 1
            points.append(dict(conc=conc, ratio=ratio, used=used, noArea=area is None, row=None,
                               area=area, isArea=isa))
            if area is not None and isa and ratio is not None and not close(area / isa, ratio):
                flags.append(["bad", f"{conc} mg/L: Peak Ratio가 area ÷ IS area와 다릅니다."])
            if used and area is None:
                flags.append(["bad", f"{conc} mg/L: area가 없는 점이 회귀에 포함되었습니다."])
        reason = rows[0][12]
        if reason is not None and str(reason).strip():
            flags.append(["bad", f"{DESI_SHEET} 시트의 확인 필요 사유: {str(reason).strip()}"])
        zero_flag = zero_calibrator([p for p in points if p["used"]])
        if zero_flag:
            flags.append(zero_flag)
        # 아래 회귀에서 말없이 빠지면, 남은 점만으로 저장된 계수가 재현돼 정상으로 보인다
        broken = [p for p in points if p["used"] and (p["conc"] is None or p["conc"] <= 0 or p["ratio"] is None)]
        if broken:
            where = ", ".join("농도 빈칸" if p["conc"] is None else f"{p['conc']} mg/L" for p in broken)
            flags.append(["bad", f"{DESI_SHEET} 시트에서 사용으로 지정한 표준점의 농도 또는 Peak Ratio가 비어 있거나 "
                                 f"농도가 0 이하입니다 ({where})."])
        pairs = [(p["conc"], p["ratio"]) for p in points if p["used"] and p["conc"] and p["ratio"] is not None]
        f = fit(pairs)
        used_range = [min(x for x, _ in pairs), max(x for x, _ in pairs)] if pairs else None
        if not f or not close(f[0], slope) or not close(f[1], icpt):
            flags.append(["bad", f"{DESI_SHEET} 시트의 Slope·Intercept가 같은 시트의 사용 표준점으로 재현되지 않습니다."])
        if slope < 0:
            flags.append(["bad", "기울기가 음수입니다."])
        if f and f[2] < 0.99:
            flags.append(["warn", f"직선성이 낮습니다 (R² = {f[2]:.4f} < 0.99)."])
        b = bias_flag(pairs, slope, icpt)
        if b:
            flags.append(b)
        if RT_WARNINGS:
            flags.append(["warn", "Desipramine-d3 검량선에는 RT 정보가 없어 이번 측정의 RT는 확인되지 않았습니다."])
        out[name] = dict(slope=slope, icpt=icpt, label=str(label), rsq=num(rsq), fitR2=f[2] if f else None,
                         usedRange=used_range, points=points, flags=flags, alt=None, istd="IS(desi)",
                         origin=f"{DESI_SHEET} 시트")
    return out


def is_label(value):
    """IS 표기의 공백·대소문자 차이를 정리한다."""
    text = "" if value is None else str(value).strip()
    known = {"is(desi)": "IS(desi)", "is(trimi)": "IS(trimi)"}
    return known.get(text.replace(" ", "").lower(), text or None)


def same_drug_spelling(a, b):
    """'phendimertrazine 1' / 'phendimetrazine 1' 같은 표기 차이인지. ion 번호는 같아야 한다."""
    return a[-1:] == b[-1:] and difflib.SequenceMatcher(None, a.lower(), b.lower()).ratio() >= 0.8


def ion_ratio_conflict(a, b):
    """같은 약물의 두 행에 적힌 ion 2 ÷ ion 1 값이 2% 넘게 다른지."""
    return bool(num(a) and num(b) and abs(a - b) > 0.02 * max(abs(a), abs(b)))


def build(src, progress=None):
    """엑셀을 읽어 뷰어 데이터를 만든다. 파일은 수정하지 않는다. progress(0~1)로 진행 정도를 알린다."""
    wb = openpyxl.load_workbook(io.BytesIO(Path(src).read_bytes()), data_only=True)
    if "Raw data" not in wb.sheetnames or "Calibration_Final" not in wb.sheetnames:
        raise ValueError("정량용 엑셀이 아닙니다(Raw data, Calibration_Final 시트가 필요합니다). "
                         "장비 결과표는 뷰어 화면의 [새 검량선 가져오기]에서 선택하십시오.")
    raw, cal = wb["Raw data"], wb["Calibration_Final"]
    if progress:  # 엑셀 열기가 전체의 절반쯤이다
        progress(0.5)

    blocks, latest_key = {}, {}
    for r in range(3, raw.max_row + 1):
        name = raw.cell(r, 3).value
        if not name:
            continue
        point = dict(row=r, conc=num(raw.cell(r, 2).value), area=num(raw.cell(r, 6).value),
                     ratio=num(raw.cell(r, 7).value), rt=num(raw.cell(r, 4).value), ert=num(raw.cell(r, 5).value))
        base_key = (str(name).strip(), raw.cell(r, 1).value)
        key = latest_key.get(base_key)
        if key is not None and point["conc"] is not None:
            previous = [p["conc"] for p in blocks[key] if p["conc"] is not None]
            if previous and point["conc"] <= previous[-1]:
                key = None
        if key is None:
            n = sum(k[:2] == base_key for k in blocks)
            key = latest_key[base_key] = base_key + (n,)
        blocks.setdefault(key, []).append(point)

    desi = read_desi(wb)

    # 모든 블록·연속 구간의 직선은 약물과 무관하므로 한 번만 계산한다. 순서가 hits의 순서가 된다
    fits = []
    for key, pts in blocks.items():
        for a in range(len(pts)):
            for b in range(a + 3, len(pts) + 1):
                f = fit([(p["conc"], p["ratio"]) for p in pts[a:b]
                         if p["conc"] is not None and p["ratio"] is not None])
                if f:
                    fits.append(((key, a, b), f[0], f[1]))

    items, skipped = [], []
    for r in range(3, cal.max_row + 1):
        if progress:
            progress(0.55 + 0.45 * (r - 3) / (cal.max_row - 2))
        name = cal.cell(r, 1).value
        if not name:
            continue
        name = name.strip()
        label, rsq, slope, icpt = (cal.cell(r, c).value for c in (2, 3, 4, 5))
        if not num(slope) or num(icpt) is None:  # 0 기울기도 계산 불가
            skipped.append(f"{r}행 {name}")
            continue

        # 원자료의 어느 연속 구간이 이 기울기/절편을 만드는지 찾는다
        hits = [h for h, s, i in fits if close(s, slope) and close(i, icpt)]

        def preference(h):  # 같은 이름 → Cal Range 표기와 같은 구간 → 긴 구간
            cs = [p["conc"] for p in blocks[h[0]][h[1]:h[2]] if p["conc"] is not None and p["ratio"] is not None]
            return (h[0][0] != name, f"{min(cs):g}-{max(cs):g}" != str(label).replace(" ", ""), -len(cs))
        hits.sort(key=preference)

        flags = []  # [등급, 설명]  bad = 확인 필요, warn = 주의
        used_range = fit_r2 = None
        if hits:
            key, a, b = hits[0]
            pts = blocks[key]
            used = [p for p in pts[a:b] if p["ratio"] is not None and p["conc"] is not None]
            used_idx = {p["row"] for p in used}
            used_range = [min(p["conc"] for p in used), max(p["conc"] for p in used)]
            fit_r2 = fit([(p["conc"], p["ratio"]) for p in used])[2]
            if key[0] != name:
                if any(k[0] == name for k in blocks) or not same_drug_spelling(name, key[0]):
                    flags.append(["bad", f"계수가 이 약물의 원자료로는 재현되지 않고 '{key[0]}'의 원자료와만 일치합니다."])
                else:
                    flags.append(["warn", f"이름 표기가 다릅니다. Raw data에는 '{key[0]}'로 되어 있습니다."])
            for p in used:
                if p["area"] is None:
                    flags.append(["bad", f"{p['conc']} mg/L 지점(Raw data {p['row']}행)은 Peak Area가 비어 있는데 "
                                         f"Peak Ratio {p['ratio']:.4g} 값이 회귀에 포함되었습니다."])
                    clean = [(q["conc"], q["ratio"]) for q in used if q["area"] is not None]
            try:
                lo, hi = (float(v) for v in str(label).split("-"))
                if not (close(lo, used_range[0]) and close(hi, used_range[1])):
                    flags.append(["warn", f"Cal Range 표기는 {label}인데, 계수는 {used_range[0]}-{used_range[1]} mg/L "
                                          f"지점으로 계산한 값과 일치합니다."])
            except ValueError:
                flags.append(["warn", f"Cal Range 표기를 읽을 수 없습니다: {label}"])
            if num(rsq) is not None and not close(rsq, fit_r2):
                flags.append(["warn", f"엑셀의 RSQ {rsq:.4f}는 이 직선의 값이 아닙니다. 사용 지점으로 다시 계산하면 {fit_r2:.4f}입니다."])
            for other in hits[1:]:
                o = blocks[other[0]]
                if other[0][0] != key[0] and [p["ratio"] for p in o] == [p["ratio"] for p in pts]:
                    flags.append(["bad", f"'{other[0][0]}'와 Raw data의 Peak Ratio 7개가 완전히 같습니다. "
                                         f"복사·붙여넣기 오류인지 원본 크로마토그램을 확인하십시오."])
        else:
            cands = [k for k in blocks if k[0] == name]
            pts = blocks[cands[0]] if cands else []
            used_idx = set()
            flags.append(["bad", "엑셀의 기울기·절편이 Raw data의 어떤 연속 구간으로도 재현되지 않습니다. "
                                 "Raw data를 고쳤다면 Calibration_Final의 Slope·Intercept도 갱신해야 합니다."])

        if fit_r2 is not None and fit_r2 < 0.99:
            flags.append(["warn", f"직선성이 낮습니다 (R² = {fit_r2:.4f} < 0.99)."])

        if slope < 0:
            flags.append(["bad", "기울기가 음수입니다."])
        zero_flag = zero_calibrator([p for p in pts if p["row"] in used_idx])
        if zero_flag:
            flags.append(zero_flag)

        used_pts = [p for p in pts if p["row"] in used_idx]
        b = bias_flag([(p["conc"], p["ratio"]) for p in used_pts
                       if p["ratio"] is not None and p["area"] is not None], slope, icpt)
        if b:
            flags.append(b)
        if not RT_WARNINGS:
            used_pts = []
        elif hits and str(hits[0][0][1]).startswith("IMP-"):  # 가져온 검량선: RT는 이전 값 복사
            flags.append(["warn", "가져온 검량선입니다. Raw data의 RT·Expected RT는 이전 값을 복사한 것이므로 "
                                  "이번 측정의 RT는 확인되지 않았습니다."])
            used_pts = []
        zero = [str(p["conc"]) for p in used_pts if p["rt"] == 0]
        if zero:
            flags.append(["warn", f"RT가 0인 표준점이 회귀에 포함되었습니다 ({', '.join(zero)} mg/L). 크로마토그램을 확인하십시오."])
        far = [p for p in used_pts if p["rt"] and p["ert"] is not None and abs(p["rt"] - p["ert"]) > RT_LIMIT + 1e-9]
        if far:
            flags.append(["warn", f"사용한 표준점 {len(far)}개의 RT가 예상값과 {RT_LIMIT}분 넘게 다릅니다 "
                                  f"({far[0]['conc']} mg/L: RT {far[0]['rt']}, 예상 {far[0]['ert']}). 피크를 확인하십시오."])
        ion = cal.cell(r, 6).value
        if isinstance(ion, str) and ion.startswith("#"):
            flags.append(["warn", f"Calibration_Final의 Ion Ratio가 오류값({ion})입니다."])

        note = cal.cell(r, 14).value  # N열 '확인 필요 사유': 사람이 확인하고 지우기 전까지 사용 불가
        manual = None
        if note is not None and str(note).strip():
            manual = ["bad", f"엑셀의 확인 필요 사유(Calibration_Final N{r}): {str(note).strip()}"]
            flags.append(manual)

        alt = None
        broken = [p for p in pts if p["row"] in used_idx and p["area"] is None]
        if broken:
            good = [p for p in pts if p["row"] in used_idx and p["area"] is not None]
            # 이상 지점을 뺀 구간 중 상한 0.1 mg/L (다른 약물의 기본 구간)
            low = [(p["conc"], p["ratio"]) for p in good if p["conc"] <= 0.1]
            f = fit(low)
            if f:
                alt = dict(slope=f[0], icpt=f[1], r2=f[2], label="0.001-0.1 mg/L 재계산 (참고)")

        items.append(dict(
            row=r, name=name, label=str(label), rsq=num(rsq), fitR2=fit_r2, slope=slope, icpt=icpt,
            usedRange=used_range, ionRatio=num(cal.cell(r, 6).value), area=num(cal.cell(r, 7).value),
            istd=is_label(cal.cell(r, 10).value),
            ref=[None if cal.cell(r, c).value is None else str(cal.cell(r, c).value) for c in (11, 12, 13)],
            refSource=None if cal.cell(r, 15).value is None or r < 3 else str(cal.cell(r, 15).value),
            points=[dict(conc=p["conc"], ratio=p["ratio"], used=p["row"] in used_idx,
                         noArea=p["area"] is None, row=p["row"], area=p["area"]) for p in pts],
            flags=flags, alt=alt, desi=desi.get(name)))
        d = items[-1]["desi"]
        # 이 행이 IS(desi)이면 화면은 Desi_Curve 시트의 검량선을 대신 보여주므로, 사람이 남긴 사유를 옮겨 둔다
        if manual and d and items[-1]["istd"] == "IS(desi)":
            items[-1]["desi"] = dict(d, flags=[list(manual)] + d["flags"])

    for it in items:
        if it["istd"] not in (None, "IS(desi)", "IS(trimi)"):
            it["flags"].append(["bad", f"알 수 없는 IS 표기입니다: {it['istd']}. IS(trimi) 또는 IS(desi)인지 확인하십시오."])
        d = it["desi"]
        if it["istd"] == "IS(desi)" and d and not (close(d["slope"], it["slope"]) and close(d["icpt"], it["icpt"])):
            text = f"Calibration_Final의 IS(desi) 검량선과 {DESI_SHEET} 시트의 검량선이 서로 다릅니다. 어느 것이 맞는지 확인하십시오."
            it["flags"].append(["bad", text])
            d["flags"].insert(0, ["bad", text])
    by_drug = {}
    for it in items:
        drug, ion = split_ion(it["name"])
        by_drug.setdefault(drug, {})[ion] = it
    for pair in by_drug.values():
        a, b = pair.get("1"), pair.get("2")
        if a and b and ion_ratio_conflict(a["ionRatio"], b["ionRatio"]):
            for it in (a, b):
                it["flags"].append(["warn", f"ion 1·2 행의 Ion Ratio가 서로 다릅니다 ({a['ionRatio']:.4g} / {b['ionRatio']:.4g}). "
                                            "어느 값이 맞는지 확인하기 전에는 이온비 확인에 사용하지 마십시오."])
    items.sort(key=lambda i: i["name"].casefold())

    return dict(source=Path(src).name, sourceId=str(Path(src).resolve()), built=datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                isArea=num(cal["H1"].value), items=items, skipped=skipped)


def render(data, live=False):
    html = TEMPLATE.read_text(encoding="utf-8")
    payload = json.dumps(dict(data, live=live), ensure_ascii=False).replace("</", "<\\/")
    return html.replace("/*__DATA__*/null", payload)


def main():
    data = build(SRC if len(sys.argv) < 2 else Path(sys.argv[1]))
    OUT.write_text(render(data), encoding="utf-8")
    items = data["items"]
    bad = sum(any(f[0] == "bad" for f in i["flags"]) for i in items)
    warn = sum(bool(i["flags"]) for i in items) - bad
    print(f"{OUT.name} 생성: 약물 {len(items)}개, 확인 필요 {bad}개, 주의 {warn}개")
    for s in data["skipped"]:
        print("건너뜀 (기울기/절편이 숫자가 아님):", s)


if __name__ == "__main__":
    main()
