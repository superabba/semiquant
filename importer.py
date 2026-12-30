# -*- coding: utf-8 -*-
"""장비 정량 결과(엑셀에 붙여넣은 표)를 읽어 새 검량선을 만들고, 기존 검량선과 비교해
더 나은 쪽을 남긴 '새 엑셀 파일'을 저장한다. 원래 파일은 수정하지 않는다."""
import copy, datetime, difflib, io, os, re
from pathlib import Path
import openpyxl
import build_viewer as bv
import formula_cache

REQUIRED = ["Sample Name", "Sample Type", "File Name", "Analyte Peak Name", "Analyte Peak Area (counts)",
            "Analyte Concentration (ng/mL)", "IS Peak Area (counts)"]  # 열 제목은 ng/mL이지만 값은 mg/L (사용자 확인)
IS_NAME, IS_LABEL = "D3-Trimipramine 1", "IS(trimi)"
DESI_NAME = "D3-Desipramine 1"
NEW_DRUG_NOTE = "새 약물: 담당자 확인 전 (원자료·IS·참고농도를 확인한 뒤 이 칸을 지우십시오)"
REF_PATTERN = re.compile(r"^\d+(\.\d+)?(\s*-\s*\d+(\.\d+)?)?$")
WINDOWS = (("low", "앞 5점", 0), ("mid", "중간 5점", 1), ("high", "뒤 5점", 2))
IMPORT_PREFIX = "IMP-"


def num(v):
    return bv.num(v)


def standard_dilution_ok(value):
    """표준액 행의 Dilution Factor가 비었거나 1이면 True. 문자열 '1'·공백도 같게 본다. 불리언과 그 밖의 값은 False."""
    if value is None:
        return True
    if isinstance(value, bool):
        return False
    if isinstance(value, str):
        value = value.strip()
        if not value:
            return True
    try:
        return float(value) == 1
    except (TypeError, ValueError, OverflowError):
        return False


def parse(content):
    """붙여넣은 표를 읽는다. 열 위치가 아니라 열 제목으로 찾는다. 표준액(Standard) 행만 쓴다."""
    wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
    found = []
    for ws in wb.worksheets:
        head, rows = None, []
        for values in ws.iter_rows(values_only=True):
            if head is None:
                names = [str(v).strip() if v is not None else None for v in values]
                if "Analyte Peak Name" in names:
                    head = names
                continue
            d = {h: v for h, v in zip(head, values) if h}
            if d.get("Analyte Peak Name"):
                rows.append(d)
        if head is not None:
            found.append((ws.title, head, rows))
    if not found:
        raise ValueError("'Analyte Peak Name' 열 제목이 있는 표를 찾지 못했습니다.")
    if len(found) > 1:
        raise ValueError(f"결과표가 있는 시트가 여러 개입니다: {', '.join(f[0] for f in found)}. 하나만 남기십시오.")
    sheet, head, rows = found[0]
    missing = [c for c in REQUIRED if c not in head]
    if missing:
        raise ValueError(f"필요한 열이 없습니다: {', '.join(missing)}")

    std = [d for d in rows if str(d["Sample Type"]).strip() == "Standard"]
    if not std:
        raise ValueError("Sample Type이 Standard인 행이 없습니다.")
    key = lambda d: (str(d["File Name"]), str(d["Sample Name"]))
    ref = {}
    for d in std:
        if str(d["Analyte Peak Name"]).strip() == IS_NAME:
            if key(d) in ref:
                raise ValueError(f"{IS_NAME} 행이 한 표준액에 두 번 이상 있습니다.")
            if not standard_dilution_ok(d.get("Dilution Factor")):
                raise ValueError(f"{IS_NAME} 표준액 행의 Dilution Factor가 1이 아닙니다. IS 면적을 희석 보정 없이 검량선에 "
                                 "쓸 수 없어 가져올 수 없습니다.")
            ref[key(d)] = num(d["Analyte Peak Area (counts)"])
    if not ref:
        raise ValueError(f"표준액의 {IS_NAME} 행이 없어 IS를 확인할 수 없습니다. IS 행을 포함해 붙여넣으십시오.")

    groups = {}
    for d in std:
        groups.setdefault(str(d["Analyte Peak Name"]).strip(), []).append(d)
    drugs, rejected, no_is = {}, {}, 0
    for name, g in groups.items():
        if name.startswith("D3-"):
            continue
        if all(num(d["IS Peak Area (counts)"]) is None for d in g):
            no_is += 1  # 장비에서 IS를 연결하지 않은 항목 = 정량하지 않은 약물
            continue
        reason = None
        concs = [num(d["Analyte Concentration (ng/mL)"]) for d in g]
        if any(c is None or c <= 0 for c in concs):
            reason = "표준액 농도가 비었거나 숫자가 아닙니다."
        elif len(g) != 7 or len(set(concs)) != 7:
            reason = f"서로 다른 농도 7개가 필요합니다 (행 {len(g)}개, 농도 {len(set(concs))}종)."
        elif len({key(d) for d in g}) != 7:  # 한 표준액 주입을 농도만 바꿔 7번 적은 표는 검량선이 될 수 없다
            reason = f"서로 다른 표준액 주입 7개가 필요합니다 (주입 {len({key(d) for d in g})}개)."
        elif any(num(d["Analyte Peak Area (counts)"]) is None or d["Analyte Peak Area (counts)"] < 0 for d in g):
            reason = "분석물 area가 비었거나 숫자가 아닌 행이 있습니다."
        elif any(not (num(d["IS Peak Area (counts)"]) or 0) > 0 for d in g):
            reason = "IS area가 비었거나 0인 행이 있습니다."
        elif any(ref.get(key(d)) != d["IS Peak Area (counts)"] for d in g):
            reason = f"IS area가 {IS_NAME}의 area와 다릅니다. 이 프로그램은 D3-Trimipramine만 처리합니다."
        elif any(not standard_dilution_ok(d.get("Dilution Factor")) for d in g):
            reason = "표준액의 Dilution Factor가 1이 아닙니다."
        if reason:
            rejected[name] = reason
            continue
        g = sorted(g, key=lambda d: d["Analyte Concentration (ng/mL)"])
        drugs[name] = [dict(key=list(key(d)), conc=d["Analyte Concentration (ng/mL)"], area=d["Analyte Peak Area (counts)"],
                            isArea=d["IS Peak Area (counts)"],
                            ratio=d["Analyte Peak Area (counts)"] / d["IS Peak Area (counts)"],
                            use=d.get("Use Record")) for d in g]
    # Desipramine-d3를 IS로 쓴 비율도 만든다. 7점 모두에 area가 있을 때만
    desi_ref, dup, bad_dilution = {}, False, False
    for d in std:
        if str(d["Analyte Peak Name"]).strip() == DESI_NAME:
            dup = dup or key(d) in desi_ref
            bad_dilution = bad_dilution or not standard_dilution_ok(d.get("Dilution Factor"))
            desi_ref[key(d)] = num(d["Analyte Peak Area (counts)"])
    desi_problem = ""
    if not desi_ref:
        desi_problem = f"파일에 표준액의 {DESI_NAME} 행이 없습니다. Desipramine-d3 검량선은 만들지 않습니다."
    elif dup:
        desi_problem = f"{DESI_NAME} 행이 한 표준액에 두 번 이상 있습니다. Desipramine-d3 검량선은 만들지 않습니다."
    elif bad_dilution:
        desi_problem = f"{DESI_NAME} 표준액 행의 Dilution Factor가 1이 아닙니다. Desipramine-d3 검량선은 만들지 않습니다."
    desi = {}
    if not desi_problem:
        for name, points in drugs.items():
            g = sorted(groups[name], key=lambda d: d["Analyte Concentration (ng/mL)"])
            values = [desi_ref.get(key(d)) for d in g]
            if all(v and v > 0 for v in values):
                desi[name] = [dict(key=p["key"], conc=p["conc"], area=p["area"], isArea=v, ratio=p["area"] / v, use=None)
                              for p, v in zip(points, values)]  # 장비의 Use Record는 Trimipramine-d3 기준
            else:
                desi_problem = f"일부 표준액의 {DESI_NAME} area가 없거나 0입니다."
    # ion 비율 계산용: 같은 표준액의 모든 분석물 area
    areas = {}
    for name, g in groups.items():
        found = {}
        for d in g:  # 같은 표준액 주입끼리만 짝을 짓는다. 한 주입에 두 번 있으면 쓰지 않는다
            found[key(d)] = None if key(d) in found or not standard_dilution_ok(d.get("Dilution Factor")) \
                else num(d["Analyte Peak Area (counts)"])
        areas[name] = found
    return dict(sheet=sheet, drugs=drugs, desi=desi, desiProblem=desi_problem, rejected=rejected, noIS=no_is, areas=areas,
                standards=len({key(d) for d in std}), ignored=len(rows) - len(std),
                dataFiles=sorted({str(d["File Name"]) for d in std}))


def score(pts, slope, icpt):
    errs = [((y - icpt) / slope / x - 1) for x, y in pts]
    return dict(n=len(errs), within=sum(abs(e) <= bv.BIAS_LIMIT + 1e-9 for e in errs),
                meanErr=sum(map(abs, errs)) / len(errs), maxErr=max(errs, key=abs))


def rank(c, criterion):
    """클수록 좋은 검량선."""
    if criterion == "acc":  # 역산 오차 우선: ±20% 안에 드는 점의 비율 → 평균 오차
        return (round(c["within"] / c["n"], 9), -round(c["meanErr"], 9))
    return (round(c["r2"], 9),)  # R² 우선 (기존 엑셀에서 구간을 고른 방식과 대부분 일치)


def candidates(points):
    out = []
    for key, label, start in WINDOWS:
        sub = points[start:start + 5]
        if any(p["area"] == 0 or p["ratio"] <= 0 for p in sub):  # 피크가 없는 점이 든 구간은 쓰지 않는다
            continue
        xy = [(p["conc"], p["ratio"]) for p in sub]
        f = bv.fit(xy)
        if not f or f[0] <= 0:
            continue
        out.append(dict(key=key, label=label, start=start, slope=f[0], icpt=f[1], r2=f[2],
                        range=[sub[0]["conc"], sub[-1]["conc"]],
                        excludedByInstrument=[p["conc"] for p in sub if p["use"] == 0],
                        **score(xy, f[0], f[1])))
    return out


def main_kind(item):
    """Calibration_Final의 검량선이 어느 IS 것인지. 표기가 없으면 기본(Trimipramine-d3) 자리로 본다."""
    return "desi" if item["istd"] == "IS(desi)" else "trimi"


def old_curve(item, kind):
    """지금 엑셀에 있는 해당 IS의 검량선. 없으면 None."""
    if item.get("new"):
        return None
    if kind == "desi" and item.get("desi"):
        return item["desi"]
    return item if main_kind(item) == kind else None


def compare(points, old_src):
    cands = candidates(points)
    if not cands:
        return None
    if old_src is None:
        old = dict(exists=False, valid=False, why="", slope=None, icpt=None, r2=None, range=None, istd=None)
        old_points = []
    else:
        old = dict(exists=True, slope=old_src["slope"], icpt=old_src["icpt"], r2=old_src["fitR2"],
                   range=old_src["usedRange"], istd=old_src["istd"], valid=True, why="")
        xy = [(p["conc"], p["ratio"]) for p in old_src["points"]
              if p["used"] and not p["noArea"] and p["ratio"] is not None]
        problems = [f[1] for f in old_src["flags"] if f[0] == "bad"]
        if problems or not xy or old_src["fitR2"] is None or old_src["slope"] <= 0:
            old.update(valid=False, why=" / ".join(problems) or "원자료로 평가할 수 없습니다.")
        else:
            old.update(score(xy, old_src["slope"], old_src["icpt"]))
        old_points = [dict(conc=p["conc"], ratio=p["ratio"], used=p["used"]) for p in old_src["points"]]
    best, pick = {}, {}
    for criterion in ("r2", "acc"):
        b = max(cands, key=lambda c: rank(c, criterion))
        best[criterion] = b["key"]
        keep = old["valid"] and rank(old, criterion) >= rank(b, criterion)  # 같으면 기존 유지
        pick[criterion] = "keep" if keep else b["key"]
    return dict(points=points, candidates=cands, old=old, oldPoints=old_points, best=best, pick=pick)


def name_key(name):
    """'Tramadol 1' = 'Tramadol1', Benztropine = Benzatropine (같은 약물의 다른 표기). ion 번호는 그대로 비교한다."""
    return re.sub(r"\s+", "", name).lower().replace("benztropine", "benzatropine")


def match_names(parsed, cal_names):
    """장비 표의 약물명을 Calibration_Final의 표기로 바꾼다. 하나로 정해지는 경우만."""
    index = {}
    for n in cal_names:
        index.setdefault(name_key(n), []).append(n)
    renamed = []
    sources = set(parsed["areas"]) | set(parsed["drugs"]) | set(parsed["rejected"])
    wanted = {}  # 엑셀의 약물명 → 그 이름으로 연결되는 장비 표기들
    for old_name in sorted(sources):
        target = index.get(name_key(old_name))
        if old_name in cal_names or not target or len(target) != 1 or target[0] in sources:
            continue
        wanted.setdefault(target[0], []).append(old_name)
    for target, olds in wanted.items():
        if len(olds) > 1:  # 한 약물로 여러 표기가 모이면 한쪽이 다른 쪽을 덮어쓰므로 어느 것도 가져오지 않는다
            for old_name in olds:
                for part in ("drugs", "desi", "areas"):
                    parsed[part].pop(old_name, None)
                parsed["rejected"][old_name] = (f"같은 약물({target})로 보이는 장비 표기가 여러 개({', '.join(olds)})라 "
                                                "가져올 수 없습니다. 장비 표의 약물 이름을 확인하십시오.")
            continue
        old_name = olds[0]
        for part in ("drugs", "desi", "areas", "rejected"):
            if old_name in parsed[part]:
                parsed[part][target] = parsed[part].pop(old_name)
        renamed.append(f"{old_name} → {target}")
    return renamed


def analyze_new_drugs(parsed, names, cal):
    """Calibration_Final에 없는 약물. 장비에서 IS를 연결하지 않은 다른 ion도 같은 표준액 area로 함께 만든다."""
    added, companions = list(names), set()
    for name in names:
        partner = other_ion(name)
        if partner in parsed["drugs"]:
            continue
        points, why = companion_points(parsed, partner, parsed["drugs"][name], "trimi")
        if points is None:
            parsed["rejected"][partner] = why
            continue
        parsed["drugs"][partner] = points
        if name in parsed["desi"]:
            desi_points, _ = companion_points(parsed, partner, parsed["desi"][name], "desi")
            if desi_points:
                parsed["desi"][partner] = desi_points
        added.append(partner)
        companions.add(partner)

    existing = {}
    for n in cal:
        existing.setdefault(name_key(bv.split_ion(n)[0]), bv.split_ion(n)[0])
    out = []
    for name in sorted(added):
        trimi = compare(parsed["drugs"][name], None)
        if trimi is None:
            parsed["rejected"][name] = "세 구간 모두 검량선을 만들 수 없습니다 (면적 0 또는 기울기 0 이하)."
            continue
        desi = compare(parsed["desi"][name], None) if name in parsed["desi"] else None
        drug = bv.split_ion(name)[0]
        similar = [existing[k] for k in difflib.get_close_matches(name_key(drug), list(existing), n=3, cutoff=0.8)]
        for part in (trimi, desi):
            if part is None:
                continue
            notes = ["목록에 없는 새 약물입니다. 저장해도 담당자가 확인하기 전까지 '확인 필요'(사용 불가)입니다."]
            if similar:
                notes.append(f"비슷한 이름의 약물이 이미 있습니다: {', '.join(similar)}. 같은 약물이 아닌지 확인하십시오.")
            if name in companions:
                notes.append("장비에서 IS를 연결하지 않은 ion입니다. 같은 표준액 주입의 area로 계산했습니다.")
            best = max(part["candidates"], key=lambda c: c["r2"])
            if best["r2"] < 0.99:
                notes.append(f"가장 높은 R²도 {best['r2']:.4f}로 0.99 미만입니다.")
            part["notes"] = notes
        out.append(dict(name=name, drug=drug, trimi=trimi, desi=desi, isNew=True, newDrug=True, partner=None))
    return out


def clean_refs(drug, raw_refs):
    """참고농도 입력 검사. ([치료, 독성, 치사], 출처). 비운 칸은 None."""
    raw_refs = raw_refs if isinstance(raw_refs, dict) else {}
    values = []
    for key, label in (("t", "치료"), ("x", "독성"), ("l", "치사")):
        text = str(raw_refs.get(key) or "").strip()
        if not text:
            values.append(None)
            continue
        if text.upper().replace("/", "") != "ND":
            if not REF_PATTERN.match(text):
                raise ValueError(f"{drug} {label}농도 '{text}' 형식 오류: 0.02-0.05 또는 1.5처럼 mg/L 숫자로 쓰십시오.")
            numbers = [float(v) for v in text.split("-")]
            if min(numbers) <= 0 or numbers[0] > numbers[-1]:
                raise ValueError(f"{drug} {label}농도 '{text}': 0보다 커야 하고 앞의 값이 뒤의 값보다 클 수 없습니다.")
        values.append(text)
    source = str(raw_refs.get("source") or "").strip()
    if any(values) and not source:
        raise ValueError(f"{drug}: 참고농도를 입력하면 출처도 입력해야 합니다.")
    for text in values + [source]:
        if text and text.startswith(("=", "+", "@")):
            raise ValueError(f"{drug}: '=', '+', '@'로 시작하는 값은 입력할 수 없습니다.")
    return values, source or None


def analyze(parsed, base):
    """base: build_viewer.build()가 만든 현재 엑셀 데이터"""
    cal = {i["name"]: i for i in base["items"]}
    # 시트에는 있으나 기울기·절편이 숫자가 아니어서 읽히지 않은 행('143행 약물명' 형식에서 약물명만)
    unreadable = {re.sub(r"^\d+행\s*", "", str(s)).strip() for s in base.get("skipped") or []}
    renamed = match_names(parsed, set(cal) | unreadable)
    results, outside, new_drug_names = [], [], []
    for name, points in parsed["drugs"].items():
        item = cal.get(name)
        if item is None and (name in unreadable or other_ion(name) in unreadable):
            parsed["rejected"][name] = ("Calibration_Final에 이미 있는 약물이지만 기울기·절편이 숫자가 아니어서 읽을 수 없습니다. "
                                        "중복 행이 생기지 않도록 가져오지 않습니다. 엑셀에서 그 행을 먼저 확인하십시오.")
            continue
        if item is None:
            partner = other_ion(name)
            if partner not in cal:
                if partner is None:
                    outside.append(name)
                else:
                    new_drug_names.append(name)  # 목록에 없는 새 약물
                continue
            # 같은 약물의 다른 ion만 있는 경우: Calibration_Final에 새 행을 추가할 수 있다
            item = dict(name=name, new=True, partner=partner, istd=None, desi=None, points=[], row=None)
        trimi = compare(points, old_curve(item, "trimi"))
        if trimi is None:
            parsed["rejected"][name] = "세 구간 모두 기울기가 0 이하이거나 직선을 만들 수 없습니다."
            continue
        desi = compare(parsed["desi"][name], old_curve(item, "desi")) if name in parsed["desi"] else None
        for part in (trimi, desi):
            if part is None:
                continue
            notes = []
            if part is trimi and part["old"]["exists"] and not item["istd"]:
                notes.append("기존 검량선에는 IS 표기가 없습니다. Trimipramine-d3로 만든 것인지 확인하십시오.")
            if part is trimi and not part["old"]["exists"]:
                notes.append("기존 검량선은 Desipramine-d3 것입니다. 새 Trimipramine-d3 검량선을 반영하면 "
                             "기존 Desipramine-d3 검량선은 Desipramine-d3 자리에서 비교·보존합니다.")
            if part["best"]["r2"] != part["best"]["acc"]:
                notes.append("R² 기준과 역산 오차 기준의 최적 구간이 다릅니다.")
            if part is trimi and item.get("new"):
                notes = [x for x in notes if "기존 검량선은" not in x]
                notes.append(f"Calibration_Final에 이 ion의 행이 없어 새로 추가합니다. 참고 혈중농도는 {item['partner']} 행에서 복사합니다.")
            part["notes"] = notes
        results.append(dict(name=name, trimi=trimi, desi=desi, isNew=bool(item.get("new")),
                            partner=item.get("partner")))
    results += analyze_new_drugs(parsed, new_drug_names, cal)
    return dict(drugs=results, renamed=renamed, outside=sorted(outside), rejected=parsed["rejected"], noIS=parsed["noIS"],
                standards=parsed["standards"], ignored=parsed["ignored"], dataFiles=parsed["dataFiles"],
                desiProblem=parsed["desiProblem"], missingFromFile=len(cal) - sum(not r["isNew"] for r in results))


def write_desi(wb, updates):
    """updates: {약물명: 7행}. 해당 약물의 기존 행만 바꾸고 나머지는 그대로 둔다."""
    if not updates:
        return
    if bv.DESI_SHEET in wb.sheetnames:
        ws = wb[bv.DESI_SHEET]
        kept = [list(r) for r in ws.iter_rows(min_row=2, max_col=13, values_only=True)
                if r[0] and str(r[0]).strip() not in updates]
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        ws.cell(1, 13).value = bv.DESI_HEADER[12]
    else:
        ws, kept = wb.create_sheet(bv.DESI_SHEET), []
        ws.append(bv.DESI_HEADER)
        for col, width in zip("ABCDEFGHIJKLM", (28, 12, 14, 22, 14, 10, 12, 14, 14, 10, 40, 20, 70)):
            ws.column_dimensions[col].width = width
    for row in kept:
        ws.append(row)
    for rows in updates.values():
        for row in rows:
            ws.append(row)


def apply_formulas(wb):
    """Calibration_Final의 Result와 Ion 2 예상값 수식을 안전한 형태로 맞춘다."""
    cal = wb["Calibration_Final"]
    pairs = {}
    for r in range(3, cal.max_row + 1):
        if cal.cell(r, 1).value:
            drug, ion = bv.split_ion(cal.cell(r, 1).value)
            pairs.setdefault(drug, {})[ion] = r
    conflict = set()
    for rows in pairs.values():
        if "1" in rows and "2" in rows and bv.ion_ratio_conflict(cal.cell(rows["1"], 6).value, cal.cell(rows["2"], 6).value):
            conflict |= {rows["1"], rows["2"]}
    for r in range(3, cal.max_row + 1):
        if not cal.cell(r, 1).value:
            continue
        text = str(cal.cell(r, 8).value or "")
        m = formula_cache.OLD_RESULT.match(text)
        ours = text.startswith((f'=IF(G{r}="",', f"=IF(NOT(AND(ISNUMBER(G{r})", f'=IF(TRIM($N{r}&'))
        if (m and len({g for g in m.groups() if g}) == 1 and m.group(2) == str(r)) or ours:
            cal.cell(r, 8).value = formula_cache.result_formula(r)
        text = str(cal.cell(r, 9).value or "")
        standard = text in (f"=G{r}*F{r}", f'=IF(G{r}="","",G{r}*F{r})', formula_cache.ion_formula(r),
                            formula_cache.ION_CONFLICT)
        if standard:
            cal.cell(r, 9).value = formula_cache.ION_CONFLICT if r in conflict else formula_cache.ion_formula(r)
    if cal.cell(1, 14).value in (None, ""):
        cal.cell(1, 14).value = "확인 필요 사유 (내용이 있으면 뷰어에서 사용 불가)"
        cal.cell(1, 14)._style = copy.copy(cal.cell(1, 13)._style)
        cal.column_dimensions["N"].width = 70


def record_blocked_rows(path, original_bytes, progress=None):
    """뷰어가 '확인 필요'로 막는 행은 N열에도 사유를 적어, Excel의 Result에도 숫자가 나오지 않게 한다."""
    report = progress or (lambda fraction: None)  # 앞의 20%는 build(), 나머지는 엑셀 열기·저장·수식 값 채우기
    reasons = {i["row"]: " / ".join(f[1] for f in i["flags"] if f[0] == "bad")
               for i in bv.build(path, lambda fraction: report(0.2 * fraction))["items"]}
    wb = openpyxl.load_workbook(io.BytesIO(path.read_bytes()))
    report(0.35)
    cal = wb["Calibration_Final"]
    added = 0
    for r, text in reasons.items():
        if text and not str(cal.cell(r, 14).value or "").strip():
            cal.cell(r, 14).value = text
            added += 1
    if added:
        wb.calculation.fullCalcOnLoad = True
        data = io.BytesIO()
        wb.save(data)
        path.write_bytes(data.getvalue())
        report(0.5)
        formula_cache.restore(path, original_bytes, lambda fraction: report(0.5 + 0.5 * fraction))
    return added


OUT_DIR = None      # 설정하면, 기준 엑셀이 프로그램 폴더 안에 있을 때 새 엑셀을 이 폴더에 저장한다(app_paths.setup)
PROGRAM_DIR = None


def _out_folder(base_path):
    try:
        if OUT_DIR is not None and PROGRAM_DIR is not None and base_path.parent.resolve() == PROGRAM_DIR.resolve():
            return Path(OUT_DIR)
    except OSError:
        pass
    return base_path.parent


def output_path(base_path):
    base_path = Path(base_path)
    folder = _out_folder(base_path)
    stem = re.sub(r"(_\d{8}_\d{6}(_\d+)?)$", "", base_path.stem)
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out, n = folder / f"{stem}_{stamp}.xlsx", 2
    while out.exists():
        out, n = folder / f"{stem}_{stamp}_{n}.xlsx", n + 1
    return out


def other_ion(name):
    """'Quetiapine 2' → 'Quetiapine 1', 'Tramadol2' → 'Tramadol1'. ion 번호가 없으면 None."""
    # 공백이 있으면 앞 글자가 숫자여도 된다(JWH-018 1). 공백이 없으면 앞 글자가 숫자가 아니어야 한다(Tramadol2)
    m = re.match(r"^(.*\S)(\s+)([12])$", name) or re.match(r"^(.*?[^\d\s])()([12])$", name)
    return f"{m.group(1)}{m.group(2)}{'2' if m.group(3) == '1' else '1'}" if m else None


def companion_points(parsed, name, rep_points, kind):
    """대표 ion이 아닌 ion의 표준액 7점. (points, 저장하지 못한 이유)"""
    if name in parsed["rejected"]:
        return None, parsed["rejected"][name]
    found = parsed["drugs" if kind == "trimi" else "desi"].get(name)
    if found:
        return found, ""
    areas = parsed["areas"].get(name)  # 장비에서 IS를 연결하지 않은 ion: 같은 표준액의 IS area를 쓴다
    if not areas or any(areas.get(tuple(p["key"])) is None for p in rep_points):
        return None, "파일에 같은 표준액 주입의 이 ion area 7점이 없습니다."
    return [dict(key=p["key"], conc=p["conc"], area=areas[tuple(p["key"])], isArea=p["isArea"],
                 ratio=areas[tuple(p["key"])] / p["isArea"], use=None) for p in rep_points], ""


def add_calibration_row(cal, name, partner_row, copy_refs=True):
    """Calibration_Final 맨 아래에 행을 추가한다(기존 행은 옮기지 않는다). 서식과 참고농도는 같은 약물의 행에서 복사."""
    r = cal.max_row + 1
    for col in range(1, 14):
        cal.cell(r, col)._style = copy.copy(cal.cell(partner_row, col)._style)
    if cal.row_dimensions[partner_row].height:
        cal.row_dimensions[r].height = cal.row_dimensions[partner_row].height
    cal.cell(r, 1).value = name
    # Peak Area(G)는 비워 두며, 비어 있으면 결과를 계산하지 않는다
    cal.cell(r, 8).value = f'=IF(G{r}="","",((G{r}/$H$1)-E{r})/D{r})'
    cal.cell(r, 9).value = f'=IF(G{r}="","",G{r}*F{r})'
    for col in (11, 12, 13, 15):  # 참고농도와 그 출처
        cal.cell(r, col).value = cal.cell(partner_row, col).value if copy_refs else None
    return r


class Steps:
    """오래 걸리는 일의 진행률. 단계마다 걸리는 시간 비율(weights)을 정해 두고 전체 0~1로 알린다."""

    def __init__(self, report, weights):
        self.report, self.weights, self.total, self.done = report, list(weights), sum(weights) or 1, 0
        self.current = 0

    def next(self):
        """앞 단계를 마치고 다음 단계를 시작한다. 그 단계 안의 진행률(0~1)을 받는 함수를 돌려준다."""
        self.done += self.current
        self.current = self.weights.pop(0) if self.weights else 0  # 비율을 덜 적어도 저장은 실패하지 않는다
        done, part = self.done, self.current

        def inside(fraction):
            if self.report:
                self.report(min(1.0, (done + part * fraction) / self.total))
        inside(0)
        return inside


# 저장 단계별 소요 시간 비율(잰 값): 기준 읽기, 엑셀 열기, 내용 쓰기, 파일 저장, 수식 값 채우기,
# 막는 행 기록(다시 읽기), 저장본 확인(다시 읽기), 나머지 확인
SAVE_STEPS = (11, 5, 1, 6, 23, 31, 11, 12)


def save(base_path, parsed, analysis, choices, criterion, source_name, keep_raw=False, refs=None, progress=None):
    """choices: {약물명: {'trimi': 'low'|'mid'|'high'|'keep', 'desi': 같은 값(Desipramine-d3 자료가 있을 때)}}
    progress: 진행률(0~1)을 받는 함수."""
    by_name = {d["name"]: d for d in analysis["drugs"]}
    for name, c in choices.items():
        d = by_name.get(name)
        ok = d is not None and isinstance(c, dict)
        for kind in ("trimi", "desi"):
            if not ok:
                break
            part = d[kind]
            value = c.get(kind, "keep")
            ok = value == "keep" or (part is not None and value in [x["key"] for x in part["candidates"]])
        if not ok:
            raise ValueError(f"선택 값이 올바르지 않습니다: {name}")
    changes = {n: c["trimi"] for n, c in choices.items() if c.get("trimi", "keep") != "keep"}
    desi_changes = {n: c["desi"] for n, c in choices.items() if c.get("desi", "keep") != "keep"}
    for n, c in choices.items():
        if by_name[n]["isNew"] and c.get("desi", "keep") != "keep" and n not in changes:
            raise ValueError(f"{n}: 새로 추가하는 ion은 Trimipramine-d3 검량선을 함께 선택해야 합니다.")
    raw_names = [n for n, c in choices.items() if keep_raw or n in changes]  # Raw data에 새 값을 넣을 약물
    if not raw_names and not desi_changes:
        raise ValueError("새 검량선을 선택한 약물이 없어 저장할 내용이 없습니다.")

    steps = Steps(progress, SAVE_STEPS)
    base = bv.build(base_path, steps.next())
    items = {i["name"]: i for i in base["items"]}
    existing = set(items)
    for d in analysis["drugs"]:
        if d["isNew"]:
            if d["name"] in existing:
                raise ValueError(f"이미 있는 항목입니다: {d['name']}")
            items[d["name"]] = dict(name=d["name"], new=True, partner=d["partner"], istd=None, desi=None,
                                    points=[], row=None, newDrug=bool(d.get("newDrug")))
    # 새 약물의 참고농도는 저장 전에 모두 검사한다
    new_refs = {}
    for d in analysis["drugs"]:
        if d.get("newDrug") and choices.get(d["name"], {}).get("trimi", "keep") != "keep":
            new_refs[d["drug"]] = clean_refs(d["drug"], (refs or {}).get(d["drug"]))
    steps.next()
    wb = openpyxl.load_workbook(io.BytesIO(Path(base_path).read_bytes()))  # 수식을 유지한 채 연다
    steps.next()
    raw, cal = wb["Raw data"], wb["Calibration_Final"]
    # 대표 행(IS(desi))을 Trimipramine-d3로 바꾸면 N열이 지워지므로, 사람이 남긴 사유를 미리 적어 둔다
    manual_notes = {n: str(cal.cell(items[n]["row"], 14).value or "").strip() for n in changes if items[n].get("row")}
    now = datetime.datetime.now()
    out = output_path(base_path)
    used_labels = {raw.cell(r, 1).value for r in range(3, raw.max_row + 1)}
    label, n = IMPORT_PREFIX + now.strftime("%y%m%d-%H%M%S"), 2
    while label in used_labels:
        label, n = IMPORT_PREFIX + now.strftime("%y%m%d-%H%M%S") + f"-{n}", n + 1

    row = raw.max_row + 1
    expected = {}
    desi_rows, desi_expected = {}, {}
    saved_at = now.strftime("%Y-%m-%d %H:%M:%S")
    for name, choice in desi_changes.items():
        part = by_name[name]["desi"]
        cand = next(c for c in part["candidates"] if c["key"] == choice)
        lo, hi = cand["range"]
        desi_rows[name] = [[name, p["conc"], p["area"], p["isArea"], p["ratio"],
                            1 if cand["start"] <= i < cand["start"] + 5 else 0,
                            f"{lo:g}-{hi:g}", cand["slope"], cand["icpt"], cand["r2"], source_name, saved_at]
                           for i, p in enumerate(part["points"])]
        desi_expected[name] = (cand["slope"], cand["icpt"])
    # 담당자 확인 전인 새 약물은 다시 가져와도 '확인 전' 상태를 유지한다
    def unconfirmed_note(name):
        item = items[name]
        if item.get("new") and not item.get("newDrug") and item.get("partner") in items:
            return unconfirmed_note(item["partner"])  # 새 ion은 짝 ion이 담당자 확인 전이면 같은 상태를 이어받는다
        if item.get("row"):
            note = str(cal.cell(item["row"], 14).value or "")
            if note.startswith("새 약물: 담당자 확인 전"):
                return note
        for f in (item.get("desi") or {}).get("flags", []):
            if "새 약물: 담당자 확인 전" in f[1]:
                return NEW_DRUG_NOTE
        return NEW_DRUG_NOTE if item.get("newDrug") else None

    notes_before = {name: unconfirmed_note(name) for name in choices}
    for name, rows13 in desi_rows.items():
        if notes_before.get(name):
            for one in rows13:
                one.append(NEW_DRUG_NOTE)

    for name in changes:
        item = items[name]
        # Trimipramine-d3으로 덮어쓰기 전에, Calibration_Final에만 있던 Desipramine-d3 검량선을 옮겨 보존한다
        if name not in desi_rows and not item["desi"] and not item.get("new") and main_kind(item) == "desi":
            desi_rows[name] = [[name, p["conc"], p["area"],
                                p["area"] / p["ratio"] if p["area"] and p["ratio"] else None, p["ratio"],
                                1 if p["used"] else 0, item["label"], item["slope"], item["icpt"], item["rsq"],
                                f"{Path(base_path).name}의 Calibration_Final에서 보존", saved_at,
                                " / ".join(f[1] for f in item["flags"] if f[0] == "bad") or None]
                               for p in item["points"]]
            desi_expected[name] = (item["slope"], item["icpt"])

    # 추가하기 전의 원자료 위치 (RT 복사용)
    raw_index = {}
    for r in range(3, row):
        if raw.cell(r, 3).value:
            raw_index.setdefault(str(raw.cell(r, 3).value).strip(), {}).setdefault(raw.cell(r, 1).value, {})[raw.cell(r, 2).value] = r
    notes, appended = [], []  # notes: (약물, IS, 내용)

    def append_block(name, points, rt_rows, ratio_of, kept, is_name=IS_NAME):
        """Raw data 맨 아래에 7행을 넣는다. RT는 새 측정값이 없으므로 이전 값을 농도별로 복사한다."""
        nonlocal row
        first = row
        for p in points:
            src = rt_rows.get(p["conc"])
            for col in range(1, 24):
                raw.cell(row, col)._style = copy.copy(raw.cell(src or 3, col)._style)
            values = (label, p["conc"], name,
                      raw.cell(src, 4).value if src else None, raw.cell(src, 5).value if src else None,
                      p["area"], p["ratio"])
            for col, v in enumerate(values, 1):
                raw.cell(row, col).value = v
            appended.append((row, name, p["conc"], p["area"], p["ratio"]))
            row += 1
        # 기존 시트와 같은 배치: H~K 전체, L~O 앞 5점, P~S 중간 5점, T~W 뒤 5점
        for col, a, b in ((8, 0, 7), (12, 0, 5), (16, 1, 6), (20, 2, 7)):
            y = f"$G{first + a}:$G{first + b - 1}"
            x = f"$B{first + a}:$B{first + b - 1}"
            raw.cell(first, col).value = f"=SLOPE({y},{x})"
            raw.cell(first, col + 1).value = f"=INTERCEPT({y},{x})"
            raw.cell(first, col + 2).value = ratio_of(points[a:b])
            raw.cell(first, col + 3).value = f"=RSQ({y},{x})"
        raw.cell(first, 24).value = (f"가져온 파일: {source_name} / IS: {is_name} / RT·Expected RT는 이전 값 복사(새 측정값 아님)"
                                     + (" / 원자료 보관(대표 검량선은 기존 유지)" if kept else ""))

    def ratio_function(name):
        """ion 1 블록에만 (ion 2 area ÷ ion 1 area)의 평균을 적는다."""
        other = None if other_ion(name) in parsed["rejected"] else parsed["areas"].get(other_ion(name))

        def ratio(sub):
            if not other:
                return None
            v = []
            for p in sub:
                own, partner = p["area"], other.get(tuple(p["key"]))
                ion1, ion2 = (own, partner) if bv.split_ion(name)[1] == "1" else (partner, own)
                if ion1 and ion2 is not None:
                    v.append(ion2 / ion1)
            return sum(v) / len(v) if v and len(v) == len(sub) else None
        return ratio

    for name in raw_names:
        d, item = by_name[name], items[name]
        part, kept = d["trimi"], name not in changes
        rep_rows = {p["conc"]: p["row"] for p in item["points"]}
        source_set = next((raw.cell(p["row"], 1).value for p in item["points"] if p["used"]), None)
        if not rep_rows:  # 새 항목: 같은 이름의 원자료 중 마지막 것의 RT를 복사
            own = raw_index.get(name, {})
            rep_rows = list(own.values())[-1] if own else {}
        blocks = [(name, part["points"], rep_rows)]
        partner = other_ion(name)
        if partner and partner not in raw_names:
            points, why = companion_points(parsed, partner, part["points"], "trimi")
            if points is None:
                notes.append((partner, IS_NAME, f"Raw data에 저장하지 못함: {why}"))
            else:
                sets = raw_index.get(partner, {})
                rt_rows = sets.get(source_set) or (list(sets.values())[-1] if sets else {})
                blocks.append((partner, points, rt_rows))
        for n_, points, rt_rows in sorted(blocks):  # ion 1, ion 2 순서
            append_block(n_, points, rt_rows, ratio_function(n_) if bv.split_ion(n_)[1] == "1" else (lambda sub: None), kept)
            notes.append((n_, IS_NAME, "Raw data에 새 표준액 7점 저장" + (" (대표 검량선은 기존 유지)" if kept else "")))

        if kept:
            continue
        cand = next(c for c in part["candidates"] if c["key"] == changes[name])
        r = item["row"]
        if item.get("new"):
            if item.get("newDrug"):
                r = add_calibration_row(cal, name, 3, copy_refs=False)
                values, ref_source = new_refs[bv.split_ion(name)[0]]
                for col, v in zip((11, 12, 13), values):
                    cal.cell(r, col).value = v
                if cal.cell(1, 15).value in (None, ""):
                    cal.cell(1, 15).value = "참고농도 출처"
                    cal.cell(1, 15)._style = copy.copy(cal.cell(1, 13)._style)
                    cal.column_dimensions["O"].width = 40
                cal.cell(r, 15).value = ref_source
            else:
                r = add_calibration_row(cal, name, items[item["partner"]]["row"])
        lo, hi = cand["range"]
        cal.cell(r, 2).value = f"{lo:g}-{hi:g}"
        cal.cell(r, 3).value = cand["r2"]
        cal.cell(r, 4).value = cand["slope"]
        cal.cell(r, 5).value = cand["icpt"]
        new_ratio = ratio_function(name)(part["points"][cand["start"]:cand["start"] + 5])
        had_ratio = cal.cell(r, 6).value not in (None, "")
        # ion 2 행은 원래 값이 있던 경우에만 갱신하고, 계산할 수 없으면 기존 값을 지우지 않는다
        if new_ratio is not None and (bv.split_ion(name)[1] == "1" or had_ratio):
            cal.cell(r, 6).value = new_ratio
        cal.cell(r, 10).value = IS_LABEL
        cal.cell(r, 14).value = notes_before[name]  # 이전 계산 사유는 지우되, 새 약물의 '확인 전'은 유지
        if item.get("newDrug") and cand["r2"] < 0.99:
            cal.cell(r, 14).value = f"{NEW_DRUG_NOTE} / 5점 R² {cand['r2']:.4f} (0.99 미만)"
        expected[name] = (cand["slope"], cand["icpt"], cand["range"])

    # Desipramine-d3를 새로 반영한 약물은 다른 ion의 값도 보관한다. 검량선 칸(G~J)은 비워 둔다
    for name in desi_changes:
        partner = other_ion(name)
        if not partner or partner in desi_changes:
            continue
        points, why = companion_points(parsed, partner, by_name[name]["desi"]["points"], "desi")
        if points is None:
            notes.append((partner, DESI_NAME, f"Desi_Curve에 저장하지 못함: {why}"))
            continue
        if "Desi_Raw" in wb.sheetnames:
            store = wb["Desi_Raw"]
        else:
            store = wb.create_sheet("Desi_Raw")
            store.append(["약물", "농도 (mg/L)", "분석물 area", "D3-Desipramine 1 area", "Peak Ratio", "출처", "저장 시각"])
            for col, width in zip("ABCDEFG", (28, 12, 14, 22, 14, 40, 20)):
                store.column_dimensions[col].width = width
        for p in points:
            store.append([partner, p["conc"], p["area"], p["isArea"], p["ratio"], source_name, saved_at])
        notes.append((partner, DESI_NAME, "Desi_Raw에 원자료 7점 보관 (검량선은 바꾸지 않음)"))

    # Calibration_Final의 대표가 IS(desi)인 약물에서 Desipramine-d3만 바꾸면, 대표 행도 같은 검량선으로 맞춘다
    for name, choice in desi_changes.items():
        item = items[name]
        if name in changes or item.get("new") or main_kind(item) != "desi":
            continue
        part = by_name[name]["desi"]
        cand = next(c for c in part["candidates"] if c["key"] == choice)
        own = {p["conc"]: p["row"] for p in item["points"]}
        append_block(name, part["points"], own, ratio_function(name) if bv.split_ion(name)[1] == "1" else (lambda sub: None),
                     False, DESI_NAME)
        r, (lo, hi) = item["row"], cand["range"]
        for col, v in ((2, f"{lo:g}-{hi:g}"), (3, cand["r2"]), (4, cand["slope"]), (5, cand["icpt"]), (14, notes_before[name])):
            cal.cell(r, col).value = v
        new_ratio = ratio_function(name)(part["points"][cand["start"]:cand["start"] + 5])
        if new_ratio is not None and (bv.split_ion(name)[1] == "1" or cal.cell(r, 6).value not in (None, "")):
            cal.cell(r, 6).value = new_ratio
        expected[name] = (cand["slope"], cand["icpt"], cand["range"])
        notes.append((name, DESI_NAME, "Calibration_Final(IS(desi))도 새 검량선으로 갱신, Raw data에 추가"))

    if raw.auto_filter.ref and appended:
        start, end = raw.auto_filter.ref.split(":")
        raw.auto_filter.ref = f"{start}:{re.sub(r'[0-9]+$', '', end)}{raw.max_row}"

    # IS(desi) 대표 행을 새 Trimipramine-d3 검량선으로 바꾸고 Desi_Curve를 그대로 두면, 대표 행에 있던 사유가 사라져
    # Desipramine-d3 검량선의 차단도 풀린다. 사유를 Desi_Curve에 옮겨 차단을 유지한다
    if bv.DESI_SHEET in wb.sheetnames:
        desi_sheet = wb[bv.DESI_SHEET]
        for name in changes:
            item, note = items[name], manual_notes.get(name)
            if not note or name in desi_rows or name in desi_changes or item.get("new") or main_kind(item) != "desi" \
                    or not item.get("desi"):
                continue
            rows = [list(r)[:13] for r in desi_sheet.iter_rows(min_row=2, max_col=13, values_only=True)
                    if str(r[0] or "").strip() == name]
            if rows:
                rows[0] += [None] * (13 - len(rows[0]))
                rows[0][12] = f"{rows[0][12]} / {note}" if rows[0][12] else note
                desi_rows[name] = rows

    write_desi(wb, desi_rows)

    if "Import_Log" in wb.sheetnames:
        log = wb["Import_Log"]
    else:
        log = wb.create_sheet("Import_Log")
        log.append(["저장 시각", "가져온 파일", "약물", "IS", "선택", "자동 선택 기준", "자동 추천", "기존 구간",
                    "기존 기울기", "기존 절편", "기존 R²", "새 구간", "새 기울기", "새 절편", "새 R²", "이전 엑셀"])
    span = lambda v: f"{v[0]:g}-{v[1]:g}" if v else ""
    for name, choice in choices.items():
        for kind, is_name in (("trimi", IS_NAME), ("desi", DESI_NAME)):
            part = by_name[name][kind]
            if part is None:
                continue
            value = choice.get(kind, "keep")
            cand = next((c for c in part["candidates"] if c["key"] == value), None) or \
                next(c for c in part["candidates"] if c["key"] == part["best"][criterion])
            old = part["old"]
            log.append([saved_at, source_name, name, is_name,
                        "반영 안 함(기존 유지)" if value == "keep" else "새 검량선 " + cand["label"],
                        "R² 우선" if criterion == "r2" else "역산 오차 우선",
                        "기존 유지" if part["pick"][criterion] == "keep" else part["pick"][criterion],
                        span(old["range"]), old["slope"], old["icpt"], old["r2"],
                        *([None] * 4 if value == "keep" else [span(cand["range"]), cand["slope"], cand["icpt"], cand["r2"]]),
                        Path(base_path).name])

    for n_, is_name, text in notes:
        log.append([saved_at, source_name, n_, is_name, text] + [None] * 10 + [Path(base_path).name])

    apply_formulas(wb)
    wb.calculation.fullCalcOnLoad = True  # Excel에서 열 때 수식을 다시 계산
    tmp = out.with_name(out.stem + ".tmp")
    steps.next()
    wb.save(tmp)
    try:
        formula_cache.restore(tmp, Path(base_path).read_bytes(), steps.next())
        record_blocked_rows(tmp, Path(base_path).read_bytes(), steps.next())
        # 기존 Ion Ratio가 지워지지 않았는지 확인
        old_cal = openpyxl.load_workbook(io.BytesIO(Path(base_path).read_bytes()), data_only=True)["Calibration_Final"]
        new_cal = openpyxl.load_workbook(io.BytesIO(tmp.read_bytes()), data_only=True)["Calibration_Final"]
        for r in range(3, old_cal.max_row + 1):
            if old_cal.cell(r, 6).value not in (None, "") and new_cal.cell(r, 6).value in (None, ""):
                raise ValueError(f"저장 확인 실패: Ion Ratio가 지워집니다 ({r}행)")
        # 저장한 파일을 다시 읽어, 선택한 검량선이 그대로 재현되는지 확인한 뒤에만 확정한다
        check = {i["name"]: i for i in bv.build(tmp, steps.next())["items"]}
        steps.next()
        if set(check) != existing | {n for n in expected if items[n].get("new")}:
            raise ValueError("저장 확인 실패: 약물 목록이 달라졌습니다.")
        for name, it in check.items():
            if name in expected:
                s, c, rng = expected[name]
                ok = bv.close(it["slope"], s) and bv.close(it["icpt"], c) and it["usedRange"] == rng \
                    and not any(f[0] == "bad" and "재현" in f[1] for f in it["flags"])
            else:
                ok = bv.close(it["slope"], items[name]["slope"]) and bv.close(it["icpt"], items[name]["icpt"])
            if ok and name in desi_expected:
                dc, (s, c) = it["desi"], desi_expected[name]
                ok = dc is not None and bv.close(dc["slope"], s) and bv.close(dc["icpt"], c) \
                    and (name not in desi_changes or not any(f[0] == "bad" and "새 약물: 담당자 확인 전" not in f[1]
                                                        for f in dc["flags"]))
            elif ok:
                before, after = items[name]["desi"], it["desi"]
                ok = (before is None and after is None) or bool(
                    before and after and bv.close(after["slope"], before["slope"])
                    and bv.close(after["icpt"], before["icpt"]))
            if not ok:
                raise ValueError(f"저장 확인 실패: {name}")
        # 바꾸지 않은 검량선의 '확인 필요' 차단이 저장 때문에 풀리면 저장하지 않는다
        for old_item in base["items"]:
            for kind, changed in (("trimi", changes), ("desi", desi_changes)):
                before = old_curve(old_item, kind)
                if before is None or old_item["name"] in changed or not any(f[0] == "bad" for f in before["flags"]):
                    continue
                after = old_curve(check[old_item["name"]], kind)
                if after is None or not any(f[0] == "bad" for f in after["flags"]):
                    raise ValueError(f"저장 확인 실패: {old_item['name']}의 '확인 필요' 차단이 풀립니다.")
        saved_raw = openpyxl.load_workbook(io.BytesIO(tmp.read_bytes()), data_only=True)["Raw data"]
        got = {i: v for i, v in enumerate(saved_raw.iter_rows(max_col=7, values_only=True), 1)}
        for r, n_, conc, area, ratio in appended:
            v = got.get(r)
            if not v or v[2] != n_ or v[1] != conc or v[5] != area or not bv.close(v[6], ratio):
                raise ValueError(f"저장 확인 실패: Raw data {r}행")
        if appended:
            ref = openpyxl.load_workbook(io.BytesIO(tmp.read_bytes()))["Raw data"].auto_filter.ref
            if ref and not ref.endswith(str(appended[-1][0])):
                raise ValueError("저장 확인 실패: Raw data 필터 범위")
        os.replace(tmp, out)
    finally:
        if tmp.exists():
            tmp.unlink()
    return out
