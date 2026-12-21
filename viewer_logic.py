# -*- coding: utf-8 -*-
"""전용 창 뷰어의 계산·판정. viewer_template.html의 스크립트를 그대로 옮긴 것이다.
화면(tkinter)과 분리되어 있으며, test_parity.py가 원래 스크립트와 결과를 대조한다.
이 파일이나 viewer_template.html의 판정을 고치면 반드시 둘 다 고치고 대조를 다시 실행한다."""
import json, math, re
from decimal import Decimal, ROUND_HALF_UP, localcontext

DEFAULT_DILUTION = "2"  # 희석배수 기본값(검체를 2배 희석해 분석)
MAX_DILUTION = 1000000  # 이보다 큰 값은 입력 실수로 본다
MIN_DILUTION = 0.000001  # 이보다 작은 값도 입력 실수로 본다
IS_TITLE = {"trimi": "Trimipramine-d3", "desi": "Desipramine-d3"}
SYM = {"bad": "✖", "warn": "!", "": ""}
REF_NAMES = ["치료", "독성", "치사"]
NAN = float("nan")


# ---------------------------------------------------------------- 숫자 표기 (JavaScript와 같게)
def js_str(v):
    """JavaScript의 String(number). 1.0 → '1', 1e-07 → '1e-7', None → 'null'."""
    if v is None:
        return "null"
    if isinstance(v, str):
        return v
    v = float(v)
    if math.isnan(v):
        return "NaN"
    if math.isinf(v):
        return "Infinity" if v > 0 else "-Infinity"
    if v == 0:
        return "0"
    sign, v = ("-", -v) if v < 0 else ("", v)
    _, digits, exp = Decimal(repr(v)).as_tuple()
    s = "".join(map(str, digits))
    point = len(s) + exp  # 소수점 위치
    s = s.rstrip("0")
    k = len(s)
    if k <= point <= 21:
        out = s + "0" * (point - k)
    elif 0 < point <= 21:
        out = s[:point] + "." + s[point:]
    elif -6 < point <= 0:
        out = "0." + "0" * -point + s
    else:
        e = point - 1
        out = (s if k == 1 else s[0] + "." + s[1:]) + "e" + ("+" if e >= 0 else "-") + str(abs(e))
    return sign + out


def to_fixed(v, n):
    d = Decimal(float(v))
    with localcontext() as context:
        context.prec = 400  # 아주 큰 값도 오류 없이 표기한다
        text = f"{abs(d).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP):f}"
    return "-" + text if d < 0 else text


def fmt_plain(v):
    """String(Number(v.toPrecision(4))): 가져오기 화면의 숫자 표기."""
    if v is None or not math.isfinite(v):
        return "–"
    if v == 0:
        return "0"
    d = Decimal(float(v))
    return js_str(float(d.quantize(Decimal(1).scaleb(d.adjusted() - 3), rounding=ROUND_HALF_UP)))


def fmt(v):
    if v is None or not math.isfinite(v):
        return "–"
    if v == 0:
        return "0"
    d = Decimal(float(v))
    if abs(v) >= 1000:  # toLocaleString은 가장 짧은 10진 표기를 반올림한다
        with localcontext() as context:
            context.prec = 400
            return f"{int(Decimal(repr(float(v))).quantize(Decimal(1), rounding=ROUND_HALF_UP)):,}"
    rounded = d.quantize(Decimal(1).scaleb(d.adjusted() - 3), rounding=ROUND_HALF_UP)
    return js_str(float(rounded))


# JavaScript의 trim()이 지우는 문자
JS_SPACE = ("\t\n\v\f\r              "
            "    　﻿")
DECIMAL_LITERAL = re.compile(r"[+-]?(Infinity|([0-9]+(\.[0-9]*)?|\.[0-9]+)([eE][+-]?[0-9]+)?)")


def js_number(text):
    """JavaScript의 Number(string)."""
    s = text.strip(JS_SPACE)
    if not s:
        return 0.0
    if DECIMAL_LITERAL.fullmatch(s):
        return float(s)
    m = re.fullmatch(r"0([xX][0-9a-fA-F]+|[oO][0-7]+|[bB][01]+)", s)
    return float(int(s, 0)) if m else NAN


# ---------------------------------------------------------------- 상태
class State:
    """화면에 입력한 값. 파일로 저장하지 않는다."""

    def __init__(self):
        self.areas = {}      # 약물명 → 입력 문자열
        self.is_map = {}     # IS 키 → 입력 문자열
        self.confirmed = set()  # IS 표기가 없는 검량선에서 사용자가 IS 일치를 확인한 항목
        self.cleared = set()    # IS Area가 바뀌어 Peak Area를 지웠고 아직 다시 입력하지 않은 약물
        self.removed_is = set()  # IS Area가 바뀌면서 함께 지웠고 아직 다시 입력하지 않은 다른 IS
        self.both_confirmed = None  # 두 IS 값이 모두 지금 검체의 것이라고 확인한 시점의 (Trimi, Desi) 값
        self.is_pref = "trimi"
        self.picks = {}      # '약물|IS' → 임시로 고른 검량점 번호. 엑셀에는 저장하지 않는다
        self.picks_removed = False  # IS Area가 바뀌면서 임시 검량점 선택도 되돌렸고 아직 다시 입력하지 않았다
        self.dilution = DEFAULT_DILUTION  # 희석배수 입력 문자열. 검체 하나에 하나이며 약물을 옮겨도 유지한다
        self.dilution_reset = False  # IS Area가 바뀌면서 기본값이 아니던 희석배수를 기본값으로 되돌렸다
        self.dilution_touched = False  # 사용자가 이 검체의 희석배수 칸을 직접 입력했다(기본값 그대로가 아니라 확인한 값)
        self.is_kept_note = False  # 값이 있던 IS Area를 고쳐 입력이 지워졌지만 IS 선택(Desipramine-d3)은 유지했다. IS 버튼을 누를 때까지 알린다
        self.stale = ""      # 비어 있지 않으면 모든 결과를 사용 불가로 한다


# ---------------------------------------------------------------- 검량선
def level(it):
    return "bad" if any(f[0] == "bad" for f in it["flags"]) else "warn" if it["flags"] else ""


def curves_of(it):
    """약물별로 가진 검량선. IS 표기가 없는 기존 검량선은 Trimipramine-d3 자리에 둔다."""
    desi_main = it["istd"] == "IS(desi)"
    return dict(trimi=None if desi_main else it,
                desi=it["desi"] if it["desi"] else it if desi_main else None)


def curve_of(it, pref="trimi"):
    c = curves_of(it)
    kind = pref if c[pref] else "desi" if pref == "trimi" else "trimi"
    x = c[kind]
    if x is it:
        return dict(it, kind=kind)
    keys = ("slope", "icpt", "label", "rsq", "fitR2", "usedRange", "points", "flags", "alt", "istd", "origin")
    return dict(it, kind=kind, **{k: x.get(k) for k in keys})


def is_tag(drug):
    """약물 목록에 붙이는 표시. T = Trimipramine-d3, D = Desipramine-d3, ? = 엑셀에 IS 표기가 없는 검량선."""
    c = curves_of(drug)
    parts = []
    if c["trimi"]:
        parts.append("T" if drug["istd"] == "IS(trimi)" else "T?")
    if c["desi"]:
        parts.append("D")
    return "·".join(parts)


def is_status(drug):
    """이 약물의 검량선이 어떤 IS로 만든 것인지(엑셀에 입력된 IS 표기)."""
    c = curves_of(drug)
    if not c["trimi"]:
        trimi = "없음"
    elif drug["istd"] == "IS(trimi)":
        trimi = "✔ (엑셀 IS(trimi) 표기)"
    elif drug["istd"] is None:
        trimi = "✔ (엑셀에 IS 표기 없음: 기본 자리로 취급 — 검체의 IS와 같은지 확인 필요)"
    else:
        trimi = f"✔ (알 수 없는 IS 표기 '{drug['istd']}')"
    if not c["desi"]:
        desi = "없음"
    elif drug["desi"]:
        desi = "✔ (Desi_Curve 시트)"
    else:
        desi = "✔ (엑셀 IS(desi) 표기)"
    return f"이 약물의 검량선 IS — Trimipramine-d3: {trimi}  ·  Desipramine-d3: {desi}"


def worst_level(it):
    found = [level(curve_of(it, "trimi")), level(curve_of(it, "desi"))]
    return "bad" if "bad" in found else "warn" if "warn" in found else ""


def shown(items, query, status_filter):
    """[(약물 번호, 표시 등급, 이름)]"""
    q = query.strip(JS_SPACE).lower()
    out = []
    for i, it in enumerate(items):
        mark = worst_level(it)
        name = curve_of(it)["name"]
        if q in name.lower() and (status_filter == "all" or (mark if status_filter == "flag" else mark == "bad")):
            out.append((i, mark, name))
    return out


def is_key(it):
    """IS 표기가 없는 약물은 어떤 IS인지 알 수 없으므로 약물마다 따로 입력받는다."""
    return it["istd"] or f"미표기:{it['name']}"


def confirm_key(it):
    return f"{it['name']}|{it['kind']}"


def needs_confirm(st, it):
    return not it["istd"] and confirm_key(it) not in st.confirmed


def can_pick(p):
    return p["ratio"] is not None and p["conc"] is not None and p["conc"] > 0


# ---------------------------------------------------------------- 검량점 선택 (화면에서만 쓰는 임시 선택)
def is_zero_point(p):
    """피크가 없는 점."""
    return p.get("area") == 0 or (p["ratio"] is not None and p["ratio"] <= 0)


def used_indexes(it):
    return [i for i, p in enumerate(it["points"]) if p["used"]]


def pick_key(it):
    return f"{it['name']}|{it['kind']}"


def _total(values):
    """앞에서부터 차례로 더한다(JavaScript의 reduce와 같은 순서)."""
    out = 0
    for v in values:
        out += v
    return out


def _is_falsy_number(v):
    return v == 0 or v != v


def linear_fit(xy):
    n = len(xy)
    if n < 2:
        return None
    mx, my = _total(p[0] for p in xy) / n, _total(p[1] for p in xy) / n
    sxx = syy = sxy = 0
    for x, y in xy:
        sxx += (x - mx) * (x - mx)
        syy += (y - my) * (y - my)
        sxy += (x - mx) * (y - my)
    if _is_falsy_number(sxx) or _is_falsy_number(syy):
        return None
    return dict(slope=sxy / sxx, icpt=my - sxy / sxx * mx, r2=sxy * sxy / sxx / syy)


def js_round(v):
    """JavaScript의 Math.round: 가장 가까운 정수, 가운데 값은 큰 쪽."""
    if not math.isfinite(v):
        return v
    return float(math.floor(Decimal(v) + Decimal("0.5")))


def bias_text(xy, m, b):
    errs = [(((y - b) / m) / x - 1, x) for x, y in xy]
    over = [e for e in errs if abs(e[0]) > 0.2 + 1e-9]
    if not over:
        return None
    w = over[0]
    for e in over[1:]:
        if abs(e[0]) > abs(w[0]):
            w = e
    return (f"사용한 표준점 {len(errs)}개 중 {len(over)}개의 역산 오차가 ±20%를 넘습니다 "
            f"(최대 {'+' if w[0] > 0 else ''}{js_str(js_round(w[0] * 100))}%, {js_str(w[1])} mg/L)."
            + (" 역산농도가 음수인 표준점이 있습니다." if any(e[0] < -1 for e in errs) else ""))


# 계수·구간 표기에 관한 경고는 다시 계산하고, 원자료 자체의 '확인 필요' 사유는 유지한다
_RECALCULATED = re.compile(r"(?!엑셀|Desi_Curve)[^\n\r  ]*"
                           r"(Peak Area가 비어 있는데|기울기가 음수|0인 표준점이 검량선에|area가 없는 점이 회귀에)")


def with_picks(st, base):
    """저장된 검량선(base)에서 검량점 선택을 바꾼 경우의 검량선. 바꾸지 않았으면 base 그대로."""
    chosen = st.picks.get(pick_key(base))
    if chosen is None or chosen == used_indexes(base):
        return base
    points = [dict(p, used=i in chosen) for i, p in enumerate(base["points"])]
    sel = [p for p in points if p["used"] and can_pick(p)]
    xy = [(p["conc"], p["ratio"]) for p in sel]
    f = linear_fit(xy)
    concs = [v[0] for v in xy]
    flags = [g for g in base["flags"] if g[0] == "bad" and not _RECALCULATED.match(g[1])]
    zeros = [p for p in sel if is_zero_point(p)]
    if zeros:
        flags.append(["bad", "Peak Area 또는 Peak Ratio가 0인 표준점은 검량점으로 쓸 수 없습니다 "
                             f"({', '.join(js_str(p['conc']) for p in zeros)} mg/L). 이 점을 해제하십시오."])
    for p in sel:
        if p["noArea"]:
            flags.append(["bad", f"{js_str(p['conc'])} mg/L 지점은 Peak Area가 비어 있습니다. 이 점을 해제하십시오."])
    if len(sel) < 3:
        flags.append(["bad", f"검량점이 {len(sel)}개입니다. 3개 이상 선택해야 검량선을 계산합니다."])
    elif not f:
        flags.append(["bad", "선택한 점으로는 직선을 계산할 수 없습니다."])
    elif not f["slope"] > 0:
        flags.append(["bad", "선택한 점의 기울기가 0 이하입니다."])
    ok = len(sel) >= 3 and f and f["slope"] > 0
    if ok:
        if len(sel) < 5:
            flags.append(["warn", f"검량점이 {len(sel)}개뿐입니다 (기존 방식은 5점)."])
        if f["r2"] < 0.99:
            flags.append(["warn", f"직선성이 낮습니다 (R² = {to_fixed(f['r2'], 4)} < 0.99)."])
        text = bias_text([v for v, p in zip(xy, sel) if not p["noArea"]], f["slope"], f["icpt"])
        if text:
            flags.append(["warn", text])
    span = [min(concs), max(concs)] if concs else None
    return dict(base, custom=True, original=base, points=points, flags=flags, alt=None, rsq=None,
                slope=f["slope"] if ok else NAN, icpt=f["icpt"] if ok else NAN, fitR2=f["r2"] if ok else None,
                usedRange=span if ok else None,
                label=f"{js_str(span[0])}-{js_str(span[1])}" if span else "–", count=len(sel))


def active(st, drug):
    """지금 화면에 쓰는 검량선(선택한 IS의 검량선에 임시 검량점 선택을 적용한 것)."""
    return with_picks(st, curve_of(drug, st.is_pref))


def toggle_point(st, drug, i):
    it = active(st, drug)
    base = it["original"] if it.get("custom") else it
    if not 0 <= i < len(base["points"]) or not can_pick(base["points"][i]):
        return
    key = pick_key(base)
    now = set(st.picks[key] if key in st.picks else used_indexes(base))
    if i not in now and is_zero_point(base["points"][i]):
        return  # 0인 점은 해제만 할 수 있다
    now.symmetric_difference_update({i})
    st.picks[key] = sorted(now)
    if st.picks[key] == used_indexes(base):  # 원래 선택과 같아지면 임시 선택이 아니다
        del st.picks[key]


def reset_points(st, drug):
    """그 약물의 두 IS 검량선의 임시 선택을 모두 되돌린다(보고 있지 않은 IS의 선택이 남지 않게)."""
    for kind in IS_TITLE:
        st.picks.pop(f"{drug['name']}|{kind}", None)


# ---------------------------------------------------------------- 입력
# 아래의 IS 관련 규칙은 이전 검체의 값이 섞이지 않게 하려고 전용 창에만 둔 것이다(원래 화면에는 없다)
def change_is(st, key, text, before):
    """IS Area 입력. before는 이번에 IS 칸을 고치기 전의 값이다.
    값이 있었는데 달라지면 검체가 바뀌었을 수 있으므로, 지금 고치는 IS 값만 남기고 다른 입력을 모두 지운다.
    비어 있던 칸에 처음 입력할 때는 지우지 않는다."""
    previous = str(st.is_map.get(key, "")).strip(JS_SPACE)
    st.is_map[key] = text
    st.removed_is.discard(key)
    before, new = before.strip(JS_SPACE), text.strip(JS_SPACE)
    if not before and previous and not new.startswith(previous):
        # 처음 입력하던 칸이라도, 뒤에 이어 치는 것이 아니라 지우거나 바꾸면 '값이 있던 IS를 고친 것'으로 본다
        before = previous
    if not before or new == before:
        return
    st.confirmed, st.both_confirmed = set(), None  # 확인은 다시 받는다
    st.picks_removed = st.picks_removed or bool(st.picks)  # 이전 검체에서 바꿔 둔 임시 검량선으로 새 검체를 계산하지 않는다
    st.picks = {}
    # 이전 검체의 희석배수도 남기지 않는다. 안내는 새 IS 값을 한 글자씩 입력하는 동안에도 유지한다
    st.dilution_reset = st.dilution_reset or st.dilution.strip(JS_SPACE) != DEFAULT_DILUTION
    st.dilution = DEFAULT_DILUTION
    st.dilution_touched = False
    # IS 버튼 선택은 유지한다(고치는 칸이 숨겨지지 않게). 대신 사용자가 IS 버튼을 눌러 확인할 때까지 알린다
    st.is_kept_note = st.is_kept_note or st.is_pref != "trimi"
    st.cleared |= {name for name, value in st.areas.items() if str(value).strip(JS_SPACE)}
    st.removed_is |= {k for k, value in st.is_map.items() if k != key and str(value).strip(JS_SPACE)}
    st.areas, st.is_map = {}, {key: text}


def is_title(key):
    return {"IS(trimi)": "Trimipramine-d3 IS", "IS(desi)": "Desipramine-d3 IS"}.get(
        key, f"{key.split(':', 1)[-1]} 전용 IS")


def cleared_note(st, current):
    """입력값을 지운 사실을 알리는 문구. 없으면 ''."""
    filled = {name for name, value in st.areas.items() if str(value).strip(JS_SPACE)}
    pending = st.cleared - filled  # 아직 다시 입력하지 않은 약물
    # 지운 값을 모두 다시 입력해 새 값으로 작업하고 있으면 안내를 거둔다
    keep_is = (f"검량선 IS 선택은 {IS_TITLE[st.is_pref]}로 유지되어 있습니다. 이 검체의 IS가 {IS_TITLE[st.is_pref]}이면 "
               f"[{IS_TITLE[st.is_pref]}] 버튼을 한 번 눌러 확인하십시오(그 IS의 검량선이 없는 약물에서는 버튼이 비활성이니 "
               "있는 약물에서 누르십시오). 기본(Trimipramine-d3) 검체이면 [입력값 모두 지우기]를 누르고 값을 다시 입력하십시오.")
    if not pending and (filled or not (st.removed_is or st.picks_removed or st.dilution_reset)):
        # 입력을 모두 다시 채웠어도, 되돌린 희석배수와 유지된 IS 선택은 사용자가 확인하기 전까지 알린다
        extra = []
        if st.dilution_reset:
            extra.append(f"! 희석배수를 기본값({DEFAULT_DILUTION})으로 되돌렸습니다. 이 검체의 희석배수를 확인하고 희석배수 칸에 "
                         "입력하십시오.")
        if st.is_kept_note:
            extra.append("! " + keep_is)
        return " ".join(extra)
    out = ["! IS Area가 바뀌어, 지금 고치는 IS 값만 남기고 다른 입력을 모두 지웠습니다."]
    if st.removed_is:
        out.append(f"함께 지운 IS: {', '.join(sorted(map(is_title, st.removed_is)))}.")
    if st.picks_removed:
        out.append("임시로 바꿨던 검량점 선택도 원래대로 되돌렸습니다.")
    if st.dilution_reset:
        out.append(f"희석배수도 기본값({DEFAULT_DILUTION})으로 되돌렸습니다. 이 검체의 희석배수를 확인하십시오.")
    if current in pending:
        out.append("이 약물의 이전 Peak Area도 지웠습니다.")
    if pending:
        names = sorted(pending, key=str.casefold)
        out.append(f"Peak Area를 다시 입력하지 않은 약물 {len(names)}개: {', '.join(names[:8])}"
                   f"{' 외' if len(names) > 8 else ''}.")
    if st.is_kept_note:
        out.append(keep_is)
    out.append("지금 검체의 값을 입력하십시오.")
    return " ".join(out)


def both_is(st):
    """Trimipramine-d3와 Desipramine-d3 IS 값이 모두 있으면 (Trimi 값, Desi 값), 아니면 None."""
    values = tuple(str(st.is_map.get(k, "")).strip(JS_SPACE) for k in ("IS(trimi)", "IS(desi)"))
    return values if all(values) else None


def can_confirm_both(st):
    """두 값이 모두 쓸 수 있는 숫자일 때만 확인할 수 있다. 읽는 중이나 읽기 오류일 때는 확인하지 않는다."""
    values = both_is(st)
    if not needs_both_confirm(st) or st.stale:
        return False
    return all((number := parse_num(v)) is not None and number > 0 for v in values)


def needs_both_confirm(st):
    """두 IS 중 하나는 이전 검체의 값일 수 있다. 확인은 확인한 시점의 두 값에만 유효하다."""
    values = both_is(st)
    return values is not None and st.both_confirmed != values


def parse_num(text):
    """빈칸은 None, 형식 오류는 NaN."""
    s = str(text).strip(JS_SPACE)
    if not s:
        return None
    if re.fullmatch(r"[1-9][0-9]{0,2}(,[0-9]{3})+(\.[0-9]+)?", s):
        s = s.replace(",", "")
    if not re.fullmatch(r"([0-9]+(\.[0-9]*)?|\.[0-9]+)([eE][+-]?[0-9]+)?", s):
        return NAN
    v = float(s)
    return v if math.isfinite(v) else NAN


def input_problems(st, it):
    raw_is = str(st.is_map.get(is_key(it), "")).strip(JS_SPACE)
    raw_a = str(st.areas.get(it["name"], "")).strip(JS_SPACE)
    if not raw_is and not raw_a:
        return []  # 아직 아무것도 입력하지 않음
    is_, a = parse_num(raw_is), parse_num(raw_a)
    out = []
    form = "숫자 형식이 잘못되었습니다. 소수점은 마침표(.)를 쓰고 쉼표는 천 단위(예: 2,470,000)에만 쓰십시오."
    if is_ is None:
        out.append("IS Area가 비어 있습니다. 이 검체의 IS 면적을 입력하십시오.")
    elif math.isnan(is_):
        out.append(f"IS Area의 {form}")
    elif is_ == 0:
        out.append("IS Area가 0입니다. IS가 검출되지 않았으므로 주입·IS 첨가를 확인하고 재분석하십시오.")
    if a is None:
        out.append("Peak Area가 비어 있습니다. 이 약물의 분석물 면적을 입력하십시오.")
    elif math.isnan(a):
        out.append(f"Peak Area의 {form}")
    elif a == 0:
        out.append("Peak Area가 0입니다. 분석물 피크가 없으므로 검량식으로 농도를 계산할 수 없습니다. "
                   "검출 여부는 크로마토그램으로 판단하십시오.")
    return out


def round15(x):
    """JavaScript의 Number(x.toPrecision(15)): 유효숫자 15자리로 반올림한다(가운데 값은 절댓값이 큰 쪽)."""
    if x == 0 or not math.isfinite(x):
        return x
    d = Decimal(x)
    with localcontext() as context:
        context.prec = 400
        return float(d.quantize(Decimal(1).scaleb(d.adjusted() - 14), rounding=ROUND_HALF_UP))


def dilution_of(st):
    """(희석배수, 문제 문구). 쓸 수 있으면 문제 문구는 None."""
    v = parse_num(st.dilution)
    if v is None:
        return None, "희석배수가 비어 있습니다. 희석하지 않았으면 1을 입력하십시오."
    if "," in str(st.dilution):  # 천 단위 쉼표를 쓰는 면적 입력과 달리 희석배수는 소수점 쉼표(1,5)와 구별할 수 없다
        return None, "희석배수에는 쉼표를 쓸 수 없습니다. 소수점은 마침표(.)를 쓰고 1500처럼 쉼표 없이 입력하십시오."
    if math.isnan(v):
        return None, "희석배수의 숫자 형식이 잘못되었습니다. 소수점은 마침표(.)를 쓰십시오."
    if not v > 0:
        return None, "희석배수는 0보다 커야 합니다. 희석하지 않았으면 1을 입력하십시오."
    if v > MAX_DILUTION:
        return None, f"희석배수가 너무 큽니다. {MAX_DILUTION:,}배 이하로 입력하십시오."
    if v < MIN_DILUTION:
        return None, "희석배수가 너무 작습니다. 0.000001 이상으로 입력하십시오."
    return v, None


def sample(st, it):
    """(Peak Ratio, 측정 농도, 희석배수를 곱한 최종 농도) 사전. 계산할 수 없으면 None.
    측정 농도는 검량선으로 구한 값이며 검량 범위 확인에 쓰고, 최종 농도는 결과와 참고농도 판정에 쓴다."""
    is_ = parse_num(st.is_map.get(is_key(it), ""))
    a = parse_num(st.areas.get(it["name"], ""))
    if is_ is None or not is_ > 0 or a is None or not a > 0 or not it["slope"] > 0:
        return None
    ratio = a / is_  # 엑셀과 동일: ((Peak/IS) - 절편) / 기울기
    conc = (ratio - it["icpt"]) / it["slope"]
    dil = dilution_of(st)[0]
    final = None
    if dil is not None:
        # 곱셈의 부동소수점 오차(0.7×3 = 2.0999999999999996)로 경계값 판정이 달라지지 않게 유효숫자 15자리로 정리한다.
        # 희석하지 않을 때(×1)는 측정 농도 그대로다.
        final = conc if dil == 1 else round15(conc * dil)
        if not math.isfinite(final) or (final == 0 and conc != 0):
            final = None
    return dict(ratio=ratio, conc=conc, final=final)


# ---------------------------------------------------------------- 참고 혈중농도
def parse_ref(text):
    """'0.02-0.05', '9.6' → [lo, hi] / 해석 불가면 None. * 표시는 뜻이 확인되지 않아 원문 확인."""
    if text is None or re.search(r";|\(|\*", text):
        return None
    v = [js_number(x) for x in text.split("-")]
    return [v[0], v[-1]] if len(v) <= 2 and all(math.isfinite(n) and n > 0 for n in v) else None


def judge(text, c):
    if text is None or re.fullmatch(r"N/?D", text.strip(JS_SPACE), re.IGNORECASE):
        return dict(state="자료 없음")
    r = parse_ref(text)
    if not r or r[0] > r[1]:
        return dict(state="자동 판정 불가 (원문 확인)")
    if c is None:
        return dict(state="입력 대기")
    if r[0] == r[1]:
        return dict(state="보고값 미만" if c < r[0] else "보고값 이상", point=True)
    if c < r[0]:
        return dict(state="범위 미만")
    if c > r[1]:
        return dict(state="범위 초과")
    return {"state": "범위 안", "in": True}


def summary(it, c):
    res = [judge(t, c) for t in it["ref"]]
    parts, below, unread = [], [], []
    for i in (2, 1, 0):  # 치사 → 독성 → 치료 순으로 알린다
        r, n = res[i], REF_NAMES[i]
        if r.get("in"):
            parts.append(f"{n}농도 범위에 해당")
        elif r["state"] == "범위 초과":
            parts.append(f"{n}농도 범위 상한({js_str(parse_ref(it['ref'][i])[1])}) 초과")
        elif r["state"] == "보고값 이상":
            parts.append(f"{n} 보고값({it['ref'][i]}) 이상")
        elif r["state"] in ("범위 미만", "보고값 미만"):
            below.insert(0, n)
        elif r["state"].startswith("자동"):
            unread.insert(0, n)
    if not parts:
        parts.append(f"{'·'.join(below)} 참고값보다 낮음" if below else "자동 비교할 수 있는 참고농도가 없습니다")
    if unread:
        parts.append(f"{'·'.join(unread)}농도는 원문 확인 필요")
    return res, " · ".join(parts)


# ---------------------------------------------------------------- 사용 불가
def domain(it):
    return list(it["usedRange"]) if it["usedRange"] else [js_number(v) for v in it["label"].split("-")]


def judge_range(it):
    """판정에 쓰는 구간: Cal Range 표기와 계수를 만든 표준점 구간이 겹치는 부분."""
    if it.get("custom"):  # 임시 검량선: 선택한 점의 구간
        return it["usedRange"] if it["usedRange"] and it["usedRange"][0] < it["usedRange"][1] else None
    m = [js_number(x) for x in it["label"].split("-")]
    if not it["usedRange"] or len(m) != 2 or not all(math.isfinite(v) and v > 0 for v in m):
        return None
    lo, hi = max(m[0], it["usedRange"][0]), min(m[1], it["usedRange"][1])
    return [lo, hi] if lo < hi else None


def range_problem(it, s):
    """판정 구간 밖이면 ('below'|'above', 사유 문구), 아니면 None. problems()와 outside_ref()가 같은 값을 쓴다."""
    r = judge_range(it)
    if not (s and r and s["conc"] > 0):
        return None
    if s["conc"] < r[0] * (1 - 1e-9):
        return "below", f"판정 구간 하한 {js_str(r[0])} mg/L 미만입니다. 검량 범위 밖의 값입니다."
    if s["conc"] > r[1] * (1 + 1e-9):
        return "above", (f"판정 구간 상한 {js_str(r[1])} mg/L 초과입니다. 고농도일 수 있으므로 "
                         "실험실 절차(희석 재분석 등)로 확인하십시오.")
    return None


def ref_fmt(v):
    """참고 농도는 소수점 3자리까지. 0보다 크고 0.0005 미만(3자리로 0이 되는 값)은 '<0.001', 1e9 이상은 지수 표기."""
    if not math.isfinite(v):
        return "–"
    if abs(v) >= 1e9:
        return f"{v:.3e}"
    return "<0.001" if 0 < v < 0.0005 else to_fixed(v, 3)


def outside_ref(bad, s, dil, dtag, it):
    """사용 불가 사유가 '검량 범위 밖' 하나뿐일 때, 화면에 참고용으로 보여줄 농도. 아니면 None.
    보고·판정에는 쓰지 않는다(결과 칸과 판정은 그대로 막혀 있다). 희석배수를 곱한 최종 농도를 쓴다."""
    rp = range_problem(it, s)
    if not rp or dil is None or s["final"] is None or bad != [rp[1]]:
        return None
    # 범위 판정은 희석 전 측정 농도 기준이므로, 희석했을 때는 측정 농도도 함께 적는다
    mult = f"(측정 농도 {ref_fmt(s['conc'])} mg/L × 희석배수 {js_str(dil)}{dtag} 적용) · " if dil != 1 else ""
    temp = "⚠ 임시 검량선(저장 안 됨) · " if it.get("custom") else ""
    value, note = ref_fmt(s["final"]), f"{temp}{mult}보고·판정에 사용 금지"
    return dict(side=rp[0], final=s["final"], conc=s["conc"], value=value, note=note,
                text=f"참고용 {value} mg/L · ⛔ 검량점 바깥 · {note}")


def problems(st, it):
    """결과를 사용하면 안 되는 이유. 하나라도 있으면 농도와 판정을 결과로 보여주지 않는다."""
    out = []
    if st.stale:
        out.append(st.stale)
    if it["kind"] != st.is_pref:
        want, have = IS_TITLE[st.is_pref], IS_TITLE[it["kind"]]
        pressed = f"지금 선택은 아직 {want}입니다(버튼의 눌린 모양은 표시 중인 검량선을 뜻합니다)."
        warn = f"이 선택은 다음 약물에도 유지되며 그 IS의 검량선이 없는 약물은 사용할 수 없으니, 다음 약물에서 IS 선택을 다시 확인하십시오."
        if it["istd"] is None:
            out.append(f"{want} 검량선이 없어, 엑셀에 IS 표기가 없는 검량선이 [{have}] 버튼 자리에 표시되어 있습니다. {pressed} "
                       f"이 검량선이 검체의 IS와 같은 것으로 만든 것이 맞을 때만 위의 [{have}] 버튼을 눌러 선택을 바꾼 뒤 "
                       f"아래 확인 버튼을 누르십시오. {warn}")
        else:
            out.append(f"{want} 검량선이 없어 {have} 검량선이 표시되어 있습니다. {pressed} 검체를 {have}(으)로 분석한 것이 "
                       f"맞으면 위의 [{have}] 버튼을 직접 눌러 선택을 바꾸십시오. {warn}")
    out += [f"검량선 확인 필요: {f[1]}" for f in it["flags"] if f[0] == "bad"]
    if needs_both_confirm(st):
        trimi, desi = both_is(st)
        usable = all((number := parse_num(v)) is not None and number > 0 for v in (trimi, desi))
        out.append(f"IS Area가 두 가지 모두 입력되어 있습니다 (Trimipramine-d3 {trimi} · Desipramine-d3 {desi}). "
                   "하나라도 이전 검체의 값이면 [입력값 모두 지우기]를 누르십시오. "
                   + ("두 값 중 0이거나 숫자가 아닌 값이 있어 확인할 수 없습니다." if not usable else
                      "엑셀을 정상적으로 읽은 뒤에 두 값을 확인할 수 있습니다." if st.stale else
                      "두 값이 모두 이 검체의 것이 맞을 때만 아래 확인 버튼을 누르십시오."))
    if needs_confirm(st, it) and it["kind"] == st.is_pref:
        out.append("이 검량선은 IS 표기가 없습니다. 검량선과 검체의 IS가 같은 것을 확인한 뒤 "
                   + ("엑셀을 정상적으로 읽은 뒤에 확인할 수 있습니다. " if st.stale else "아래 확인 버튼을 누르십시오. ")
                   + "확인할 수 없으면 결과를 사용하지 마십시오.")
    r = judge_range(it)
    if not r and not it.get("custom"):
        out.append("판정 구간을 정할 수 없습니다. Cal Range 표기와 검량선의 표준점 구간을 확인하십시오.")
    if not r and it.get("custom") and it["slope"] > 0:
        out.append("선택한 점의 농도 구간이 없어 판정할 수 없습니다.")
    out += input_problems(st, it)
    dil, dil_problem = dilution_of(st)
    if dil_problem:
        out.append(dil_problem)
    s = sample(st, it)
    if s and not math.isfinite(s["conc"]):
        out.append("계산 농도가 유한한 수가 아닙니다. 입력한 면적이 지나치게 크거나 작은지 확인하십시오.")
    if s and dil is not None and s["final"] is None and math.isfinite(s["conc"]):
        out.append("희석배수를 곱한 농도가 너무 크거나 작아서 계산할 수 없습니다. 입력한 면적과 희석배수를 확인하십시오.")
    if it.get("custom") and not it["slope"] > 0:
        return out
    if s and r:
        rp = range_problem(it, s)
        if not s["conc"] > 0:
            out.append("계산 농도가 0 이하입니다 (Peak Ratio가 절편 이하). 이 검량선으로는 정량할 수 없습니다.")
        elif rp:
            out.append(rp[1])
    return out


def position(it, s):
    if not s:
        return ""
    if s["conc"] <= 0:
        return "검량선 위치: 계산 농도가 0 이하입니다 (Peak Ratio가 절편 이하)."
    # 농도가 빈 점은 원래 화면(JavaScript)의 계산처럼 0으로 본다
    xs = [p["conc"] if p["conc"] is not None else 0 for p in it["points"] if p["used"] and not p["noArea"]]
    if not xs:
        return "검량선 위치: 사용한 표준점을 확인할 수 없습니다."
    lo, hi, c = min(xs), max(xs), s["conc"]
    if c < lo:
        return f"검량선 위치: 최저 표준점 {js_str(lo)} mg/L 아래 (외삽)"
    if c > hi:
        return f"검량선 위치: 최고 표준점 {js_str(hi)} mg/L 위 (외삽)"
    same = next((x for x in xs if abs(x - c) <= x * 1e-9), None)
    if same is not None:
        return f"검량선 위치: {js_str(same)} mg/L 표준점"
    return (f"검량선 위치: 표준점 {js_str(max(x for x in xs if x < c))} mg/L 와 "
            f"{js_str(min(x for x in xs if x > c))} mg/L 사이")


# ---------------------------------------------------------------- 화면에 보여줄 문구
def equation(it):
    if it.get("custom"):
        if not math.isfinite(it["slope"]):
            return f"⚠ 임시 검량선 (저장 안 됨)  ·  계산할 수 없음 (선택 {it['count']}점)"
        return (f"⚠ 임시 검량선 (저장 안 됨)  ·  y = {fmt(it['slope'])}·x {'−' if it['icpt'] < 0 else '+'} "
                f"{fmt(abs(it['icpt']))}  ·  R² {to_fixed(it['fitR2'], 4)}  ·  선택 {it['count']}점, 구간 {it['label']}"
                f"  ·  {it['istd'] or 'IS 표기 없음'}")
    sign = "−" if it["icpt"] < 0 else "+"
    r2 = to_fixed(it["fitR2"], 4) if it["fitR2"] is not None else "재현 불가"
    rsq = to_fixed(it["rsq"], 4) if it["rsq"] is not None else "–"
    origin = it.get("origin") or f"Calibration_Final {it['row']}행"
    return (f"y = {fmt(it['slope'])}·x {sign} {fmt(abs(it['icpt']))}  ·  R² {r2} (엑셀 RSQ {rsq})  ·  "
            f"Cal Range 표기 {it['label']}  ·  {it['istd'] or 'IS 표기 없음'}  ·  {origin}")


def table_rows(it):
    """[(사용, 표준 농도, Peak Ratio, 역산농도, 오차, 비고)]"""
    out = []
    for p in it["points"]:
        back = None if p["ratio"] is None or not it["slope"] > 0 else (p["ratio"] - it["icpt"]) / it["slope"]
        bias = None if back is None or p["conc"] is None or not p["conc"] > 0 else (back / p["conc"] - 1) * 100
        note = ["사용" if p["used"] else "제외", "✖ Peak Area 없음" if p["noArea"] else "",
                "▲ ±20% 초과" if p["used"] and bias is not None and abs(bias) > 20 else ""]
        out.append((bool(p["used"]), js_str(p["conc"]), fmt(p["ratio"]), fmt(back),
                    "–" if bias is None else to_fixed(bias, 1), " · ".join(x for x in note if x)))
    return out


def view_model(st, drug):
    """한 약물 화면의 모든 글자를 만든다. 화면은 이 값을 그대로 보여준다."""
    it = active(st, drug)
    has = curves_of(drug)
    s, bad, rng = sample(st, it), problems(st, it), judge_range(it)
    dil = dilution_of(st)[0]
    # 사용자가 확인하지 않은 기본값이 적용되고 있으면 결과 곳곳에 '(기본값)'을 붙인다
    default = dil is not None and st.dilution.strip(JS_SPACE) == DEFAULT_DILUTION and not st.dilution_touched
    dtag = "(기본값)" if default else ""

    # 입력과 결과
    is_v = parse_num(st.is_map.get(is_key(it), ""))
    a_v = parse_num(st.areas.get(it["name"], ""))
    typed = bool(input_problems(st, it))
    if bad:
        result, note = "⛔ 사용 불가", f"사유 {len(bad)}건 — 아래 빨간 상자를 확인하십시오"
    elif s:
        result = fmt(s["final"])
        diluted = f"측정 농도 {fmt(s['conc'])} mg/L × 희석배수 {js_str(dil)}{dtag} · " if dil != 1 else ""
        inside = "✓ 측정 농도가 판정 구간 안" if dil != 1 else "✓ 판정 구간 안"
        note = (f"{'⚠ 임시 검량선(저장 안 됨) · ' if it.get('custom') else ''}{diluted}Peak Ratio {fmt(s['ratio'])} · "
                f"{inside} ({js_str(rng[0])}-{js_str(rng[1])} mg/L)")
    else:
        result, note = "–", "IS Area와 Peak Area를 입력하면 계산합니다"
    block_calc = (f"Peak Ratio {fmt(s['ratio'])} · 계산값 {fmt(s['conc'])} mg/L"
                  f"{f' (희석배수 {js_str(dil)}{dtag} 적용 전)' if dil not in (None, 1) else ''} (원인 확인용. 보고·판정에 사용 금지)"
                  if bad and s else "")

    # 판정
    noref = all(v is None for v in it["ref"])
    c = s["final"] if s and not bad else None  # 사용 불가면 어떤 범위에도 검체를 표시하지 않는다(희석배수를 곱한 최종 농도)
    res, text = summary(it, c)
    verdict = "IS Area와 Peak Area를 입력하면 판정합니다"
    if bad:
        verdict = "⛔ 판정하지 않습니다. 위의 사용 불가 사유를 확인하십시오."
    elif c is not None:
        tag = f"[검량선 IS: {IS_TITLE[it['kind']] if it['istd'] else '표기 없음'}] " \
            + (f"[희석배수 ×{js_str(dil)}{dtag} 적용] " if dil != 1 else "")
        verdict = ("⚠ 임시 검량선 결과 · " if it.get("custom") else "") + tag + f"{fmt(c)} mg/L → " \
            + ("이 약물은 참고농도 자료가 없습니다" if noref else text)
        if not it["istd"]:
            verdict += " (! IS 표기가 없는 검량선: 사용자가 IS 일치를 확인함)"
        if it["flags"]:
            verdict += " (! 이 검량선의 주의 항목을 함께 확인하십시오)"
    pos = position(it, s) + (" — 위치 참고용이며 결과로 사용할 수 없습니다" if s and bad else "")
    tiles = []
    for i, n in enumerate(REF_NAMES):
        state = "판정 보류" if bad and res[i]["state"] != "자료 없음" else res[i]["state"]
        over = i > 0 and state in ("범위 초과", "보고값 이상")
        mark = "● " if state == "범위 안" else "▲ " if over else ""
        tiles.append(dict(title=f"{n}농도 (mg/L): {it['ref'][i] if it['ref'][i] is not None else '–'}",
                          state=mark + state, kind="in" if state == "범위 안" else "over" if over else ""))

    # 지금 안 보는 IS 검량선의 경고
    other_kind = "desi" if it["kind"] == "trimi" else "trimi"
    other = curve_of(drug, other_kind) if has[other_kind] else None
    other_note = None
    if other and other["flags"]:
        what = "확인 필요" if level(other) == "bad" else "주의"
        other_note = (f"{SYM[level(other)]} {IS_TITLE[other_kind]} 검량선의 {what} 사항",
                      f"(지금 보는 {IS_TITLE[it['kind']]} 검량선에는 해당하지 않습니다. "
                      f"[{IS_TITLE[other_kind]}] 버튼을 누르면 그 검량선을 볼 수 있습니다)",
                      [f[1] for f in other["flags"]])

    chips = [dict(index=i, label=js_str(p["conc"]) + (" (0)" if is_zero_point(p) else ""), pressed=bool(p["used"]),
                  enabled=can_pick(p) and (bool(p["used"]) or not is_zero_point(p)),
                  title="면적 또는 비율이 0인 점" if is_zero_point(p) else "")
             for i, p in enumerate(it["points"])]
    original, original_text, selected_text = it.get("original"), "", ""
    if original:
        o = original
        original_text = (f"원래: y = {fmt(o['slope'])}·x {'−' if o['icpt'] < 0 else '+'} {fmt(abs(o['icpt']))} · "
                         f"R² {to_fixed(o['fitR2'], 4) if o['fitR2'] is not None else '재현 불가'} · "
                         f"점 {len(used_indexes(o))}개")
        selected_text = ("선택: " + (
            f"y = {fmt(it['slope'])}·x {'−' if it['icpt'] < 0 else '+'} {fmt(abs(it['icpt']))} · "
            f"R² {to_fixed(it['fitR2'], 4)} · 점 {it['count']}개 · 판정 구간 {it['label']} mg/L"
            if math.isfinite(it["slope"]) else f"계산할 수 없음 (점 {it['count']}개)"))

    return dict(
        curve=it, sample=s, problems=bad, name=it["name"], meta=equation(it), dilution=dil, isStatus=is_status(drug),
        dilutionInvalid=dilution_of(st)[1] is not None, dilutionText=st.dilution, dilutionDefault=default,
        custom=bool(original), chips=chips, customOriginal=original_text, customSelected=selected_text,
        buttons={k: dict(enabled=bool(has[k]), pressed=it["kind"] == k) for k in ("trimi", "desi")},
        isNote="Desipramine-d3 검량선 없음 (1-full 파일을 가져오면 추가됩니다)" if not has["desi"]
        else "Trimipramine-d3 검량선 없음" if not has["trimi"] else "",
        isLabel=f"{IS_TITLE[it['kind']]} Area" if it["istd"] else "IS Area (IS 표기 없음: 이 약물 전용)",
        isInvalid=typed and not (is_v is not None and is_v > 0),
        areaInvalid=typed and not (a_v is not None and a_v > 0),
        result=result, resultNote=note, blockCalc=block_calc, needsConfirm=bool(bad) and needs_confirm(st, it) and it["kind"] == st.is_pref,
        needsBothConfirm=can_confirm_both(st),
        flags=[("✖ 확인 필요" if f[0] == "bad" else "! 주의", f[1], f[0]) for f in it["flags"]],
        otherNote=other_note, verdict=verdict, position=pos, tiles=tiles, concForRef=c, outside=outside_ref(bad, s, dil, dtag, it),
        refSource=f"참고농도 출처: {it['refSource']}" if it.get("refSource") else "",
        table=table_rows(it))


# ---------------------------------------------------------------- 그래프 보조
def make_scale(lo, hi, a, b, log):
    t = math.log10 if log else float
    t0, t1 = t(lo), t(hi)
    return lambda v: a + (t(v) - t0) / (t1 - t0) * (b - a)


def ticks(lo, hi, log):
    out = []
    if log:
        for e in range(math.floor(math.log10(lo)), math.ceil(math.log10(hi)) + 1):
            v = 10.0 ** e
            if lo * .999 <= v <= hi * 1.001:
                out.append(float(f"{v:.0e}"))
        return out
    raw = (hi - lo) / 6
    if not raw > 0:
        return out
    p = 10.0 ** math.floor(math.log10(raw))
    step = next((m * p for m in (1, 2, 2.5, 5, 10) if m * p >= raw), None)
    if not p > 0 or not step:  # 0에 아주 가까운 범위는 눈금 간격을 만들 수 없다
        return out
    v = math.ceil(lo / step) * step
    while v <= hi + step * 1e-6:
        out.append(float(f"{v:.10g}"))
        v += step
    return out


# ---------------------------------------------------------------- 다시 읽기
def _rounded(v):
    """저장할 때 생기는 부동소수점 끝자리 차이는 변경으로 보지 않는다."""
    if isinstance(v, float):
        return float(f"{v:.10g}")
    if isinstance(v, int) and not isinstance(v, bool):
        return float(v)
    if isinstance(v, (list, tuple)):
        return [_rounded(x) for x in v]
    return v


def signature(data):
    out = {}
    for it in data["items"]:
        d = it["desi"]
        points = lambda c: [[p["conc"], p["ratio"], p["used"]] for p in c["points"]]
        # 원래 화면보다 넓게 비교한다. Cal Range 표기, IS 표기, 확인 필요·주의 사유는 판정에 영향을 준다
        extra = lambda c: [c["usedRange"], c["label"], c["istd"], c["flags"]]
        out[it["name"]] = json.dumps(_rounded([it["slope"], it["icpt"], it["ref"], extra(it), points(it),
                                               [d["slope"], d["icpt"], extra(d), points(d)] if d else None]))
    return out


def excel_key(data):
    """바뀌면 입력값을 버린다. 작은 변경도 놓치지 않도록 반올림하지 않는다."""
    number = lambda v: float(v) if isinstance(v, int) and not isinstance(v, bool) else v
    return json.dumps([data["sourceId"], number(data["isArea"]),
                       [[i["name"], number(i["area"])] for i in data["items"]]])


def is_layout(data):
    """약물마다 어떤 IS 검량선이 있고 어떤 IS 표기인지. 바뀌면 입력값이 다른 IS의 값과 계산될 수 있다."""
    return [[it["name"], it["istd"], bool(it["desi"]),
             [[kind, curve_of(it, kind)["istd"]] for kind, has in curves_of(it).items() if has]]
            for it in data["items"]]


def changed_names(before, after):
    old, new = signature(before), signature(after)
    return [n for n in dict.fromkeys(list(new) + list(old)) if new.get(n) != old.get(n)]
