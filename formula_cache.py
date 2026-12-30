# -*- coding: utf-8 -*-
"""openpyxl로 저장하면 수식의 '저장된 계산 결과'가 비워진다. 이 모듈은 저장한 파일에 결과를 다시 써넣는다.
이 통합 문서에서 쓰는 수식(SLOPE, INTERCEPT, RSQ, Result, Ion 2 예상값)은 직접 계산하고,
그 밖의 수식은 원래 파일과 수식이 같을 때 원래 결과를 옮긴다. Excel은 열 때 다시 계산한다."""
import io, math, re, zipfile
from xml.sax.saxutils import escape
import openpyxl

DIV0 = "#DIV/0!"
UNUSABLE = ("사용 불가: 면적 없음", "사용 불가: 면적 0 이하", "사용 불가: 계산 0 이하", "사용 불가: 확인 필요")
ION_ERROR = "Ion Ratio 확인 필요"
ION_CONFLICT = "사용 불가: ion 1·2 행의 Ion Ratio 불일치"
OLD_RESULT = re.compile(r'^=(?:IF\(G(\d+)="","",)?\(\(G(\d+)/\$H\$1\)-E(\d+)\)/D(\d+)\)?$')


def result_formula(r):
    """Calibration_Final의 Result: 면적이 없거나 0 이하이거나 계산값이 0 이하면 숫자 대신 이유를 보여준다."""
    value = f"((G{r}/$H$1)-E{r})/D{r}"
    return (f'=IF(TRIM($N{r}&"")<>"","{UNUSABLE[3]}",'
            f'IF(NOT(AND(ISNUMBER(G{r}),ISNUMBER($H$1))),"{UNUSABLE[0]}",'
            f'IF(OR(G{r}<=0,$H$1<=0),"{UNUSABLE[1]}",IF({value}<=0,"{UNUSABLE[2]}",{value}))))')


def ion_formula(r):
    """Ion 2 예상값: 면적이나 Ion Ratio가 없으면 0이 아니라 빈칸, Ion Ratio가 오류값이면 안내 문구."""
    return f'=IF(ISERROR(F{r}),"{ION_ERROR}",IF(OR(G{r}&""="",F{r}&""=""),"",G{r}*F{r}))'


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def evaluate(ws, ref, formula):
    """계산할 수 있으면 (True, 값), 모르는 수식이면 (False, None)."""
    m = re.match(r"^=(SLOPE|INTERCEPT|RSQ)\(\$?([A-Z]+)\$?(\d+):\$?[A-Z]+\$?(\d+),\$?([A-Z]+)\$?(\d+):\$?[A-Z]+\$?(\d+)\)$", formula)
    if m:
        kind, yc, y1, y2, xc, x1, x2 = m.groups()
        ys = [ws[f"{yc}{i}"].value for i in range(int(y1), int(y2) + 1)]
        xs = [ws[f"{xc}{i}"].value for i in range(int(x1), int(x2) + 1)]
        if any(isinstance(v, str) and v.startswith("=") for v in xs + ys) or len(xs) != len(ys):
            return False, None
        pts = [(x, y) for x, y in zip(xs, ys) if is_number(x) and is_number(y)]
        if len(pts) < 2:
            return True, DIV0
        n = len(pts)
        mx, my = sum(x for x, _ in pts) / n, sum(y for _, y in pts) / n
        sxx = sum((x - mx) ** 2 for x, _ in pts)
        syy = sum((y - my) ** 2 for _, y in pts)
        sxy = sum((x - mx) * (y - my) for x, y in pts)
        if not sxx or (kind == "RSQ" and not syy):
            return True, DIV0
        if kind == "SLOPE":
            return True, sxy / sxx
        if kind == "INTERCEPT":
            return True, my - sxy / sxx * mx
        return True, sxy * sxy / sxx / syy
    m = re.match(r'^=IF\(TRIM\(\$N(\d+)&""\)', formula)
    if m and formula == result_formula(int(m.group(1))):
        r = int(m.group(1))
        note = ws[f"N{r}"].value
        if note is not None and str(note).strip():
            return True, UNUSABLE[3]
        g, h, d, e = ws[f"G{r}"].value, ws["H1"].value, ws[f"D{r}"].value, ws[f"E{r}"].value
        if not (is_number(g) and is_number(h)):
            return True, UNUSABLE[0]
        if g <= 0 or h <= 0:
            return True, UNUSABLE[1]
        if not (is_number(d) and is_number(e)) or not d:
            return False, None
        v = (g / h - e) / d
        return True, v if v > 0 else UNUSABLE[2]
    m = re.match(r"^=IF\(ISERROR\(F(\d+)\)", formula)
    if m and formula == ion_formula(int(m.group(1))):
        r = int(m.group(1))
        g, f = ws[f"G{r}"].value, ws[f"F{r}"].value
        if isinstance(f, str) and f.startswith("#"):
            return True, ION_ERROR
        if g in (None, "") or f in (None, ""):
            return True, ""
        if is_number(g) and is_number(f):
            return True, g * f
        return False, None
    m = re.match(r'^=(?:IF\(G\d+="","",)?G(\d+)\*F(\d+)\)?$', formula)
    if m:
        r = int(m.group(1))
        g, f = ws[f"G{r}"].value, ws[f"F{m.group(2)}"].value
        if formula.startswith("=IF") and g in (None, ""):
            return True, ""
        for v in (g, f):
            if isinstance(v, str) and v.startswith("#"):
                return True, v
            if v is not None and not is_number(v):
                return False, None
        return True, (g or 0) * (f or 0)
    return False, None


def restore(path, original_bytes, progress=None):
    """path(저장 직후의 파일)에 수식 결과를 써넣는다. 채우지 못한 수식 셀 수를 돌려준다.
    progress(0~1)로 진행 정도를 알린다."""
    report = progress or (lambda fraction: None)
    wb = openpyxl.load_workbook(io.BytesIO(path.read_bytes()))
    report(0.25)
    before_f = openpyxl.load_workbook(io.BytesIO(original_bytes))
    report(0.5)
    before_v = openpyxl.load_workbook(io.BytesIO(original_bytes), data_only=True)
    report(0.75)
    sheets, missing = {}, 0
    for index, ws in enumerate(wb.worksheets, 1):
        values = {}
        for row in ws.iter_rows():
            for c in row:
                if not (isinstance(c.value, str) and c.value.startswith("=")):
                    continue
                ok, v = evaluate(ws, c.coordinate, c.value)
                if not ok and ws.title in before_f.sheetnames and before_f[ws.title][c.coordinate].value == c.value:
                    v = before_v[ws.title][c.coordinate].value
                    ok = v is not None
                if ok:
                    values[c.coordinate] = v
                else:
                    missing += 1
        sheets[f"xl/worksheets/sheet{index}.xml"] = values
    report(0.85)

    pattern = re.compile(r'<c r="([A-Z]+\d+)"([^>]*)>(<f>[^<]*</f>)(?:<v\s*/>|<v></v>|<v>[^<]*</v>)?</c>')

    def fill(values):
        def one(m):
            ref, attrs, f = m.group(1), re.sub(r'\s+t="[^"]*"', "", m.group(2)), m.group(3)
            if ref not in values:
                return m.group(0)
            v = values[ref]
            if is_number(v) and math.isfinite(v):
                return f'<c r="{ref}"{attrs}>{f}<v>{float(v)!r}</v></c>'
            text = str(v)
            kind = "e" if text.startswith("#") else "str"
            return f'<c r="{ref}"{attrs} t="{kind}">{f}<v>{escape(text)}</v></c>'
        return one

    source = io.BytesIO(path.read_bytes())
    target = io.BytesIO()
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in sheets:
                data = pattern.sub(fill(sheets[info.filename]), data.decode("utf-8")).encode("utf-8")
            zout.writestr(info, data)
    path.write_bytes(target.getvalue())
    return missing
