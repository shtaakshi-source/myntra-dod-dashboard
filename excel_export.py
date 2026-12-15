"""Builds the downloadable SKU daily Excel for one month (called by update_dashboard.py)."""
from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "Arial"
GREEN_FILL = PatternFill("solid", fgColor="DCF1E4")
RED_FILL = PatternFill("solid", fgColor="F9E0DC")
HEAD_FILL = PatternFill("solid", fgColor="1C2230")
TOTAL_FILL = PatternFill("solid", fgColor="ECEDEA")
THIN = Side(style="thin", color="DADDD5")
FIRST_ROW = 7          # first SKU row (row 6 = totals, row 5 = headers)


def _f(bold=False, color="1C2230", size=10, italic=False):
    return Font(name=FONT, bold=bold, color=color, size=size, italic=italic)


def write_sku_excel(m: dict, path: Path) -> None:
    days = [date.fromisoformat(d) for d in m["days"]]
    elapsed = sum(1 for r in m["daily"] if r["actual"] is not None)
    wb = Workbook()
    wb.remove(wb.active)
    for kind in ("units", "revenue"):
        _sheet(wb, m, days, elapsed, kind)
    wb.calculation.fullCalcOnLoad = True
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def _sheet(wb, m, days, elapsed, kind):
    rev = kind == "revenue"
    ws = wb.create_sheet("SKU daily revenue" if rev else "SKU daily units")
    key = "r" if rev else "u"

    fixed = ["NH SKU", "Style IDs", "Variant", "Category",
             "Month plan ₹" if rev else "Month plan units",
             "Planned ₹/day" if rev else "Planned DRR",
             "Prev month DRR (units)"]
    n_fixed = len(fixed)
    day_cols = [n_fixed + 1 + i for i in range(len(days))]
    c_mtd = day_cols[-1] + 1
    c_drr, c_vs, c_pom = c_mtd + 1, c_mtd + 2, c_mtd + 3
    last_col = c_pom
    col = get_column_letter
    PLAN, MONTH = col(6), col(5)

    # ---- info block
    ws["A1"] = f"Myntra SKU daily {'revenue (₹, final amount)' if rev else 'units'} – {m['label']}"
    ws["A1"].font = _f(True, size=14)
    ws["A2"] = (f"Data through {m['dataThrough'] or '–'}. Actuals exclude cancelled, RTO, lost and returned lines. "
                f"Green = at or above {'planned ₹/day' if rev else 'planned DRR'}, red = below.")
    ws["A2"].font = _f(color="626A7C", italic=True)
    ws["A3"] = "Days of data"
    ws["A3"].font = _f(True)
    ws["C3"] = elapsed
    ws["C3"].font = _f(True, color="0000FF")
    ws["D3"] = "Used for MTD DRR. Filled from the sales report; change only to test a scenario."
    ws["D3"].font = _f(color="626A7C", italic=True)
    ELAPSED = "$C$3"

    # ---- headers
    headers = fixed + [d.strftime("%d %a") for d in days] + \
        ["MTD ₹" if rev else "MTD units", "MTD ₹/day" if rev else "MTD DRR", "DRR vs plan", "% of month plan"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(5, i, h)
        c.font = _f(True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[5].height = 32

    # ---- SKU rows
    skus = sorted(m["skus"], key=lambda s: -((s["planRev"] if rev else s["plan"]) or -1))
    last_row = FIRST_ROW + len(skus) - 1
    for r_i, s in enumerate(skus, start=FIRST_ROW):
        vals = [s["sku"], ", ".join(map(str, s.get("styles") or [])), s["name"], s["cat"],
                s["planAmt"] if rev else s["planUnits"],
                s["planRev"] if rev else s["plan"],
                s["prevDrr"]]
        for c_i, v in enumerate(vals, start=1):
            ws.cell(r_i, c_i, v)
        for c_i, v in zip(day_cols, s[key]):
            if v is not None:
                ws.cell(r_i, c_i, v)
        first, last = col(day_cols[0]), col(day_cols[-1])
        ws.cell(r_i, c_mtd, f"=SUM({first}{r_i}:{last}{r_i})")
        ws.cell(r_i, c_drr, f"=IF({ELAPSED}>0,{col(c_mtd)}{r_i}/{ELAPSED},\"\")")
        ws.cell(r_i, c_vs, f"=IF(AND(ISNUMBER({PLAN}{r_i}),{PLAN}{r_i}>0,ISNUMBER({col(c_drr)}{r_i})),{col(c_drr)}{r_i}/{PLAN}{r_i},\"\")")
        ws.cell(r_i, c_pom, f"=IF(AND(ISNUMBER({MONTH}{r_i}),{MONTH}{r_i}>0),{col(c_mtd)}{r_i}/{MONTH}{r_i},\"\")")

    # ---- totals row (SUBTOTAL ignores rows hidden by a filter)
    t = FIRST_ROW - 1
    ws.cell(t, 1, "Total (visible rows)")
    for c_i in [5, 6, 7] + day_cols + [c_mtd]:
        L = col(c_i)
        if c_i in day_cols and days[c_i - day_cols[0]].isoformat() > (m["dataThrough"] or ""):
            continue
        ws.cell(t, c_i, f"=SUBTOTAL(109,{L}{FIRST_ROW}:{L}{last_row})")
    ws.cell(t, c_drr, f"=IF({ELAPSED}>0,{col(c_mtd)}{t}/{ELAPSED},\"\")")
    ws.cell(t, c_vs, f"=IF({PLAN}{t}>0,{col(c_drr)}{t}/{PLAN}{t},\"\")")
    ws.cell(t, c_pom, f"=IF({MONTH}{t}>0,{col(c_mtd)}{t}/{MONTH}{t},\"\")")
    for c_i in range(1, last_col + 1):
        ws.cell(t, c_i).fill = TOTAL_FILL
        ws.cell(t, c_i).font = _f(True)

    # ---- formats
    num = '#,##0;-#,##0;0' if rev else '#,##0;-#,##0;0'
    for row in ws.iter_rows(min_row=t, max_row=last_row, max_col=last_col):
        for c in row:
            if c.row != t:
                c.font = _f()
            c.border = Border(bottom=THIN)
            if c.column in (5, c_mtd) or c.column in day_cols:
                c.number_format = num
                c.alignment = Alignment(horizontal="center") if c.column in day_cols else Alignment()
            elif c.column in (6, 7, c_drr):
                c.number_format = '#,##0' if rev and c.column in (6, c_drr) else '#,##0.0'
            elif c.column in (c_vs, c_pom):
                c.number_format = '0%'

    # ---- colour rules (live: they recolour if you edit a plan or a value)
    rng = f"{col(day_cols[0])}{t}:{col(day_cols[-1])}{last_row}"
    a = f"{col(day_cols[0])}{t}"
    p = f"${PLAN}{t}"
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f"AND(ISNUMBER({a}),ISNUMBER({p}),{a}>={p},NOT(AND({p}=0,{a}=0)))"],
        fill=GREEN_FILL, font=Font(name=FONT, color="17804F", bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f"AND(ISNUMBER({a}),ISNUMBER({p}),{a}<{p})"],
        fill=RED_FILL, font=Font(name=FONT, color="C23A2C", bold=True)))
    vs = f"{col(c_vs)}{t}:{col(c_vs)}{last_row}"
    ws.conditional_formatting.add(vs, FormulaRule(formula=[f"AND(ISNUMBER({col(c_vs)}{t}),{col(c_vs)}{t}>=1)"],
                                                  font=Font(name=FONT, color="17804F", bold=True)))
    ws.conditional_formatting.add(vs, FormulaRule(formula=[f"AND(ISNUMBER({col(c_vs)}{t}),{col(c_vs)}{t}<1)"],
                                                  font=Font(name=FONT, color="C23A2C", bold=True)))

    # ---- layout
    widths = {1: 20, 2: 14, 3: 38, 4: 18, 5: 12, 6: 11, 7: 11}
    for c_i in range(1, last_col + 1):
        ws.column_dimensions[col(c_i)].width = widths.get(c_i, 13 if rev else 8)
    for c_i in (c_mtd, c_drr, c_vs, c_pom):
        ws.column_dimensions[col(c_i)].width = 12
    ws.freeze_panes = f"{col(5)}{FIRST_ROW}"
    ws.auto_filter.ref = f"A5:{col(last_col)}{last_row}"


def write_sjit_excel(m: dict, path: Path) -> None:
    """SJIT share by NH SKU and day: FBM orders / total orders (net of cancellations and returns)."""
    days = [date.fromisoformat(d) for d in m["days"]]
    through = m["dataThrough"] or ""
    shown = [i for i, d in enumerate(days) if d.isoformat() <= through]
    skus = []
    for s in m["skus"]:
        t = sum(s["u"][i] or 0 for i in shown if s["f"][i] is not None)
        if t > 0 or s["inPlan"]:
            skus.append((s, t))
    skus.sort(key=lambda x: -x[1])
    n = len(skus)
    first, last = FIRST_ROW, FIRST_ROW + n - 1
    col = get_column_letter
    N_FIXED = 4                                   # NH SKU, Style IDs, Variant, Category
    day_cols = [N_FIXED + 1 + k for k in range(len(shown))]

    wb = Workbook()
    share = wb.active
    share.title = "SJIT share"
    fbm_ws = wb.create_sheet("FBM orders")
    tot_ws = wb.create_sheet("Total orders")

    def header(ws, title, extra):
        ws["A1"] = title
        ws["A1"].font = _f(True, size=14)
        ws["A2"] = (f"{m['label']}, data through {through or '–'}. FBM = fulfilled from Myntra warehouses (po_type FBM). "
                    "Net orders: cancelled, RTO, lost and returned lines removed.")
        ws["A2"].font = _f(color="626A7C", italic=True)
        heads = ["NH SKU", "Style IDs", "Variant", "Category"] + extra + [days[i].strftime("%d %a") for i in shown]
        for i, h in enumerate(heads, start=1):
            c = ws.cell(5, i, h)
            c.font = _f(True, color="FFFFFF")
            c.fill = HEAD_FILL
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[5].height = 32
        for c_i, w in {1: 20, 2: 14, 3: 38, 4: 18}.items():
            ws.column_dimensions[col(c_i)].width = w
        ws.freeze_panes = f"{col(N_FIXED + 1 + len(extra))}{FIRST_ROW}"

    def fixed(ws, r, s):
        for c_i, v in enumerate([s["sku"], ", ".join(map(str, s.get("styles") or [])), s["name"], s["cat"]], start=1):
            ws.cell(r, c_i, v).font = _f()

    # ---- raw count sheets
    for ws, key, title in ((fbm_ws, "f", "FBM (SJIT) orders by SKU and day"), (tot_ws, "u", "Total net orders by SKU and day")):
        header(ws, title, ["MTD"])
        mtd = N_FIXED + 1
        dcols = [mtd + 1 + k for k in range(len(shown))]
        for r, (s, _) in enumerate(skus, start=first):
            fixed(ws, r, s)
            for c_i, i in zip(dcols, shown):
                v = s[key][i] if s["f"][i] is not None else None
                if v is not None:
                    ws.cell(r, c_i, v)
            if dcols:
                ws.cell(r, mtd, f"=SUM({col(dcols[0])}{r}:{col(dcols[-1])}{r})")
        t = first - 1
        ws.cell(t, 1, "Total")
        for c_i in [mtd] + dcols:
            ws.cell(t, c_i, f"=SUM({col(c_i)}{first}:{col(c_i)}{last})")
        for c_i in range(1, (dcols[-1] if dcols else mtd) + 1):
            ws.cell(t, c_i).fill = TOTAL_FILL
            ws.cell(t, c_i).font = _f(True)
            ws.column_dimensions[col(c_i)].width = ws.column_dimensions[col(c_i)].width if c_i <= N_FIXED else 8
        for row in ws.iter_rows(min_row=t, max_row=last, min_col=mtd, max_col=(dcols[-1] if dcols else mtd)):
            for c in row:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center")
        ws.auto_filter.ref = f"A5:{col(dcols[-1] if dcols else mtd)}{last}"

    # ---- share sheet: formulas over the two count sheets
    header(share, "SJIT share by SKU and day", ["MTD orders", "FBM", "PPMP", "SJIT share"])
    c_ord, c_fbm, c_ppmp, c_sh = 5, 6, 7, 8
    sdays = [c_sh + 1 + k for k in range(len(shown))]
    src = lambda k: col(N_FIXED + 2 + k)          # day k's column on the count sheets
    for r, (s, _) in enumerate(skus, start=first):
        fixed(share, r, s)
        share.cell(r, c_ord, f"='Total orders'!E{r}")
        share.cell(r, c_fbm, f"='FBM orders'!E{r}")
        share.cell(r, c_ppmp, f"={col(c_ord)}{r}-{col(c_fbm)}{r}")
        share.cell(r, c_sh, f"=IF({col(c_ord)}{r}>0,{col(c_fbm)}{r}/{col(c_ord)}{r},\"\")")
        for k, c_i in enumerate(sdays):
            L = src(k)
            share.cell(r, c_i, f"=IF(N('Total orders'!{L}{r})>0,'FBM orders'!{L}{r}/'Total orders'!{L}{r},\"\")")
    t = first - 1
    share.cell(t, 1, "All SKUs")
    share.cell(t, c_ord, f"='Total orders'!E{t}")
    share.cell(t, c_fbm, f"='FBM orders'!E{t}")
    share.cell(t, c_ppmp, f"={col(c_ord)}{t}-{col(c_fbm)}{t}")
    share.cell(t, c_sh, f"=IF({col(c_ord)}{t}>0,{col(c_fbm)}{t}/{col(c_ord)}{t},\"\")")
    for k, c_i in enumerate(sdays):
        L = src(k)
        share.cell(t, c_i, f"=IF('Total orders'!{L}{t}>0,'FBM orders'!{L}{t}/'Total orders'!{L}{t},\"\")")
    last_col = sdays[-1] if sdays else c_sh
    for c_i in range(1, last_col + 1):
        share.cell(t, c_i).fill = TOTAL_FILL
        share.cell(t, c_i).font = _f(True)
        if c_i > N_FIXED:
            share.column_dimensions[col(c_i)].width = 9
    for row in share.iter_rows(min_row=t, max_row=last, min_col=c_ord, max_col=last_col):
        for c in row:
            c.number_format = "0%" if c.column >= c_sh else "#,##0"
            c.alignment = Alignment(horizontal="center")
            c.border = Border(bottom=THIN)
    from openpyxl.formatting.rule import ColorScaleRule
    share.conditional_formatting.add(f"{col(c_sh)}{t}:{col(last_col)}{last}",
                                     ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                    end_type="num", end_value=1, end_color="8FA8D8"))
    share.cell(3, 1, "Blank cell = no orders that day. Darker = more fulfilled from Myntra warehouses. "
                     "Filters on this sheet don't change the totals row.").font = _f(color="626A7C", italic=True)
    share.auto_filter.ref = f"A5:{col(last_col)}{last}"
    wb.calculation.fullCalcOnLoad = True
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
