"""Myntra Now (Mnow) tab: quick-commerce sales from Mnow dark stores.

Mnow orders are SJIT (po_type FBM) orders shipped from Mnow dark stores, so they are already
inside the Seller Orders Report. The tab counts them from the report itself, so total, SJIT
and Mnow are on the same basis (net of cancellations / RTO / lost / returns):

    Mnow units  = report lines whose warehouse id is a Type = Mnow row in inputs/warehouses.csv
                  (data/sales_wh/YYYY-MM.csv, saved on every sales run)

Myntra's own Mnow sales file (sale_raw_data.csv: date, style_id, city, qty, gmv ...) is optional:
    inputs/mnow_reports/*.csv  ->  data/mnow/YYYY-MM.csv
It adds Mnow GMV, a reconciliation against the orders report (to prove the units are not extra
sales), and the days the orders report hasn't reached yet.
"""
from __future__ import annotations

from datetime import date
from pathlib import Path

import pandas as pd

from inventory import SALES_WH_DIR, load_warehouses

ROOT = Path(__file__).resolve().parent
MNOW_REPORTS_DIR = ROOT / "inputs" / "mnow_reports"
MNOW_DIR = ROOT / "data" / "mnow"
# Myntra's Mnow file spells some cities differently from inputs/warehouses.csv
CITY_ALIASES = {"Bangalore": "Bengaluru", "Banglore": "Bengaluru", "Gurgaon": "Gurugram", "Calcutta": "Kolkata",
                "Bombay": "Mumbai", "New Delhi": "Delhi"}


def log(msg: str) -> None:
    print(f"  {msg}")


def _mkey(d: date) -> str:
    return f"{d.year:04d}-{d.month:02d}"


# --------------------------------------------------------------------------- Mnow sales files -> data/mnow
def is_mnow_report(path: Path) -> bool:
    try:
        cols = {c.strip().lower() for c in pd.read_csv(path, nrows=0, encoding="utf-8-sig").columns}
    except Exception:
        return False
    return {"date", "style_id", "qty"} <= cols and ("po_type" in cols or "gmv (in rs.)" in cols)


def process_mnow_reports() -> None:
    """Every file in inputs/mnow_reports (oldest first; a newer file replaces the dates it covers)."""
    files = sorted((p for p in MNOW_REPORTS_DIR.glob("*.csv") if is_mnow_report(p)),
                   key=lambda p: p.stat().st_mtime) if MNOW_REPORTS_DIR.exists() else []
    if not files:
        return
    store: dict[str, pd.DataFrame] = {}
    for p in sorted(MNOW_DIR.glob("*.csv")) if MNOW_DIR.exists() else []:
        old = pd.read_csv(p)
        old["date"] = pd.to_datetime(old["date"]).dt.date
        store[p.stem] = old
    for p in files:
        df = pd.read_csv(p, encoding="utf-8-sig")
        df.columns = [c.strip().lower() for c in df.columns]
        gmv_col = next((c for c in df.columns if c.startswith("gmv")), None)
        df["date"] = pd.to_datetime(df["date"], errors="coerce").dt.date
        df["style_id"] = pd.to_numeric(df["style_id"], errors="coerce")
        df = df[df["date"].notna() & df["style_id"].notna()].copy()
        df["style_id"] = df["style_id"].astype("int64")
        df["qty"] = pd.to_numeric(df["qty"], errors="coerce").fillna(0)
        ret = pd.to_numeric(df.get("is_returned", 0), errors="coerce").fillna(0).clip(0, 1)
        df["net"] = df["qty"] * (1 - ret)
        df["gmv"] = pd.to_numeric(df[gmv_col], errors="coerce").fillna(0) if gmv_col else 0.0
        df["net_gmv"] = df["gmv"] * (1 - ret)
        df["city"] = (df["city"].astype(str).str.strip().str.title().replace(CITY_ALIASES)
                      if "city" in df.columns else "")
        g = (df.groupby(["date", "style_id", "city"], as_index=False)
               .agg(units=("qty", "sum"), net_units=("net", "sum"), gmv=("gmv", "sum"), net_gmv=("net_gmv", "sum")))
        covered = set(g["date"])
        for month in sorted({_mkey(d) for d in covered}):
            new = g[g["date"].map(_mkey) == month]
            old = store.get(month)
            if old is not None:
                old = old[~old["date"].isin(covered)]
                new = pd.concat([old, new], ignore_index=True)
            store[month] = new
        log(f"Mnow file {p.name}: {int(df['qty'].sum()):,} units, Rs {df['gmv'].sum():,.0f} GMV, "
            f"{min(covered)} to {max(covered)}")
    MNOW_DIR.mkdir(parents=True, exist_ok=True)
    for month, df in store.items():
        df.sort_values(["date", "style_id", "city"]).to_csv(MNOW_DIR / f"{month}.csv", index=False)


def _load_mnow_file_data(month: str) -> pd.DataFrame | None:
    p = MNOW_DIR / f"{month}.csv"
    if not p.exists():
        return None
    df = pd.read_csv(p)
    df["date"] = pd.to_datetime(df["date"]).dt.date
    return df


# --------------------------------------------------------------------------- dashboard payload
def build_mnow(month: str, days: list[date], through_d: date | None, to_key) -> tuple[dict | None, dict]:
    """Returns (month-level payload, {sku key: per-day fields}) for the Mnow tab.
    to_key maps a style id to the NH SKU key used on the other tabs."""
    wh = load_warehouses()
    mnow_ids = set(wh.index[wh["type"].str.lower().str.replace(" ", "") == "mnow"]) if len(wh) else set()
    path = SALES_WH_DIR / f"{month}.csv"
    rep = pd.read_csv(path, dtype={"warehouse_id": str}) if path.exists() else pd.DataFrame(
        columns=["date", "style_id", "warehouse_id", "units", "gross_units"])
    rep["date"] = pd.to_datetime(rep["date"]).dt.date
    wh_days = set(rep["date"])                         # days the orders report gave warehouse detail for
    mrep = rep[rep["warehouse_id"].astype(str).isin(mnow_ids)].copy()
    fdata = _load_mnow_file_data(month)
    if not mnow_ids or (not len(mrep) and fdata is None):
        return None, {}

    def known(d):
        return through_d is not None and d <= through_d and d in wh_days

    mrep["key"] = mrep["style_id"].map(to_key) if len(mrep) else []
    per_key: dict = {}
    if len(mrep):
        n = mrep.groupby(["key", "date"])["units"].sum()
        g = mrep.groupby(["key", "date"])["gross_units"].sum()
        for key in mrep["key"].unique():
            per_key[key] = {"mn": [(int(n.get((key, d), 0)) if known(d) else None) for d in days],
                            "mg": [(int(g.get((key, d), 0)) if known(d) else None) for d in days]}
    if fdata is not None and len(fdata):
        fdata = fdata.copy()
        fdata["key"] = fdata["style_id"].map(to_key)
        fu = fdata.groupby(["key", "date"])["units"].sum()
        fv = fdata.groupby(["key", "date"])["gmv"].sum()
        fdays = set(fdata["date"])
        for key in fdata["key"].unique():
            k = per_key.setdefault(key, {"mn": [None if not known(d) else 0 for d in days],
                                         "mg": [None if not known(d) else 0 for d in days]})
            k["fu"] = [(int(fu.get((key, d), 0)) if d in fdays else None) for d in days]
            k["fv"] = [(round(float(fv.get((key, d), 0)), 2) if d in fdays else None) for d in days]
    else:
        fdays = set()

    # ---- day level
    dn = mrep.groupby("date")["units"].sum() if len(mrep) else pd.Series(dtype=float)
    dg = mrep.groupby("date")["gross_units"].sum() if len(mrep) else pd.Series(dtype=float)
    if fdata is not None and len(fdata):
        fd_u = fdata.groupby("date")["units"].sum()
        fd_v = fdata.groupby("date")["gmv"].sum()
        # units in the Mnow file that the orders report also shows at a Mnow store (same style, same day)
        rep_sd = mrep.groupby(["date", "style_id"])["gross_units"].sum() if len(mrep) else pd.Series(dtype=float)
        file_sd = fdata.groupby(["date", "style_id"])["units"].sum()
        matched = {}
        for (d, sid), u in file_sd.items():
            if known(d):
                matched[d] = matched.get(d, 0) + min(u, rep_sd.get((d, sid), 0))
    else:
        fd_u = fd_v = pd.Series(dtype=float)
        matched = {}
    daily = []
    for d in days:
        daily.append({
            "date": d.isoformat(),
            "mn": int(dn.get(d, 0)) if known(d) else None,
            "mg": int(dg.get(d, 0)) if known(d) else None,
            "fu": int(fd_u.get(d, 0)) if d in fdays else None,
            "fv": round(float(fd_v.get(d, 0)), 2) if d in fdays else None,
            "match": int(matched.get(d, 0)) if (d in fdays and known(d)) else None,
        })

    # ---- city and store level (report basis, net)
    names = wh["name"].to_dict()
    cities = wh["city"].to_dict()
    mrep["city"] = mrep["warehouse_id"].map(lambda i: cities.get(i, "") or "Unknown")
    city_rows, store_rows = [], []
    if len(mrep):
        kept = mrep[mrep["date"].map(known)]
        for c, gdf in kept.groupby("city"):
            city_rows.append({"city": c, "n": int(gdf["units"].sum()), "g": int(gdf["gross_units"].sum()),
                              "stores": int(gdf.loc[gdf["units"] > 0, "warehouse_id"].nunique()),
                              "d": [int(gdf.loc[gdf["date"] == d, "units"].sum()) if known(d) else None for d in days]})
        for w, gdf in kept.groupby("warehouse_id"):
            store_rows.append({"id": w, "name": names.get(w, w), "city": cities.get(w, ""),
                               "n": int(gdf["units"].sum()), "skus": int(gdf.loc[gdf["units"] > 0, "style_id"].nunique())})
    if fdata is not None and len(fdata):
        fc = fdata.groupby("city")["units"].sum()
        for r in city_rows:
            r["fu"] = int(fc.get(r["city"], 0))
        for c in set(fc.index) - {r["city"] for r in city_rows}:
            city_rows.append({"city": c, "n": 0, "g": 0, "stores": 0, "d": [None] * len(days), "fu": int(fc[c])})
    city_rows.sort(key=lambda r: -(r["n"] or r.get("fu", 0)))
    store_rows.sort(key=lambda r: -r["n"])

    # ---- reconciliation summary
    recon = None
    if fdata is not None and len(fdata):
        comparable = [d for d in fdays if known(d)]
        f_cmp = int(fdata.loc[fdata["date"].isin(comparable), "units"].sum())
        r_cmp = int(mrep.loc[mrep["date"].isin(comparable), "gross_units"].sum()) if len(mrep) else 0
        m_cmp = int(sum(matched.get(d, 0) for d in comparable))
        later = sorted(d for d in fdays if not known(d))
        recon = {
            "from": min(fdays).isoformat(), "to": max(fdays).isoformat(),
            "compareFrom": min(comparable).isoformat() if comparable else None,
            "compareTo": max(comparable).isoformat() if comparable else None,
            "fileUnits": f_cmp, "reportUnits": r_cmp, "matched": m_cmp,
            "fileGmv": round(float(fdata["gmv"].sum()), 2),
            "fileOnlyDays": [d.isoformat() for d in later],
            "fileOnlyUnits": int(fdata.loc[fdata["date"].isin(later), "units"].sum()),
        }
        if comparable:
            log(f"Mnow {month}: {m_cmp} of {f_cmp} Mnow-file units ({m_cmp / f_cmp:.0%}) found in the orders report "
                f"at Mnow stores ({min(comparable)} to {max(comparable)})" if f_cmp else f"Mnow {month}: no units to compare")
    if len(mrep):
        tot = int(mrep.loc[mrep["date"].map(known), "units"].sum())
        log(f"Mnow {month}: {tot:,} net units from {mrep['warehouse_id'].nunique()} Mnow stores (orders report)")

    return ({"daily": daily, "cities": city_rows, "stores": store_rows, "recon": recon,
             "hasReport": bool(len(mrep)), "hasFile": fdata is not None and len(fdata) > 0,
             "nStores": len(mnow_ids)}, per_key)


# --------------------------------------------------------------------------- Excel download
def write_mnow_excel(m: dict, path: Path) -> None:
    """Mnow units by NH SKU and day, with Mnow as a share of the SKU's SJIT and total orders."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter as col

    from excel_export import FIRST_ROW, HEAD_FILL, TOTAL_FILL, _f

    days = [date.fromisoformat(d) for d in m["days"]]
    mn = m["mnow"]
    shown = [i for i, r in enumerate(mn["daily"]) if r["mn"] is not None]
    rows = []
    for s in m["skus"]:
        a = s.get("mn")
        if not a:
            continue
        mt = sum(a[i] or 0 for i in shown)
        sj = sum((s["f"][i] or 0) for i in shown if s["f"][i] is not None)
        tot = sum((s["u"][i] or 0) for i in shown)
        if mt or sum(v or 0 for v in s.get("fu") or []):
            rows.append((s, mt, sj, tot))
    rows.sort(key=lambda x: -x[1])
    wb = Workbook()

    def head(ws, title, heads, widths):
        ws["A1"] = title
        ws["A1"].font = _f(True, size=14)
        ws["A2"] = (f"{m['label']}, data through {m['dataThrough'] or '–'}. Mnow = net orders (cancelled, RTO, lost and "
                    "returned removed) shipped from Myntra Now dark stores in the Seller Orders Report; they are part of "
                    "SJIT (po_type FBM) and of total orders, not extra sales.")
        ws["A2"].font = _f(color="626A7C", italic=True)
        for i, h in enumerate(heads, start=1):
            c = ws.cell(5, i, h)
            c.font = _f(True, color="FFFFFF")
            c.fill = HEAD_FILL
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[col(i)].width = widths.get(i, 8)
        ws.row_dimensions[5].height = 32

    # ---- by SKU
    ws = wb.active
    ws.title = "Mnow by SKU"
    fixed = ["NH SKU", "Variant", "Category", "Mnow units", "SJIT units", "Total units", "Mnow % of SJIT", "Mnow % of total"]
    head(ws, "Mnow sales by SKU and day (units)", fixed + [days[i].strftime("%d %a") for i in shown],
         {1: 20, 2: 38, 3: 18, 4: 10, 5: 10, 6: 10, 7: 11, 8: 11})
    first, last = FIRST_ROW, FIRST_ROW + len(rows) - 1
    dc = [len(fixed) + 1 + k for k in range(len(shown))]
    for r, (s, mt, sj, tot) in enumerate(rows, start=first):
        for c_i, v in enumerate([s["sku"], s["name"], s["cat"]], start=1):
            ws.cell(r, c_i, v).font = _f()
        for c_i, i in zip(dc, shown):
            ws.cell(r, c_i, s["mn"][i])
        ws.cell(r, 4, f"=SUM({col(dc[0])}{r}:{col(dc[-1])}{r})" if dc else 0)
        ws.cell(r, 5, sj)
        ws.cell(r, 6, tot)
        ws.cell(r, 7, f'=IF(E{r}>0,D{r}/E{r},"")')
        ws.cell(r, 8, f'=IF(F{r}>0,D{r}/F{r},"")')
    t = first - 1
    ws.cell(t, 1, "Total")
    for c_i in [4, 5, 6] + dc:
        ws.cell(t, c_i, f"=SUM({col(c_i)}{first}:{col(c_i)}{max(last, first)})")
    ws.cell(t, 7, f'=IF(E{t}>0,D{t}/E{t},"")')
    ws.cell(t, 8, f'=IF(F{t}>0,D{t}/F{t},"")')
    end = dc[-1] if dc else 8
    for c_i in range(1, end + 1):
        ws.cell(t, c_i).fill = TOTAL_FILL
        ws.cell(t, c_i).font = _f(True)
    for row in ws.iter_rows(min_row=t, max_row=max(last, t), min_col=4, max_col=end):
        for c in row:
            c.number_format = "0.0%" if c.column in (7, 8) else "#,##0"
            c.alignment = Alignment(horizontal="center")
    ws.freeze_panes = f"D{FIRST_ROW}"
    ws.auto_filter.ref = f"A5:{col(end)}{max(last, first)}"

    # ---- by day
    wd = wb.create_sheet("Mnow by day")
    heads = ["Date", "Day", "Mnow units", "SJIT units", "Total units", "Mnow % of SJIT", "Mnow % of total"]
    if mn.get("hasFile"):
        heads += ["Mnow file units", "Mnow file GMV ₹", "File units found in orders report"]
    head(wd, "Mnow sales by day", heads, {1: 12, 2: 6, 3: 11, 4: 11, 5: 11, 6: 12, 7: 12, 8: 12, 9: 13, 10: 14})
    r = FIRST_ROW
    for i, (d, dr, mr) in enumerate(zip(days, m["daily"], mn["daily"])):
        if mr["mn"] is None and mr["fu"] is None:
            continue
        vals = [d, d.strftime("%a"), mr["mn"], dr.get("fbm"), dr.get("units")]
        for c_i, v in enumerate(vals, start=1):
            wd.cell(r, c_i, v)
        wd.cell(r, 1).number_format = "dd-mmm-yy"
        wd.cell(r, 6, f'=IF(AND(ISNUMBER(C{r}),D{r}>0),C{r}/D{r},"")')
        wd.cell(r, 7, f'=IF(AND(ISNUMBER(C{r}),E{r}>0),C{r}/E{r},"")')
        if mn.get("hasFile"):
            wd.cell(r, 8, mr["fu"])
            wd.cell(r, 9, mr["fv"])
            wd.cell(r, 10, mr["match"])
        r += 1
    last_d = r - 1
    t = FIRST_ROW - 1
    wd.cell(t, 1, "Total")
    sum_cols = [3, 4, 5] + ([8, 9, 10] if mn.get("hasFile") else [])
    for c_i in sum_cols:
        wd.cell(t, c_i, f"=SUM({col(c_i)}{FIRST_ROW}:{col(c_i)}{max(last_d, FIRST_ROW)})")
    # shares only over days that have Mnow data
    wd.cell(t, 6, f'=IFERROR(C{t}/SUMIFS(D{FIRST_ROW}:D{last_d},C{FIRST_ROW}:C{last_d},"<>"),"")')
    wd.cell(t, 7, f'=IFERROR(C{t}/SUMIFS(E{FIRST_ROW}:E{last_d},C{FIRST_ROW}:C{last_d},"<>"),"")')
    for c_i in range(1, len(heads) + 1):
        wd.cell(t, c_i).fill = TOTAL_FILL
        wd.cell(t, c_i).font = _f(True)
    for row in wd.iter_rows(min_row=t, max_row=max(last_d, t), min_col=3, max_col=len(heads)):
        for c in row:
            c.number_format = "0.0%" if c.column in (6, 7) else "#,##0"
    wd.freeze_panes = f"C{FIRST_ROW}"

    # ---- by city
    wc = wb.create_sheet("Mnow by city")
    ch = ["City", "Stores with sales", "Mnow units (net)", "All Mnow orders"] + (["Mnow file units"] if mn.get("hasFile") else [])
    head(wc, "Mnow sales by city", ch, {1: 16, 2: 12, 3: 12, 4: 12, 5: 12})
    for r, c in enumerate(mn["cities"], start=FIRST_ROW):
        vals = [c["city"], c["stores"], c["n"], c["g"]] + ([c.get("fu", 0)] if mn.get("hasFile") else [])
        for c_i, v in enumerate(vals, start=1):
            wc.cell(r, c_i, v)

    wb.calculation.fullCalcOnLoad = True
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
