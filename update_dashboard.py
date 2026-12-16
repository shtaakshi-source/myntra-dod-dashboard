#!/usr/bin/env python3
"""
Myntra DOD sales dashboard - daily updater.

Usage
-----
    python update_dashboard.py                      # newest CSV in inputs/sales_reports/
    python update_dashboard.py path/to/report.csv   # a specific Myntra Seller Orders Report
    python update_dashboard.py --rebuild            # only rebuild the dashboard from saved data
    python update_dashboard.py --push               # ...and commit + push to GitHub afterwards

Myntra Now sales files (sale_raw_data.csv) go in inputs/mnow_reports/ and are read on every run.

What it does
------------
1. Reads the Myntra Seller Orders Report.
2. Adds a `units` column (1 per order line).
3. Keeps only lines where ALL of these are blank (drops cancellations, RTOs, lost, returns):
       cancellation reason id fk, cancellation reason, cancelled on,
       rto creation date, lost date, return creation date
4. Pivots: created-on date x style id -> units, sum(final amount).
5. Saves that into data/sales/YYYY-MM.csv (one file per month, kept forever).
   Dates covered by the new report replace the old numbers for those dates,
   so late cancellations/returns are picked up on every run.
6. Combines saved sales with the month's target + traffic phasing
   (inputs/targets/) and SKU plan (inputs/sku_plans/), and writes
   docs/index.html (the dashboard) plus CSV exports in data/exports/.
"""
from __future__ import annotations

import argparse
import calendar
import json
import re
import subprocess
import sys
from datetime import date, datetime, timezone, timedelta
from pathlib import Path

import pandas as pd

from excel_export import write_sjit_excel, write_sku_excel
from inventory import (build_inventory_payload, is_inventory_report, process_all_inventory_reports,
                       save_wh_sales)
from mnow import build_mnow, is_mnow_report, process_mnow_reports, write_mnow_excel

ROOT = Path(__file__).resolve().parent
REPORTS_DIR = ROOT / "inputs" / "sales_reports"
TARGETS_DIR = ROOT / "inputs" / "targets"
PLANS_DIR = ROOT / "inputs" / "sku_plans"
MAPPING_DIR = ROOT / "inputs" / "sku_mapping"
SALES_DIR = ROOT / "data" / "sales"
EXPORTS_DIR = ROOT / "data" / "exports"
META_FILE = ROOT / "data" / "meta.json"
LOG_FILE = ROOT / "data" / "update_log.csv"
TEMPLATE = ROOT / "dashboard_template.html"
OUTPUT_HTML = ROOT / "docs" / "index.html"

EXCLUDE_COLS = [
    "cancellation reason id fk",
    "cancellation reason",
    "cancelled on",
    "rto creation date",
    "lost date",
    "return creation date",
]
SJIT_COLS = ["fbm_units", "gross_units", "gross_fbm_units"]
IST = timezone(timedelta(hours=5, minutes=30))


# --------------------------------------------------------------------------- helpers
def log(msg: str) -> None:
    print(f"  {msg}")


def is_blank(series: pd.Series) -> pd.Series:
    return series.isna() | (series.astype(str).str.strip() == "")


def month_key(d: date) -> str:
    return f"{d.year:04d}-{d.month:02d}"


def month_days(month: str) -> list[date]:
    y, m = map(int, month.split("-"))
    return [date(y, m, d) for d in range(1, calendar.monthrange(y, m)[1] + 1)]


def load_meta() -> dict:
    if META_FILE.exists():
        return json.loads(META_FILE.read_text())
    return {"months": {}}


def save_meta(meta: dict) -> None:
    META_FILE.parent.mkdir(parents=True, exist_ok=True)
    META_FILE.write_text(json.dumps(meta, indent=2, sort_keys=True))


# --------------------------------------------------------------------------- step 1-4
def process_report(path: Path) -> tuple[pd.DataFrame, date, date]:
    """Clean a Seller Orders Report and pivot it to date x style."""
    print(f"\nReading {path.name}")
    df = pd.read_csv(path, dtype=str, keep_default_na=True)
    df.columns = [c.strip().lower() for c in df.columns]

    missing = [c for c in EXCLUDE_COLS + ["created on", "style id", "final amount"] if c not in df.columns]
    if missing:
        sys.exit(f"Report is missing expected columns: {missing}")

    total_lines = len(df)
    df["units"] = 1

    keep = pd.Series(True, index=df.index)
    for col in EXCLUDE_COLS:
        keep &= is_blank(df[col])
    clean = df[keep].copy()
    log(f"{total_lines:,} order lines -> {len(clean):,} kept after removing "
        f"cancelled / RTO / lost / returned ({total_lines - len(clean):,} removed)")

    # SJIT: po_type FBM = fulfilled from Myntra warehouses, PPMP = from our own.
    # Net = after removing cancellations/returns (same as sales); gross = every order line.
    df["kept"] = keep.astype(int)
    df["fbm"] = (df["po_type"].astype(str).str.strip().str.upper() == "FBM").astype(int) if "po_type" in df.columns else 0
    df["fbm_kept"] = df["fbm"] * df["kept"]
    df["date"] = pd.to_datetime(df["created on"], errors="coerce").dt.date
    df["amount_kept"] = pd.to_numeric(df["final amount"], errors="coerce").fillna(0.0) * df["kept"]
    df["style id"] = pd.to_numeric(df["style id"], errors="coerce")
    df = df[df["date"].notna() & df["style id"].notna()].copy()
    df["style id"] = df["style id"].astype("int64")
    clean = df[df["kept"] == 1]
    sku_col = "seller sku code" if "seller sku code" in df.columns else "style id"
    if "po_type" not in df.columns:
        log("NOTE: report has no po_type column - SJIT share will be blank for these dates")

    pivot = (
        df.groupby(["date", "style id"])
        .agg(units=("kept", "sum"),
             revenue=("amount_kept", "sum"),
             fbm_units=("fbm_kept", "sum"),
             gross_units=("units", "sum"),
             gross_fbm_units=("fbm", "sum"),
             seller_sku=(sku_col, lambda s: s.mode().iat[0] if len(s.mode()) else s.iat[0]),
             style_name=("style name", "first") if "style name" in df.columns else (sku_col, "first"),
             article_type=("article type", "first") if "article type" in df.columns else (sku_col, "first"))
        .reset_index()
        .rename(columns={"style id": "style_id"})
    )
    pivot["revenue"] = pivot["revenue"].round(2)

    # Which dates does this report fully cover? Prefer the range in the file name
    # (Myntra names it ..._YYYY-MM-DD_YYYY-MM-DD.csv); fall back to the data itself.
    dates = re.findall(r"(\d{4}-\d{2}-\d{2})", path.name)
    if len(dates) >= 2:
        start = datetime.strptime(dates[-2], "%Y-%m-%d").date()
        end = datetime.strptime(dates[-1], "%Y-%m-%d").date()
    else:
        start, end = min(pivot["date"]), max(pivot["date"])
    log(f"Report covers {start} to {end}")

    by_day = clean.groupby("date").agg(rev=("amount_kept", "sum"), units=("kept", "sum"), fbm=("fbm_kept", "sum"))
    for d, r in by_day.iterrows():
        log(f"{d}  Rs {r.rev:>12,.2f}   {int(r.units):>5} units   SJIT {r.fbm / r.units:>4.0%}")

    save_wh_sales(df, start, end)
    _append_log(path.name, total_lines, len(clean), start, end)
    return pivot, start, end


def _append_log(name, total, kept, start, end) -> None:
    row = pd.DataFrame([{
        "run_at": datetime.now(IST).strftime("%Y-%m-%d %H:%M"),
        "report": name, "lines_in_report": total, "lines_kept": kept,
        "from": start, "to": end,
    }])
    row.to_csv(LOG_FILE, mode="a", header=not LOG_FILE.exists(), index=False)


# --------------------------------------------------------------------------- step 5
def merge_into_store(pivot: pd.DataFrame, start: date, end: date) -> list[str]:
    """Replace the covered dates in each month file with the new numbers."""
    SALES_DIR.mkdir(parents=True, exist_ok=True)
    meta = load_meta()
    touched = []
    covered = pd.date_range(start, end).date
    months = sorted({month_key(d) for d in covered} | {month_key(d) for d in pivot["date"]})

    for month in months:
        path = SALES_DIR / f"{month}.csv"
        new = pivot[pivot["date"].map(month_key) == month]
        if path.exists():
            old = pd.read_csv(path, parse_dates=["date"])
            old["date"] = old["date"].dt.date
            replace = set(d for d in covered if month_key(d) == month) | set(new["date"])
            old = old[~old["date"].isin(replace)]
            merged = pd.concat([old, new], ignore_index=True)
        else:
            merged = new
        merged = merged.sort_values(["date", "style_id"])
        merged.to_csv(path, index=False)

        m = meta["months"].setdefault(month, {})
        month_end = [d for d in covered if month_key(d) == month]
        if month_end:
            last = max(month_end).isoformat()
            m["data_through"] = max(m.get("data_through", last), last)
        m["updated_at"] = datetime.now(IST).strftime("%d %b %Y, %I:%M %p IST")
        touched.append(month)
        log(f"Saved data/sales/{month}.csv ({len(merged):,} rows)")

    save_meta(meta)
    return touched


# --------------------------------------------------------------------------- step 6
TARGET_ALIASES = {
    "date": ["date"],
    "day": ["day", "weekday"],
    "event": ["event", "event name", "events"],
    "offer_type": ["offer type", "offer_type", "type", "offer"],
    "phasing": ["phasing", "pla phasing", "traffic phasing", "phasing %", "traffic", "phasing%"],
}


def _to_number(v) -> float | None:
    """'7,028,287' -> 7028287 ; '2.45%' -> 0.0245 ; 0.0245 -> 0.0245"""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    txt = str(v).strip().replace(",", "").replace("₹", "").replace("Rs", "").strip()
    if not txt:
        return None
    pct = txt.endswith("%")
    try:
        n = float(txt.rstrip("%").strip())
    except ValueError:
        return None
    return n / 100 if pct else n


def _parse_day(v, month: str) -> date | None:
    """Accepts 2026-12-01, 01-12-2026, 01/12/2026, 1-Dec-2026, 1-Dec-26, 1-Dec, 1 Dec, Excel dates."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.date()
    if isinstance(v, date):
        return v
    txt = str(v).strip()
    y = int(month[:4])
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%Y", "%d-%b-%y", "%d %b %Y", "%d %b %y",
                "%d-%B-%Y", "%d %B %Y", "%Y/%m/%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(txt, fmt).date()
        except ValueError:
            pass
    for fmt in ("%d-%b", "%d %b", "%b-%d", "%b %d", "%d-%B", "%d %B"):   # no year: take it from the file name
        try:
            return datetime.strptime(f"{txt} {y}", fmt + " %Y").date()
        except ValueError:
            pass
    return None


def load_monthly_targets() -> dict[str, float]:
    """Reads monthly_targets.csv line by line so a target typed as 7,028,287 still works."""
    out = {}
    path = TARGETS_DIR / "monthly_targets.csv"
    if not path.exists():
        return out
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        if "," not in line:
            continue
        month_txt, rest = line.split(",", 1)
        month_txt = month_txt.strip().strip('"')
        val = _to_number(rest.strip().strip('"'))
        if val is None:
            continue                                    # header line
        m = re.fullmatch(r"(\d{4})-(\d{1,2})", month_txt)
        if not m:
            try:                                        # Excel rewrites 2026-12 as Dec-26 / Dec-2026
                d = datetime.strptime(month_txt, "%b-%y") if len(month_txt) <= 6 else datetime.strptime(month_txt, "%b-%Y")
                month_txt = f"{d.year:04d}-{d.month:02d}"
            except ValueError:
                log(f"WARNING: monthly_targets.csv: can't read month '{month_txt}' - write it as 2026-12")
                continue
        else:
            month_txt = f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
        out[month_txt] = val
    return out


def load_targets(month: str) -> pd.DataFrame | None:
    path = TARGETS_DIR / f"{month}.csv"
    if not path.exists():
        return None
    t = pd.read_csv(path, dtype=str, encoding="utf-8-sig").dropna(how="all")
    rename = {}
    for col in t.columns:
        n = _norm(col)
        for std, names in TARGET_ALIASES.items():
            if n in {_norm(x) for x in names} and std not in rename.values():
                rename[col] = std
                break
    t = t.rename(columns=rename)
    if "phasing" not in t.columns:                      # any column with "phasing" in its name
        cand = [c for c in t.columns if "phas" in _norm(c)]
        if cand:
            t = t.rename(columns={cand[0]: "phasing"})
    missing = [c for c in ("date", "phasing") if c not in t.columns]
    if missing:
        sys.exit(f"{path.name}: can't find column(s) {missing}. Columns found: {list(t.columns)}")

    t["date"] = [_parse_day(v, month) for v in t["date"]]
    bad = t[t["date"].isna()]
    if len(bad):
        sys.exit(f"{path.name}: can't read these dates: {list(bad.index + 2)} (row numbers). Use 2026-12-01 or 1-Dec.")
    outside = [d for d in t["date"] if month_key(d) != month]
    if outside:
        sys.exit(f"{path.name}: {len(outside)} date(s) are not in {month}, e.g. {outside[0]}. "
                 f"Check the date column (Excel may have swapped day and month).")
    t["phasing"] = [(_to_number(v) or 0.0) for v in t["phasing"]]
    if t["phasing"].sum() > 1.5:                         # typed as 2.45 meaning 2.45 %
        t["phasing"] = t["phasing"] / 100
    for c in ("day", "event", "offer_type"):
        if c not in t.columns:
            t[c] = ""
        t[c] = t[c].fillna("").astype(str).str.strip()
    t = t.sort_values("date").reset_index(drop=True)
    n_days = len(month_days(month))
    if len(t) != n_days:
        log(f"NOTE: {path.name} has {len(t)} rows; {month} has {n_days} days")

    monthly = load_monthly_targets()
    if month not in monthly:
        log(f"WARNING: {month} has a phasing file but no row in monthly_targets.csv - skipping target")
        return None
    target = monthly[month]

    total = t["phasing"].sum()
    if abs(total - 1) > 0.001:
        log(f"NOTE: {month} phasing adds up to {total:.2%}, rescaling so the days sum to the monthly target")
    t["phasing_norm"] = t["phasing"] / total if total else 0
    t["dod_target"] = (t["phasing_norm"] * target).round(2)
    t["cum_target"] = t["dod_target"].cumsum().round(2)
    t.attrs["monthly_target"] = target
    return t


# Column names accepted in the plan / mapping files (case, spaces and underscores don't matter).
ALIASES = {
    "nh_sku": ["nh_sku", "nh sku", "nhsku", "sku", "nh_sku_code", "nh sku code", "sku code", "nh code",
               "product sku", "sku id", "nh sku id", "item sku"],
    "style_id": ["style_id", "style id", "styleid", "myntra style id"],
    "planned_units": ["planned_units", "units", "planned units", "plan units", "target units", "qty",
                      "quantity", "planned qty", "plan qty", "total units", "month units", "units plan"],
    "planned_amount": ["planned_amount", "final amount", "final_amount", "amount", "planned amount",
                       "plan amount", "planned final amount", "revenue", "target amount", "planned revenue",
                       "plan revenue", "gmv", "plan gmv", "planned gmv", "total revenue", "final amt", "revenue plan"],
    "planned_drr": ["planned_drr", "planned drr"],
    "prev_month_drr": ["prev_month_drr", "prev month drr", "oct drr", "previous drr"],
    "category": ["category"],
    "variant": ["variant", "name", "product name"],
    "sp": ["sp", "selling price"],
}


def _norm(c: str) -> str:
    return re.sub(r"[\s_]+", " ", str(c).strip().lower())


def _match(col) -> str | None:
    n = _norm(col)
    for std, names in ALIASES.items():
        if n in {_norm(x) for x in names}:
            return std
    return None


def _fuzzy(col) -> str | None:
    """Fallback when a header isn't an exact alias: 'NH SKU (Myntra)' -> nh_sku, 'Dec Units' -> planned_units."""
    n = _norm(col)
    if "style" in n and "id" in n:
        return "style_id"
    if "sku" in n and "seller" not in n:
        return "nh_sku"
    if "drr" in n:
        return None
    if "unit" in n or "qty" in n or "quantity" in n:
        return "planned_units"
    if any(w in n for w in ("amount", "revenue", "gmv", "amt")):
        return "planned_amount"
    return None


def _read_loose_csv(path: Path) -> pd.DataFrame:
    """Reads a hand-edited CSV: any encoding Notepad/Excel/PowerShell might use, rows with
    extra or missing commas, blank lines. Extra trailing cells are ignored."""
    import csv
    raw = path.read_bytes()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = raw.decode("utf-16")
    else:
        for enc in ("utf-8-sig", "cp1252"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
    delim = ";" if text.count(";") > text.count(",") else ","
    rows = [r for r in csv.reader(text.splitlines(), delimiter=delim) if any(c.strip() for c in r)]
    width = max((len(r) for r in rows), default=0)
    rows = [[c.strip() if c.strip() else None for c in r] + [None] * (width - len(r)) for r in rows]
    return pd.DataFrame(rows, dtype=object)


def read_table(path: Path) -> pd.DataFrame:
    """Reads a plan / mapping file. Finds the header row even if it isn't row 1, and in Excel
    files picks the first sheet that has an NH SKU column."""
    if path.suffix.lower() in (".xlsx", ".xls"):
        sheets = pd.read_excel(path, sheet_name=None, header=None)
    else:
        sheets = {"csv": _read_loose_csv(path)}
    for raw in sheets.values():
        raw = raw.dropna(how="all").dropna(axis=1, how="all")
        for i in range(min(15, len(raw))):
            row = raw.iloc[i]
            if any((_match(v) or _fuzzy(v)) == "nh_sku" for v in row if isinstance(v, str)):
                df = raw.iloc[i + 1:].copy()
                df.columns = [str(v).strip() if pd.notna(v) else f"col{j}" for j, v in enumerate(row)]
                rename, used = {}, set()
                for col in df.columns:                    # exact names first ...
                    std = _match(col)
                    if std and std not in used:
                        rename[col] = std; used.add(std)
                for col in df.columns:                    # ... then close-enough names
                    if col in rename:
                        continue
                    std = _fuzzy(col)
                    if std and std not in used:
                        rename[col] = std; used.add(std)
                df = df.rename(columns=rename).dropna(how="all")
                df.attrs["found_columns"] = list(row)
                return df.infer_objects()
    first = next(iter(sheets.values()))
    sys.exit(f"{path.name}: couldn't find an 'NH SKU' header in the first 15 rows of any sheet.\n"
             f"  First rows look like: {first.head(3).values.tolist()}")


def _month_file(folder: Path, month: str) -> Path | None:
    """This month's file in a folder (csv or xlsx), else the latest earlier one."""
    files = [p for p in folder.glob("*") if p.suffix.lower() in (".csv", ".xlsx", ".xls")
             and re.fullmatch(r"\d{4}-\d{2}", p.stem)]
    exact = [p for p in files if p.stem == month]
    if exact:
        return exact[0]
    earlier = sorted((p for p in files if p.stem < month), key=lambda p: p.stem)
    return earlier[-1] if earlier else None


CATEGORY_FILE = ROOT / "inputs" / "sku_categories.csv"


def load_category_lookup(month: str) -> dict[str, str]:
    """NH SKU -> category for SKUs that this month's plan doesn't categorise.
    Sources, weakest first (later ones win): every other month's plan file, then
    inputs/sku_categories.csv (your own list, always wins)."""
    out: dict[str, str] = {}
    others = sorted((p for p in PLANS_DIR.glob("*") if p.suffix.lower() in (".csv", ".xlsx", ".xls")
                     and re.fullmatch(r"\d{4}-\d{2}", p.stem) and p.stem != month),
                    key=lambda p: (abs(int(p.stem[:4]) * 12 + int(p.stem[5:]) - int(month[:4]) * 12 - int(month[5:])), p.stem),
                    reverse=True)                     # nearest month applied last, so it wins
    for path in others:
        try:
            t = read_table(path)
        except SystemExit:
            continue
        if {"nh_sku", "category"} <= set(t.columns):
            for r in t.dropna(subset=["nh_sku", "category"]).itertuples():
                if str(r.category).strip():
                    out[str(r.nh_sku).strip()] = str(r.category).strip()
    if CATEGORY_FILE.exists():
        try:
            t = read_table(CATEGORY_FILE)
        except SystemExit:
            t = pd.DataFrame()
        if {"nh_sku", "category"} <= set(t.columns):
            for r in t.dropna(subset=["nh_sku", "category"]).itertuples():
                if str(r.category).strip():
                    out[str(r.nh_sku).strip()] = str(r.category).strip()
        elif len(t):
            log(f"WARNING: {CATEGORY_FILE.name} needs 'NH SKU' and 'Category' columns")
    return out


def load_plan(month: str) -> tuple[pd.DataFrame | None, dict, str | None]:
    """
    Returns (plan indexed by nh_sku, {style_id: nh_sku}, plan month used).

    New format (Dec 2026 onwards):
      inputs/sku_plans/YYYY-MM.csv|xlsx    NH SKU, Units, Final Amount  (+ optional Category, Variant)
      inputs/sku_mapping/YYYY-MM.csv|xlsx  NH SKU, Style ID  (one row per style ID)
    Planned DRR = units / days in month; planned revenue per day = final amount / days in month.

    Old format (Nov 2026): one file with style_id, nh_sku, sp, category, variant, prev_month_drr, planned_drr.
    """
    path = _month_file(PLANS_DIR, month)
    if path is None:
        return None, {}, None
    plan = read_table(path)
    if "nh_sku" not in plan.columns:
        sys.exit(f"{path.name}: needs an 'NH SKU' column. Columns found: {plan.attrs.get('found_columns')}")
    plan["nh_sku"] = plan["nh_sku"].astype(str).str.strip()
    n_days = len(month_days(month))

    mapping: dict[int, str] = {}
    # Mappings accumulate: every mapping file up to this month is applied, oldest first,
    # so a later file only needs new or changed rows (it can also be a full list).
    map_files = sorted((p for p in MAPPING_DIR.glob("*") if p.suffix.lower() in (".csv", ".xlsx", ".xls")
                        and re.fullmatch(r"\d{4}-\d{2}", p.stem) and p.stem <= month),
                       key=lambda p: p.stem) if MAPPING_DIR.exists() else []
    # Style IDs listed inside earlier plan files (e.g. Nov 2026's plan) also count as mappings.
    for old_plan in sorted((p for p in PLANS_DIR.glob("*") if p.suffix.lower() in (".csv", ".xlsx", ".xls")
                            and re.fullmatch(r"\d{4}-\d{2}", p.stem) and p.stem < month), key=lambda p: p.stem):
        try:
            op = read_table(old_plan)
        except SystemExit:
            continue
        if {"nh_sku", "style_id"} <= set(op.columns):
            for r in op.dropna(subset=["nh_sku", "style_id"]).itertuples():
                try:
                    mapping[int(float(r.style_id))] = str(r.nh_sku).strip()
                except (TypeError, ValueError):
                    pass
    for map_path in map_files:
        mp = read_table(map_path)
        if not {"nh_sku", "style_id"} <= set(mp.columns):
            sys.exit(f"{map_path.name}: needs 'NH SKU' and 'Style ID' columns")
        mp = mp.dropna(subset=["nh_sku", "style_id"])
        for r in mp.itertuples():
            mapping[int(float(r.style_id))] = str(r.nh_sku).strip()
    if "style_id" in plan.columns:  # style IDs inside the plan file also count
        for r in plan.dropna(subset=["style_id"]).itertuples():
            mapping.setdefault(int(float(r.style_id)), r.nh_sku)

    if "planned_units" not in plan.columns and "planned_drr" not in plan.columns:
        sys.exit(f"{path.name}: can't find a units column (e.g. 'Units'). Columns found: {plan.attrs.get('found_columns')}")
    if "planned_units" in plan.columns:            # new format
        num = lambda c: pd.to_numeric(plan[c], errors="coerce") if c in plan.columns else pd.Series(0.0, index=plan.index)
        plan["planned_units"] = num("planned_units").fillna(0)
        plan["planned_amount"] = num("planned_amount").fillna(0)
        agg = {"planned_units": "sum", "planned_amount": "sum"}
        for c in ("category", "variant", "prev_month_drr"):
            if c in plan.columns:
                agg[c] = "first"
        plan = plan.groupby("nh_sku", sort=False).agg(agg)
        plan["planned_drr"] = plan["planned_units"] / n_days
        plan["planned_rev_drr"] = plan["planned_amount"] / n_days
        plan["sp"] = (plan["planned_amount"] / plan["planned_units"]).where(plan["planned_units"] > 0)
    else:                                          # old format
        plan["planned_drr"] = pd.to_numeric(plan.get("planned_drr"), errors="coerce").fillna(0)
        plan["sp"] = pd.to_numeric(plan.get("sp"), errors="coerce")
        plan = plan.drop_duplicates("nh_sku").set_index("nh_sku")
        plan["planned_units"] = plan["planned_drr"] * n_days
        plan["planned_rev_drr"] = plan["planned_drr"] * plan["sp"]
        plan["planned_amount"] = plan["planned_rev_drr"] * n_days

    for c in ("category", "variant", "prev_month_drr"):
        if c not in plan.columns:
            plan[c] = None
    unmapped = [s for s in plan.index if s not in set(mapping.values())]
    if unmapped:
        log(f"NOTE: {len(unmapped)} NH SKU(s) in the {path.stem} plan have no style ID mapping "
            f"and will show zero sales: {', '.join(unmapped[:8])}{' ...' if len(unmapped) > 8 else ''}")
    return plan, mapping, path.stem


def load_sales(month: str) -> pd.DataFrame:
    path = SALES_DIR / f"{month}.csv"
    if not path.exists():
        return pd.DataFrame(columns=["date", "style_id", "units", "revenue", "seller_sku", "style_name"] + SJIT_COLS)
    s = pd.read_csv(path, parse_dates=["date"])
    s["date"] = s["date"].dt.date
    for c in SJIT_COLS:          # data saved before the SJIT tab existed has no such columns
        if c not in s.columns:
            s[c] = float("nan")
    return s


def prev_month(month: str) -> str:
    y, m = map(int, month.split("-"))
    return f"{y - 1}-12" if m == 1 else f"{y:04d}-{m - 1:02d}"


def build_month(month: str, meta: dict) -> dict:
    days = month_days(month)
    sales = load_sales(month)
    targets = load_targets(month)
    plan, mapping, plan_month = load_plan(month)
    cat_lookup = load_category_lookup(month)
    info = meta["months"].get(month, {})
    through = info.get("data_through") or (max(sales["date"]).isoformat() if len(sales) else None)
    through_d = date.fromisoformat(through) if through else None

    # ---- day level
    daily = sales.groupby("date").agg(units=("units", "sum"), revenue=("revenue", "sum"))
    sj_daily = sales.groupby("date")[SJIT_COLS].sum(min_count=1)

    def sj(d, col):
        if through_d is None or d > through_d:
            return None
        if d not in sj_daily.index:
            return 0
        v = sj_daily.at[d, col]
        return None if pd.isna(v) else int(v)
    day_rows, cum_t, cum_a = [], 0.0, 0.0
    tmap = {r.date: r for r in targets.itertuples()} if targets is not None else {}
    for d in days:
        t = tmap.get(d)
        has_data = through_d is not None and d <= through_d
        actual = float(daily["revenue"].get(d, 0.0)) if has_data else None
        units = int(daily["units"].get(d, 0)) if has_data else None
        dod = float(t.dod_target) if t is not None else None
        if dod is not None:
            cum_t += dod
        if actual is not None:
            cum_a += actual
        day_rows.append({
            "date": d.isoformat(),
            "day": (t.day if t is not None and t.day else d.strftime("%a")),
            "event": t.event if t is not None else "",
            "offer": t.offer_type if t is not None else "",
            "phasing": float(t.phasing) if t is not None else None,
            "target": round(dod, 2) if dod is not None else None,
            "actual": round(actual, 2) if actual is not None else None,
            "units": units,
            "fbm": sj(d, "fbm_units"), "gross": sj(d, "gross_units"), "grossFbm": sj(d, "gross_fbm_units"),
            "cumTarget": round(cum_t, 2) if dod is not None else None,
            "cumActual": round(cum_a, 2) if actual is not None else None,
            "delta": round(cum_a - cum_t, 2) if (actual is not None and dod is not None) else None,
            "dayDelta": round(actual - dod, 2) if (actual is not None and dod is not None) else None,
        })

    # ---- SKU level (NH SKU = sum of all its style IDs)
    def to_sku(df: pd.DataFrame) -> pd.Series:
        return df["style_id"].map(lambda sid: mapping.get(int(sid), f"STYLE-{int(sid)}"))

    if len(sales):
        sales = sales.copy()
        sales["key"] = to_sku(sales)
    else:
        sales["key"] = []

    prev_sales = load_sales(prev_month(month))
    prev_days = prev_sales["date"].nunique() if len(prev_sales) else 0
    if prev_days:
        prev_sales["key"] = to_sku(prev_sales)
        prev_drr_calc = prev_sales.groupby("key")["units"].sum() / prev_days
    else:
        prev_drr_calc = pd.Series(dtype=float)

    units_pv = sales.pivot_table(index="key", columns="date", values="units", aggfunc="sum", fill_value=0)
    rev_pv = sales.pivot_table(index="key", columns="date", values="revenue", aggfunc="sum", fill_value=0)
    sj_pv = {c: sales.groupby(["key", "date"])[c].sum(min_count=1).unstack() if len(sales) else pd.DataFrame()
             for c in SJIT_COLS}

    def sj_series(key, col):
        pv = sj_pv[col]
        out = []
        for d in days:
            if through_d is None or d > through_d:
                out.append(None)
            elif key in pv.index and d in pv.columns:
                v = pv.at[key, d]
                out.append(None if pd.isna(v) else int(v))
            elif d in sj_daily.index and pd.isna(sj_daily.at[d, col]):
                out.append(None)    # that day was saved before SJIT tracking
            else:
                out.append(0)
        return out

    def sj_fields(key):
        return {"f": sj_series(key, "fbm_units"), "g": sj_series(key, "gross_units"),
                "gf": sj_series(key, "gross_fbm_units")}
    info_by_key = (sales.sort_values("units").drop_duplicates("key", keep="last").set_index("key")
                   if len(sales) else pd.DataFrame())
    styles_by_sku: dict[str, list[int]] = {}
    for sid, sku in mapping.items():
        styles_by_sku.setdefault(sku, []).append(sid)

    def series_for(key, pv, cast):
        out = []
        for d in days:
            if through_d is None or d > through_d:
                out.append(None)
            elif key in pv.index and d in pv.columns:
                out.append(cast(pv.at[key, d]))
            else:
                out.append(0)
        return out

    def from_sales(key, col, default=""):
        if len(info_by_key) and key in info_by_key.index and col in info_by_key.columns:
            v = info_by_key.at[key, col]
            return "" if pd.isna(v) else str(v)
        return default

    skus = []
    if plan is not None:
        for sku, r in plan.iterrows():
            prev = prev_drr_calc.get(sku, r.get("prev_month_drr"))
            skus.append({
                "_key": sku, "sku": sku, "styles": sorted(styles_by_sku.get(sku, [])),
                "sp": _num(r.get("sp")),
                "cat": str(r["category"]) if pd.notna(r.get("category")) and str(r.get("category")).strip() else cat_lookup.get(sku, "Uncategorised"),
                "name": str(r["variant"]) if pd.notna(r.get("variant")) and r.get("variant") else from_sales(sku, "style_name"),
                "prevDrr": _num(prev, 2),
                "plan": _num(r["planned_drr"], 2), "planRev": _num(r["planned_rev_drr"], 2),
                "planUnits": _num(r["planned_units"], 1), "planAmt": _num(r["planned_amount"], 0),
                "u": series_for(sku, units_pv, int),
                "r": series_for(sku, rev_pv, lambda v: round(float(v), 2)),
                **sj_fields(sku),
                "inPlan": True,
            })
    planned = set(plan.index) if plan is not None else set()
    for key in units_pv.index:
        if key in planned:
            continue
        if units_pv.loc[key].sum() == 0 and not (len(sj_pv["gross_units"]) and key in sj_pv["gross_units"].index):
            continue
        mapped = not str(key).startswith("STYLE-")
        skus.append({
            "_key": key, "sku": key if mapped else (from_sales(key, "seller_sku") or key),
            "styles": sorted(styles_by_sku.get(key, [])) if mapped else [int(str(key)[6:])],
            "sp": None, "cat": cat_lookup.get(key if mapped else (from_sales(key, "seller_sku") or key), "Uncategorised"),
            "name": from_sales(key, "style_name"),
            "prevDrr": _num(prev_drr_calc.get(key), 2), "plan": None, "planRev": None,
            "planUnits": None, "planAmt": None,
            "u": series_for(key, units_pv, int),
            "r": series_for(key, rev_pv, lambda v: round(float(v), 2)),
            **sj_fields(key),
            "inPlan": False,
        })

    # ---- Mnow (quick commerce from Myntra Now dark stores) per SKU and day
    mnow, mnow_by_key = build_mnow(month, days, through_d, lambda sid: mapping.get(int(sid), f"STYLE-{int(sid)}"))
    have = set()
    for s_ in skus:
        k = s_.pop("_key")
        have.add(k)
        if k in mnow_by_key:
            s_.update(mnow_by_key[k])
    missing = [k for k in mnow_by_key if k not in have]
    if missing:
        log(f"NOTE: {len(missing)} Mnow style(s) have no orders-report sales in {month} and aren't on the Mnow tab: "
            f"{', '.join(map(str, missing[:6]))}")

    if plan is not None and targets is not None:
        tot = plan["planned_amount"].sum()
        if tot and abs(tot / targets.attrs["monthly_target"] - 1) > 0.02:
            log(f"NOTE: {month} SKU plan adds up to Rs {tot:,.0f} vs monthly target Rs {targets.attrs['monthly_target']:,.0f}")

    uncat = [x["sku"] for x in skus if x["cat"] == "Uncategorised"]
    if uncat:
        log(f"NOTE: {len(uncat)} SKU(s) in {month} have no category - add them to inputs/sku_categories.csv: "
            f"{', '.join(uncat[:8])}{' ...' if len(uncat) > 8 else ''}")
    unmapped = _unmapped_styles(month, sales, mapping, planned, plan is not None, days, through_d)
    _export(month, day_rows, skus, days)

    return {
        "month": month,
        "label": datetime.strptime(month, "%Y-%m").strftime("%B %Y"),
        "monthlyTarget": targets.attrs["monthly_target"] if targets is not None else None,
        "dataThrough": through,
        "updatedAt": info.get("updated_at"),
        "planMonth": plan_month,
        "days": [d.isoformat() for d in days],
        "daily": day_rows,
        "skus": skus,
        "unmapped": unmapped,
        "mnow": mnow,
        "unmappedCsv": f"downloads/unmapped_styles_{month}.csv" if unmapped else None,
    }


def _num(v, nd=None):
    try:
        if v is None or pd.isna(v):
            return None
        return round(float(v), nd) if nd is not None else float(v)
    except (TypeError, ValueError):
        return None


def _unmapped_styles(month, sales, mapping, planned, has_plan, days, through_d) -> list[dict]:
    """Style IDs that received orders this month but aren't mapped to an NH SKU
    (or are mapped to an NH SKU that isn't in this month's plan)."""
    if not has_plan or not len(sales):
        return []
    out = []
    for sid, g in sales.groupby("style_id"):
        sid = int(sid)
        if sid in mapping and mapping[sid] in planned:
            continue
        gross = g["gross_units"].sum(min_count=1)
        if g["units"].sum() == 0 and not (pd.notna(gross) and gross > 0):
            continue
        last = g.sort_values("date").iloc[-1]
        by_day = g.groupby("date")["units"].sum()
        fbm = g["fbm_units"].sum(min_count=1)
        out.append({
            "style": sid,
            "sellerSku": "" if pd.isna(last.get("seller_sku")) else str(last.get("seller_sku")),
            "name": "" if pd.isna(last.get("style_name")) else str(last.get("style_name")),
            "type": "" if pd.isna(last.get("article_type")) else str(last.get("article_type")),
            "reason": "not_in_plan" if sid in mapping else "not_mapped",
            "mappedTo": mapping.get(sid, ""),
            "first": min(g["date"]).isoformat(), "last": max(g["date"]).isoformat(),
            "orders": int(g["units"].sum()),
            "gross": None if pd.isna(gross) else int(gross),
            "fbm": None if pd.isna(fbm) else int(fbm),
            "revenue": round(float(g["revenue"].sum()), 2),
            "u": [None if (through_d is None or d > through_d) else int(by_day.get(d, 0)) for d in days],
        })
    out.sort(key=lambda r: -r["revenue"])
    n_new = sum(r["reason"] == "not_mapped" for r in out)
    if n_new:
        log(f"NOTE: {n_new} style ID(s) with orders in {month} are not in the NH SKU mapping "
            f"(Rs {sum(r['revenue'] for r in out if r['reason'] == 'not_mapped'):,.0f}) - see the Unmapped styles tab")
    csv_path = OUTPUT_HTML.parent / "downloads" / f"unmapped_styles_{month}.csv"
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    if out:
        pd.DataFrame([{"NH SKU": r["mappedTo"], "Style ID": r["style"], "Seller SKU": r["sellerSku"],
                       "Style name": r["name"], "Article type": r["type"],
                       "Issue": "Style ID not in mapping" if r["reason"] == "not_mapped" else "NH SKU not in plan",
                       "Orders (net)": r["orders"], "Revenue": r["revenue"],
                       "First order": r["first"], "Last order": r["last"]} for r in out]
                     ).to_csv(csv_path, index=False, encoding="utf-8-sig")
    elif csv_path.exists():
        csv_path.unlink()
    return out


def _export(month, day_rows, skus, days) -> None:
    EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(day_rows).to_csv(EXPORTS_DIR / f"{month}_dod_target_vs_actual.csv", index=False)
    for kind, field in (("units", "u"), ("revenue", "r")):
        rows = []
        for s in skus:
            row = {"nh_sku": s["sku"], "style_ids": " ".join(map(str, s["styles"])), "category": s["cat"],
                   "variant": s["name"], "planned_units": s["planUnits"], "planned_amount": s["planAmt"],
                   "planned_drr": s["plan"], "prev_month_drr": s["prevDrr"]}
            for d, v in zip(days, s[field]):
                row[d.isoformat()] = v
            row[f"mtd_{kind}"] = round(sum(v for v in s[field] if v), 2)
            rows.append(row)
        pd.DataFrame(rows).to_csv(EXPORTS_DIR / f"{month}_sku_daily_{kind}.csv", index=False)


def render(meta: dict) -> None:
    months = sorted(
        {p.stem for p in SALES_DIR.glob("*.csv")}
        | {p.stem for p in TARGETS_DIR.glob("*.csv") if re.fullmatch(r"\d{4}-\d{2}", p.stem)}
    )
    if not months:
        sys.exit("Nothing to show yet: add a sales report or a target file first.")
    payload = {"generatedAt": datetime.now(IST).strftime("%d %b %Y, %I:%M %p IST"),
               "months": [build_month(m, meta) for m in months]}
    for m in payload["months"]:
        if m["skus"]:
            name = f"myntra_sku_daily_{m['month']}.xlsx"
            write_sku_excel(m, OUTPUT_HTML.parent / "downloads" / name)
            m["excel"] = f"downloads/{name}"
            if any(v is not None for sk in m["skus"] for v in sk.get("f", [])):
                sj = f"myntra_sjit_share_{m['month']}.xlsx"
                write_sjit_excel(m, OUTPUT_HTML.parent / "downloads" / sj)
                m["sjitExcel"] = f"downloads/{sj}"
            if m.get("mnow"):
                mn = f"myntra_mnow_{m['month']}.xlsx"
                write_mnow_excel(m, OUTPUT_HTML.parent / "downloads" / mn)
                m["mnowExcel"] = f"downloads/{mn}"
    inv = None
    try:
        latest = months[-1]
        _, mapping, _ = load_plan(latest)
        info = {s["sku"]: {"name": s["name"], "cat": s["cat"]} for m in payload["months"] for s in m["skus"]}
        cats = load_category_lookup(latest)
        for sku, c in cats.items():
            info.setdefault(sku, {"name": "", "cat": c})
        inv = build_inventory_payload(mapping, info)
    except Exception as e:                          # inventory must never block the sales dashboard
        log(f"WARNING: inventory tab skipped ({e})")
    html = TEMPLATE.read_text(encoding="utf-8")
    html = html.replace("/*__DATA__*/null", json.dumps(payload, separators=(",", ":")))
    html = html.replace("/*__INV__*/null", json.dumps(inv, separators=(",", ":")))
    OUTPUT_HTML.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT_HTML.write_text(html, encoding="utf-8")
    print(f"\nDashboard written to {OUTPUT_HTML.relative_to(ROOT)} ({len(months)} month(s): {', '.join(months)})")


# --------------------------------------------------------------------------- main
def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("report", nargs="?", help="Myntra Seller Orders Report or Seller_Inventory_Report CSV "
                                              "(default: newest orders report in inputs/sales_reports/)")
    ap.add_argument("--rebuild", action="store_true", help="skip reading a sales report; rebuild the dashboard only")
    ap.add_argument("--inventory", action="store_true", help="only read inventory reports (skip the sales report)")
    ap.add_argument("--push", action="store_true", help="git add, commit and push data/ docs/ inputs/ after updating")
    args = ap.parse_args()

    given = Path(args.report) if args.report else None
    extra_inv = [given] if given and is_inventory_report(given) else []
    # An inventory report dropped into the sales folder by mistake is picked up as inventory.
    extra_inv += [p for p in REPORTS_DIR.glob("*.csv") if is_inventory_report(p)]

    given_is_inv = bool(given and is_inventory_report(given))
    if not args.rebuild and not args.inventory and not given_is_inv:
        if given:
            report = given
        else:
            files = sorted((p for p in REPORTS_DIR.glob("*.csv") if not is_inventory_report(p) and not is_mnow_report(p)),
                           key=lambda p: p.stat().st_mtime)
            if not files:
                sys.exit("No report found. Put the Myntra CSV in inputs/sales_reports/ or pass its path.")
            report = files[-1]
        pivot, start, end = process_report(report)
        merge_into_store(pivot, start, end)

    process_all_inventory_reports(extra_inv)
    process_mnow_reports()

    render(load_meta())
    if args.push:
        push()


def push() -> None:
    msg = f"Update dashboard {datetime.now(IST).strftime('%Y-%m-%d %H:%M')} IST"
    try:
        paths = ["data", "docs", "inputs/targets", "inputs/sku_plans", "inputs/sku_mapping",
                 "inputs/sku_categories.csv", "inputs/warehouses.csv"]
        subprocess.run(["git", "add", "--"] + [p for p in paths if (ROOT / p).exists()], cwd=ROOT, check=True)
        if subprocess.run(["git", "diff", "--cached", "--quiet"], cwd=ROOT).returncode == 0:
            print("Nothing new to push.")
            return
        subprocess.run(["git", "commit", "-m", msg], cwd=ROOT, check=True)
        # Pick up anything pushed from elsewhere first; for files both sides changed, keep this laptop's.
        subprocess.run(["git", "pull", "--no-rebase", "--no-edit", "-X", "ours"], cwd=ROOT)
        subprocess.run(["git", "push"], cwd=ROOT, check=True)
        print("Pushed to GitHub.")
    except (subprocess.CalledProcessError, FileNotFoundError) as e:
        print(f"Git push failed ({e}). The dashboard is updated locally; push it manually.")


if __name__ == "__main__":
    main()
