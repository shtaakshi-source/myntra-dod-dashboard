"""Inventory in Myntra warehouses (SJIT / FBM / Mnow) from the Seller_Inventory_Report.

- inputs/warehouses.csv           Warehouse ID, Name, City, State, Type, Track (Y/N)
                                  Track = N for Nat Habit's own warehouses (not tracked).
- inputs/inventory_reports/*.csv  Seller_Inventory_Report downloads (date in the file name)
- data/inventory/YYYY-MM-DD.csv   one cleaned snapshot per day (tracked warehouses only)
- data/sales_wh/YYYY-MM.csv       net orders per day x style x warehouse (for days of cover)
"""
from __future__ import annotations

import re
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent
WAREHOUSE_FILE = ROOT / "inputs" / "warehouses.csv"
INV_REPORTS_DIR = ROOT / "inputs" / "inventory_reports"
INV_DIR = ROOT / "data" / "inventory"
SALES_WH_DIR = ROOT / "data" / "sales_wh"
HISTORY_DAYS = 60          # snapshots kept on the dashboard
COVER_WINDOW = 7           # days of orders used for days of cover


def log(msg: str) -> None:
    print(f"  {msg}")


def is_inventory_report(path: Path) -> bool:
    return "inventory" in path.name.lower()


# --------------------------------------------------------------------------- warehouses
def load_warehouses() -> pd.DataFrame:
    if not WAREHOUSE_FILE.exists():
        return pd.DataFrame(columns=["id", "name", "city", "state", "type", "track"])
    w = pd.read_csv(WAREHOUSE_FILE, dtype=str, encoding="utf-8-sig").fillna("")
    w.columns = [c.strip().lower().replace("warehouse ", "") for c in w.columns]
    w = w.rename(columns={"warehouse id": "id", "wh id": "id"})
    w["id"] = w["id"].str.strip().str.replace(r"\.0$", "", regex=True)
    w["track"] = w.get("track", "Y").astype(str).str.strip().str.upper().replace({"": "Y"})
    for c in ("name", "city", "state", "type"):
        if c not in w.columns:
            w[c] = ""
        w[c] = w[c].astype(str).str.strip()
    return w[w["id"] != ""].drop_duplicates("id", keep="last").set_index("id")


# --------------------------------------------------------------------------- reports -> snapshots
def _snapshot_date(path: Path) -> date | None:
    m = re.search(r"(\d{4}-\d{2}-\d{2})", path.name)
    return datetime.strptime(m.group(1), "%Y-%m-%d").date() if m else None


def process_inventory_report(path: Path) -> date | None:
    """Clean one Seller_Inventory_Report and save it as data/inventory/<date>.csv."""
    snap = _snapshot_date(path)
    if snap is None:
        log(f"SKIP {path.name}: no date in the file name")
        return None
    df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
    df.columns = [c.strip().lower() for c in df.columns]
    need = {"warehouse id", "seller sku code", "style id", "inventory count"}
    if not need <= set(df.columns):
        log(f"SKIP {path.name}: not a Seller_Inventory_Report (columns: {list(df.columns)[:6]} ...)")
        return None
    wh = load_warehouses()
    df["warehouse id"] = df["warehouse id"].str.strip()
    nh_ids = set(wh.index[wh["track"] == "N"])
    df = df[~df["warehouse id"].isin(nh_ids)].copy()
    for c in ("inventory count", "blocked count", "sellable inventory count"):
        df[c] = pd.to_numeric(df.get(c), errors="coerce").fillna(0)
    df["style id"] = pd.to_numeric(df["style id"], errors="coerce")
    df = df[df["style id"].notna()]
    # A SKU can appear on several lines in one warehouse (different batches) -> add them up.
    snap_df = (df.groupby(["warehouse id", "style id"], as_index=False)
                 .agg(seller_sku=("seller sku code", "first"),
                      stock=("inventory count", "sum"),
                      blocked=("blocked count", "sum"),
                      sellable=("sellable inventory count", "sum"),
                      lines=("inventory count", "size"),
                      modified=("modified on", "max") if "modified on" in df.columns else ("seller sku code", "first"))
                 .rename(columns={"warehouse id": "warehouse_id", "style id": "style_id"}))
    snap_df["style_id"] = snap_df["style_id"].astype("int64")
    INV_DIR.mkdir(parents=True, exist_ok=True)
    out = INV_DIR / f"{snap.isoformat()}.csv"
    snap_df.to_csv(out, index=False)
    unknown = sorted(set(snap_df["warehouse_id"]) - set(wh.index))
    log(f"Inventory {snap}: {int(snap_df['stock'].sum()):,} units across {snap_df['warehouse_id'].nunique()} "
        f"Myntra warehouses ({len(snap_df):,} SKU-warehouse rows)")
    if unknown:
        log(f"NOTE: {len(unknown)} warehouse ID(s) aren't in inputs/warehouses.csv yet - add their name/city/state: "
            f"{', '.join(unknown)}")
    return snap


def process_all_inventory_reports(extra: list[Path] | None = None) -> list[date]:
    """Process every report in inputs/inventory_reports (newest file wins for a date)."""
    files = sorted(INV_REPORTS_DIR.glob("*.csv"), key=lambda p: p.stat().st_mtime) if INV_REPORTS_DIR.exists() else []
    files += [p for p in (extra or []) if p not in files]
    done = {}
    for p in files:
        d = _snapshot_date(p)
        if d is None:
            continue
        snap_file = INV_DIR / f"{d.isoformat()}.csv"
        if d in done or (snap_file.exists() and snap_file.stat().st_mtime >= p.stat().st_mtime and p not in (extra or [])):
            done.setdefault(d, p)
            continue
        print(f"\nReading {p.name}")
        if process_inventory_report(p):
            done[d] = p
    return sorted(done)


# --------------------------------------------------------------------------- warehouse-level orders
def save_wh_sales(df: pd.DataFrame, start: date, end: date) -> None:
    """df: the order lines from process_report with columns date, style id, warehouse id, kept, fbm."""
    if "warehouse id" not in df.columns:
        return
    g = (df.assign(wh=df["warehouse id"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True))
           .groupby(["date", "style id", "wh"], as_index=False)
           .agg(units=("kept", "sum"), gross_units=("units", "sum"))
           .rename(columns={"style id": "style_id", "wh": "warehouse_id"}))
    SALES_WH_DIR.mkdir(parents=True, exist_ok=True)
    covered = set(pd.date_range(start, end).date) | set(g["date"])
    for month in sorted({f"{d.year:04d}-{d.month:02d}" for d in covered}):
        path = SALES_WH_DIR / f"{month}.csv"
        new = g[g["date"].map(lambda d: f"{d.year:04d}-{d.month:02d}") == month]
        if path.exists():
            old = pd.read_csv(path, dtype={"warehouse_id": str})
            old["date"] = pd.to_datetime(old["date"]).dt.date
            old = old[~old["date"].isin(covered)]
            new = pd.concat([old, new], ignore_index=True)
        new.sort_values(["date", "warehouse_id", "style_id"]).to_csv(path, index=False)


def _load_wh_sales() -> pd.DataFrame:
    files = sorted(SALES_WH_DIR.glob("*.csv")) if SALES_WH_DIR.exists() else []
    if not files:
        return pd.DataFrame(columns=["date", "style_id", "warehouse_id", "units"])
    s = pd.concat([pd.read_csv(f, dtype={"warehouse_id": str}) for f in files], ignore_index=True)
    s["date"] = pd.to_datetime(s["date"]).dt.date
    return s


# --------------------------------------------------------------------------- dashboard payload
def build_inventory_payload(mapping: dict[int, str], sku_info: dict[str, dict]) -> dict | None:
    """mapping: style id -> NH SKU; sku_info: NH SKU -> {name, cat}."""
    snaps = sorted(INV_DIR.glob("????-??-??.csv")) if INV_DIR.exists() else []
    if not snaps:
        return None
    snaps = snaps[-HISTORY_DAYS:]
    wh = load_warehouses()
    sales = _load_wh_sales()
    has_sales = len(sales) > 0
    if has_sales:
        sales["sku"] = sales["style_id"].map(lambda s: mapping.get(int(s), None))
        sales_min, sales_max = min(sales["date"]), max(sales["date"])

    def to_sku(row):
        return mapping.get(int(row.style_id)) or str(row.seller_sku)

    rows_by_date, used_wh, used_sku = {}, set(), {}
    for f in snaps:
        d = date.fromisoformat(f.stem)
        s = pd.read_csv(f, dtype={"warehouse_id": str})
        s["sku"] = [to_sku(r) for r in s.itertuples()]
        g = s.groupby(["warehouse_id", "sku"], as_index=False).agg(stock=("stock", "sum"),
                                                                    style_id=("style_id", "first"),
                                                                    seller_sku=("seller_sku", "first"))
        # orders from that warehouse in the COVER_WINDOW full days before the snapshot
        l7 = {}
        cover_ok = False
        if has_sales:
            lo, hi = d - timedelta(days=COVER_WINDOW), d - timedelta(days=1)
            cover_ok = sales_min <= lo and sales_max >= hi
            w = sales[(sales["date"] >= lo) & (sales["date"] <= hi)].copy()
            w["sku"] = [mapping.get(int(r.style_id)) or f"STYLE-{int(r.style_id)}" for r in w.itertuples()]
            l7 = w.groupby(["warehouse_id", "sku"])["units"].sum().to_dict()
        out = []
        for r in g.itertuples():
            used_wh.add(r.warehouse_id)
            used_sku.setdefault(r.sku, {"style": int(r.style_id), "seller": str(r.seller_sku)})
            o = l7.get((r.warehouse_id, r.sku))
            out.append([r.warehouse_id, r.sku, int(r.stock), (int(o) if o is not None else 0) if cover_ok else None])
        # SKUs that sold from a warehouse recently but have no stock line there now (sold out)
        if cover_ok:
            have = {(r[0], r[1]) for r in out}
            nh_ids = set(wh.index[wh["track"] == "N"])
            for (w_id, sku), units in l7.items():
                if units > 0 and (w_id, sku) not in have and w_id not in nh_ids and w_id not in ("", "nan", "0"):
                    out.append([w_id, sku, 0, int(units)])
                    used_wh.add(w_id)
                    used_sku.setdefault(sku, {"style": None, "seller": sku})
        rows_by_date[d.isoformat()] = {"rows": out, "coverOk": cover_ok}

    whs = {}
    for w_id in sorted(used_wh, key=lambda x: int(x) if x.isdigit() else 0):
        if w_id in wh.index:
            r = wh.loc[w_id]
            whs[w_id] = {"name": r["name"] or f"Warehouse {w_id}", "city": r["city"] or "Unknown",
                         "state": r["state"] or "Unknown", "type": r["type"] or "Other", "known": True}
        else:
            whs[w_id] = {"name": f"Warehouse {w_id} (not in mapping)", "city": "Unknown", "state": "Unknown",
                         "type": "Unknown", "known": False}
    skus = {}
    for sku, extra in used_sku.items():
        info = sku_info.get(sku, {})
        skus[sku] = {"name": info.get("name", ""), "cat": info.get("cat", "Uncategorised"),
                     "style": extra["style"]}
    return {"dates": list(rows_by_date), "snapshots": rows_by_date, "warehouses": whs, "skus": skus,
            "coverWindow": COVER_WINDOW}
