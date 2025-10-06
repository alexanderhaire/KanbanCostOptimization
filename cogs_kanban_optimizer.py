# cogs_kanban_optimizer.py
# ------------------------------------------------------------
# Dynamics GP (SQL Server) -> Kanban Wireframe (Phase 1/2)
# + Multi-period Total COGS Optimization (Phase 3) using PuLP
# ------------------------------------------------------------
# Server connection is pre-configured for:
#   SERVER=DYNAMICSGP, DATABASE=CDI  (Windows/Integrated Auth)
#
# Usage examples:
#   python cogs_kanban_optimizer.py --phase wireframe --start 2022-10-01 --end 2025-09-30
#   python cogs_kanban_optimizer.py --phase optimize  --start 2022-10-01 --end 2025-09-30
#   python cogs_kanban_optimizer.py --phase both      --start 2022-10-01 --end 2025-09-30
#
# Optional CSV overrides in ./inputs/ :
#   - inputs/vendor_prices.csv   (Item[,Month],UnitPrice[,TaxRate])
#   - inputs/freight_rates.csv   (Mode,ModeCostFixed,ModeCostVar)
#   - inputs/distances.csv       (Item,Distance)
# ------------------------------------------------------------

from __future__ import annotations

import os
import re
import argparse
import warnings
from dataclasses import dataclass
from typing import Optional, Tuple, List

import numpy as np
import pandas as pd
from dateutil.relativedelta import relativedelta

# DB + Solver
try:
    import pyodbc
except Exception:
    pyodbc = None

try:
    from pulp import (
        LpProblem, LpMinimize, LpVariable, lpSum,
        LpBinary, PULP_CBC_CMD, LpStatus
    )
except Exception:
    LpProblem = None

# -------------------- Configuration -------------------------

OUT_DIR = os.path.join(os.getcwd(), "outputs")
os.makedirs(OUT_DIR, exist_ok=True)

# Hard-wired GP server setup to match your Power BI connection
GP_SERVER = "DYNAMICSGP"
GP_DATABASE = "CDI"

# Force modern TLS-capable driver (prevents DBNETLIB SSL errors)
PREFERRED_DRIVERS = ["{ODBC Driver 18 for SQL Server}"]

# Business rules / patterns
PKG_EXCLUSION_PATTERNS = [r"THRIVE", r"TOPSIDE"]  # private label to exclude
PKG_REGEX_O2 = r"\bO2\b"
PKG_REGEX_250 = r"\b250\b"

GAL_PER_PALLET_O2 = 180.0
GAL_PER_TOTE_250 = 250.0

DEFAULT_TAX_RATE = 0.00                    # used if no TaxRate provided
DEFAULT_HOLDING_RATE_PER_MONTH = 0.03      # 3% of unit cost per month
YOY_POS_THRESH = 0.20
YOY_NEG_THRESH = -0.20
YOY_UP_FACTOR = 1.20
YOY_DOWN_FACTOR = 0.80

BIG_M_CAP = 1e9                            # capacity big-M (when no explicit cap)

# Optional CSV overrides (either root or ./inputs/)
CSV_VENDOR_PRICES = ["vendor_prices.csv", os.path.join("inputs", "vendor_prices.csv")]
CSV_FREIGHT = ["freight_rates.csv", os.path.join("inputs", "freight_rates.csv")]
CSV_DISTANCES = ["distances.csv", os.path.join("inputs", "distances.csv")]

# -------------------- Helpers --------------------------------

def first_existing(paths: List[str]) -> Optional[str]:
    for p in paths:
        if os.path.exists(p):
            return p
    return None

def month_floor(dt: pd.Timestamp) -> pd.Timestamp:
    return pd.Timestamp(year=dt.year, month=dt.month, day=1)

def safe_div(a: float, b: float) -> float:
    try:
        b = float(b)
        return float(a) / b if b != 0.0 else 0.0
    except Exception:
        return 0.0

def classify_item(item: str, desc: str) -> Tuple[str, bool]:
    s = f"{item} {desc}".upper()
    is_private = any(re.search(pat, s) for pat in PKG_EXCLUSION_PATTERNS)
    if re.search(PKG_REGEX_O2, s):
        return "O2", is_private
    if re.search(PKG_REGEX_250, s):
        return "250", is_private
    return "OTHER", is_private

def choose_driver() -> str:
    if pyodbc is None:
        return PREFERRED_DRIVERS[0]
    available = set(d.strip() for d in pyodbc.drivers())
    for d in PREFERRED_DRIVERS:
        if d.strip() in available:
            return d
    # fail closed — prefer to error rather than fall back to legacy DBNETLIB
    raise RuntimeError(
        "Required driver not found: 'ODBC Driver 18 for SQL Server'. "
        "Install it, then rerun: winget install --id Microsoft.msodbcsql.18 -e"
    )

def assert_driver18_installed():
    if pyodbc is None:
        return
    drivers = [d.strip() for d in pyodbc.drivers()]
    if "ODBC Driver 18 for SQL Server" not in drivers:
        raise RuntimeError(
            "Required driver not found: 'ODBC Driver 18 for SQL Server'. "
            "Install it, then rerun: winget install --id Microsoft.msodbcsql.18 -e"
        )

def excel_col_letter(idx_zero_based: int) -> str:
    """Convert 0-based column index to Excel column letters (A, B, ... AA, AB, ...)."""
    idx = idx_zero_based + 1
    letters = ""
    while idx:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters

# -------------------- Dynamics GP Client ---------------------

class GPClient:
    def __init__(self, server: str, database: str, driver: Optional[str] = None,
                 user: Optional[str] = None, password: Optional[str] = None):
        self.server = server
        self.database = database
        self.user = user
        self.password = password
        self.driver = driver or choose_driver()
        self.cnxn = None

    def connect(self):
        if pyodbc is None:
            raise RuntimeError("pyodbc not installed. Run: pip install pyodbc")

        if self.user and self.password:
            conn_str = (
                f"DRIVER={self.driver};"
                f"SERVER={self.server};"
                f"DATABASE={self.database};"
                f"UID={self.user};PWD={self.password};"
                "Encrypt=yes;TrustServerCertificate=yes;"
            )
        else:
            # Windows integrated auth (same behavior as Power BI when using Windows creds)
            conn_str = (
                f"DRIVER={self.driver};"
                f"SERVER={self.server};"
                f"DATABASE={self.database};"
                "Trusted_Connection=Yes;"
                "Encrypt=yes;TrustServerCertificate=yes;"
            )

        self.cnxn = pyodbc.connect(conn_str, timeout=30)
        return self

    # --- helpers to discover schema ---
    def _table_has_column(self, table: str, col: str) -> bool:
        q = """
        SELECT 1
        FROM sys.columns c
        JOIN sys.objects o ON o.object_id = c.object_id
        WHERE o.name = ? AND c.name = ?
        """
        cur = self.cnxn.cursor()
        cur.execute(q, (table, col))
        return cur.fetchone() is not None

    def _resolve_sop_qty_column(self) -> str:
        # Try common shipped/selected/ordered columns in SOP30300
        for col in ("QTYSHPPD", "QTYSLCTD", "QUANTITY"):
            if self._table_has_column("SOP30300", col):
                return col
        raise RuntimeError(
            "Could not find a shipped quantity column in SOP30300 "
            "(tried QTYSHPPD, QTYSLCTD, QUANTITY)."
        )

    def fetch_sales_history(self, start: str, end: str) -> pd.DataFrame:
        """
        Return sales lines with quantities and extended price.
        SOP30200/30300 (history). Adjust column names if your GP differs.
        """
        qty_col = self._resolve_sop_qty_column()

        sql = f"""
        SELECT
            L.ITEMNMBR         AS Item,
            H.DOCDATE          AS DocDate,
            L.{qty_col}        AS QtyRaw,
            L.UOFM             AS UofM,
            L.XTNDPRCE         AS ExtendedPrice,
            IM.ITEMDESC        AS ItemDesc
        FROM SOP30200 H
        JOIN SOP30300 L
          ON H.SOPNUMBE = L.SOPNUMBE AND H.SOPTYPE = L.SOPTYPE
        LEFT JOIN IV00101 IM
          ON IM.ITEMNMBR = L.ITEMNMBR
        WHERE H.DOCDATE >= ? AND H.DOCDATE < ?
        """
        df = pd.read_sql(sql, self.cnxn, params=[start, end])
        df["DocDate"] = pd.to_datetime(df["DocDate"], errors="coerce")
        # Line-level fallback unit price
        df["UnitPriceLine"] = df.apply(
            lambda r: safe_div(r["ExtendedPrice"], r["QtyRaw"]) if r.get("QtyRaw") else 0.0, axis=1
        )
        return df

    def fetch_onhand(self) -> pd.DataFrame:
        sql = "SELECT ITEMNMBR AS Item, QTYONHND AS OnHand FROM IV00102"
        return pd.read_sql(sql, self.cnxn)

    def fetch_item_master(self) -> pd.DataFrame:
        sql = "SELECT ITEMNMBR AS Item, ITEMDESC AS ItemDesc FROM IV00101"
        return pd.read_sql(sql, self.cnxn)

# -------------------- Data shaping ---------------------------

def to_gallons(qty: float, uom: str, pkg: str) -> float:
    u = (uom or "").upper()
    if "GAL" in u:
        return float(qty)
    if "PALLET" in u and pkg == "O2":
        return float(qty) * GAL_PER_PALLET_O2
    if "TOTE" in u and pkg == "250":
        return float(qty) * GAL_PER_TOTE_250
    # fallback: treat as gallons
    return float(qty)

def build_monthly_sales(sales: pd.DataFrame, items_master: pd.DataFrame) -> pd.DataFrame:
    # Ensure master has expected columns
    items_master = items_master.copy()
    if "Item" not in items_master.columns:
        raise ValueError("items_master must have column 'Item'")
    if "ItemDesc" not in items_master.columns:
        items_master["ItemDesc"] = ""  # safe default

    # Classify package & private label
    items_master["PackageCode"], items_master["IsPrivateLabel"] = zip(*items_master.apply(
        lambda r: classify_item(r["Item"], r.get("ItemDesc", "") or ""), axis=1
    ))

    # Merge & safe defaults
    df = sales.merge(items_master, on="Item", how="left")
    if "UofM" not in df.columns:
        df["UofM"] = ""
    if "DocDate" not in df.columns:
        raise ValueError("sales must have column 'DocDate'")

    # Convert and month bucket
    df["Gallons"] = df.apply(
        lambda r: to_gallons(r.get("QtyRaw", 0.0), r.get("UofM", ""), r.get("PackageCode", "OTHER")), axis=1
    )
    df["DocDate"] = pd.to_datetime(df["DocDate"])
    df["Month"] = df["DocDate"].apply(month_floor)

    # Group-by columns: include only those that exist
    group_cols = ["Item", "Month", "PackageCode", "IsPrivateLabel"]
    if "ItemDesc" in df.columns:
        group_cols.append("ItemDesc")

    grouped = df.groupby(group_cols, dropna=False).agg(
        Gallons=("Gallons", "sum"),
        ExtendedPrice=("ExtendedPrice", "sum")
    ).reset_index()

    grouped["UnitPriceAvg"] = grouped.apply(
        lambda r: safe_div(r["ExtendedPrice"], r["Gallons"]) if r["Gallons"] else 0.0,
        axis=1
    )
    return grouped

def compute_36mo_avg(summary: pd.DataFrame, end_month: pd.Timestamp) -> pd.DataFrame:
    start_36 = end_month - relativedelta(months=36)
    window = summary[(summary["Month"] >= start_36) & (summary["Month"] < end_month)]
    group_cols = [c for c in ["Item", "PackageCode", "IsPrivateLabel", "ItemDesc"] if c in summary.columns]
    avg = window.groupby(group_cols, dropna=False)["Gallons"].mean().reset_index()
    avg.rename(columns={"Gallons": "AvgMonthly36"}, inplace=True)
    return avg

def compute_yoy_growth(summary: pd.DataFrame) -> pd.DataFrame:
    if summary.empty:
        return pd.DataFrame(columns=["Item", "YoYGrowth"])

    srt = summary.sort_values(["Item", "Month"]).copy()
    srt["Roll12"] = (
        srt.groupby("Item")["Gallons"]
           .rolling(12, min_periods=6)
           .sum()
           .reset_index(level=0, drop=True)
    )
    # explicit fill_method=None to silence the FutureWarning
    srt["YoYGrowth"] = srt.groupby("Item")["Roll12"].pct_change(periods=12, fill_method=None)

    latest = (
        srt.dropna(subset=["YoYGrowth"])
           .sort_values(["Item", "Month"])
           .groupby("Item")
           .tail(1)
    )
    return latest[["Item", "YoYGrowth"]]

def apply_kanban_logic(avg36: pd.DataFrame, onhand: pd.DataFrame, yoy: pd.DataFrame) -> pd.DataFrame:
    df = avg36.merge(onhand, on="Item", how="left").merge(yoy, on="Item", how="left")
    df["OnHand"] = df["OnHand"].fillna(0.0)
    df["KanbanBase"] = 0.5 * df["AvgMonthly36"].fillna(0.0)

    def adjust(row):
        g = row.get("YoYGrowth")
        base = row.get("KanbanBase", 0.0)
        if pd.isna(g): return base
        if g >= YOY_POS_THRESH: return base * YOY_UP_FACTOR
        if g <= YOY_NEG_THRESH: return base * YOY_DOWN_FACTOR
        return base

    df["KanbanAdj"] = df.apply(adjust, axis=1)
    df["GapToKanban"] = df["KanbanAdj"] - df["OnHand"]
    return df

def add_unit_conversions(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["GallonsForConv"] = out["AvgMonthly36"].fillna(0.0)
    out["Pallets_O2"] = np.where(out.get("PackageCode", "") == "O2", out["GallonsForConv"] / GAL_PER_PALLET_O2, np.nan)
    out["Totes_250"] = np.where(out.get("PackageCode", "") == "250", out["GallonsForConv"] / GAL_PER_TOTE_250, np.nan)
    return out

def filter_top_skus(df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    o2 = df[df.get("PackageCode") == "O2"].copy().sort_values("AvgMonthly36", ascending=False).head(40)
    c250 = df[df.get("PackageCode") == "250"].copy().sort_values("AvgMonthly36", ascending=False).head(30)
    return o2, c250

# -------------------- Optional external maps -----------------

def load_optional_maps():
    vp = fr = dist = pd.DataFrame()
    p1 = first_existing(CSV_VENDOR_PRICES)
    p2 = first_existing(CSV_FREIGHT)
    p3 = first_existing(CSV_DISTANCES)
    if p1:
        vp = pd.read_csv(p1)
        if "Month" in vp.columns:
            vp["Month"] = pd.to_datetime(vp["Month"]).apply(month_floor)
    if p2:
        fr = pd.read_csv(p2)
    if p3:
        dist = pd.read_csv(p3)
    return vp, fr, dist

# -------------------- Excel writers --------------------------

def write_wireframe_excel(o2: pd.DataFrame, c250: pd.DataFrame, full: pd.DataFrame):
    path = os.path.join(OUT_DIR, "kanban_wireframe.xlsx")
    with pd.ExcelWriter(path, engine="xlsxwriter") as xw:
        o2.to_excel(xw, sheet_name="Top40_O2", index=False)
        c250.to_excel(xw, sheet_name="Top30_250", index=False)
        full.to_excel(xw, sheet_name="All_SKUs", index=False)

        # conditional formatting on GapToKanban
        def cf(sheet_name: str, data: pd.DataFrame):
            ws = xw.sheets[sheet_name]
            if "GapToKanban" in data.columns:
                gap_col = list(data.columns).index("GapToKanban")
                col_letter = excel_col_letter(gap_col)
                rng = f"{col_letter}2:{col_letter}{len(data)+1}"
                fmt = xw.book.add_format({"bg_color": "#FFC7CE"})  # light red
                ws.conditional_format(rng, {"type": "cell", "criteria": "<", "value": 0, "format": fmt})

        cf("Top40_O2", o2)
        cf("Top30_250", c250)
        cf("All_SKUs", full)

    print(f"[OK] Phase 1 wireframe → {path}")

# -------------------- Optimization dataset -------------------

@dataclass
class OptParams:
    holding_rate_per_month: float = DEFAULT_HOLDING_RATE_PER_MONTH

def build_opt_dataset(
    summary: pd.DataFrame,
    kanban_tbl: pd.DataFrame,
    start_month: pd.Timestamp,
    end_month: pd.Timestamp
) -> pd.DataFrame:
    months = pd.period_range(start=start_month, end=end_month, freq="M").to_timestamp()

    base = summary[(summary["Month"] >= start_month) & (summary["Month"] <= end_month)].copy()
    idx = pd.MultiIndex.from_product([summary["Item"].unique(), months], names=["Item", "Month"])
    panel = base.set_index(["Item", "Month"]).reindex(idx).reset_index()

    # carry metadata (only if present)
    meta_cols = [c for c in ["PackageCode", "IsPrivateLabel", "ItemDesc"] if c in summary.columns]
    if meta_cols:
        meta = summary.groupby("Item")[meta_cols].agg(
            lambda s: s.dropna().iloc[0] if len(s.dropna()) else np.nan
        )
        panel = panel.merge(meta, on="Item", how="left")

    # demand & unit prices
    panel["Gallons"] = panel.get("Gallons", 0.0)
    panel["Gallons"] = panel["Gallons"].fillna(0.0).astype(float)
    panel = panel.sort_values(["Item", "Month"])
    panel["UnitPriceAvg"] = panel.get("UnitPriceAvg", 0.0)
    panel["UnitPriceAvg"] = panel.groupby("Item")["UnitPriceAvg"].ffill().bfill().fillna(0.0)

    # Kanban + OnHand (initial inventory)
    k = kanban_tbl[["Item", "KanbanAdj", "OnHand"]].drop_duplicates()
    panel = panel.merge(k, on="Item", how="left")
    panel["KanbanAdj"] = panel["KanbanAdj"].fillna(0.0)
    panel["OnHand"] = panel["OnHand"].fillna(0.0)

    # Optional maps
    vendor_prices, freight_rates, distances = load_optional_maps()

    # Price override
    if not vendor_prices.empty:
        if "Month" in vendor_prices.columns:
            panel = panel.merge(
                vendor_prices[["Item", "Month", "UnitPrice"]].rename(columns={"UnitPrice": "UnitPriceOverride"}),
                on=["Item", "Month"], how="left"
            )
        else:
            panel = panel.merge(
                vendor_prices[["Item", "UnitPrice"]].rename(columns={"UnitPrice": "UnitPriceOverride"}),
                on="Item", how="left"
            )
        panel["UnitPriceFinal"] = panel["UnitPriceOverride"].fillna(panel["UnitPriceAvg"])
    else:
        panel["UnitPriceFinal"] = panel["UnitPriceAvg"]

    # Tax
    if (not vendor_prices.empty) and ("TaxRate" in vendor_prices.columns):
        if "Month" in vendor_prices.columns:
            panel = panel.merge(vendor_prices[["Item", "Month", "TaxRate"]], on=["Item", "Month"], how="left")
        else:
            panel = panel.merge(vendor_prices[["Item", "TaxRate"]], on="Item", how="left")
    panel["TaxRate"] = panel.get("TaxRate", pd.Series(DEFAULT_TAX_RATE, index=panel.index)).fillna(DEFAULT_TAX_RATE)

    # Distance
    if not distances.empty:
        panel = panel.merge(distances[["Item", "Distance"]], on="Item", how="left")
    panel["Distance"] = panel.get("Distance", pd.Series(0.0, index=panel.index)).fillna(0.0)

    # Freight (single effective mode unless you extend to multi-mode binaries)
    if not freight_rates.empty:
        fr = freight_rates.sort_values(["ModeCostVar", "ModeCostFixed"]).head(1)
        mode_fixed = float(fr["ModeCostFixed"].iloc[0])
        mode_var = float(fr["ModeCostVar"].iloc[0])
    else:
        mode_fixed = 0.0
        mode_var = 0.0

    panel["ModeCostFixed"] = mode_fixed
    panel["ModeCostVar"] = mode_var

    # Capacity (set very large if not constrained)
    panel["Capacity"] = BIG_M_CAP

    # Rename demand
    panel.rename(columns={"Gallons": "Demand"}, inplace=True)

    return panel

# -------------------- Optimization model ---------------------

def run_optimization(opt_df: pd.DataFrame, params: OptParams) -> pd.DataFrame:
    if LpProblem is None:
        raise RuntimeError("PuLP not installed. Run: pip install pulp")

    items = opt_df["Item"].unique().tolist()
    months = sorted(opt_df["Month"].unique())

    # Build lookup dicts
    demand = {(r.Item, r.Month): float(r.Demand) for _, r in opt_df.iterrows()}
    price  = {(r.Item, r.Month): float(r.UnitPriceFinal) for _, r in opt_df.iterrows()}
    tax    = {(r.Item, r.Month): float(r.TaxRate) for _, r in opt_df.iterrows()}
    dist   = {(r.Item, r.Month): float(r.Distance) for _, r in opt_df.iterrows()}
    f_fix  = {(r.Item, r.Month): float(r.ModeCostFixed) for _, r in opt_df.iterrows()}
    f_var  = {(r.Item, r.Month): float(r.ModeCostVar) for _, r in opt_df.iterrows()}
    cap    = {(r.Item, r.Month): float(r.Capacity) for _, r in opt_df.iterrows()}
    k_level = {i: float(opt_df[opt_df["Item"] == i]["KanbanAdj"].iloc[0]) for i in items}
    init_onhand = {i: float(opt_df[opt_df["Item"] == i]["OnHand"].iloc[0]) for i in items}

    model = LpProblem("MultiPeriod_COGS_Optimization", LpMinimize)

    # Decision variables
    q = {(i, t): LpVariable(f"q_{i}_{pd.Timestamp(t).strftime('%Y%m')}", lowBound=0) for i in items for t in months}
    I = {(i, t): LpVariable(f"I_{i}_{pd.Timestamp(t).strftime('%Y%m')}", lowBound=0) for i in items for t in months}
    y = {(i, t): LpVariable(f"y_{i}_{pd.Timestamp(t).strftime('%Y%m')}", lowBound=0, upBound=1, cat=LpBinary) for i in items for t in months}

    # Objective: purchase+tax + freight (fixed+var) + holding
    model += lpSum(
        (price[(i, t)] * (1.0 + tax[(i, t)]) * q[(i, t)]) +
        (f_fix[(i, t)] * y[(i, t)] + f_var[(i, t)] * dist[(i, t)] * q[(i, t)]) +
        (params.holding_rate_per_month * price[(i, t)] * I[(i, t)])
        for i in items for t in months
    )

    # Constraints
    for i in items:
        k = k_level[i]
        for idx, t in enumerate(months):
            if idx == 0:
                model += I[(i, t)] == init_onhand[i] + q[(i, t)] - demand.get((i, t), 0.0)
            else:
                prev_t = months[idx - 1]
                model += I[(i, t)] == I[(i, prev_t)] + q[(i, t)] - demand.get((i, t), 0.0)

            # Kanban safety floor
            model += I[(i, t)] >= k
            # Capacity linkage with fixed-cost activation
            model += q[(i, t)] <= cap[(i, t)] * y[(i, t)]

    status = model.solve(PULP_CBC_CMD(msg=False))
    print(f"[Solver] Status: {LpStatus[status]}")

    rows = []
    for i in items:
        for t in months:
            rows.append({
                "Item": i,
                "Month": pd.Timestamp(t),
                "OrderQty": q[(i, t)].value(),
                "EndInventory": I[(i, t)].value(),
                "ActiveFreight": y[(i, t)].value(),
            })
    return pd.DataFrame(rows)

def write_opt_results_excel(opt_input: pd.DataFrame, opt_results: pd.DataFrame, params: OptParams):
    path = os.path.join(OUT_DIR, "optimized_plan.xlsx")

    # Cost breakdown for transparency
    merged = opt_results.merge(
        opt_input.rename(columns={"Demand": "DemandInput"})[
            ["Item", "Month", "UnitPriceFinal", "TaxRate", "Distance", "ModeCostFixed", "ModeCostVar", "KanbanAdj"]
        ],
        on=["Item", "Month"], how="left"
    )
    merged["ProcureCost"] = merged["OrderQty"] * merged["UnitPriceFinal"] * (1.0 + merged["TaxRate"])
    merged["FreightFixed"] = merged["ActiveFreight"] * merged["ModeCostFixed"]
    merged["FreightVar"] = merged["OrderQty"] * merged["ModeCostVar"] * merged["Distance"]
    merged["HoldingCost"] = merged["EndInventory"] * merged["UnitPriceFinal"] * params.holding_rate_per_month
    merged["TotalCost"] = merged[["ProcureCost", "FreightFixed", "FreightVar", "HoldingCost"]].sum(axis=1)

    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        oi = opt_input.copy()
        oi["Month"] = pd.to_datetime(oi["Month"]).dt.date
        orr = opt_results.copy()
        orr["Month"] = pd.to_datetime(orr["Month"]).dt.date
        br = merged.copy()
        br["Month"] = pd.to_datetime(br["Month"]).dt.date

        oi.to_excel(xw, sheet_name="Optimization_Input", index=False)
        orr.to_excel(xw, sheet_name="Optimization_Results", index=False)
        br.to_excel(xw, sheet_name="Cost_Breakdown", index=False)

    print(f"[OK] Phase 3 optimization → {path}")

# -------------------- Pipeline -------------------------------

def run_pipeline(start: str, end: str, phase: str = "both"):
    assert_driver18_installed()

    start_dt = pd.to_datetime(start)
    end_dt = pd.to_datetime(end)
    end_month_exclusive = month_floor(end_dt) + relativedelta(months=1)

    # Pull from GP or fall back to demo if needed
    try:
        gp = GPClient(GP_SERVER, GP_DATABASE, driver="{ODBC Driver 18 for SQL Server}").connect()
        sales = gp.fetch_sales_history(start, end)
        onhand = gp.fetch_onhand()
        master = gp.fetch_item_master()
        print("[GP] Pulled sales, on-hand, item master.")
    except Exception as e:
        warnings.warn(f"[GP] Falling back to demo data: {e}")
        rng = pd.date_range(start, end, freq="MS")
        demo_items = ["O2-205", "O2-107", "250-701", "O2-999", "250-888"]
        master = pd.DataFrame({"Item": demo_items,
                               "ItemDesc": ["Demo O2 205", "Demo O2 107", "Demo 250 701", "Demo O2 999", "Demo 250 888"]})
        rows = []
        for it in demo_items:
            for m in rng:
                g = np.random.randint(200, 1200)
                rows.append({"Item": it, "DocDate": m, "QtyRaw": g, "UofM": "GAL",
                             "ExtendedPrice": g * np.random.uniform(0.9, 1.5),
                             "ItemDesc": master.loc[master["Item"] == it, "ItemDesc"].iloc[0]})
        sales = pd.DataFrame(rows)
        onhand = pd.DataFrame({"Item": demo_items, "OnHand": [500, 300, 1200, 200, 900]})

    # Monthly summary
    monthly = build_monthly_sales(sales, master)

    # Product filtering rules
    filtered = monthly[~monthly["IsPrivateLabel"].fillna(False)].copy()
    filtered = filtered[filtered["PackageCode"].isin(["O2", "250"])].copy()

    # 36-month average (Phase 1)
    avg36 = compute_36mo_avg(filtered, end_month=end_month_exclusive)

    # YoY growth (Phase 2)
    yoy = compute_yoy_growth(filtered)

    # Kanban + Gap + conversions
    kanban_tbl = apply_kanban_logic(avg36, onhand, yoy)
    kanban_tbl = add_unit_conversions(kanban_tbl)

    # Top lists
    top_o2, top_250 = filter_top_skus(kanban_tbl)

    if phase in ("wireframe", "both"):
        # Phase 1/2 output
        wf_full = kanban_tbl.sort_values(["PackageCode", "AvgMonthly36"], ascending=[True, False]).reset_index(drop=True)
        write_wireframe_excel(top_o2, top_250, wf_full)

    if phase in ("optimize", "both"):
        # Build optimization dataset (Phase 3)
        opt_df = build_opt_dataset(
            summary=filtered,
            kanban_tbl=kanban_tbl,
            start_month=month_floor(start_dt),
            end_month=month_floor(end_dt)
        )
        params = OptParams()
        opt_results = run_optimization(opt_df, params=params)
        write_opt_results_excel(opt_df, opt_results, params)

# -------------------- CLI ------------------------------------

def main():
    parser = argparse.ArgumentParser(description="GP -> Kanban + Multi-period COGS Optimizer")
    parser.add_argument("--phase", choices=["wireframe", "optimize", "both"], default="both",
                        help="Which pipeline stages to run.")
    parser.add_argument("--start", required=True, help="Start date (YYYY-MM-DD)")
    parser.add_argument("--end", required=True, help="End date   (YYYY-MM-DD)")
    args = parser.parse_args()
    run_pipeline(start=args.start, end=args.end, phase=args.phase)

if __name__ == "__main__":
    main()
