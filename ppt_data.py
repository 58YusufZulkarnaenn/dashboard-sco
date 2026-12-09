from dataclasses import dataclass, field
from typing import Dict, Optional
import pandas as pd
import numpy as np

CASH_BASIS = "Cash Basis"
CASHLESS = "Cashless"
COD = "COD Ongkir"
CASH = "Cash"
E_PAYMENT = "e-Payment"

CASHLESS_PM_NORMALIZE = {
    "SHOPEE": "Shopee", "TOKOPEDIA": "Tokopedia", "TOKGISTIC": "Tokopedia",
    "LASTANA EXPRESS": "Lainnya", "TOCO RAMAI DIGITAL": "Lainnya",
    "GLOBAL DIGITAL NIAGA": "Lainnya", "FASHION MARKETPLACE": "Lainnya",
}

def _normalize_cashless_pm(pm: str) -> str:
    key = str(pm).strip().upper()
    return CASHLESS_PM_NORMALIZE.get(key, "Lainnya")

def _top_segment(kpi: str, pm: str) -> str:
    if str(kpi).strip().lower() == "cashless": return CASHLESS
    pm_norm = str(pm).strip()
    if pm_norm in (CASH, E_PAYMENT): return CASH_BASIS
    if pm_norm == COD: return COD
    return CASHLESS if str(kpi).strip().lower() == "cashless" else CASH_BASIS

def _detail_segment(kpi: str, pm: str) -> str:
    if str(kpi).strip().lower() == "cashless": return _normalize_cashless_pm(pm)
    return str(pm).strip() or "Lainnya"

@dataclass
class ReportData:
    curr_month: pd.Period
    prev_month: pd.Period
    df_curr: pd.DataFrame
    df_prev: pd.DataFrame
    revenue_curr: float = 0.0
    revenue_prev: float = 0.0
    shipments_curr: int = 0
    shipments_prev: int = 0
    weight_curr: float = 0.0
    weight_prev: float = 0.0
    segment_top_curr: pd.DataFrame = field(default_factory=pd.DataFrame)
    segment_top_prev: pd.DataFrame = field(default_factory=pd.DataFrame)
    segment_detail_curr: pd.DataFrame = field(default_factory=pd.DataFrame)
    segment_detail_prev: pd.DataFrame = field(default_factory=pd.DataFrame)
    sco_curr: pd.DataFrame = field(default_factory=pd.DataFrame)
    sco_prev: pd.DataFrame = field(default_factory=pd.DataFrame)
    top_cash: pd.DataFrame = field(default_factory=pd.DataFrame)
    top_cashless: pd.DataFrame = field(default_factory=pd.DataFrame)
    daily_curr: pd.DataFrame = field(default_factory=pd.DataFrame)
    cumulative_curr: pd.DataFrame = field(default_factory=pd.DataFrame)
    cashless_by_method: pd.DataFrame = field(default_factory=pd.DataFrame)
    highest_day: dict = field(default_factory=dict)
    lowest_day: dict = field(default_factory=dict)
    top_growth_segment: dict = field(default_factory=dict)
    worst_segment: dict = field(default_factory=dict)
    active_cust_curr: int = 0
    active_cust_prev: int = 0

def _slice_month(df: pd.DataFrame, month: pd.Period) -> pd.DataFrame:
    if df.empty: return df.copy()
    return df[(df["Date"].dt.year == month.year) & (df["Date"].dt.month == month.month)].copy()

def _agg_top(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty: return pd.DataFrame(columns=["Segment", "Revenue", "Shipments", "Rp_per_shipment"])
    g = df.groupby("_TopSegment", as_index=False).agg(Revenue=("Revenue", "sum"), Shipments=("Revenue", "count")).rename(columns={"_TopSegment": "Segment"})
    g["Rp_per_shipment"] = (g["Revenue"] / g["Shipments"].replace(0, np.nan)).fillna(0)
    for seg in (CASH_BASIS, CASHLESS, COD):
        if seg not in g["Segment"].values:
            g = pd.concat([g, pd.DataFrame([{"Segment": seg, "Revenue": 0, "Shipments": 0, "Rp_per_shipment": 0}])], ignore_index=True)
    return g

def _agg_detail(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty: return pd.DataFrame(columns=["Segment", "Revenue", "Shipments", "Rp_per_shipment"])
    g = df.groupby("_DetailSegment", as_index=False).agg(Revenue=("Revenue", "sum"), Shipments=("Revenue", "count")).rename(columns={"_DetailSegment": "Segment"})
    g["Rp_per_shipment"] = (g["Revenue"] / g["Shipments"].replace(0, np.nan)).fillna(0)
    return g

def _agg_sco(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty: return pd.DataFrame(columns=["SCO", "Shipments", "Revenue"])
    return df.groupby("SCO", as_index=False).agg(Shipments=("Revenue", "count"), Revenue=("Revenue", "sum"))

def _top_customers(df_curr: pd.DataFrame, df_prev: pd.DataFrame, segment_filter_top: str) -> pd.DataFrame:
    if df_curr.empty: return pd.DataFrame()
    df_c = df_curr[df_curr["_TopSegment"] == segment_filter_top].copy()
    df_p = df_prev[df_prev["_TopSegment"] == segment_filter_top].copy() if not df_prev.empty else pd.DataFrame()
    df_c = df_c[df_c["Customer"].astype(str).str.strip() != "-"]
    df_c["Customer"] = df_c["Customer"].astype(str).str.strip()
    df_c = df_c[df_c["Customer"] != ""]
    if df_c.empty: return pd.DataFrame()

    agg_c = df_c.groupby("Customer", as_index=False).agg(RevCurr=("Revenue", "sum"), Shipments=("Revenue", "count"))
    agg_p = df_p.groupby("Customer", as_index=False).agg(RevPrev=("Revenue", "sum")) if not df_p.empty else pd.DataFrame(columns=["Customer", "RevPrev"])

    merged = agg_c.merge(agg_p, on="Customer", how="left").fillna({"RevPrev": 0})
    # AMBIL UP TO 50 (Biar UI bisa milih Top 10/20/30)
    merged = merged.sort_values("RevCurr", ascending=False).head(50).reset_index(drop=True)
    merged["No"] = merged.index + 1
    merged["Growth"] = merged.apply(lambda r: "Baru" if r["RevPrev"] == 0 else f"{(r['RevCurr'] - r['RevPrev']) / r['RevPrev'] * 100:+.1f}%".replace(".", ","), axis=1)
    seg_total = df_c["Revenue"].sum()
    merged["Share"] = (merged["RevCurr"] / seg_total * 100).round(2) if seg_total else 0
    return merged

def _daily_and_cumulative(df: pd.DataFrame, month: pd.Period) -> tuple:
    if df.empty: return pd.DataFrame(), pd.DataFrame()
    import calendar
    n_days = calendar.monthrange(month.year, month.month)[1]
    all_days = pd.date_range(start=f"{month.year}-{month.month:02d}-01", end=f"{month.year}-{month.month:02d}-{n_days}", freq="D").date
    work = df.copy()
    work["Date_Only"] = work["Date"].dt.date
    g = work.groupby("Date_Only", as_index=False).agg(Revenue=("Revenue", "sum"), Shipments=("Revenue", "count"))
    full = pd.DataFrame({"Date_Only": list(all_days)})
    merged = full.merge(g, on="Date_Only", how="left").fillna({"Revenue": 0, "Shipments": 0})
    merged["CumulativeRevenue"] = merged["Revenue"].cumsum()
    merged["CumulativeShipments"] = merged["Shipments"].cumsum()
    return merged, merged.copy()

def _cashless_by_method(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty: return pd.DataFrame(columns=["Method", "Revenue", "Shipments"])
    m = df[df["_TopSegment"] == CASHLESS].copy()
    if m.empty: return pd.DataFrame(columns=["Method", "Revenue", "Shipments"])
    m["_Method"] = m["Payment_Method"].apply(_normalize_cashless_pm)
    return m.groupby("_Method", as_index=False).agg(Revenue=("Revenue", "sum"), Shipments=("Revenue", "count")).rename(columns={"_Method": "Method"}).sort_values("Revenue", ascending=False).reset_index(drop=True)

def prepare_report(df_global: pd.DataFrame, curr_month: pd.Period, prev_month: pd.Period) -> ReportData:
    df = df_global.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"])
    if "Customer" in df.columns: df["Customer"] = df["Customer"].astype(str).str.strip()
    if "SCO" in df.columns: df["SCO"] = df["SCO"].astype(str).str.strip()

    df["_TopSegment"] = df.apply(lambda r: _top_segment(r.get("KPI", ""), r.get("Payment_Method", "")), axis=1)
    df["_DetailSegment"] = df.apply(lambda r: _detail_segment(r.get("KPI", ""), r.get("Payment_Method", "")), axis=1)
    df_curr, df_prev = _slice_month(df, curr_month), _slice_month(df, prev_month)

    rd = ReportData(curr_month=curr_month, prev_month=prev_month, df_curr=df_curr, df_prev=df_prev)
    rd.revenue_curr, rd.revenue_prev = float(df_curr["Revenue"].sum()) if not df_curr.empty else 0.0, float(df_prev["Revenue"].sum()) if not df_prev.empty else 0.0
    rd.shipments_curr, rd.shipments_prev = len(df_curr), len(df_prev)
    rd.weight_curr, rd.weight_prev = float(pd.to_numeric(df_curr.get("Weight"), errors="coerce").sum()) if not df_curr.empty else 0.0, float(pd.to_numeric(df_prev.get("Weight"), errors="coerce").sum()) if not df_prev.empty else 0.0

    rd.segment_top_curr, rd.segment_top_prev = _agg_top(df_curr), _agg_top(df_prev)
    rd.segment_detail_curr, rd.segment_detail_prev = _agg_detail(df_curr), _agg_detail(df_prev)
    rd.sco_curr, rd.sco_prev = _agg_sco(df_curr), _agg_sco(df_prev)
    rd.top_cash = _top_customers(df_curr, df_prev, CASH_BASIS)
    rd.top_cashless = _top_customers(df_curr, df_prev, CASHLESS)
    rd.daily_curr, rd.cumulative_curr = _daily_and_cumulative(df_curr, curr_month)
    rd.cashless_by_method = _cashless_by_method(df_curr)

    if not df_curr.empty: rd.active_cust_curr = df_curr[df_curr["Customer"].notna() & (df_curr["Customer"] != "-")]["Customer"].nunique()
    if not df_prev.empty: rd.active_cust_prev = df_prev[df_prev["Customer"].notna() & (df_prev["Customer"] != "-")]["Customer"].nunique()

    if not rd.daily_curr.empty and rd.daily_curr["Revenue"].sum() > 0:
        idx_max = rd.daily_curr["Revenue"].idxmax()
        rd.highest_day = {"date": rd.daily_curr.loc[idx_max, "Date_Only"], "revenue": float(rd.daily_curr.loc[idx_max, "Revenue"])}
        idx_min = rd.daily_curr.loc[rd.daily_curr["Revenue"] > 0, "Revenue"].idxmin() if (rd.daily_curr["Revenue"] > 0).any() else None
        if idx_min is not None: rd.lowest_day = {"date": rd.daily_curr.loc[idx_min, "Date_Only"], "revenue": float(rd.daily_curr.loc[idx_min, "Revenue"])}

    st_c, st_p = rd.segment_top_curr.set_index("Segment"), rd.segment_top_prev.set_index("Segment")
    growths = {}
    for seg in (CASH_BASIS, CASHLESS, COD):
        vc, vp = float(st_c.loc[seg, "Revenue"]) if seg in st_c.index else 0.0, float(st_p.loc[seg, "Revenue"]) if seg in st_p.index else 0.0
        growths[seg] = ((vc - vp) / vp * 100) if vp > 0 else (float("inf") if vc > 0 else 0.0)
    if growths:
        rd.top_growth_segment = {"segment": max(growths.items(), key=lambda x: x[1])[0], "growth": max(growths.items(), key=lambda x: x[1])[1]}
        rd.worst_segment = {"segment": min(growths.items(), key=lambda x: x[1])[0], "growth": min(growths.items(), key=lambda x: x[1])[1]}
    return rd
