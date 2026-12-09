"""Chart engine untuk PPT Report KP Grand Taruma."""
import io
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
import pandas as pd
import numpy as np
from ppt_brand import GREY_TEXT, GREY_MUTED, LIGHT_BLUE


def _fmt_rupiah_axis(v, _):
    if abs(v) >= 1_000_000_000: return f"{v/1_000_000_000:.1f}M"
    if abs(v) >= 1_000_000: return f"{v/1_000_000:.1f}jt"
    if abs(v) >= 1_000: return f"{v/1_000:.0f}rb"
    return f"{v:.0f}"


def _style(ax):
    ax.grid(True, alpha=.20, linestyle="--", axis="y", color=GREY_MUTED)
    ax.set_axisbelow(True)
    ax.tick_params(colors=GREY_TEXT, labelsize=9)
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    for spine in ("left", "bottom"):
        ax.spines[spine].set_color("#D1D5DB")


def _save(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=200, bbox_inches="tight", facecolor="white", pad_inches=.15)
    plt.close(fig)
    return buf.getvalue()


def _empty_chart(figsize, message="Tidak ada data untuk ditampilkan"):
    fig, ax = plt.subplots(figsize=figsize, facecolor="white")
    ax.text(.5, .5, message, ha="center", va="center", fontsize=12, color=GREY_MUTED, transform=ax.transAxes)
    ax.axis("off")
    return _save(fig)


def segment_chart(segment_df: pd.DataFrame, theme: dict, chart_type="donut", figsize=(6, 5.5)) -> bytes:
    df = segment_df[segment_df["Revenue"] > 0].copy() if not segment_df.empty else pd.DataFrame()
    if df.empty: return _empty_chart(figsize)
    colors_map = {"Cash Basis": theme["primary"], "Cashless": theme["secondary"], "COD Ongkir": theme["accent"]}
    colors = [colors_map.get(s, "#888888") for s in df["Segment"]]
    total = float(df["Revenue"].sum())
    fig, ax = plt.subplots(figsize=figsize, facecolor="white")
    if chart_type in ("bar", "horizontal bar"):
        horizontal = chart_type == "horizontal bar"
        if horizontal:
            bars = ax.barh(df["Segment"], df["Revenue"], color=colors, height=.58)
            ax.invert_yaxis()
            for b in bars:
                ax.text(b.get_width(), b.get_y()+b.get_height()/2, f"  {b.get_width()/1e6:.1f} jt", va="center", fontsize=9, color=GREY_TEXT)
            ax.xaxis.set_major_formatter(FuncFormatter(_fmt_rupiah_axis))
        else:
            bars = ax.bar(df["Segment"], df["Revenue"], color=colors, width=.58)
            for b in bars:
                ax.text(b.get_x()+b.get_width()/2, b.get_height(), f"{b.get_height()/1e6:.1f} jt", ha="center", va="bottom", fontsize=9, color=GREY_TEXT)
            ax.yaxis.set_major_formatter(FuncFormatter(_fmt_rupiah_axis))
        _style(ax)
    else:
        wedges, _ = ax.pie(df["Revenue"], colors=colors, startangle=90,
                           wedgeprops=dict(width=.42 if chart_type == "donut" else 1, edgecolor="white", linewidth=2))
        for w, (_, row) in zip(wedges, df.iterrows()):
            ang = (w.theta2+w.theta1)/2
            radius = .78 if chart_type == "donut" else .62
            ax.text(np.cos(np.radians(ang))*radius, np.sin(np.radians(ang))*radius,
                    f"{row['Revenue']/total*100:.1f}%", ha="center", va="center", fontsize=10,
                    fontweight="bold", color="white")
        if chart_type == "donut":
            ax.text(0, .08, "TOTAL REVENUE", ha="center", fontsize=9, color=GREY_TEXT)
            ax.text(0, -.13, f"Rp {total/1e6:.1f} jt", ha="center", fontsize=14, fontweight="bold", color=theme["primary"])
        ax.legend(wedges, df["Segment"].tolist(), loc="lower center", bbox_to_anchor=(.5, -.12), ncol=3, frameon=False, fontsize=9)
        ax.set_aspect("equal")
    plt.tight_layout()
    return _save(fig)


def cumulative_chart(daily_df: pd.DataFrame, chart_type: str, theme: dict, figsize=(10, 3.5)) -> bytes:
    df = daily_df.copy()
    if df.empty or "CumulativeRevenue" not in df or df["CumulativeRevenue"].sum() == 0: return _empty_chart(figsize)
    x, y = df["Date_Only"].apply(lambda d: d.day).values, df["CumulativeRevenue"].values
    fig, ax = plt.subplots(figsize=figsize, facecolor="white")
    if chart_type == "bar":
        ax.bar(x, y, color=theme["primary"], alpha=.88, width=.72)
    elif chart_type == "area":
        ax.fill_between(x, y, alpha=.18, color=theme["primary"])
        ax.plot(x, y, color=theme["primary"], linewidth=2.6)
    elif chart_type == "line marker":
        ax.plot(x, y, color=theme["primary"], linewidth=2.5, marker="o", markersize=3.5, markerfacecolor=theme["accent"])
    else:
        ax.plot(x, y, color=theme["primary"], linewidth=2.8)
    ax.yaxis.set_major_formatter(FuncFormatter(_fmt_rupiah_axis))
    ax.set_xlabel("Tanggal", color=GREY_TEXT); ax.set_ylabel("Revenue kumulatif", color=GREY_TEXT)
    _style(ax); plt.tight_layout()
    return _save(fig)


def mom_chart(seg_curr, seg_prev, curr_label, prev_label, theme, chart_type="bar", figsize=(10, 3.5)) -> bytes:
    segments = ["Cash Basis", "Cashless", "COD Ongkir"]
    prev_vals = [float(seg_prev[seg_prev.Segment == s].Revenue.sum()) if not seg_prev.empty else 0 for s in segments]
    curr_vals = [float(seg_curr[seg_curr.Segment == s].Revenue.sum()) if not seg_curr.empty else 0 for s in segments]
    if sum(prev_vals)+sum(curr_vals) == 0: return _empty_chart(figsize)
    fig, ax = plt.subplots(figsize=figsize, facecolor="white")
    x = np.arange(len(segments))
    if chart_type == "line":
        ax.plot(x, prev_vals, color=LIGHT_BLUE, marker="o", linewidth=2.5, label=prev_label)
        ax.plot(x, curr_vals, color=theme["primary"], marker="o", linewidth=2.5, label=curr_label)
    elif chart_type == "stacked bar":
        ax.bar(x, prev_vals, color=LIGHT_BLUE, label=prev_label)
        ax.bar(x, curr_vals, bottom=prev_vals, color=theme["primary"], label=curr_label)
    else:
        w=.34
        ax.bar(x-w/2, prev_vals, w, label=prev_label, color=LIGHT_BLUE)
        ax.bar(x+w/2, curr_vals, w, label=curr_label, color=theme["primary"])
    ax.yaxis.set_major_formatter(FuncFormatter(_fmt_rupiah_axis))
    ax.set_xticks(x); ax.set_xticklabels(segments)
    ax.legend(frameon=False, fontsize=9)
    _style(ax); plt.tight_layout()
    return _save(fig)


def sco_chart(sco_df: pd.DataFrame, theme: dict, chart_type="horizontal bar", figsize=(8, 3.2)) -> bytes:
    if sco_df is None or sco_df.empty: return _empty_chart(figsize)
    df=sco_df.sort_values("Shipments", ascending=True).tail(15)
    fig, ax=plt.subplots(figsize=figsize, facecolor="white")
    if chart_type == "bar":
        bars=ax.bar(df["SCO"].astype(str), df["Shipments"], color=theme["primary"])
        ax.tick_params(axis="x", rotation=35)
        for b in bars: ax.text(b.get_x()+b.get_width()/2,b.get_height(),f"{b.get_height():.0f}",ha="center",va="bottom",fontsize=8)
    else:
        bars=ax.barh(df["SCO"].astype(str),df["Shipments"],color=theme["primary"],height=.6)
        for b in bars: ax.text(b.get_width(),b.get_y()+b.get_height()/2,f"  {b.get_width():.0f}",va="center",fontsize=8,color=GREY_TEXT)
    _style(ax); ax.set_xlabel("Jumlah shipment",color=GREY_TEXT); plt.tight_layout()
    return _save(fig)


def customer_chart(customer_df: pd.DataFrame, theme: dict, chart_type="horizontal bar", figsize=(8, 3.2)) -> bytes:
    if customer_df is None or customer_df.empty: return _empty_chart(figsize)
    df=customer_df.head(12).sort_values("RevCurr", ascending=True)
    fig, ax=plt.subplots(figsize=figsize, facecolor="white")
    if chart_type == "bar":
        bars=ax.bar(df["Customer"].astype(str),df["RevCurr"],color=theme["primary"])
        ax.tick_params(axis="x",rotation=45,labelsize=7)
        ax.yaxis.set_major_formatter(FuncFormatter(_fmt_rupiah_axis))
    else:
        bars=ax.barh(df["Customer"].astype(str),df["RevCurr"],color=theme["primary"],height=.62)
        for b in bars: ax.text(b.get_width(),b.get_y()+b.get_height()/2,f"  {b.get_width()/1e6:.1f} jt",va="center",fontsize=7,color=GREY_TEXT)
        ax.xaxis.set_major_formatter(FuncFormatter(_fmt_rupiah_axis))
    _style(ax); plt.tight_layout()
    return _save(fig)
