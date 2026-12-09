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
    if abs(v) >= 1_000_000: return f"{v/1_000_000:.0f}jt"
    if abs(v) >= 1_000: return f"{v/1_000:.0f}rb"
    return f"{v:.0f}"

def _save(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=180, bbox_inches="tight", facecolor="white", pad_inches=0.15)
    plt.close(fig)
    return buf.getvalue()

def segment_chart(segment_df: pd.DataFrame, theme: dict, chart_type: str = "donut", figsize=(6, 5.5)) -> bytes:
    df = segment_df[segment_df["Revenue"] > 0].copy()
    fig, ax = plt.subplots(figsize=figsize, facecolor="white")
    if df.empty:
        ax.text(0.5, 0.5, "Tidak ada data", ha="center", va="center", fontsize=14, color=GREY_MUTED, transform=ax.transAxes)
        ax.axis("off"); return _save(fig)

    colors_map = {"Cash Basis": theme["primary"], "Cashless": theme["secondary"], "COD Ongkir": theme["accent"]}
    colors = [colors_map.get(s, "#888") for s in df["Segment"]]
    total = df["Revenue"].sum()

    if chart_type == "bar":
        bars = ax.bar(df["Segment"], df["Revenue"], color=colors, edgecolor='white', linewidth=1.5)
        ax.yaxis.set_major_formatter(FuncFormatter(_fmt_rupiah_axis))
        for b in bars:
            h = b.get_height()
            if h > 0: ax.text(b.get_x() + b.get_width()/2, h, f"{h/1_000_000:.1f}jt", ha="center", va="bottom", fontsize=10, color=GREY_TEXT)
        ax.grid(True, alpha=0.2, linestyle="--", axis="y", color=GREY_MUTED); ax.set_axisbelow(True)
        ax.tick_params(colors=GREY_TEXT, labelsize=10)
        for spine in ["top", "right"]: ax.spines[spine].set_visible(False)
    elif chart_type == "pie":
        wedges, _ = ax.pie(df["Revenue"], colors=colors, startangle=90, wedgeprops=dict(edgecolor="white", linewidth=2))
        for w, (_, row) in zip(wedges, df.iterrows()):
            ang = (w.theta2 + w.theta1) / 2
            x, y = np.cos(np.radians(ang)) * 0.7, np.sin(np.radians(ang)) * 0.7
            pct = row["Revenue"] / total * 100
            ax.text(x, y, f"{pct:.1f}%".replace(".", ","), ha="center", va="center", fontsize=12, fontweight="bold", color="white")
        ax.legend(wedges, df["Segment"].tolist(), loc="lower center", bbox_to_anchor=(0.5, -0.1), ncol=3, frameon=False, fontsize=10)
        ax.set_aspect("equal")
    else: # donut
        wedges, _ = ax.pie(df["Revenue"], colors=colors, startangle=90, wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2))
        ax.text(0, 0.08, "Total", ha="center", va="center", fontsize=11, color=GREY_TEXT)
        ax.text(0, -0.12, f"Rp {total/1_000_000:.1f} jt".replace(".", ","), ha="center", va="center", fontsize=15, fontweight="bold", color=theme["primary"])
        for w, (_, row) in zip(wedges, df.iterrows()):
            ang = (w.theta2 + w.theta1) / 2
            x, y = np.cos(np.radians(ang)) * 0.79, np.sin(np.radians(ang)) * 0.79
            pct = row["Revenue"] / total * 100
            ax.text(x, y, f"{pct:.1f}%".replace(".", ","), ha="center", va="center", fontsize=12, fontweight="bold", color="white")
        ax.legend(wedges, df["Segment"].tolist(), loc="lower center", bbox_to_anchor=(0.5, -0.15), ncol=3, frameon=False, fontsize=10)
        ax.set_aspect("equal")
    
    plt.tight_layout()
    return _save(fig)

def cumulative_chart(daily_df: pd.DataFrame, chart_type: str, theme: dict, figsize=(10, 3.5)) -> bytes:
    df = daily_df.copy()
    fig, ax = plt.subplots(figsize=figsize, facecolor="white")
    if df.empty or df["CumulativeRevenue"].sum() == 0:
        ax.text(0.5, 0.5, "Tidak ada data", ha="center", va="center", fontsize=14, color=GREY_MUTED, transform=ax.transAxes)
        ax.axis("off"); return _save(fig)

    x, y = df["Date_Only"].apply(lambda d: d.day).values, df["CumulativeRevenue"].values

    if chart_type == "bar": ax.bar(x, y, color=theme["primary"], alpha=0.8, edgecolor=theme["secondary"], linewidth=0.5)
    elif chart_type == "area":
        ax.fill_between(x, y, alpha=0.3, color=theme["primary"])
        ax.plot(x, y, color=theme["primary"], linewidth=2.5)
    else: ax.plot(x, y, color=theme["primary"], linewidth=2.5, marker="o", markersize=4, markerfacecolor=theme["accent"], markeredgecolor=theme["primary"])

    ax.yaxis.set_major_formatter(FuncFormatter(_fmt_rupiah_axis))
    ax.grid(True, alpha=0.25, linestyle="--", color=GREY_MUTED); ax.set_axisbelow(True)
    ax.set_xlabel("Tanggal", fontsize=10, color=GREY_TEXT); ax.set_ylabel("Revenue", fontsize=10, color=GREY_TEXT)
    ax.tick_params(colors=GREY_TEXT, labelsize=9)
    for spine in ["top", "right"]: ax.spines[spine].set_visible(False)
    for spine in ["left", "bottom"]: ax.spines[spine].set_color(GREY_MUTED)
    plt.tight_layout()
    return _save(fig)

def mom_chart(seg_curr: pd.DataFrame, seg_prev: pd.DataFrame, curr_label: str, prev_label: str, theme: dict, chart_type: str = "bar", figsize=(10, 3.5)) -> bytes:
    segments = ["Cash Basis", "Cashless", "COD Ongkir"]
    prev_vals = [float(seg_prev[seg_prev["Segment"] == s]["Revenue"].sum()) if not seg_prev.empty else 0 for s in segments]
    curr_vals = [float(seg_curr[seg_curr["Segment"] == s]["Revenue"].sum()) if not seg_curr.empty else 0 for s in segments]

    fig, ax = plt.subplots(figsize=figsize, facecolor="white")
    x = np.arange(len(segments))

    if chart_type == "line":
        ax.plot(x, prev_vals, color=LIGHT_BLUE, marker="o", linewidth=2.5, label=prev_label)
        ax.plot(x, curr_vals, color=theme["primary"], marker="o", linewidth=2.5, label=curr_label)
        for i, v in enumerate(curr_vals):
            ax.text(i, v, f"{v/1_000_000:.1f}", ha="center", va="bottom", fontsize=9, color=GREY_TEXT)
    else: # bar
        w = 0.36
        ax.bar(x - w/2, prev_vals, w, label=prev_label, color=LIGHT_BLUE, edgecolor=theme["primary"], linewidth=0.8)
        ax.bar(x + w/2, curr_vals, w, label=curr_label, color=theme["primary"], edgecolor=theme["primary"], linewidth=0.8)
        for i, v in enumerate(curr_vals):
            if v > 0: ax.text(i + w/2, v, f"{v/1_000_000:.1f}", ha="center", va="bottom", fontsize=9, color=GREY_TEXT)

    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v/1_000_000:.0f} jt"))
    ax.set_xticks(x); ax.set_xticklabels(segments, fontsize=10)
    ax.grid(True, alpha=0.2, linestyle="--", axis="y", color=GREY_MUTED); ax.set_axisbelow(True)
    ax.legend(loc="upper right", frameon=False, fontsize=10)
    ax.tick_params(colors=GREY_TEXT, labelsize=9)
    for spine in ["top", "right"]: ax.spines[spine].set_visible(False)
    plt.tight_layout()
    return _save(fig)
