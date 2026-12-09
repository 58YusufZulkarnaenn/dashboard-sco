"""PPT Report Builder — single-page simplified UI (setup → slide expanders → generate)."""
import streamlit as st
import io
import os
import hashlib
import calendar
import traceback
import pandas as pd
import numpy as np
from pptx import Presentation

import ppt_charts as ch
import ppt_slides as sl
import ppt_data as dt
from ppt_brand import *


# ============================================================
# HELPERS
# ============================================================

def _load_logo_bytes():
    for path in ("logo.png", "assets/logo.png", "logo_jne.png", "logo_gt.png"):
        if os.path.exists(path):
            try:
                with open(path, "rb") as f:
                    return f.read()
            except Exception:
                pass
    try:
        from PIL import Image
        img = Image.new("RGB", (240, 240), (255, 255, 255))
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return buf.getvalue()
    except Exception:
        return b""


def _fmt_month(p):
    try:
        return format_month_id(p)
    except Exception:
        return str(p)


def _df_hash(df):
    h = hashlib.md5()
    h.update(str(len(df)).encode())
    if "Date" in df.columns and len(df) > 0:
        try:
            h.update(str(df["Date"].min()).encode())
            h.update(str(df["Date"].max()).encode())
        except Exception:
            pass
    return h.hexdigest()


def _insight_box(text, warning=False):
    cls = "insight-box insight-warning" if warning else "insight-box"
    st.markdown(f'<div class="{cls}">{text}</div>', unsafe_allow_html=True)


# ============================================================
# BUILD PPTX
# ============================================================

def _build_pptx(rd, theme, num_fmt, settings, logo_bytes):
    prs = Presentation()
    try:
        prs.slide_width = SLIDE_W
        prs.slide_height = SLIDE_H
    except Exception:
        pass

    sl.slide_cover(prs, rd, logo_bytes)
    sl.slide_summary(prs, rd, logo_bytes, theme, num_fmt,
                     show_table=settings["summary"]["show_table"])
    sl.slide_cumulative(prs, rd, logo_bytes, theme,
                        settings["cumulative"]["chart_type"], num_fmt,
                        show_table=settings["cumulative"]["show_table"])
    sl.slide_mom(prs, rd, logo_bytes, theme,
                 settings["mom"]["chart_type"], num_fmt,
                 show_table=settings["mom"]["show_table"])
    sl.slide_segment(prs, rd, logo_bytes, theme, num_fmt,
                     chart_type=settings["segment"]["chart_type"],
                     show_table=settings["segment"]["show_table"])
    sl.slide_productivity(prs, rd, logo_bytes, theme, num_fmt,
                          show_table=settings["productivity"]["show_table"],
                          chart_type=settings["productivity"]["chart_type"])
    sl.slide_new_member(prs, rd, logo_bytes,
                        manual_data=settings["new_member"]["manual_data"])
    sl.slide_top_cash(prs, rd, logo_bytes, theme, num_fmt,
                      top_n=settings["top_cash"]["top_n"],
                      chart_type=settings["top_cash"]["chart_type"],
                      show_table=settings["top_cash"]["show_table"])
    sl.slide_top_cashless(prs, rd, logo_bytes, theme, num_fmt,
                          top_n=settings["top_cashless"]["top_n"],
                          chart_type=settings["top_cashless"]["chart_type"],
                          show_table=settings["top_cashless"]["show_table"])
    sl.slide_highlight(prs, rd, logo_bytes, theme)
    sl.slide_problem_solving(prs, rd, logo_bytes, theme,
                             problem_rows=settings["problem"]["problem_rows"])
    sl.slide_closing(prs, rd, logo_bytes)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ============================================================
# PREVIEW — SUMMARY
# ============================================================

def _preview_summary(rd, theme, num_fmt, show_table):
    abbr = (num_fmt == "abbr")
    avg = rd.revenue_curr / rd.shipments_curr if rd.shipments_curr else 0
    delta = rd.revenue_curr - rd.revenue_prev
    growth = (delta / rd.revenue_prev * 100) if rd.revenue_prev else 0
    growth_label = format_pct(growth) if rd.revenue_prev else ("Baru" if rd.revenue_curr > 0 else "—")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Revenue", format_rupiah(rd.revenue_curr, abbreviated=abbr), delta=growth_label)
    c2.metric("Total Shipment", format_number(rd.shipments_curr),
              delta=f"Prev: {format_number(rd.shipments_prev)}")
    c3.metric("Avg Rev / Shipment", format_rupiah(avg, abbreviated=abbr),
              delta="Nilai rata-rata per shipment")
    c4.metric("Customer Aktif", format_number(rd.active_cust_curr),
              delta=f"Prev: {format_number(rd.active_cust_prev)}")

    growth_note = format_pct(growth, signed=False) if rd.revenue_prev else "basis pembanding 0; growth tidak dapat dihitung"
    parts = [f"Revenue {'naik' if delta >= 0 else 'turun'} "
             f"{format_rupiah(abs(delta), abbreviated=abbr)} ({growth_note})."]
    if rd.top_growth_segment:
        parts.append(f"Segmen tumbuh tertinggi: {rd.top_growth_segment['segment']}.")
    if rd.highest_day:
        parts.append(f"Hari revenue tertinggi: {rd.highest_day['date'].strftime('%d %B')} "
                     f"({format_rupiah(rd.highest_day['revenue'], abbreviated=abbr)}).")
    _insight_box("💡 " + " ".join(parts))

    if show_table:
        prev_label, curr_label = _fmt_month(rd.prev_month), _fmt_month(rd.curr_month)
        tbl = pd.DataFrame([
            ["Revenue", format_rupiah(rd.revenue_prev, abbreviated=abbr),
             format_rupiah(rd.revenue_curr, abbreviated=abbr), growth_label],
            ["Shipment", format_number(rd.shipments_prev),
             format_number(rd.shipments_curr),
             f"{rd.shipments_curr - rd.shipments_prev:+,}".replace(",", ".")],
            ["Customer Aktif", format_number(rd.active_cust_prev),
             format_number(rd.active_cust_curr),
             f"{rd.active_cust_curr - rd.active_cust_prev:+,}".replace(",", ".")],
            ["Berat (kg)", format_number(int(rd.weight_prev)),
             format_number(int(rd.weight_curr)),
             f"{rd.weight_curr - rd.weight_prev:+,.0f}".replace(",", ".")],
        ], columns=["Metrik", prev_label, curr_label, "Perubahan"])
        st.dataframe(tbl, use_container_width=True, hide_index=True)


# ============================================================
# PREVIEW — CUMULATIVE
# ============================================================

def _preview_cumulative(rd, theme, num_fmt, chart_type, show_table):
    if rd.daily_curr.empty or rd.daily_curr["CumulativeRevenue"].sum() == 0:
        st.info("Tidak ada data harian untuk bulan ini.")
        return
    png = ch.cumulative_chart(rd.daily_curr, chart_type, theme,
                              figsize=(10, 3.5 if show_table else 5))
    st.image(png)
    if show_table:
        df = rd.daily_curr.copy()
        df["week"] = pd.cut(df["Date_Only"].apply(lambda d: d.day),
                            bins=[0, 7, 14, 21, 31],
                            labels=["Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4"])
        weekly = df.groupby("week", observed=True).agg(
            Revenue=("Revenue", "sum"), Cum=("CumulativeRevenue", "last")).reset_index()
        abbr = (num_fmt == "abbr")
        rows = [["Periode", "Revenue Minggu Ini", "Kumulatif"]]
        for _, r in weekly.iterrows():
            rows.append([str(r["week"]),
                         format_rupiah(float(r["Revenue"]), abbreviated=abbr),
                         format_rupiah(float(r["Cum"]), abbreviated=abbr)])
        rows.append(["Total", format_rupiah(rd.revenue_curr, abbreviated=abbr),
                     format_rupiah(rd.revenue_curr, abbreviated=abbr)])
        st.dataframe(pd.DataFrame(rows[1:], columns=rows[0]),
                     use_container_width=True, hide_index=True)


# ============================================================
# PREVIEW — MOM
# ============================================================

def _preview_mom(rd, theme, num_fmt, chart_type, show_table):
    abbr = (num_fmt == "abbr")
    prev_rev, curr_rev = rd.revenue_prev, rd.revenue_curr
    delta = curr_rev - prev_rev
    growth = ((curr_rev - prev_rev) / prev_rev * 100) if prev_rev > 0 else 0.0
    growth_label = format_pct(growth) if prev_rev > 0 else ("Baru" if curr_rev > 0 else "—")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric(f"Revenue {_fmt_month(rd.prev_month)}", format_rupiah(prev_rev, abbreviated=abbr))
    c2.metric(f"Revenue {_fmt_month(rd.curr_month)}", format_rupiah(curr_rev, abbreviated=abbr))
    c3.metric("Growth MoM", growth_label, delta=format_rupiah(delta, abbreviated=abbr))
    c4.metric("Selisih", format_rupiah(delta, abbreviated=abbr))

    if rd.segment_top_curr.empty:
        st.info("Tidak ada data segmen.")
        return
    png = ch.mom_chart(rd.segment_top_curr, rd.segment_top_prev,
                       _fmt_month(rd.curr_month), _fmt_month(rd.prev_month),
                       theme, chart_type=chart_type,
                       figsize=(10, 3.2 if show_table else 4.5))
    st.image(png)

    if show_table:
        rows = [["Segmen", "Prev", "Curr", "Growth"]]
        for seg in ("Cash Basis", "Cashless", "COD Ongkir"):
            vc = float(rd.segment_top_curr[rd.segment_top_curr["Segment"] == seg]["Revenue"].sum())
            vp = float(rd.segment_top_prev[rd.segment_top_prev["Segment"] == seg]["Revenue"].sum())
            g = f"{(vc - vp) / vp * 100:+.1f}%".replace(".", ",") if vp > 0 else ("Baru" if vc > 0 else "—")
            rows.append([seg, format_rupiah(vp, abbreviated=abbr),
                         format_rupiah(vc, abbreviated=abbr), g])
        rows.append(["Total", format_rupiah(prev_rev, abbreviated=abbr),
                     format_rupiah(curr_rev, abbreviated=abbr), growth_label])
        st.dataframe(pd.DataFrame(rows[1:], columns=rows[0]),
                     use_container_width=True, hide_index=True)


# ============================================================
# PREVIEW — SEGMENT
# ============================================================

def _preview_segment(rd, theme, num_fmt, chart_type, show_table):
    if rd.segment_top_curr.empty:
        st.info("Tidak ada data segmen.")
        return
    png = ch.segment_chart(rd.segment_top_curr, theme, chart_type=chart_type,
                           figsize=(6, 5.5) if show_table else (10, 5))
    st.image(png)

    if show_table:
        abbr = (num_fmt == "abbr")
        total_rev = rd.revenue_curr
        st_dict = rd.segment_top_curr.set_index("Segment")
        dt_dict = rd.segment_detail_curr.set_index("Segment") if not rd.segment_detail_curr.empty else pd.DataFrame()

        def _row(name, rev, shp, indent=False):
            share = (rev / total_rev * 100) if total_rev else 0
            return [f"{'   – ' if indent else ''}{name}",
                    format_number(shp),
                    format_rupiah(rev, abbreviated=abbr),
                    f"{share:.1f}%".replace(".", ","),
                    format_rupiah(rev / shp if shp else 0, abbreviated=abbr)]

        def _seg_row(name):
            if name in st_dict.index:
                return _row(name, float(st_dict.loc[name, "Revenue"]), int(st_dict.loc[name, "Shipments"]))
            return _row(name, 0, 0)

        rows = [["Segmen", "Shpmt", "Revenue", "Share", "Rp/shpmt"]]
        rows.append(_seg_row("Cash Basis"))
        for sub in ("Cash", "e-Payment"):
            if sub in dt_dict.index:
                rows.append(_row(sub, float(dt_dict.loc[sub, "Revenue"]),
                                 int(dt_dict.loc[sub, "Shipments"]), indent=True))
        rows.append(_seg_row("Cashless"))
        if not rd.cashless_by_method.empty:
            for _, r in rd.cashless_by_method.head(3).iterrows():
                shp = int(r["Shipments"])
                rev = float(r["Revenue"])
                rows.append([f"   – {r['Method']}",
                             format_number(shp),
                             format_rupiah(rev, abbreviated=abbr),
                             f"{(rev / total_rev * 100):.1f}%" if total_rev else "0,0%",
                             format_rupiah(rev / shp if shp else 0, abbreviated=abbr)])
        rows.append(_seg_row("COD Ongkir"))
        rows.append(["Total", format_number(rd.shipments_curr),
                     format_rupiah(rd.revenue_curr, abbreviated=abbr), "100,0%",
                     format_rupiah(rd.revenue_curr / rd.shipments_curr if rd.shipments_curr else 0,
                                   abbreviated=abbr)])
        st.dataframe(pd.DataFrame(rows[1:], columns=rows[0]),
                     use_container_width=True, hide_index=True)


# ============================================================
# PREVIEW — PRODUCTIVITY
# ============================================================

def _preview_productivity(rd, theme, num_fmt, chart_type, show_table):
    abbr = (num_fmt == "abbr")
    n_days = calendar.monthrange(rd.curr_month.year, rd.curr_month.month)[1]
    sco_aktif = rd.sco_curr["SCO"].nunique() if not rd.sco_curr.empty else 0

    c1, c2, c3 = st.columns(3)
    c1.metric("Total Entry", format_number(rd.shipments_curr),
              delta=f"Prev: {format_number(rd.shipments_prev)}")
    c2.metric("Rata-rata Entry/Hari",
              f"{rd.shipments_curr / n_days:.1f}" if n_days else "0",
              delta=f"Basis {n_days} hari")
    c3.metric("SCO Aktif", str(sco_aktif), delta="SCO dengan transaksi")

    if rd.sco_curr.empty:
        st.info("Data SCO belum tersedia.")
        return

    merged = rd.sco_curr.merge(
        rd.sco_prev[["SCO", "Shipments"]].rename(columns={"Shipments": "PrevEntry"}),
        on="SCO", how="left").fillna({"PrevEntry": 0})
    merged["PrevEntry"] = merged["PrevEntry"].astype(int)
    merged["Delta"] = merged["Shipments"] - merged["PrevEntry"]
    merged["EntryPerDay"] = (merged["Shipments"] / n_days).round(1) if n_days else 0
    merged = merged.sort_values("Shipments", ascending=False)

    if chart_type != "none":
        png = ch.sco_chart(merged, theme, chart_type=chart_type,
                           figsize=(11, 2.6 if show_table else 4.5))
        st.image(png)

    if show_table:
        rows = [["SCO", "Entry Prev", "Entry Curr", "Δ", "Revenue", "Entry/Hari"]]
        for _, r in merged.head(10).iterrows():
            rows.append([str(r["SCO"]),
                         format_number(int(r["PrevEntry"])),
                         format_number(int(r["Shipments"])),
                         f"{int(r['Delta']):+d}",
                         format_rupiah(r["Revenue"], abbreviated=abbr),
                         f"{r['EntryPerDay']:.1f}"])
        rows.append(["Total", format_number(rd.shipments_prev),
                     format_number(rd.shipments_curr),
                     f"{rd.shipments_curr - rd.shipments_prev:+d}",
                     format_rupiah(rd.revenue_curr, abbreviated=abbr),
                     f"{rd.shipments_curr / n_days:.1f}" if n_days else "0"])
        st.dataframe(pd.DataFrame(rows[1:], columns=rows[0]),
                     use_container_width=True, hide_index=True)


# ============================================================
# PREVIEW — NEW MEMBER
# ============================================================

def _preview_new_member(manual_data):
    curr = int(manual_data.get("current", 0) or 0)
    prev = int(manual_data.get("previous", 0) or 0)
    delta = curr - prev
    growth = (delta / prev * 100) if prev else 0
    growth_label = format_pct(growth) if prev else ("Baru" if curr > 0 else "—")

    c1, c2, c3 = st.columns(3)
    c1.metric("New Member Bulan Ini", format_number(curr))
    c2.metric("Bulan Sebelumnya", format_number(prev))
    c3.metric("Growth", growth_label, delta=f"Selisih {delta:+,}".replace(",", "."))

    note = str(manual_data.get("note", "")).strip()
    if note:
        _insight_box(note)

    sco_rows = manual_data.get("sco", []) or []
    if sco_rows:
        df = pd.DataFrame(sco_rows).rename(columns={"sco": "SCO", "count": "New Member"})
        st.dataframe(df, use_container_width=True, hide_index=True)
    else:
        st.caption("(Belum ada breakdown per SCO — bisa diisi di form bawah ini.)")


# ============================================================
# PREVIEW — TOP CUSTOMER
# ============================================================

def _preview_top_customer(rd, theme, num_fmt, segment_label, top_n, chart_type, show_table, top_df):
    if top_df is None or top_df.empty:
        st.info(f"Tidak ada data customer {segment_label}.")
        return
    abbr = (num_fmt == "abbr")
    top = top_df.head(top_n).copy()

    if chart_type != "none":
        col_chart, col_tbl = st.columns([1, 2])
        with col_chart:
            png = ch.customer_chart(top, theme, chart_type=chart_type, figsize=(5.0, 4.6))
            st.image(png)
        target = col_tbl
    else:
        target = st.container() # <--- UDAH DIBENERIN DI SINI BRO

    if show_table:
        with target:
            rows = [["No", "Customer", "Rev Prev", "Rev Curr", "Growth", "Shpmt", "Share"]]
            for _, r in top.iterrows():
                rows.append([str(int(r["No"])),
                             str(r["Customer"])[:26],
                             format_rupiah(float(r["RevPrev"]), abbreviated=abbr),
                             format_rupiah(float(r["RevCurr"]), abbreviated=abbr),
                             str(r["Growth"]),
                             format_number(int(r["Shipments"])),
                             f"{r['Share']:.1f}%".replace(".", ",")])
            st.dataframe(pd.DataFrame(rows[1:], columns=rows[0]),
                         use_container_width=True, hide_index=True,
                         height=min(560, 36 * (top_n + 1)))


# ============================================================
# PREVIEW — HIGHLIGHT
# ============================================================

def _preview_highlight(rd):
    cells = [("Total Revenue", format_rupiah(rd.revenue_curr, abbreviated=False),
              f"{format_number(rd.shipments_curr)} shipment tercatat.")]
    delta = rd.revenue_curr - rd.revenue_prev
    growth = (delta / rd.revenue_prev * 100) if rd.revenue_prev > 0 else 0
    cells.append((f"Revenue vs {_fmt_month(rd.prev_month)}", format_pct(growth),
                  f"{format_rupiah(rd.revenue_prev, abbreviated=False)} → "
                  f"{format_rupiah(rd.revenue_curr, abbreviated=False)}"))
    if rd.top_growth_segment:
        cells.append(("Segmen Tumbuh",
                      f"{rd.top_growth_segment['segment']}  {format_pct(rd.top_growth_segment['growth'])}",
                      "Kenaikan tertinggi" if rd.top_growth_segment["growth"] > 0 else "Tidak ada kenaikan"))
    if rd.worst_segment:
        cells.append(("Segmen Turun",
                      f"{rd.worst_segment['segment']}  {format_pct(rd.worst_segment['growth'])}",
                      "Perlu perhatian khusus"))
    if not rd.top_cash.empty:
        seg_rev = float(rd.df_curr[rd.df_curr["_TopSegment"] == "Cash Basis"]["Revenue"].sum())
        top20_share = (float(rd.top_cash["RevCurr"].sum()) / seg_rev * 100) if seg_rev else 0
        cells.append(("Top 20 Cust Cash", f"{top20_share:.1f}%".replace(".", ","),
                      f"Basis {format_number(rd.df_curr[rd.df_curr['_TopSegment'] == 'Cash Basis']['Customer'].nunique())} aktif"))
    if rd.highest_day:
        cells.append(("Hari Rev Tertinggi",
                      rd.highest_day["date"].strftime("%d %b"),
                      format_rupiah(rd.highest_day["revenue"], abbreviated=False)))

    for i in range(0, len(cells[:6]), 3):
        cols = st.columns(3)
        for j, col in enumerate(cols):
            if i + j < len(cells[:6]):
                label, val, sub = cells[i + j]
                with col:
                    st.metric(label.upper(), val)
                    st.caption(sub)


# ============================================================
# PREVIEW — PROBLEM SOLVING
# ============================================================

def _preview_problem(problem_rows):
    if not problem_rows:
        st.caption("(Belum ada problem/action plan — bisa diisi di form bawah ini.)")
    else:
        rows = [["No", "Problem", "Data/Fakta", "Akar Masalah", "Action Plan", "PIC/Status/Due"]]
        for i, r in enumerate(problem_rows, 1):
            rows.append([str(i),
                         str(r.get("problem", "")),
                         str(r.get("facts", "")),
                         str(r.get("cause", "")),
                         str(r.get("action", "")),
                         f"{r.get('pic', '')} / {r.get('status', '')} / {r.get('due', '')}"])
        st.dataframe(pd.DataFrame(rows[1:], columns=rows[0]),
                     use_container_width=True, hide_index=True)


# ============================================================
# MAIN RENDER
# ============================================================

def render_ppt_report_page(df_global):
    st.title("📊 PPT Report Generator")
    st.caption("Setup → atur tiap slide → generate PPTX.")

    if df_global is None or df_global.empty:
        st.error("Data kosong. Tidak bisa membuat report.")
        return

    df = df_global.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"])
    if df.empty:
        st.error("Tidak ada data dengan tanggal valid.")
        return

    all_months = sorted(pd.PeriodIndex(df["Date"].dt.to_period("M")).unique())
    if not all_months:
        st.error("Tidak ada bulan dengan data.")
        return

    # ================= SETUP =================
    st.markdown("### ⚙️ Setup")
    sc1, sc2, sc3, sc4 = st.columns([1, 1, 1, 1])
    theme_names = list(THEMES.keys()) if THEMES else ["default"]
    default_theme_idx = theme_names.index("jne") if "jne" in theme_names else 0
    with sc1:
        theme_name = st.selectbox("🎨 Tema", theme_names, index=default_theme_idx,
                                  key="ppt_theme")
    with sc2:
        curr_month = st.selectbox("📅 Bulan Report", all_months,
                                  index=len(all_months) - 1,
                                  format_func=_fmt_month, key="ppt_curr_month")
    with sc3:
        prev_candidates = [m for m in all_months if m < curr_month]
        if not prev_candidates:
            st.warning("Tidak ada bulan sebelum bulan report.")
            prev_month = curr_month - 1
        else:
            prev_month = st.selectbox("📅 Bulan Pembanding", prev_candidates,
                                      index=len(prev_candidates) - 1,
                                      format_func=_fmt_month, key="ppt_prev_month")
    with sc4:
        num_fmt = st.radio("🔢 Format Angka", ["full", "abbr"], index=1,
                           horizontal=True, key="ppt_num_fmt",
                           help="full = Rp 12.345.678 · abbr = Rp 12,3 jt")

    theme = THEMES.get(theme_name) or {"primary": "#0f9b8e", "secondary": "#ffd166", "accent": "#00b4d8"}

    # color chips preview
    chips = st.columns(3)
    for i, key in enumerate(("primary", "secondary", "accent")):
        with chips[i]:
            st.markdown(
                f"<div style='background:{theme.get(key, '#888')};padding:6px;border-radius:8px;"
                f"text-align:center;color:white;font-size:11px;font-weight:600'>"
                f"{key.upper()}</div>", unsafe_allow_html=True)

    # Prepare data with session_state cache
    cache_key = (_df_hash(df_global), str(curr_month), str(prev_month))
    if st.session_state.get("ppt_rd_key") != cache_key:
        with st.spinner("Menyiapkan report data..."):
            try:
                st.session_state["ppt_rd"] = dt.prepare_report(df_global, curr_month, prev_month)
                st.session_state["ppt_rd_key"] = cache_key
            except Exception as e:
                st.error(f"Gagal prepare data: {e}")
                st.code(traceback.format_exc())
                return
    rd = st.session_state["ppt_rd"]

    st.markdown("---")
    st.markdown("### 📑 Konfigurasi Slide")
    st.caption("Klik tiap slide di bawah untuk atur jenis chart & lihat preview.")

    settings = {}

    # ---------- 1. COVER ----------
    with st.expander("1/12 · 🎨 Cover", expanded=False):
        cover_theme = st.selectbox("Cover Theme", ["Default"],
                                   key="ppt_cover_theme",
                                   help="Coming soon: pilihan tema cover custom")
        settings["cover"] = {"cover_theme": cover_theme}
        st.caption(f"Preview: cover slide dengan judul, periode "
                   f"**{_fmt_month(curr_month)}** vs pembanding **{_fmt_month(prev_month)}**, dan logo.")

    # ---------- 2. SUMMARY ----------
    with st.expander("2/12 · 📋 Executive Summary", expanded=False):
        show_tbl = st.checkbox("Tampilkan tabel perbandingan", value=True,
                               key="ppt_summary_tbl")
        settings["summary"] = {"show_table": show_tbl}
        _preview_summary(rd, theme, num_fmt, show_tbl)

    # ---------- 3. CUMULATIVE ----------
    with st.expander("3/12 · 📈 Revenue Kumulatif Harian", expanded=False):
        cc1, cc2 = st.columns([2, 1])
        with cc1:
            cum_type = st.selectbox("Jenis Chart",
                                    ["line", "area", "bar", "line marker"],
                                    key="ppt_cum_type")
        with cc2:
            cum_tbl = st.checkbox("Tampilkan tabel mingguan", value=True,
                                  key="ppt_cum_tbl")
        settings["cumulative"] = {"chart_type": cum_type, "show_table": cum_tbl}
        _preview_cumulative(rd, theme, num_fmt, cum_type, cum_tbl)

    # ---------- 4. MOM ----------
    with st.expander("4/12 · 📊 Pertumbuhan MoM per Segmen", expanded=False):
        mc1, mc2 = st.columns([2, 1])
        with mc1:
            mom_type = st.selectbox("Jenis Chart",
                                    ["bar", "stacked bar", "line"],
                                    key="ppt_mom_type")
        with mc2:
            mom_tbl = st.checkbox("Tampilkan tabel per segmen", value=True,
                                  key="ppt_mom_tbl")
        settings["mom"] = {"chart_type": mom_type, "show_table": mom_tbl}
        _preview_mom(rd, theme, num_fmt, mom_type, mom_tbl)

    # ---------- 5. SEGMENT ----------
    with st.expander("5/12 · 🍩 Breakdown Revenue per Segmen", expanded=False):
        sg1, sg2 = st.columns([2, 1])
        with sg1:
            seg_type = st.selectbox("Jenis Chart",
                                    ["donut", "pie", "bar", "horizontal bar"],
                                    key="ppt_seg_type")
        with sg2:
            seg_tbl = st.checkbox("Tampilkan tabel detail", value=True,
                                  key="ppt_seg_tbl")
        settings["segment"] = {"chart_type": seg_type, "show_table": seg_tbl}
        _preview_segment(rd, theme, num_fmt, seg_type, seg_tbl)

    # ---------- 6. PRODUCTIVITY ----------
    with st.expander("6/12 · 👨‍💼 Productivity SCO", expanded=False):
        pc1, pc2 = st.columns([2, 1])
        with pc1:
            prod_type = st.selectbox("Jenis Chart",
                                     ["horizontal bar", "bar", "none"],
                                     key="ppt_prod_type")
        with pc2:
            prod_tbl = st.checkbox("Tampilkan tabel SCO", value=True,
                                   key="ppt_prod_tbl")
        settings["productivity"] = {"chart_type": prod_type, "show_table": prod_tbl}
        _preview_productivity(rd, theme, num_fmt, prod_type, prod_tbl)

    # ---------- 7. NEW MEMBER ----------
    with st.expander("7/12 · 🆕 Pencapaian New Member", expanded=False):
        st.caption("Slide ini butuh input manual. Default kosong.")
        nm1, nm2 = st.columns(2)
        with nm1:
            nm_curr = st.number_input("New Member Bulan Ini", min_value=0, value=0,
                                       step=1, key="ppt_nm_curr")
        with nm2:
            nm_prev = st.number_input("New Member Bulan Sebelumnya", min_value=0,
                                       value=0, step=1, key="ppt_nm_prev")
        nm_note = st.text_area("Catatan / Insight (opsional)", value="",
                                key="ppt_nm_note", height=80)
        st.markdown("**Breakdown per SCO** (opsional):")
        sco_seed = pd.DataFrame([{"SCO": "", "Count": 0}] * 3)
        sco_edited = st.data_editor(sco_seed, num_rows="dynamic",
                                     key="ppt_nm_sco_editor",
                                     use_container_width=True)
        sco_rows = []
        for _, r in sco_edited.iterrows():
            nama = str(r.get("SCO", "")).strip()
            if nama:
                try:
                    cnt = int(r.get("Count", 0) or 0)
                except Exception:
                    cnt = 0
                sco_rows.append({"sco": nama, "count": cnt})
        manual_data = {"current": nm_curr, "previous": nm_prev,
                       "note": nm_note, "sco": sco_rows}
        settings["new_member"] = {"manual_data": manual_data}
        _preview_new_member(manual_data)

    # ---------- 8. TOP CASH ----------
    with st.expander("8/12 · 💰 Top Customer Cash", expanded=False):
        tc1, tc2, tc3 = st.columns(3)
        with tc1:
            tc_topn = st.selectbox("Top N", [10, 15, 20, 30, 50], index=2,
                                    key="ppt_tc_topn")
        with tc2:
            tc_type = st.selectbox("Jenis Chart",
                                    ["none", "horizontal bar", "bar"],
                                    key="ppt_tc_type")
        with tc3:
            tc_tbl = st.checkbox("Tampilkan tabel", value=True,
                                  key="ppt_tc_tbl")
        settings["top_cash"] = {"top_n": tc_topn, "chart_type": tc_type,
                                 "show_table": tc_tbl}
        _preview_top_customer(rd, theme, num_fmt, "Cash", tc_topn, tc_type,
                              tc_tbl, rd.top_cash)

    # ---------- 9. TOP CASHLESS ----------
    with st.expander("9/12 · 💳 Top Customer Cashless", expanded=False):
        tl1, tl2, tl3 = st.columns(3)
        with tl1:
            tl_topn = st.selectbox("Top N", [10, 15, 20, 30, 50], index=2,
                                    key="ppt_tl_topn")
        with tl2:
            tl_type = st.selectbox("Jenis Chart",
                                    ["none", "horizontal bar", "bar"],
                                    key="ppt_tl_type")
        with tl3:
            tl_tbl = st.checkbox("Tampilkan tabel", value=True,
                                  key="ppt_tl_tbl")
        settings["top_cashless"] = {"top_n": tl_topn, "chart_type": tl_type,
                                     "show_table": tl_tbl}
        _preview_top_customer(rd, theme, num_fmt, "Cashless", tl_topn, tl_type,
                              tl_tbl, rd.top_cashless)

    # ---------- 10. HIGHLIGHT ----------
    with st.expander("10/12 · ⭐ Highlight", expanded=False):
        settings["highlight"] = {}
        _preview_highlight(rd)

    # ---------- 11. PROBLEM SOLVING ----------
    with st.expander("11/12 · 🛠️ Problem Solving & Action Plan", expanded=False):
        st.caption("Slide ini butuh input manual. Default kosong.")
        prob_seed = pd.DataFrame([{
            "Problem": "", "Data / Fakta": "", "Akar Masalah": "",
            "Action Plan": "", "PIC": "", "Status": "", "Due": ""
        }] * 3)
        prob_edited = st.data_editor(prob_seed, num_rows="dynamic",
                                      key="ppt_problem_editor",
                                      use_container_width=True)
        prob_rows = []
        for _, r in prob_edited.iterrows():
            if str(r.get("Problem", "")).strip():
                prob_rows.append({
                    "problem": r.get("Problem", ""),
                    "facts": r.get("Data / Fakta", ""),
                    "cause": r.get("Akar Masalah", ""),
                    "action": r.get("Action Plan", ""),
                    "pic": r.get("PIC", ""),
                    "status": r.get("Status", ""),
                    "due": r.get("Due", ""),
                })
        settings["problem"] = {"problem_rows": prob_rows}
        _preview_problem(prob_rows)

    # ---------- 12. CLOSING ----------
    with st.expander("12/12 · 🙏 Closing", expanded=False):
        settings["closing"] = {}
        st.caption("Preview: slide penutup (template statis).")
        st.markdown("> **Terima Kasih** — *Connecting Happiness* — "
                    f"Laporan Kinerja {_fmt_month(curr_month)} · KP Grand Taruma")

    # ================= GENERATE =================
    st.markdown("---")
    st.markdown("### 🚀 Generate PPTX")
    if st.button("🎯 Build PPTX", type="primary", use_container_width=True):
        with st.spinner("Membangun 12 slide..."):
            try:
                logo_bytes = _load_logo_bytes()
                pptx_bytes = _build_pptx(rd, theme, num_fmt, settings, logo_bytes)
                st.session_state["ppt_bytes"] = pptx_bytes
                fname = f"Laporan_{_fmt_month(curr_month).replace(' ', '_')}.pptx"
                st.session_state["ppt_filename"] = fname
                st.success(f"✅ PPTX siap — {len(pptx_bytes) // 1024} KB")
            except Exception as e:
                st.error(f"Gagal build PPTX: {e}")
                st.code(traceback.format_exc())

    if "ppt_bytes" in st.session_state:
        st.download_button(
            "📥 Download PPTX",
            data=st.session_state["ppt_bytes"],
            file_name=st.session_state.get("ppt_filename", "report.pptx"),
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True,
        )
