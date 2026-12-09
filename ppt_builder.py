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
    try: return format_month_id(p)
    except Exception: return str(p)

def _df_hash(df):
    h = hashlib.md5()
    h.update(str(len(df)).encode())
    if "Date" in df.columns and len(df) > 0:
        try:
            h.update(str(df["Date"].min()).encode())
            h.update(str(df["Date"].max()).encode())
        except Exception: pass
    return h.hexdigest()

def _insight_box(text, warning=False):
    cls = "insight-box insight-warning" if warning else "insight-box"
    st.markdown(f'<div class="{cls}">{text}</div>', unsafe_allow_html=True)

def _build_pptx(rd, theme, num_fmt, settings, logo_bytes):
    prs = Presentation()
    try:
        prs.slide_width = SLIDE_W
        prs.slide_height = SLIDE_H
    except Exception: pass

    sl.slide_cover(prs, rd, logo_bytes)
    sl.slide_summary(prs, rd, logo_bytes, theme, num_fmt, target_rev=settings["summary"]["target_rev"])
    sl.slide_cumulative(prs, rd, logo_bytes, theme, settings["cumulative"]["chart_type"], num_fmt, show_table=True)
    sl.slide_mom(prs, rd, logo_bytes, theme, settings["mom"]["chart_type"], num_fmt, show_table=True)
    sl.slide_segment(prs, rd, logo_bytes, theme, num_fmt)
    sl.slide_productivity(prs, rd, logo_bytes, theme, num_fmt, chart_type="bar")
    sl.slide_new_member(prs, rd, logo_bytes)
    sl.slide_top_cash(prs, rd, logo_bytes, theme, num_fmt, top_n=20)
    sl.slide_top_cashless(prs, rd, logo_bytes, theme, num_fmt, top_n=20)
    sl.slide_highlight(prs, rd, logo_bytes, theme)
    sl.slide_problem_solving(prs, rd, logo_bytes, theme, problem_rows=settings["problem"]["problem_rows"])
    sl.slide_closing(prs, rd, logo_bytes)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()

# PREVIEWS
def _preview_summary(rd, theme, num_fmt, target_rev):
    abbr = (num_fmt == "abbr")
    curr_rev = rd.revenue_curr
    ach = (curr_rev / target_rev * 100) if target_rev else 0
    selisih = curr_rev - target_rev
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Target Revenue", format_rupiah(target_rev, abbr))
    c2.metric("Realisasi Revenue", format_rupiah(curr_rev, abbr), delta=f"{format_number(rd.shipments_curr)} shpmt")
    c3.metric("Achievement vs Target", format_pct(ach, signed=False))
    c4.metric("Selisih vs Target", format_rupiah(selisih, abbr))

def _preview_cumulative(rd, theme, num_fmt, chart_type):
    png = ch.cumulative_chart(rd.daily_curr, chart_type, theme, figsize=(10, 3.5))
    st.image(png)

def _preview_mom(rd, theme, num_fmt, chart_type):
    png = ch.mom_chart(rd.segment_top_curr, rd.segment_top_prev, _fmt_month(rd.curr_month), _fmt_month(rd.prev_month), theme, chart_type=chart_type, figsize=(10, 3.2))
    st.image(png)

def _preview_segment(rd, theme, num_fmt):
    # Sekarang murni tabel, gua tampilin dataframe aja
    st.info("Slide ini berisi tabel murni (tanpa chart) sesuai template.")

def _preview_productivity(rd, theme, num_fmt):
    png = ch.sco_chart(rd.sco_curr, theme, chart_type="bar", figsize=(10, 3.0))
    st.image(png)

def _preview_top_customer(rd, num_fmt, segment_label, top_df):
    st.info(f"Slide ini berisi tabel Top 20 Customer {segment_label} murni.")

def _preview_highlight(rd):
    st.info("Slide ini berisi 6 kotak ringkasan (Achievement, Growth, Segmen, dll).")

def _preview_problem(problem_rows):
    st.info("Slide ini berisi tabel Problem Solving manual.")

# MAIN
def render_ppt_report_page(df_global):
    st.title("📊 PPT Report Generator")
    st.caption("Setup → atur tiap slide → generate PPTX.")

    if df_global is None or df_global.empty:
        st.error("Data kosong."); return
    df = df_global.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"])
    all_months = sorted(pd.PeriodIndex(df["Date"].dt.to_period("M")).unique())

    st.markdown("### ⚙️ Setup")
    sc1, sc2, sc3, sc4 = st.columns([1, 1, 1, 1])
    with sc1: theme_name = st.selectbox("🎨 Tema", ["jne", "default"], index=0, key="ppt_theme")
    with sc2: curr_month = st.selectbox("📅 Bulan Report", all_months, index=len(all_months) - 1, format_func=_fmt_month, key="ppt_curr_month")
    with sc3:
        prev_candidates = [m for m in all_months if m < curr_month]
        prev_month = st.selectbox("📅 Bulan Pembanding", prev_candidates, index=len(prev_candidates)-1, format_func=_fmt_month, key="ppt_prev_month") if prev_candidates else curr_month - 1
    with sc4: num_fmt = st.radio("🔢 Format Angka", ["full", "abbr"], index=1, horizontal=True, key="ppt_num_fmt")

    theme = {"primary": "#1B2A47", "secondary": "#D82B2B", "accent": "#F4F5F7"} # Navy, Red, Grey

    cache_key = (_df_hash(df_global), str(curr_month), str(prev_month))
    if st.session_state.get("ppt_rd_key") != cache_key:
        with st.spinner("Menyiapkan report data..."):
            st.session_state["ppt_rd"] = dt.prepare_report(df_global, curr_month, prev_month)
            st.session_state["ppt_rd_key"] = cache_key
    rd = st.session_state["ppt_rd"]

    st.markdown("---")
    st.markdown("### 📑 Konfigurasi Slide")
    settings = {}

    with st.expander("1/12 · 🎨 Cover"):
        st.caption("Slide Cover Default Navy.")

    with st.expander("2/12 · 📋 Executive Summary", expanded=True):
        target_rev = st.number_input("Target Revenue (Rp)", min_value=0, value=100000000, step=1000000, key="ppt_target_rev")
        settings["summary"] = {"target_rev": target_rev}
        _preview_summary(rd, theme, num_fmt, target_rev)

    with st.expander("3/12 · 📈 Revenue Kumulatif Harian"):
        cum_type = st.selectbox("Jenis Chart", ["line", "area", "bar", "line marker"], key="ppt_cum_type")
        settings["cumulative"] = {"chart_type": cum_type}
        _preview_cumulative(rd, theme, num_fmt, cum_type)

    with st.expander("4/12 · 📊 Pertumbuhan MoM per Segmen"):
        mom_type = st.selectbox("Jenis Chart", ["bar", "stacked bar", "line"], key="ppt_mom_type")
        settings["mom"] = {"chart_type": mom_type}
        _preview_mom(rd, theme, num_fmt, mom_type)

    with st.expander("5/12 · 🍩 Breakdown Revenue per Segmen"):
        _preview_segment(rd, theme, num_fmt)

    with st.expander("6/12 · 👨‍💼 Productivity SCO"):
        _preview_productivity(rd, theme, num_fmt)

    with st.expander("7/12 · 🆕 Pencapaian New Member"):
        st.info("Data manual.")

    with st.expander("8/12 · 💰 Top Customer Cash"):
        _preview_top_customer(rd, num_fmt, "Cash", rd.top_cash)

    with st.expander("9/12 · 💳 Top Customer Cashless"):
        _preview_top_customer(rd, num_fmt, "Cashless", rd.top_cashless)

    with st.expander("10/12 · ⭐ Highlight"):
        _preview_highlight(rd)

    with st.expander("11/12 · 🛠️ Problem Solving & Action Plan"):
        prob_seed = pd.DataFrame([{"Problem": "", "Data / Fakta": "", "Akar Masalah": "", "Solusi": ""}] * 5)
        prob_edited = st.data_editor(prob_seed, num_rows="fixed", key="ppt_problem_editor", use_container_width=True)
        prob_rows = []
        for _, r in prob_edited.iterrows():
            if str(r.get("Problem", "")).strip():
                prob_rows.append({"problem": r.get("Problem", ""), "facts": r.get("Data / Fakta", ""), "action": r.get("Solusi", "")})
        settings["problem"] = {"problem_rows": prob_rows}
        _preview_problem(prob_rows)

    with st.expander("12/12 · 🙏 Closing"):
        st.caption("Slide penutup.")

    st.markdown("---")
    if st.button("🎯 Build PPTX (Template Navy)", type="primary", use_container_width=True):
        with st.spinner("Membangun 12 slide..."):
            try:
                pptx_bytes = _build_pptx(rd, theme, num_fmt, settings, _load_logo_bytes())
                st.session_state["ppt_bytes"] = pptx_bytes
                st.success("✅ PPTX siap — Silakan download, lalu buka di PowerPoint dan ganti transisi ke MORPH secara manual.")
            except Exception as e:
                st.error(f"Gagal build PPTX: {e}")
                st.code(traceback.format_exc())

    if "ppt_bytes" in st.session_state:
        st.download_button("📥 Download PPTX", data=st.session_state["ppt_bytes"], file_name=f"Laporan_{_fmt_month(curr_month)}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True)
