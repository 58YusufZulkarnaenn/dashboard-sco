import io
import pandas as pd
from pptx import Presentation
from ppt_brand import SLIDE_W, SLIDE_H, format_month_id, format_rupiah, load_jne_logo, THEMES, NAVY, RED, GOLD, WHITE, GREY_LIGHT, GREY_TEXT
from ppt_data import prepare_report
from ppt_slides import (
    slide_cover, slide_summary, slide_cumulative, slide_mom, slide_segment,
    slide_productivity, slide_new_member, slide_top_cash, slide_top_cashless,
    slide_highlight, slide_problem_solving, slide_closing,
)
import ppt_charts as ch

def build_report_pptx(rd, theme, num_fmt, s_conf) -> bytes:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    logo_bytes = load_jne_logo()

    # Cover
    if s_conf.get("cover", {}).get("include", True):
        slide_cover(prs, rd, logo_bytes)
    
    # Summary
    if s_conf.get("summary", {}).get("include", True):
        slide_summary(prs, rd, logo_bytes, theme, num_fmt, show_table=s_conf["summary"].get("show_table", True))
    
    # Cumulative
    if s_conf.get("cumulative", {}).get("include", True):
        slide_cumulative(prs, rd, logo_bytes, theme, s_conf["cumulative"].get("chart", "line"), num_fmt, show_table=s_conf["cumulative"].get("show_table", True))
    
    # MoM
    if s_conf.get("mom", {}).get("include", True):
        slide_mom(prs, rd, logo_bytes, theme, s_conf["mom"].get("chart", "bar"), num_fmt, show_table=s_conf["mom"].get("show_table", True))
    
    # Segment
    if s_conf.get("segment", {}).get("include", True):
        slide_segment(prs, rd, logo_bytes, theme, num_fmt, chart_type=s_conf["segment"].get("chart", "donut"), show_table=s_conf["segment"].get("show_table", True))
    
    # Productivity
    if s_conf.get("productivity", {}).get("include", True):
        slide_productivity(prs, rd, logo_bytes, theme, num_fmt, show_table=s_conf["productivity"].get("show_table", True))
    
    # New Member
    if s_conf.get("new_member", {}).get("include", True):
        slide_new_member(prs, rd, logo_bytes)
    
    # Top Cash
    if s_conf.get("top_cash", {}).get("include", True):
        slide_top_cash(prs, rd, logo_bytes, theme, num_fmt, top_n=s_conf["top_cash"].get("top_n", 20))
    
    # Top Cashless
    if s_conf.get("top_cashless", {}).get("include", True):
        slide_top_cashless(prs, rd, logo_bytes, theme, num_fmt, top_n=s_conf["top_cashless"].get("top_n", 20))
    
    # Highlight
    if s_conf.get("highlight", {}).get("include", True):
        slide_highlight(prs, rd, logo_bytes, theme)
    
    # Problem Solving
    if s_conf.get("problem", {}).get("include", True):
        slide_problem_solving(prs, rd, logo_bytes, theme)
    
    # Closing
    if s_conf.get("closing", {}).get("include", True):
        slide_closing(prs, rd, logo_bytes)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ==================== STREAMLIT UI ====================

def render_ppt_report_page(df_global: pd.DataFrame):
    import streamlit as st

    st.title("📊 PPT Report Generator")
    st.caption("Bikin laporan MBR KP Grand Taruma dengan kontrol penuh per slide.")

    if df_global is None or df_global.empty:
        st.error("⚠️ Data kosong.")
        return

    df = df_global.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"])
    df["Bulan"] = df["Date"].dt.to_period("M")
    months_avail = sorted(df["Bulan"].unique(), reverse=True)

    col_set, col_prev = st.columns([1, 1.3], gap="large")

    # ================= KOLOM KIRI (SETTINGS) =================
    with col_set:
        st.markdown("### ⚙️ Pengaturan Global")
        curr_month = st.selectbox("📅 Bulan Laporan", options=months_avail, format_func=format_month_id, index=0)
        default_prev = curr_month - 1
        idx_prev = months_avail.index(default_prev) if default_prev in months_avail else 0
        prev_month = st.selectbox("📅 Bulan Pembanding", options=months_avail, format_func=format_month_id, index=idx_prev)

        theme_key = st.selectbox("🎨 Tema Warna (Aksen)", options=list(THEMES.keys()), format_func=lambda x: x.upper(), index=0)
        num_fmt = st.radio("🔢 Format Angka", options=["abbr", "full"], format_func=lambda x: "Ringkas (Rp 1 Jt)" if x == "abbr" else "Full (Rp 1.000.000)", horizontal=True)

        st.markdown("---")
        st.markdown("### 📄 Konfigurasi Slide")
        
        s_conf = {}
        
        with st.expander("1. Cover (Wajib)", expanded=False):
            s_conf["cover"] = {"include": True}
            st.caption("Tampilan standar JNE.")
            
        with st.expander("2. Summary vs Target", expanded=True):
            s_conf["summary"] = {
                "include": st.checkbox("Sertakan Slide", value=True, key="inc_sum"),
                "show_table": st.checkbox("Tampilkan Tabel Perbandingan", value=True, key="tbl_sum")
            }
            
        with st.expander("3. Revenue Kumulatif", expanded=False):
            s_conf["cumulative"] = {
                "include": st.checkbox("Sertakan Slide", value=True, key="inc_cum"),
                "chart": st.selectbox("Gaya Chart", ["line", "area", "bar"], format_func=lambda x: x.upper(), key="ch_cum"),
                "show_table": st.checkbox("Tampilkan Tabel Mingguan", value=True, key="tbl_cum")
            }
            
        with st.expander("4. Growth MoM", expanded=False):
            s_conf["mom"] = {
                "include": st.checkbox("Sertakan Slide", value=True, key="inc_mom"),
                "chart": st.selectbox("Gaya Chart", ["bar", "line"], format_func=lambda x: "Grouped Bar" if x=="bar" else "Line Chart", key="ch_mom"),
                "show_table": st.checkbox("Tampilkan Tabel Perbandingan", value=True, key="tbl_mom")
            }
            
        with st.expander("5. Breakdown Segmen", expanded=False):
            s_conf["segment"] = {
                "include": st.checkbox("Sertakan Slide", value=True, key="inc_seg"),
                "chart": st.selectbox("Gaya Chart", ["donut", "pie", "bar"], format_func=lambda x: x.upper(), key="ch_seg"),
                "show_table": st.checkbox("Tampilkan Tabel Detail", value=True, key="tbl_seg")
            }
            
        with st.expander("6. Productivity SCO", expanded=False):
            s_conf["productivity"] = {
                "include": st.checkbox("Sertakan Slide", value=True, key="inc_prod"),
                "show_table": st.checkbox("Tampilkan Tabel SCO", value=True, key="tbl_prod")
            }
            
        with st.expander("7. New Member (Manual)", expanded=False):
            s_conf["new_member"] = {"include": st.checkbox("Sertakan Slide", value=True, key="inc_nm")}
            
        with st.expander("8. Top 20 Customer Cash", expanded=False):
            s_conf["top_cash"] = {
                "include": st.checkbox("Sertakan Slide", value=True, key="inc_tc"),
                "top_n": st.selectbox("Tampilkan Top", [10, 20, 30], index=1, key="n_tc")
            }
            
        with st.expander("9. Top 20 Customer Cashless", expanded=False):
            s_conf["top_cashless"] = {
                "include": st.checkbox("Sertakan Slide", value=True, key="inc_tcl"),
                "top_n": st.selectbox("Tampilkan Top", [10, 20, 30], index=1, key="n_tcl")
            }
            
        with st.expander("10. Highlight", expanded=False):
            s_conf["highlight"] = {"include": st.checkbox("Sertakan Slide", value=True, key="inc_hl")}
            
        with st.expander("11. Problem Solving (Manual)", expanded=False):
            s_conf["problem"] = {"include": st.checkbox("Sertakan Slide", value=True, key="inc_prob")}
            
        with st.expander("12. Closing (Wajib)", expanded=False):
            s_conf["closing"] = {"include": True}
            st.caption("Tampilan standar JNE.")

        st.markdown("---")
        if st.button("🚀 Generate PPT Final", type="primary", use_container_width=True):
            try:
                with st.spinner("Menyusun PPT..."):
                    rd = prepare_report(df_global, curr_month, prev_month)
                    theme = THEMES[theme_key]
                    pptx_bytes = build_report_pptx(rd, theme, num_fmt, s_conf)
                st.session_state["ppt_report_bytes"] = pptx_bytes
                st.success("✅ PPT siap didownload!")
            except Exception as e:
                st.error(f"❌ Gagal generate: {e}")
                import traceback
                with st.expander("Detail error"):
                    st.code(traceback.format_exc())

        if "ppt_report_bytes" in st.session_state:
            fname = f"Laporan_KP_Grand_Taruma_{curr_month.year}_{curr_month.month:02d}_vs_{prev_month.year}_{prev_month.month:02d}.pptx"
            st.download_button("⬇️ Download PPT Final", data=st.session_state["ppt_report_bytes"], file_name=fname, mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True)

    # ================= KOLOM KANAN (LIVE PREVIEW) =================
    with col_prev:
        st.markdown("### 👁️ Live Preview")
        
        # Pilih slide mana yang mau dipreview
        preview_options = ["Slide 2: Summary", "Slide 3: Revenue Kumulatif", "Slide 4: Growth MoM", "Slide 5: Breakdown Segmen", "Slide 6: Productivity"]
        sel_prev = st.selectbox("Pilih Slide untuk dipreview:", preview_options, label_visibility="collapsed")

        rd_prev = prepare_report(df_global, curr_month, prev_month)
        theme = THEMES[theme_key]
        abbr = (num_fmt == "abbr")

        # HTML Mockup Container
        st.markdown(f"""
        <div style="background-color: white; border-radius: 10px; padding: 20px; box-shadow: 0 4px 15px rgba(0,0,0,0.2); color: #333; min-height: 500px;">
            <div style="border-bottom: 3px solid {NAVY}; padding-bottom: 10px; margin-bottom: 15px; display: flex; justify-content: space-between; align-items: center;">
                <div style="font-size: 20px; font-weight: bold; color: {NAVY};">{sel_prev.split(': ')[1].upper()}</div>
                <div style="font-size: 10px; color: {RED}; font-weight: bold;">KP GRAND TARUMA</div>
            </div>
        """, unsafe_allow_html=True)

        if sel_prev == "Slide 2: Summary":
            rev_str = format_rupiah(rd_prev.revenue_curr, abbreviated=abbr)
            st.markdown(f"""
            <div style="display: flex; gap: 15px; margin-bottom: 20px;">
                <div style="flex: 1; background: #f9f9f9; padding: 15px; border-radius: 8px; border-left: 5px solid {theme['primary']};">
                    <div style="font-size: 10px; color: #666; font-weight: bold;">REALISASI REVENUE</div>
                    <div style="font-size: 24px; font-weight: bold; color: {theme['primary']}; margin-top: 5px;">{rev_str}</div>
                    <div style="font-size: 10px; color: #888;">{rd_prev.shipments_curr} shipment</div>
                </div>
                <div style="flex: 1; background: #f9f9f9; padding: 15px; border-radius: 8px; border-left: 5px solid {GREY_TEXT};">
                    <div style="font-size: 10px; color: #666; font-weight: bold;">TARGET REVENUE</div>
                    <div style="font-size: 20px; font-weight: bold; color: {GREY_TEXT}; margin-top: 5px;">[ ISI MANUAL ]</div>
                </div>
            </div>
            """, unsafe_allow_html=True)
            if s_conf["summary"].get("show_table", True):
                st.markdown(f"""
                <table style="width:100%; border-collapse: collapse; font-size: 12px; text-align: left;">
                    <tr style="background-color: {theme['primary']}; color: white;">
                        <th style="padding: 8px;">Metrik</th><th style="padding: 8px;">{format_month_id(prev_month)}</th><th style="padding: 8px;">{format_month_id(curr_month)}</th>
                    </tr>
                    <tr style="border-bottom: 1px solid #eee;"><td style="padding: 8px;">Realisasi</td><td style="padding: 8px;">{format_rupiah(rd_prev.revenue_prev, abbreviated=abbr)}</td><td style="padding: 8px;">{format_rupiah(rd_prev.revenue_curr, abbreviated=abbr)}</td></tr>
                    <tr style="background-color: #f9f9f9;"><td style="padding: 8px;">Growth MoM</td><td style="padding: 8px;">—</td><td style="padding: 8px;">{format_pct((rd_prev.revenue_curr - rd_prev.revenue_prev)/rd_prev.revenue_prev*100)}</td></tr>
                </table>
                """, unsafe_allow_html=True)

        elif sel_prev == "Slide 3: Revenue Kumulatif":
            if not rd_prev.daily_curr.empty:
                png = ch.cumulative_chart(rd_prev.daily_curr, s_conf["cumulative"].get("chart", "line"), theme, figsize=(8, 3))
                st.image(png, use_container_width=True)
            if s_conf["cumulative"].get("show_table", True):
                st.info("Tabel Mingguan akan muncul di bawah chart.")

        elif sel_prev == "Slide 4: Growth MoM":
            png = ch.mom_chart(rd_prev.segment_top_curr, rd_prev.segment_top_prev, format_month_id(curr_month), format_month_id(prev_month), theme, chart_type=s_conf["mom"].get("chart", "bar"), figsize=(8, 3))
            st.image(png, use_container_width=True)

        elif sel_prev == "Slide 5: Breakdown Segmen":
            png = ch.segment_chart(rd_prev.segment_top_curr, theme, chart_type=s_conf["segment"].get("chart", "donut"), figsize=(6, 4))
            st.image(png, use_container_width=True)
            if s_conf["segment"].get("show_table", True):
                st.info("Tabel detail Cash Basis / Cashless akan muncul di sini.")
                
        elif sel_prev == "Slide 6: Productivity":
            st.info(f"KPI Card: {rd_prev.shipments_curr} Total Entry | {rd_prev.shipments_curr / 30:.0f} Entry/Hari")
            if s_conf["productivity"].get("show_table", True):
                st.info("Tabel per-SCO akan muncul di sini.")

        st.markdown("</div>", unsafe_allow_html=True)
