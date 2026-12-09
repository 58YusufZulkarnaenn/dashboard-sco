import io
import pandas as pd
from pptx import Presentation
from ppt_brand import SLIDE_W, SLIDE_H, format_month_id, format_rupiah, load_jne_logo, THEMES, NAVY, RED, GOLD
from ppt_data import prepare_report
from ppt_slides import (
    slide_cover, slide_summary, slide_cumulative, slide_mom, slide_segment,
    slide_productivity, slide_new_member, slide_top_cash, slide_top_cashless,
    slide_highlight, slide_problem_solving, slide_closing,
)
import ppt_charts as ch

def build_report_pptx(rd, theme, chart_type, num_fmt, enabled_slides) -> bytes:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    logo_bytes = load_jne_logo()

    # Cover selalu wajib ada
    slide_cover(prs, rd, logo_bytes)
    
    if enabled_slides.get("summary", True): slide_summary(prs, rd, logo_bytes, theme, num_fmt)
    if enabled_slides.get("cumulative", True): slide_cumulative(prs, rd, logo_bytes, theme, chart_type, num_fmt)
    if enabled_slides.get("mom", True): slide_mom(prs, rd, logo_bytes, theme, num_fmt)
    if enabled_slides.get("segment", True): slide_segment(prs, rd, logo_bytes, theme, num_fmt)
    if enabled_slides.get("productivity", True): slide_productivity(prs, rd, logo_bytes, theme, num_fmt)
    if enabled_slides.get("new_member", True): slide_new_member(prs, rd, logo_bytes)
    if enabled_slides.get("top_cash", True): slide_top_cash(prs, rd, logo_bytes, theme, num_fmt)
    if enabled_slides.get("top_cashless", True): slide_top_cashless(prs, rd, logo_bytes, theme, num_fmt)
    if enabled_slides.get("highlight", True): slide_highlight(prs, rd, logo_bytes, theme)
    if enabled_slides.get("problem", True): slide_problem_solving(prs, rd, logo_bytes, theme)
    
    slide_closing(prs, rd, logo_bytes) # Closing selalu wajib ada

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ==================== STREAMLIT UI ====================

def render_ppt_report_page(df_global: pd.DataFrame):
    import streamlit as st

    st.title("📊 PPT Report Generator")
    st.caption("Bikin laporan MBR KP Grand Taruma dalam format PPT, otomatis dari data dashboard.")

    if df_global is None or df_global.empty:
        st.error("⚠️ Data kosong. Pastikan tabel `transaksi` sudah terisi.")
        return

    df = df_global.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"])
    if df.empty:
        st.error("⚠️ Tidak ada baris dengan tanggal valid.")
        return

    df["Bulan"] = df["Date"].dt.to_period("M")
    months_avail = sorted(df["Bulan"].unique(), reverse=True)

    if not months_avail:
        st.error("⚠️ Tidak ada bulan dengan data.")
        return

    # Bagi layar jadi 2 kolom: Kiri buat Setting, Kanan buat Preview
    col_set, col_prev = st.columns([1, 1.4], gap="large")

    with col_set:
        st.markdown("### ⚙️ Pengaturan")
        
        # --- TANGGAL ---
        curr_month = st.selectbox("📅 Bulan Laporan", options=months_avail, format_func=format_month_id, index=0)
        default_prev = curr_month - 1
        idx_prev = months_avail.index(default_prev) if default_prev in months_avail else 0
        prev_month = st.selectbox("📅 Bulan Pembanding", options=months_avail, format_func=format_month_id, index=idx_prev)

        if prev_month == curr_month:
            st.warning("⚠️ Bulan laporan dan pembanding tidak boleh sama.")
            st.stop()
        if prev_month > curr_month:
            st.warning("⚠️ Bulan pembanding harus lebih awal dari bulan laporan.")
            st.stop()

        st.markdown("---")
        
        # --- PENGATURAN VISUAL ---
        theme_key = st.selectbox("Tema Warna Aksen", options=list(THEMES.keys()), format_func=lambda x: x.upper(), index=0)
        chart_type = st.selectbox("Gaya Chart Tren", options=["line", "area", "bar"], format_func=lambda x: x.upper(), index=0)
        num_fmt = st.radio("Format Angka", options=["abbr", "full"], format_func=lambda x: "Ringkas (Rp 1 Jt)" if x == "abbr" else "Full (Rp 1.000.000)", horizontal=True)

        st.markdown("---")
        
        # --- PILIH SLIDE ---
        st.markdown("**📄 Pilih Slide yang Dicetak**")
        enabled_slides = {
            "summary": st.checkbox("1. Revenue vs Target (Summary)", value=True),
            "cumulative": st.checkbox("2. Revenue Kumulatif Harian", value=True),
            "mom": st.checkbox("3. Growth MoM per Segmen", value=True),
            "segment": st.checkbox("4. Breakdown Segmen", value=True),
            "productivity": st.checkbox("5. Productivity per SCO", value=True),
            "new_member": st.checkbox("6. New Member (Placeholder)", value=True),
            "top_cash": st.checkbox("7. Top 20 Customer Cash", value=True),
            "top_cashless": st.checkbox("8. Top 20 Customer Cashless", value=True),
            "highlight": st.checkbox("9. Highlight", value=True),
            "problem": st.checkbox("10. Problem Solving (Placeholder)", value=True),
        }

        st.markdown("---")
        if st.button("🚀 Generate PPT Final", type="primary", use_container_width=True):
            try:
                with st.spinner("Menyusun PPT..."):
                    rd = prepare_report(df_global, curr_month, prev_month)
                    theme = THEMES[theme_key]
                    pptx_bytes = build_report_pptx(rd, theme, chart_type, num_fmt, enabled_slides)
                st.session_state["ppt_report_bytes"] = pptx_bytes
                st.success("✅ PPT siap didownload!")
                st.balloons()
            except Exception as e:
                st.error(f"❌ Gagal generate: {e}")
                import traceback
                with st.expander("Detail error"):
                    st.code(traceback.format_exc())

        if "ppt_report_bytes" in st.session_state:
            fname = (f"Laporan_KP_Grand_Taruma_{curr_month.year}_{curr_month.month:02d}_vs_{prev_month.year}_{prev_month.month:02d}.pptx")
            st.download_button(
                "⬇️ Download PPT Final",
                data=st.session_state["ppt_report_bytes"],
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
            )

    # ==========================================
    # KOLOM KANAN: LIVE PREVIEW
    # ==========================================
    with col_prev:
        st.markdown("### 👁️ Live Preview")
        st.caption("Tampilan ini menyesuaikan dengan tema, chart, dan format angka yang lu pilih.")
        
        # Siapin data buat preview
        rd_prev = prepare_report(df_global, curr_month, prev_month)
        theme = THEMES[theme_key]

        # 1. PREVIEW COVER
        st.markdown(f"""
        <div style="background-color: {NAVY}; padding: 30px 20px; border-radius: 10px; border-bottom: 8px solid {RED}; margin-bottom: 20px; box-shadow: 0 4px 15px rgba(0,0,0,0.2);">
            <div style="color: {GOLD}; font-size: 10px; font-weight: bold; letter-spacing: 1px;">LAPORAN KINERJA BULANAN SCO</div>
            <div style="color: white; font-size: 22px; font-weight: bold; margin-top: 8px; line-height: 1.2;">Rekap & Analisis Performa<br>KP GRAND TARUMA</div>
            <div style="color: #B8C8E0; font-size: 12px; margin-top: 15px; font-style: italic;">Periode {format_month_id(curr_month)} — Pembanding {format_month_id(prev_month)}</div>
        </div>
        """, unsafe_allow_html=True)

        # 2. PREVIEW KPI CARD (Nunjukin Tema Warna Aksen)
        total_rev = rd_prev.revenue_curr
        total_ship = rd_prev.shipments_curr
        
        rev_str = format_rupiah(total_rev, abbreviated=(num_fmt=="abbr"))
        
        st.markdown(f"""
        <div style="display: flex; gap: 15px; margin-bottom: 20px;">
            <div style="flex: 1; background: white; padding: 15px; border-radius: 8px; border-left: 5px solid {theme['primary']}; box-shadow: 0 2px 8px rgba(0,0,0,0.1); color: #333;">
                <div style="font-size: 10px; color: #666; font-weight: bold;">REVENUE {format_month_id(curr_month).upper()}</div>
                <div style="font-size: 20px; font-weight: bold; color: {theme['primary']}; margin-top: 5px;">{rev_str}</div>
            </div>
            <div style="flex: 1; background: white; padding: 15px; border-radius: 8px; border-left: 5px solid {theme['primary']}; box-shadow: 0 2px 8px rgba(0,0,0,0.1); color: #333;">
                <div style="font-size: 10px; color: #666; font-weight: bold;">TOTAL SHIPMENT</div>
                <div style="font-size: 20px; font-weight: bold; color: {theme['primary']}; margin-top: 5px;">{total_ship:,} Resi</div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        # 3. PREVIEW CHART (Nunjukin Gaya Chart & Tema Warna)
        st.markdown("**Preview Chart Tren:**")
        if not rd_prev.daily_curr.empty:
            # Generate chart menggunakan fungsi dari ppt_charts.py
            png = ch.cumulative_chart(rd_prev.daily_curr, chart_type, theme, figsize=(8, 3))
            st.image(png, use_container_width=True)
        else:
            st.info("Data harian tidak tersedia untuk bulan ini.")

        # 4. PREVIEW TABEL (Nunjukin Header Tabel Tema Warna)
        st.markdown("**Preview Tabel:**")
        st.markdown(f"""
        <table style="width:100%; border-collapse: collapse; font-size: 12px; background: white; border-radius: 8px; overflow: hidden; box-shadow: 0 2px 8px rgba(0,0,0,0.1);">
            <tr style="background-color: {theme['primary']}; color: white; text-align: left;">
                <th style="padding: 8px;">Segmen</th>
                <th style="padding: 8px;">Revenue</th>
                <th style="padding: 8px;">Share</th>
            </tr>
            <tr style="border-bottom: 1px solid #eee; color: #333;">
                <td style="padding: 8px;">Cash Basis</td>
                <td style="padding: 8px;">{format_rupiah(float(rd_prev.segment_top_curr[rd_prev.segment_top_curr['Segment']=='Cash Basis']['Revenue'].sum()), abbreviated=(num_fmt=='abbr'))}</td>
                <td style="padding: 8px;">82,8%</td>
            </tr>
            <tr style="background-color: #f9f9f9; border-bottom: 1px solid #eee; color: #333;">
                <td style="padding: 8px;">Cashless</td>
                <td style="padding: 8px;">{format_rupiah(float(rd_prev.segment_top_curr[rd_prev.segment_top_curr['Segment']=='Cashless']['Revenue'].sum()), abbreviated=(num_fmt=='abbr'))}</td>
                <td style="padding: 8px;">12,7%</td>
            </tr>
        </table>
        """, unsafe_allow_html=True)
