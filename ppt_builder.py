import io
import pandas as pd
from pptx import Presentation
from ppt_brand import SLIDE_W, SLIDE_H, format_month_id, format_rupiah, load_jne_logo, THEMES
from ppt_data import prepare_report
from ppt_slides import (
    slide_cover, slide_summary, slide_cumulative, slide_mom, slide_segment,
    slide_productivity, slide_new_member, slide_top_cash, slide_top_cashless,
    slide_highlight, slide_problem_solving, slide_closing,
)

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

    # --- TANGGAL ---
    col1, col2 = st.columns(2)
    with col1:
        curr_month = st.selectbox("📅 Bulan Laporan", options=months_avail, format_func=format_month_id, index=0)
    with col2:
        default_prev = curr_month - 1
        idx_prev = months_avail.index(default_prev) if default_prev in months_avail else 0
        prev_month = st.selectbox("📅 Bulan Pembanding", options=months_avail, format_func=format_month_id, index=idx_prev)

    if prev_month == curr_month:
        st.warning("⚠️ Bulan laporan dan pembanding tidak boleh sama.")
        return
    if prev_month > curr_month:
        st.warning("⚠️ Bulan pembanding harus lebih awal dari bulan laporan.")
        return

    st.markdown("---")
    st.markdown("**⚙️ Pengaturan Visual (Advanced)**")
    
    # --- PENGATURAN VISUAL ---
    v1, v2, v3 = st.columns(3)
    with v1:
        theme_key = st.selectbox("Tema Warna Aksen", options=list(THEMES.keys()), format_func=lambda x: x.upper(), index=0)
    with v2:
        chart_type = st.selectbox("Gaya Chart Tren", options=["line", "area", "bar"], format_func=lambda x: x.upper(), index=0)
    with v3:
        num_fmt = st.radio("Format Angka", options=["abbr", "full"], format_func=lambda x: "Ringkas (Rp 1 Jt)" if x == "abbr" else "Full (Rp 1.000.000)", horizontal=True)

    st.markdown("---")
    st.markdown("**📄 Pilih Slide yang Dicetak**")
    
    # --- PILIH SLIDE ---
    s1, s2, s3, s4 = st.columns(4)
    enabled_slides = {
        "summary": s1.checkbox("Summary", value=True),
        "cumulative": s2.checkbox("Cumulative", value=True),
        "mom": s3.checkbox("MoM Growth", value=True),
        "segment": s4.checkbox("Segment Breakdown", value=True),
        
        "productivity": s1.checkbox("Productivity", value=True),
        "new_member": s2.checkbox("New Member", value=True),
        "top_cash": s3.checkbox("Top 20 Cash", value=True),
        "top_cashless": s4.checkbox("Top 20 Cashless", value=True),
        
        "highlight": s1.checkbox("Highlight", value=True),
        "problem": s2.checkbox("Problem Solving", value=True),
    }

    st.markdown("---")
    
    if st.button("🚀 Generate PPT", type="primary", use_container_width=True):
        try:
            with st.spinner("Menyusun PPT..."):
                rd = prepare_report(df_global, curr_month, prev_month)
                theme = THEMES[theme_key]
                pptx_bytes = build_report_pptx(rd, theme, chart_type, num_fmt, enabled_slides)
            st.session_state["ppt_report_bytes"] = pptx_bytes
            st.success(f"✅ PPT siap! ({len(pptx_bytes)/1024:.1f} KB)")
            st.balloons()
        except Exception as e:
            st.error(f"❌ Gagal generate: {e}")
            import traceback
            with st.expander("Detail error"):
                st.code(traceback.format_exc())

    if "ppt_report_bytes" in st.session_state:
        fname = (f"Laporan_KP_Grand_Taruma_{curr_month.year}_{curr_month.month:02d}_vs_{prev_month.year}_{prev_month.month:02d}.pptx")
        st.download_button(
            "⬇️ Download PPT",
            data=st.session_state["ppt_report_bytes"],
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True,
        )
