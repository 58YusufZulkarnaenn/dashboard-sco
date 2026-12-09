"""Orchestrator + Streamlit UI."""
import io
import pandas as pd
from pptx import Presentation
from pptx.util import Inches

from ppt_brand import (
    SLIDE_W, SLIDE_H, format_month_id, format_rupiah, load_jne_logo,
)
from ppt_data import prepare_report
from ppt_slides import (
    slide_cover, slide_summary, slide_cumulative, slide_mom, slide_segment,
    slide_productivity, slide_new_member, slide_top_cash, slide_top_cashless,
    slide_highlight, slide_problem_solving, slide_closing,
)


def build_report_pptx(rd) -> bytes:
    """Build PPTX from ReportData."""
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    logo_bytes = load_jne_logo()

    slide_cover(prs, rd, logo_bytes)
    slide_summary(prs, rd, logo_bytes)
    slide_cumulative(prs, rd, logo_bytes)
    slide_mom(prs, rd, logo_bytes)
    slide_segment(prs, rd, logo_bytes)
    slide_productivity(prs, rd, logo_bytes)
    slide_new_member(prs, rd, logo_bytes)
    slide_top_cash(prs, rd, logo_bytes)
    slide_top_cashless(prs, rd, logo_bytes)
    slide_highlight(prs, rd, logo_bytes)
    slide_problem_solving(prs, rd, logo_bytes)
    slide_closing(prs, rd, logo_bytes)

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

    col1, col2 = st.columns(2)
    with col1:
        curr_month = st.selectbox(
            "📅 Bulan Laporan",
            options=months_avail,
            format_func=format_month_id,
            index=0,
        )
    with col2:
        default_prev = curr_month - 1
        idx_prev = months_avail.index(default_prev) if default_prev in months_avail else 0
        prev_month = st.selectbox(
            "📅 Bulan Pembanding",
            options=months_avail,
            format_func=format_month_id,
            index=idx_prev,
        )

    # Validasi
    if prev_month == curr_month:
        st.warning("⚠️ Bulan laporan dan pembanding tidak boleh sama.")
        return
    if prev_month > curr_month:
        st.warning("⚠️ Bulan pembanding harus lebih awal dari bulan laporan.")
        return

    # Preview
    with st.expander("👁️ Preview Data", expanded=False):
        df_c = df[df["Bulan"] == curr_month]
        df_p = df[df["Bulan"] == prev_month]
        c1, c2 = st.columns(2)
        with c1:
            st.markdown(f"**{format_month_id(curr_month)}**")
            st.metric("Transaksi", len(df_c))
            st.metric("Revenue", format_rupiah(df_c["Revenue"].sum(), abbreviated=False))
        with c2:
            st.markdown(f"**{format_month_id(prev_month)}**")
            st.metric("Transaksi", len(df_p))
            st.metric("Revenue", format_rupiah(df_p["Revenue"].sum(), abbreviated=False))

    st.markdown("---")
    st.markdown("**📄 Struktur PPT (12 slide):**")
    st.markdown("""
    1. Cover
    2. Revenue vs Target - Summary *(target diisi manual)*
    3. Revenue Kumulatif Harian
    4. Growth MoM per Segmen
    5. Breakdown Segmen (donut + tabel)
    6. Productivity per SCO
    7. New Member *(placeholder manual)*
    8. Top 20 Customer Cash
    9. Top 20 Customer Cashless
    10. Highlight
    11. Problem Solving *(placeholder manual)*
    12. Closing
    """)

    if st.button("🚀 Generate PPT", type="primary", use_container_width=True):
        try:
            with st.spinner("Menyusun PPT..."):
                rd = prepare_report(df_global, curr_month, prev_month)
                pptx_bytes = build_report_pptx(rd)
            st.session_state["ppt_report_bytes"] = pptx_bytes
            st.success(f"✅ PPT siap! ({len(pptx_bytes)/1024:.1f} KB)")
            st.balloons()
        except Exception as e:
            st.error(f"❌ Gagal generate: {e}")
            import traceback
            with st.expander("Detail error"):
                st.code(traceback.format_exc())

    if "ppt_report_bytes" in st.session_state:
        fname = (f"Laporan_KP_Grand_Taruma_"
                 f"{curr_month.year}_{curr_month.month:02d}_"
                 f"vs_{prev_month.year}_{prev_month.month:02d}.pptx")
        st.download_button(
            "⬇️ Download PPT",
            data=st.session_state["ppt_report_bytes"],
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True,
        )
