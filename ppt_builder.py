"""
ppt_builder.py (VERSI BARU)
Halaman "📊 PPT Report" di app.py. Nama fungsi tetap `render_ppt_report_page(df_global)`,
jadi app.py tidak perlu diubah.

Sekarang halaman ini cuma jadi "remote control": pilih periode -> klik tombol -> download.
PPT-nya dibuat oleh export_ppt.py yang memakai template_laporan.pptx (desain asli lo).
"""
import os
import calendar

import pandas as pd
import streamlit as st

from export_ppt import (
    build_report_pptx, load_target_df, segment_mapping_preview,
    default_prev, target_for, Period, WARNINGS,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_DIR = os.path.join(BASE_DIR, "templates")
LEGACY_TEMPLATE = os.path.join(BASE_DIR, "template_laporan.pptx")

# Naikkan versi ini setiap ada perubahan logika generator supaya file PPT lama
# yang tersimpan di st.session_state tidak bisa ter-download ulang.
PPT_BUILD_VERSION = "morph-rotation-preserve-v2"


def _list_templates():
    """Semua .pptx di folder templates/ (nama file -> path). Fallback ke template_laporan.pptx."""
    found = {}
    if os.path.isdir(TEMPLATE_DIR):
        for fn in sorted(os.listdir(TEMPLATE_DIR)):
            if fn.lower().endswith(".pptx") and not fn.startswith("~"):
                label = os.path.splitext(fn)[0].replace("template_", "").replace("_", " ").title()
                found[label] = os.path.join(TEMPLATE_DIR, fn)
    if not found and os.path.exists(LEGACY_TEMPLATE):
        found["Template Asli"] = LEGACY_TEMPLATE
    return found
DB_PATH = "dashboard_sco.db"

BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
         "Agustus", "September", "Oktober", "November", "Desember"]


def _fmt_month(p):
    return f"{BULAN[p.month - 1]} {p.year}"


def _month_range(p):
    last = calendar.monthrange(p.year, p.month)[1]
    return pd.Timestamp(p.year, p.month, 1), pd.Timestamp(p.year, p.month, last)


def render_ppt_report_page(df_global):
    st.title("📊 PPT Report Generator")
    st.caption("Pilih periode, klik tombol, download. Desain mengikuti template yang dipilih (folder templates/). "
               "Slide New Member & Problem Solving dikosongkan buat diisi manual di PowerPoint. "
               "Slide tambahan (tren bulanan, layanan, asuransi, hari masuk SCO, pola jam, customer baru/hilang, "
               "destinasi, dst) otomatis ikut dibuat.")

    if df_global is None or df_global.empty:
        st.error("Data kosong.")
        return
    templates = _list_templates()
    if not templates:
        st.error("Tidak ada template. Taruh file .pptx template di folder `templates/` "
                 "(sejajar dengan app.py), lalu upload ke GitHub.")
        return

    df = df_global.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"])
    if df.empty:
        st.error("Tidak ada tanggal valid di data.")
        return

    target_df = load_target_df(DB_PATH)

    # ---------------- SETUP PERIODE ----------------
    st.markdown("### 🎨 Template")
    tpl_name = st.selectbox("Pilih template", list(templates.keys()), key="ppt_template")
    TEMPLATE_PATH = templates[tpl_name]

    st.markdown("### ⚙️ Setup Periode")
    mode = st.radio("Mode periode", ["Per bulan", "Rentang tanggal"], horizontal=True, key="ppt_mode")

    start = end = prev_range = None
    if mode == "Per bulan":
        months = sorted(df["Date"].dt.to_period("M").unique())
        c1, c2 = st.columns(2)
        with c1:
            cur_m = st.selectbox("📅 Bulan Report", months, index=len(months) - 1,
                                 format_func=_fmt_month, key="ppt_curr_month")
        prev_opts = [m for m in months if m < cur_m]
        with c2:
            if prev_opts:
                prev_m = st.selectbox("📅 Bulan Pembanding", prev_opts, index=len(prev_opts) - 1,
                                      format_func=_fmt_month, key="ppt_prev_month")
            else:
                prev_m = None
                st.info("Belum ada bulan sebelumnya di data, pembanding dihitung otomatis (kosong).")
        start, end = _month_range(cur_m)
        prev_range = _month_range(prev_m) if prev_m is not None else None
    else:
        dmin, dmax = df["Date"].min().date(), df["Date"].max().date()
        rng = st.date_input("📅 Rentang Tanggal Report", value=(dmin, dmax),
                            min_value=dmin, max_value=dmax, key="ppt_range")
        if isinstance(rng, (tuple, list)) and len(rng) == 2:
            start, end = pd.Timestamp(rng[0]), pd.Timestamp(rng[1])
        else:
            st.info("Pilih tanggal awal dan akhir.")
            return
        auto_prev = default_prev(Period(start, end))
        if st.checkbox("Atur tanggal pembanding manual", value=False, key="ppt_prev_manual"):
            pr = st.date_input("📅 Rentang Pembanding",
                               value=(auto_prev.start.date(), auto_prev.end.date()), key="ppt_prev_range")
            if isinstance(pr, (tuple, list)) and len(pr) == 2:
                prev_range = (pd.Timestamp(pr[0]), pd.Timestamp(pr[1]))
        else:
            st.caption(f"Pembanding otomatis: {auto_prev.start.date()} s/d {auto_prev.end.date()}")

    # ---------------- TARGET ----------------
    cur_p = Period(start, end)
    prv_p = Period(*prev_range) if prev_range else default_prev(cur_p)
    t_cur_db, t_prv_db = target_for(target_df, cur_p), target_for(target_df, prv_p)

    st.markdown("### 🎯 Target Revenue")
    if t_cur_db and t_prv_db:
        st.success("Target diambil dari tabel `target` di database.")
    else:
        st.caption("Target belum lengkap di tabel `target`. Isi manual di bawah (kosongkan / 0 = tampil '-'). "
                   "Kalau tabel `target` sudah diisi, kolom ini otomatis terisi.")
    tc1, tc2 = st.columns(2)
    with tc1:
        t_cur = st.number_input(f"Target {cur_p.card} (Rp)", min_value=0, value=int(t_cur_db or 0),
                                step=1_000_000, key=f"ppt_t_cur_{cur_p.start.date()}_{cur_p.end.date()}")
    with tc2:
        t_prv = st.number_input(f"Target {prv_p.card} (Rp)", min_value=0, value=int(t_prv_db or 0),
                                step=1_000_000, key=f"ppt_t_prv_{prv_p.start.date()}_{prv_p.end.date()}")

    # target_df override: satu baris per periode (dianggap total periode, bukan per bulan)
    override_df = None
    if t_cur or t_prv:
        rows = []
        for p, t in ((cur_p, t_cur), (prv_p, t_prv)):
            if not t:
                continue
            if p.is_month:
                rows.append({"bulan": f"{p.start.year}-{p.start.month:02d}", "target_revenue": t})
            else:
                # rentang non-bulan: tarif target per hari -> jadi nilai bulanan setara
                per_day = t / p.days
                for (y, m) in sorted({(d.year, d.month) for d in pd.date_range(p.start, p.end)}):
                    rows.append({"bulan": f"{y}-{m:02d}",
                                 "target_revenue": per_day * calendar.monthrange(y, m)[1]})
        if rows:
            override_df = pd.DataFrame(rows).groupby("bulan", as_index=False)["target_revenue"].mean()
    final_target = override_df if override_df is not None else target_df

    # ---------------- BUILD ----------------
    st.markdown("---")
    key = (PPT_BUILD_VERSION, str(start.date()), str(end.date()), str(prev_range),
           int(t_cur), int(t_prv), tpl_name)
    if st.button(f"🎯 Build PPTX ({tpl_name})", type="primary", use_container_width=True):
        with st.spinner("Menyusun PPT dari template..."):
            try:
                st.session_state["ppt_bytes"] = build_report_pptx(
                    df, start, end, template_path=TEMPLATE_PATH,
                    prev_range=prev_range, target_df=final_target)
                st.session_state["ppt_key"] = key
                st.session_state["ppt_warn"] = list(WARNINGS)
                st.success("✅ PPTX siap, silakan download.")
            except Exception as e:
                st.error(f"Gagal bikin PPT: {e}")

    if st.session_state.get("ppt_key") == key and "ppt_bytes" in st.session_state:
        for w in st.session_state.get("ppt_warn", []):
            st.warning(f"ℹ️ {w}")
        st.download_button(
            "📥 Download PPTX", data=st.session_state["ppt_bytes"],
            file_name=f"Laporan_Kinerja_KP_Grand_Taruma_{start.date()}_{end.date()}_{tpl_name.replace(' ', '_')}.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True)
    elif "ppt_bytes" in st.session_state:
        st.caption("Periode/target berubah, klik Build lagi untuk memperbarui file.")

    with st.expander("🔎 Cek mapping segmen (Cash / e-Payment / COD)"):
        d2 = df[(df["Date"] >= start) & (df["Date"] < end + pd.Timedelta(days=1))]
        st.caption("Pastikan tiap Payment_Method masuk ke segmen yang benar. "
                   "Kalau salah, ubah EPAYMENT_KEYWORDS / COD_KEYWORDS di export_ppt.py.")
        st.dataframe(segment_mapping_preview(d2), use_container_width=True)
