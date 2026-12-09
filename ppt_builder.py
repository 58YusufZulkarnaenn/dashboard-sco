"""Executive PPT Report Studio — UI dan generator laporan KP Grand Taruma."""
import io
import os
import shutil
import subprocess
import tempfile
import hashlib
from pathlib import Path

import pandas as pd
from pptx import Presentation

from ppt_brand import (
    SLIDE_W, SLIDE_H, format_month_id, format_rupiah, load_jne_logo,
    THEMES, NAVY, RED, GREY_TEXT,
)
from ppt_data import prepare_report
import ppt_charts as ch
import ppt_slides as ps
from ppt_slides import (
    slide_cover, slide_summary, slide_cumulative, slide_mom, slide_segment,
    slide_productivity, slide_new_member, slide_top_cash, slide_top_cashless,
    slide_highlight, slide_problem_solving, slide_closing,
)

SLIDE_META = {
    "cover": ("Cover", "Pembuka laporan"),
    "summary": ("Executive Summary", "KPI utama dan ringkasan performa"),
    "cumulative": ("Revenue Kumulatif", "Tren akumulasi revenue harian"),
    "mom": ("Growth MoM", "Perbandingan performa bulan berjalan dan pembanding"),
    "segment": ("Breakdown Segmen", "Komposisi revenue berdasarkan segmen"),
    "productivity": ("Productivity SCO", "Produktivitas shipment per SCO"),
    "new_member": ("New Member", "Pencapaian member baru — input manual"),
    "top_cash": ("Top Customer Cash", "Peringkat customer Cash Basis"),
    "top_cashless": ("Top Customer Cashless", "Peringkat customer Cashless"),
    "highlight": ("Highlight", "Temuan penting dari data"),
    "problem": ("Problem Solving", "Masalah, fakta, aksi, PIC, dan status"),
    "closing": ("Closing", "Penutup laporan"),
}
DEFAULT_ORDER = list(SLIDE_META.keys())


def _safe_float(value):
    try:
        return float(value)
    except Exception:
        return 0.0


def build_report_pptx(rd, theme, num_fmt, s_conf) -> bytes:
    """Generate PPTX mengikuti urutan, pilihan slide, chart, dan input manual."""
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    logo_bytes = load_jne_logo()
    order = [k for k in s_conf.get("order", DEFAULT_ORDER) if k in SLIDE_META and s_conf.get(k, {}).get("include", True)]
    if not order:
        raise ValueError("Pilih minimal satu slide untuk dibuat.")

    # Page number selalu mengikuti urutan akhir, bukan nomor statis.
    ps.IDX = {key: idx for idx, key in enumerate(order, start=1)}
    for key in order:
        cfg = s_conf.get(key, {})
        if key == "cover":
            slide_cover(prs, rd, logo_bytes)
        elif key == "summary":
            slide_summary(prs, rd, logo_bytes, theme, num_fmt, show_table=cfg.get("show_table", True))
        elif key == "cumulative":
            slide_cumulative(prs, rd, logo_bytes, theme, cfg.get("chart", "line"), num_fmt, show_table=cfg.get("show_table", True))
        elif key == "mom":
            slide_mom(prs, rd, logo_bytes, theme, cfg.get("chart", "bar"), num_fmt, show_table=cfg.get("show_table", True))
        elif key == "segment":
            slide_segment(prs, rd, logo_bytes, theme, num_fmt, chart_type=cfg.get("chart", "donut"), show_table=cfg.get("show_table", True))
        elif key == "productivity":
            slide_productivity(prs, rd, logo_bytes, theme, num_fmt, show_table=cfg.get("show_table", True), chart_type=cfg.get("chart", "horizontal bar"))
        elif key == "new_member":
            slide_new_member(prs, rd, logo_bytes, cfg.get("manual", {}))
        elif key == "top_cash":
            slide_top_cash(prs, rd, logo_bytes, theme, num_fmt, top_n=cfg.get("top_n", 20), chart_type=cfg.get("chart", "none"), show_table=cfg.get("show_table", True))
        elif key == "top_cashless":
            slide_top_cashless(prs, rd, logo_bytes, theme, num_fmt, top_n=cfg.get("top_n", 20), chart_type=cfg.get("chart", "none"), show_table=cfg.get("show_table", True))
        elif key == "highlight":
            slide_highlight(prs, rd, logo_bytes, theme)
        elif key == "problem":
            slide_problem_solving(prs, rd, logo_bytes, theme, cfg.get("rows", []))
        elif key == "closing":
            slide_closing(prs, rd, logo_bytes)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def _render_pptx_pages(pptx_bytes: bytes, max_pages=30):
    """Render PPTX via LibreOffice -> PDF -> PNG. Returns (images, reason)."""
    office = shutil.which("libreoffice") or shutil.which("soffice")
    if not office:
        return [], "LibreOffice belum tersedia. Tambahkan paket sistem `libreoffice` agar preview dapat dirender dari PPTX asli."
    try:
        import fitz  # PyMuPDF
    except Exception:
        return [], "Renderer PDF (PyMuPDF) belum terpasang. Tambahkan `pymupdf` ke requirements.txt."
    with tempfile.TemporaryDirectory(prefix="ppt_report_") as tmp:
        src = Path(tmp) / "preview.pptx"
        src.write_bytes(pptx_bytes)
        cmd = [office, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(src)]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
        pdf_path = Path(tmp) / "preview.pdf"
        if proc.returncode != 0 or not pdf_path.exists():
            detail = (proc.stderr or proc.stdout or "Konversi PDF gagal.").strip()[:400]
            return [], f"LibreOffice gagal merender preview: {detail}"
        doc = fitz.open(pdf_path)
        images = []
        for page in list(doc)[:max_pages]:
            pix = page.get_pixmap(matrix=fitz.Matrix(1.45, 1.45), alpha=False)
            images.append(pix.tobytes("png"))
        doc.close()
        return images, None


def render_ppt_report_page(df_global: pd.DataFrame):
    import streamlit as st
    global st

    st.markdown("""
    <style>
    .ppt-hero{padding:22px 24px;border-radius:16px;background:linear-gradient(115deg,#102b52,#1b3b6f);color:white;margin-bottom:18px}
    .ppt-hero h1{font-size:27px;margin:0 0 5px 0;color:white}.ppt-hero p{margin:0;color:#d8e2f0;font-size:13px}
    .ppt-kicker{font-size:11px;letter-spacing:1.4px;font-weight:700;color:#e31e24}
    div[data-testid="stMetric"]{background:#f7f9fc;border:1px solid #e6ebf2;padding:12px 14px;border-radius:12px}
    </style>
    <div class="ppt-hero"><div class="ppt-kicker">REPORT STUDIO</div><h1>Executive Business Report</h1><p>Rancang, atur, tinjau, dan hasilkan presentasi kinerja KP Grand Taruma.</p></div>
    """, unsafe_allow_html=True)

    if df_global is None or df_global.empty:
        st.error("Data sumber kosong. Pastikan data dashboard sudah berhasil dimuat.")
        return
    df = df_global.copy()
    if "Date" not in df.columns or "Revenue" not in df.columns:
        st.error("Kolom wajib `Date` dan `Revenue` tidak ditemukan pada data sumber.")
        return
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df["Revenue"] = pd.to_numeric(df["Revenue"], errors="coerce").fillna(0)
    df = df.dropna(subset=["Date"])
    if df.empty:
        st.error("Tidak ada tanggal valid pada data sumber.")
        return
    df["Bulan"] = df["Date"].dt.to_period("M")
    months_avail = sorted(df["Bulan"].unique(), reverse=True)
    if len(months_avail) < 1:
        st.warning("Tidak ada periode laporan yang dapat dipilih.")
        return

    # Global controls
    st.subheader("01 · Report setup")
    c1, c2, c3, c4 = st.columns([1.25, 1.25, 1, 1])
    with c1:
        curr_month = st.selectbox("Bulan laporan", options=months_avail, format_func=format_month_id, key="ppt_curr_month")
    default_prev = curr_month - 1
    prev_idx = months_avail.index(default_prev) if default_prev in months_avail else min(1, len(months_avail)-1)
    with c2:
        prev_month = st.selectbox("Bulan pembanding", options=months_avail, format_func=format_month_id, index=prev_idx, key="ppt_prev_month")
    with c3:
        theme_key = st.selectbox("Tema visual", list(THEMES.keys()), format_func=lambda x: x.upper(), key="ppt_theme")
    with c4:
        num_fmt = st.selectbox("Format angka", ["abbr", "full"], format_func=lambda x: "Ringkas" if x == "abbr" else "Angka penuh", key="ppt_num_fmt")
    if curr_month == prev_month:
        st.warning("Bulan laporan dan pembanding sama. Growth MoM akan bernilai 0%; pilih periode berbeda untuk analisis yang tepat.")

    rd = prepare_report(df_global, curr_month, prev_month)
    theme = THEMES[theme_key]
    k1,k2,k3,k4 = st.columns(4)
    k1.metric("Revenue", format_rupiah(rd.revenue_curr, abbreviated=(num_fmt=="abbr")), delta=(format_rupiah(rd.revenue_curr-rd.revenue_prev, abbreviated=(num_fmt=="abbr"))))
    k2.metric("Shipment", f"{rd.shipments_curr:,}".replace(",", "."), delta=f"{rd.shipments_curr-rd.shipments_prev:+,}".replace(",", "."))
    k3.metric("Customer aktif", f"{rd.active_cust_curr:,}".replace(",", "."), delta=f"{rd.active_cust_curr-rd.active_cust_prev:+,}".replace(",", "."))
    k4.metric("SCO aktif", str(rd.sco_curr["SCO"].nunique() if not rd.sco_curr.empty else 0))

    # Session state defaults, preserving all original slide features.
    defaults = {
        "cover":{"include":True}, "summary":{"include":True,"show_table":True},
        "cumulative":{"include":True,"chart":"line","show_table":True},
        "mom":{"include":True,"chart":"bar","show_table":True},
        "segment":{"include":True,"chart":"donut","show_table":True},
        "productivity":{"include":True,"chart":"horizontal bar","show_table":True},
        "new_member":{"include":True}, "top_cash":{"include":True,"top_n":20,"chart":"none","show_table":True},
        "top_cashless":{"include":True,"top_n":20,"chart":"none","show_table":True},
        "highlight":{"include":True}, "problem":{"include":True}, "closing":{"include":True},
    }
    for key, cfg in defaults.items():
        st.session_state.setdefault(f"ppt_{key}_cfg", cfg.copy())
    st.session_state.setdefault("ppt_slide_order", DEFAULT_ORDER.copy())
    st.session_state.setdefault("ppt_newmember_manual", {"current":0,"previous":0,"note":"","sco":[]})
    st.session_state.setdefault("ppt_problem_rows", [])

    tabs = st.tabs(["🧩 Slide Manager", "📊 Chart & Layout", "✍️ Manual Input", "👁️ Preview & Export"])
    # Slide Manager
    with tabs[0]:
        st.markdown("#### Pilih slide yang masuk ke presentasi")
        st.caption("Semua slide bawaan tetap tersedia. Matikan hanya slide yang memang tidak dibutuhkan.")
        cols = st.columns(3)
        for i, key in enumerate(DEFAULT_ORDER):
            cfg = st.session_state[f"ppt_{key}_cfg"]
            with cols[i % 3]:
                label, desc = SLIDE_META[key]
                cfg["include"] = st.checkbox(f"{label}", value=cfg.get("include", True), key=f"ppt_inc_{key}")
                st.caption(desc)
        enabled = [k for k in DEFAULT_ORDER if st.session_state[f"ppt_{k}_cfg"].get("include", True)]
        current_order = [k for k in st.session_state["ppt_slide_order"] if k in enabled]
        for k in enabled:
            if k not in current_order: current_order.append(k)
        if enabled:
            st.markdown("#### Atur urutan slide")
            st.caption("Urutan item yang tampil di sini akan menjadi urutan slide pada file PowerPoint. Untuk memindahkan, hapus item lalu pilih kembali pada posisi yang diinginkan.")
            # Sinkronkan daftar bila slide baru diaktifkan/dinonaktifkan, tanpa merusak urutan manual.
            previous_selection = st.session_state.get("ppt_order_editor", current_order)
            if set(previous_selection) != set(enabled):
                st.session_state["ppt_order_editor"] = current_order
            ordered = st.multiselect("Susun urutan (hapus lalu pilih kembali untuk memindahkan)", options=enabled, default=current_order,
                                     format_func=lambda k: SLIDE_META[k][0], key="ppt_order_editor")
            st.session_state["ppt_slide_order"] = ordered
        st.info(f"Total slide aktif: {len(enabled)}")

    # Chart and layout controls
    with tabs[1]:
        st.markdown("#### Atur chart untuk masing-masing slide")
        left, right = st.columns(2, gap="large")
        with left:
            with st.expander("Revenue Kumulatif", expanded=True):
                cfg=st.session_state["ppt_cumulative_cfg"]
                cfg["chart"] = st.selectbox("Jenis chart", ["line","line marker","area","bar"], format_func=lambda x:{"line":"Line","line marker":"Line + Marker","area":"Area","bar":"Column / Bar"}[x], index=["line","line marker","area","bar"].index(cfg.get("chart","line")), key="ppt_chart_cum")
                cfg["show_table"] = st.checkbox("Tampilkan tabel rekap mingguan", cfg.get("show_table",True), key="ppt_tbl_cum")
            with st.expander("Growth MoM", expanded=True):
                cfg=st.session_state["ppt_mom_cfg"]
                cfg["chart"] = st.selectbox("Jenis chart", ["bar","line","stacked bar"], format_func=lambda x:{"bar":"Grouped Column","line":"Line Comparison","stacked bar":"Stacked Column"}[x], index=["bar","line","stacked bar"].index(cfg.get("chart","bar")), key="ppt_chart_mom")
                cfg["show_table"] = st.checkbox("Tampilkan tabel perbandingan segmen", cfg.get("show_table",True), key="ppt_tbl_mom")
            with st.expander("Breakdown Segmen", expanded=True):
                cfg=st.session_state["ppt_segment_cfg"]
                cfg["chart"] = st.selectbox("Jenis chart", ["donut","pie","bar","horizontal bar"], format_func=lambda x:{"donut":"Donut","pie":"Pie","bar":"Column","horizontal bar":"Horizontal Bar"}[x], index=["donut","pie","bar","horizontal bar"].index(cfg.get("chart","donut")), key="ppt_chart_segment")
                cfg["show_table"] = st.checkbox("Tampilkan tabel detail segmen", cfg.get("show_table",True), key="ppt_tbl_segment")
        with right:
            with st.expander("Productivity SCO", expanded=True):
                cfg=st.session_state["ppt_productivity_cfg"]
                cfg["chart"] = st.selectbox("Jenis chart", ["horizontal bar","bar","none"], format_func=lambda x:{"horizontal bar":"Horizontal Bar","bar":"Column","none":"Tanpa Chart"}[x], index=["horizontal bar","bar","none"].index(cfg.get("chart","horizontal bar")), key="ppt_chart_sco")
                cfg["show_table"] = st.checkbox("Tampilkan tabel SCO", cfg.get("show_table",True), key="ppt_tbl_sco")
            for key, title in [("top_cash","Top Customer Cash"),("top_cashless","Top Customer Cashless")]:
                with st.expander(title, expanded=(key=="top_cash")):
                    cfg=st.session_state[f"ppt_{key}_cfg"]
                    cfg["top_n"] = st.selectbox("Jumlah customer", [10,20,30], index=[10,20,30].index(cfg.get("top_n",20)), key=f"ppt_n_{key}")
                    cfg["chart"] = st.selectbox("Jenis chart", ["none","horizontal bar","bar"], format_func=lambda x:{"none":"Tanpa Chart","horizontal bar":"Horizontal Bar","bar":"Column"}[x], index=["none","horizontal bar","bar"].index(cfg.get("chart","none")), key=f"ppt_chart_{key}")
                    cfg["show_table"] = st.checkbox("Tampilkan tabel customer", cfg.get("show_table",True), key=f"ppt_tbl_{key}")
            with st.expander("Executive Summary"):
                cfg=st.session_state["ppt_summary_cfg"]
                cfg["show_table"] = st.checkbox("Tampilkan tabel perbandingan", cfg.get("show_table",True), key="ppt_tbl_summary")

    # Manual data entry
    with tabs[2]:
        st.markdown("#### New Member")
        nm=st.session_state["ppt_newmember_manual"]
        a,b=st.columns(2)
        with a: nm["current"] = st.number_input(f"Total New Member — {format_month_id(curr_month)}", min_value=0, step=1, value=int(nm.get("current",0)), key="ppt_nm_curr")
        with b: nm["previous"] = st.number_input(f"Total New Member — {format_month_id(prev_month)}", min_value=0, step=1, value=int(nm.get("previous",0)), key="ppt_nm_prev")
        nm["note"] = st.text_area("Catatan / insight manual New Member", value=nm.get("note",""), key="ppt_nm_note", height=70)
        st.caption("Breakdown per SCO bersifat opsional.")
        n_sco = st.number_input("Jumlah baris breakdown SCO", min_value=0, max_value=20, value=len(nm.get("sco",[])), step=1, key="ppt_nm_sco_count")
        sco_rows=[]
        for i in range(int(n_sco)):
            old = nm.get("sco",[])[i] if i < len(nm.get("sco",[])) else {}
            x,y=st.columns([2,1])
            with x: sco_name=st.text_input(f"Nama SCO #{i+1}", value=old.get("sco",""), key=f"ppt_nm_sco_name_{i}")
            with y: sco_count=st.number_input(f"New Member #{i+1}", min_value=0, value=int(old.get("count",0)), step=1, key=f"ppt_nm_sco_count_{i}")
            sco_rows.append({"sco":sco_name,"count":sco_count})
        nm["sco"]=sco_rows
        st.divider()
        st.markdown("#### Problem Solving / Action Plan")
        st.caption("Isi masalah berdasarkan fakta. Kolom PIC, due date, dan status membantu laporan menjadi rencana aksi yang bisa ditindaklanjuti.")
        count=st.number_input("Jumlah problem", min_value=0, max_value=10, value=len(st.session_state["ppt_problem_rows"]), step=1, key="ppt_problem_count")
        rows=[]
        for i in range(int(count)):
            old=st.session_state["ppt_problem_rows"][i] if i < len(st.session_state["ppt_problem_rows"]) else {}
            with st.expander(f"Problem #{i+1}", expanded=(i==0)):
                p1,p2=st.columns(2)
                with p1: problem=st.text_input("Problem", value=old.get("problem",""), key=f"ppt_prob_p_{i}")
                with p2: facts=st.text_area("Data / Fakta Pendukung", value=old.get("facts",""), key=f"ppt_prob_f_{i}", height=68)
                p3,p4=st.columns(2)
                with p3: cause=st.text_area("Akar Masalah", value=old.get("cause",""), key=f"ppt_prob_c_{i}", height=68)
                with p4: action=st.text_area("Action Plan", value=old.get("action",""), key=f"ppt_prob_a_{i}", height=68)
                p5,p6,p7=st.columns(3)
                with p5: pic=st.text_input("PIC", value=old.get("pic",""), key=f"ppt_prob_pic_{i}")
                with p6: due=st.text_input("Due Date", value=old.get("due",""), placeholder="dd/mm/yyyy", key=f"ppt_prob_due_{i}")
                with p7: status=st.selectbox("Status", ["Belum Dimulai","On Progress","Selesai","Tertunda"], index=["Belum Dimulai","On Progress","Selesai","Tertunda"].index(old.get("status","Belum Dimulai")) if old.get("status","Belum Dimulai") in ["Belum Dimulai","On Progress","Selesai","Tertunda"] else 0, key=f"ppt_prob_status_{i}")
            rows.append({"problem":problem,"facts":facts,"cause":cause,"action":action,"pic":pic,"due":due,"status":status})
        st.session_state["ppt_problem_rows"]=rows

    # Compose config from session values
    s_conf={k:st.session_state[f"ppt_{k}_cfg"].copy() for k in DEFAULT_ORDER}
    s_conf["order"]=[k for k in st.session_state.get("ppt_order_editor", st.session_state["ppt_slide_order"]) if k in DEFAULT_ORDER]
    s_conf["new_member"]["manual"]=st.session_state["ppt_newmember_manual"]
    s_conf["problem"]["rows"]=st.session_state["ppt_problem_rows"]
    active_order=[k for k in s_conf["order"] if s_conf.get(k,{}).get("include",True)]

    with tabs[3]:
        st.markdown("#### Preview PowerPoint")
        st.caption("Preview dirender dari file PPTX sementara. Hasil tampilan mengikuti urutan slide dan pengaturan chart yang aktif.")
        if not active_order:
            st.warning("Aktifkan minimal satu slide pada Slide Manager.")
        else:
            try:
                preview_bytes=build_report_pptx(rd, theme, num_fmt, s_conf)
                preview_key=hashlib.md5(preview_bytes).hexdigest()
                if st.session_state.get("ppt_preview_key") != preview_key:
                    with st.spinner("Merender slide preview dari PowerPoint..."):
                        images, render_error = _render_pptx_pages(preview_bytes)
                    st.session_state["ppt_preview_key"]=preview_key
                    st.session_state["ppt_preview_images"]=images
                    st.session_state["ppt_preview_error"]=render_error
                    st.session_state["ppt_preview_bytes"]=preview_bytes
                images=st.session_state.get("ppt_preview_images",[])
                render_error=st.session_state.get("ppt_preview_error")
                if images:
                    idx=st.selectbox("Pilih slide", options=list(range(len(images))), format_func=lambda i:f"Slide {i+1:02d} · {SLIDE_META[active_order[i]][0] if i < len(active_order) else 'Slide'}", key="ppt_preview_idx")
                    st.image(images[idx], use_container_width=True)
                    thumbs=st.columns(min(4,len(images)))
                    for i, col in enumerate(thumbs):
                        if i < len(images):
                            with col:
                                st.image(images[i], caption=f"Slide {i+1}", use_container_width=True)
                else:
                    st.warning(render_error or "Preview renderer tidak tersedia.")
                    st.info("File PowerPoint tetap dapat dibuat. Untuk preview identik di Streamlit Cloud, pasang LibreOffice dan PyMuPDF sesuai catatan instalasi.")
                    # chart-level preview fallback: display real chart output, not an HTML imitation of a slide.
                    preview_slide=st.selectbox("Pilih visual untuk dicek", ["Revenue Kumulatif","Growth MoM","Breakdown Segmen","Productivity SCO"], key="ppt_chart_fallback")
                    if preview_slide=="Revenue Kumulatif": st.image(ch.cumulative_chart(rd.daily_curr,s_conf["cumulative"].get("chart","line"),theme),use_container_width=True)
                    elif preview_slide=="Growth MoM": st.image(ch.mom_chart(rd.segment_top_curr,rd.segment_top_prev,format_month_id(curr_month),format_month_id(prev_month),theme,s_conf["mom"].get("chart","bar")),use_container_width=True)
                    elif preview_slide=="Breakdown Segmen": st.image(ch.segment_chart(rd.segment_top_curr,theme,s_conf["segment"].get("chart","donut")),use_container_width=True)
                    else: st.image(ch.sco_chart(rd.sco_curr,theme,s_conf["productivity"].get("chart","horizontal bar")),use_container_width=True)
            except Exception as e:
                st.error(f"Preview gagal dibuat: {e}")
                preview_bytes=None

        st.divider()
        st.markdown("#### Validasi & Export")
        problems=[]
        if not active_order: problems.append("Belum ada slide aktif.")
        if "new_member" in active_order and not any([s_conf["new_member"].get("manual",{}).get("current"),s_conf["new_member"].get("manual",{}).get("previous"),s_conf["new_member"].get("manual",{}).get("note"),s_conf["new_member"].get("manual",{}).get("sco")]):
            problems.append("Slide New Member aktif tetapi input manual masih kosong.")
        if "problem" in active_order and not any(r.get("problem") or r.get("action") for r in s_conf["problem"].get("rows",[])):
            problems.append("Slide Problem Solving aktif tetapi belum ada problem/action yang diisi.")
        if problems:
            for p in problems: st.caption("• "+p)
        else:
            st.success("Pemeriksaan dasar selesai. Konfigurasi siap diekspor.")
        if st.button("🚀 Generate PPT Final", type="primary", use_container_width=True, disabled=not active_order):
            try:
                with st.spinner("Menyusun file PowerPoint final..."):
                    final_bytes=build_report_pptx(rd,theme,num_fmt,s_conf)
                st.session_state["ppt_report_bytes"]=final_bytes
                st.session_state["ppt_report_filename"]=f"Laporan_KP_Grand_Taruma_{curr_month.year}_{curr_month.month:02d}_vs_{prev_month.year}_{prev_month.month:02d}.pptx"
                st.success(f"PPT berhasil dibuat · {len(active_order)} slide · {len(final_bytes)/1024:.0f} KB")
            except Exception as e:
                st.error(f"Gagal generate PPT: {e}")
        if "ppt_report_bytes" in st.session_state:
            st.download_button("⬇️ Download PPT Final", data=st.session_state["ppt_report_bytes"], file_name=st.session_state.get("ppt_report_filename","Laporan_KP_Grand_Taruma.pptx"), mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True)
