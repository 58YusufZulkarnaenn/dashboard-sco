"""
export_ppt.py
Generator "Laporan Kinerja Bulanan SCO - KP Grand Taruma" dari data dashboard.

Cara kerja:
  - File PPT (template_hexhive.pptx) dipakai sebagai TEMPLATE.
  - Desain, layout, logo, posisi card/chart/tabel TIDAK diubah.
  - Yang diganti hanya isinya (angka, chart, tabel, kalimat insight) sesuai periode yang dipilih.
  - Shape di template dicari lewat NAMA (!!title, !!kpi1, !!chart, !!table, !!note, !!meta, !!period).
    Kalau ada nama shape yang tidak ketemu, export akan ERROR dengan pesan jelas
    (bukan diam-diam menghasilkan PPT lama).
  - Slide "New Member" dan "Problem Solving" dikosongkan (diisi manual di PowerPoint).
  - Ada 8 slide TAMBAHAN (tren bulanan, layanan & pembayaran, asuransi, hari masuk SCO, kontribusi SCO,
    pola hari/jam, customer baru vs hilang, top destinasi). Dibuat dengan menduplikasi slide template yang
    sudah ada, jadi desainnya (termasuk transisi Morph) ikut template yang dipilih. Kalau ada yang gagal,
    slide itu dilewati dan alasannya masuk ke `WARNINGS` (ditampilkan di halaman PPT Report).
  - Target revenue dibaca dari tabel `target` di dashboard_sco.db
        kolom: bulan (mis. '2026-11')  |  target_revenue (angka rupiah)
"""
import calendar
import copy
import datetime as dt
import io
import re

import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData

DEFAULT_TEMPLATE = "template_hexhive.pptx"

# =====================================================================
# KONFIGURASI (ubah di sini kalau nilai Payment_Method di database beda)
# =====================================================================
EPAYMENT_KEYWORDS = ["E-PAY", "EPAY", "E PAY", "QRIS", "TRANSFER", "DEBIT", "CREDIT", "EDC", "WALLET"]
COD_KEYWORDS = ["COD"]
CUSTOMER_KOSONG = {"", "-", "(TIDAK DIISI)", "NAN", "NONE"}

SEGMEN = ["Cash Basis", "Cashless", "COD Ongkir"]

BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
         "Agustus", "September", "Oktober", "November", "Desember"]
BULAN3 = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]


# =====================================================================
# FORMAT ANGKA (gaya Indonesia: 1.234.567 dan 12,5)
# =====================================================================
def num(v, d=0):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "-"
    s = f"{v:,.{d}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def rp(v):
    return f"Rp {num(v)}"


def rp_jt(v, d=1):
    return f"Rp {num(v / 1e6, d)} jt"


def pct(v, d=1, sign=False):
    if v is None:
        return "-"
    s = num(abs(v) * 100, d)
    if v < 0:
        return f"-{s}%"
    return f"+{s}%" if sign and v > 0 else f"{s}%"


def growth(cur, prev):
    if prev is None or prev == 0:
        return None
    return (cur - prev) / prev


def selisih_rp(v):
    return f"−Rp {num(abs(v))}" if v < 0 else f"Rp {num(v)}"


# =====================================================================
# PERIODE
# =====================================================================
class Period:
    def __init__(self, start, end):
        self.start, self.end = pd.Timestamp(start).normalize(), pd.Timestamp(end).normalize()
        self.days = (self.end - self.start).days + 1
        last = calendar.monthrange(self.start.year, self.start.month)[1]
        self.is_month = (self.start.day == 1 and self.end.year == self.start.year
                         and self.end.month == self.start.month and self.end.day == last)
        s, e = self.start, self.end
        if self.is_month:
            self.card = BULAN[s.month - 1]
            self.short = self.card.upper()
            self.long = f"{self.short} {s.year}"
            self.abbr = BULAN3[s.month - 1]
        else:
            if (s.year, s.month) == (e.year, e.month):
                rng = f"{s.day:02d}–{e.day:02d} {BULAN3[s.month - 1]}"
            else:
                rng = f"{s.day:02d} {BULAN3[s.month - 1]} – {e.day:02d} {BULAN3[e.month - 1]}"
            yr = f" {e.year}" if s.year == e.year else f" {s.year}/{e.year}"
            self.card = rng + yr
            self.short = self.card.upper()
            self.long = self.short
            self.abbr = "Periode"


def default_prev(p: Period) -> Period:
    """Bulan penuh -> bulan penuh sebelumnya. Selain itu -> periode sama panjang tepat sebelumnya."""
    if p.is_month:
        y, m = (p.start.year, p.start.month - 1) if p.start.month > 1 else (p.start.year - 1, 12)
        return Period(pd.Timestamp(y, m, 1), pd.Timestamp(y, m, calendar.monthrange(y, m)[1]))
    end = p.start - pd.Timedelta(days=1)
    return Period(end - pd.Timedelta(days=p.days - 1), end)


# =====================================================================
# DATA
# =====================================================================
def _is_valid_cust(s):
    return ~s.astype(str).str.strip().str.upper().isin(CUSTOMER_KOSONG) & s.notna()


def prepare(df):
    d = df.copy()
    d["Date"] = pd.to_datetime(d["Date"], errors="coerce")
    d = d.dropna(subset=["Date"])
    d["_day"] = d["Date"].dt.normalize()
    d["Revenue"] = pd.to_numeric(d["Revenue"], errors="coerce").fillna(0)
    d["_kpi"] = d["KPI"].astype(str).str.strip().str.lower()
    pm = d["Payment_Method"].astype(str).str.upper() if "Payment_Method" in d else pd.Series("", index=d.index)
    is_cod = pm.apply(lambda x: any(k in x for k in COD_KEYWORDS))
    is_epay = pm.apply(lambda x: any(k in x for k in EPAYMENT_KEYWORDS))
    d["_seg"] = np.where(d["_kpi"] == "cashless", "Cashless", np.where(is_cod, "COD Ongkir", "Cash Basis"))
    d["_sub"] = np.where(d["_seg"] == "Cashless",
                         d["Payment_Method"].astype(str).str.strip().str.title() if "Payment_Method" in d else "Cashless",
                         np.where(d["_seg"] == "COD Ongkir", "COD Ongkir", np.where(is_epay, "e-Payment", "Cash")))
    d["_cust_ok"] = _is_valid_cust(d["Customer"]) if "Customer" in d else False
    return d


def segment_mapping_preview(df):
    """Tabel bantu buat ngecek mapping segmen (dipakai di expander)."""
    d = prepare(df)
    return (d.groupby(["KPI", "Payment_Method", "_seg", "_sub"], dropna=False)
              .agg(Resi=("Revenue", "size"), Revenue=("Revenue", "sum"))
              .reset_index().rename(columns={"_seg": "Masuk segmen", "_sub": "Sub-segmen"})
              .sort_values("Revenue", ascending=False))


def slice_period(d, p: Period):
    return d[(d["_day"] >= p.start) & (d["_day"] <= p.end)]


def summarize(sl):
    r = {"rev": float(sl["Revenue"].sum()), "ship": int(len(sl))}
    r["avg"] = r["rev"] / r["ship"] if r["ship"] else 0
    r["seg_rev"] = {s: float(sl.loc[sl["_seg"] == s, "Revenue"].sum()) for s in SEGMEN}
    r["seg_ship"] = {s: int((sl["_seg"] == s).sum()) for s in SEGMEN}
    r["sub_rev"] = sl.groupby("_sub")["Revenue"].sum().to_dict()
    r["sub_ship"] = sl.groupby("_sub")["Revenue"].size().to_dict()
    return r


# ---- target -----------------------------------------------------------
def _parse_bulan(v):
    s = str(v).strip()
    m = re.match(r"^(\d{4})-(\d{1,2})", s)
    if m:
        return int(m.group(1)), int(m.group(2))
    t = pd.to_datetime(s, errors="coerce")
    return (t.year, t.month) if pd.notna(t) else None


def target_for(target_df, p: Period):
    """Target periode. Bulan penuh = target bulan itu. Rentang lain = prorata per hari."""
    if target_df is None or len(target_df) == 0:
        return None
    cols = {c.lower().strip(): c for c in target_df.columns}
    cb = cols.get("bulan")
    ct = cols.get("target_revenue") or cols.get("target")
    if not cb or not ct:
        return None
    lookup = {}
    for _, row in target_df.iterrows():
        k = _parse_bulan(row[cb])
        val = pd.to_numeric(row[ct], errors="coerce")
        if k and pd.notna(val):
            lookup[k] = float(val)
    total = 0.0
    for day in pd.date_range(p.start, p.end):
        k = (day.year, day.month)
        if k not in lookup:
            return None
        total += lookup[k] / calendar.monthrange(day.year, day.month)[1]
    return total


def load_target_df(db_path="dashboard_sco.db"):
    """Baca tabel `target` dari SQLite. Kalau belum ada -> None."""
    import sqlite3
    try:
        conn = sqlite3.connect(db_path, check_same_thread=False)
        t = pd.read_sql_query("SELECT * FROM target", conn)
        conn.close()
        return t
    except Exception:
        return None


# =====================================================================
# HELPER PPTX
# =====================================================================
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _set_par(par, text):
    runs = par.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        r = par.add_run()
        r.text = text
        end = par._p.find(_A + "endParaRPr")
        if end is not None:
            rpr = copy.deepcopy(end)
            rpr.tag = _A + "rPr"
            r._r.insert(0, rpr)


def set_lines(shape, lines):
    tf = shape.text_frame
    pars = tf.paragraphs
    while len(pars) < len(lines):
        pars[-1]._p.addnext(copy.deepcopy(pars[-1]._p))
        pars = tf.paragraphs
    while len(pars) > len(lines):
        pars[-1]._p.getparent().remove(pars[-1]._p)
        pars = tf.paragraphs
    for p, t in zip(pars, lines):
        _set_par(p, t)


def _set_cell(cell, text):
    pars = cell.text_frame.paragraphs
    _set_par(pars[0], text)
    for extra in pars[1:]:
        extra._p.getparent().remove(extra._p)


def set_table(shape, rows, has_total=True, header=None):
    """rows = list of list[str] untuk baris isi (tanpa header). Kalau has_total, baris terakhir
    di `rows` adalah baris Total. Jumlah baris template disesuaikan otomatis."""
    tbl = shape.table
    trs = tbl._tbl.tr_lst
    n_body_now = len(trs) - 1 - (1 if has_total else 0)
    n_body_new = len(rows) - (1 if has_total else 0)
    while n_body_now < n_body_new:
        src = trs[1 + n_body_now - 2] if n_body_now >= 2 else trs[n_body_now]   # jaga pola zebra
        new = copy.deepcopy(src)
        trs[n_body_now].addnext(new)
        trs = tbl._tbl.tr_lst
        n_body_now += 1
    while n_body_now > n_body_new:
        trs[n_body_now].getparent().remove(trs[n_body_now])
        trs = tbl._tbl.tr_lst
        n_body_now -= 1
    if header:
        for c, t in zip(tbl.rows[0].cells, header):
            _set_cell(c, t)
    for ri, rowvals in enumerate(rows, start=1):
        for c, t in zip(tbl.rows[ri].cells, rowvals):
            _set_cell(c, t)


def set_chart(shape, categories, series):
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, vals)
    shape.chart.replace_data(cd)


def set_chart_title(shape, text):
    ch = shape.chart
    if ch.has_title:
        _set_par(ch.chart_title.text_frame.paragraphs[0], text)


# ---- pencarian shape berdasarkan NAMA (template hexhive) --------------
MISSING = []


def _find(slide, names):
    for n in names:
        r = [s for s in slide.shapes if s.name == n]
        if r:
            return r[0]
    return None


def maybe(slide, name, *legacy):
    """Cari shape (nama baru '!!xxx', lalu nama lama); boleh tidak ada."""
    return _find(slide, (name,) + legacy)


def one(slide, name, *legacy):
    """Cari shape; kalau tidak ada dicatat -> export di-stop dengan pesan jelas di akhir."""
    r = _find(slide, (name,) + legacy)
    if r is None:
        MISSING.append(f"slide '{slide_title(slide)}': shape '{name}'" + (f" / '{legacy[0]}'" if legacy else ""))
        return _Dummy()
    return r


class _Dummy:
    """Pengganti shape yang hilang supaya proses tetap jalan sampai pesan error dikumpulkan."""
    def __getattr__(self, _):
        return self

    def __call__(self, *a, **k):
        return self

    def __iter__(self):
        return iter([])

    def __len__(self):
        return 0

    def __getitem__(self, _):
        return self


def slide_title(slide):
    t = maybe(slide, "!!title", "TextBox 5")
    return t.text_frame.text.strip() if t is not None else "(tanpa judul)"


def cards(slide):
    """Card KPI: '!!kpi1','!!kpi2',... (template baru) atau 'Card' (template lama, urut posisi)."""
    cs = [x for x in slide.shapes if re.fullmatch(r"!!kpi\d+", x.name)]
    if cs:
        cs.sort(key=lambda x: int(x.name[5:]))
        return cs
    cs = [x for x in slide.shapes if x.name == "Card"]
    cs.sort(key=lambda x: (round(x.top / 150000), x.left))
    if not cs:
        MISSING.append(f"slide '{slide_title(slide)}': shape '!!kpi1' / 'Card' (card KPI)")
    return cs


def find_slide(prs, prefix):
    exact = prefix == "TOP 20 CUSTOMER CASH"   # biar tidak ketuker dengan "...CASHLESS"
    for s in prs.slides:
        t = maybe(s, "!!title", "TextBox 5")
        if t is None:
            continue
        txt = t.text_frame.text.strip().upper()
        if (txt == prefix) if exact else txt.startswith(prefix):
            return s
    return None


# =====================================================================
# INSIGHT (berbasis aturan, tanpa API)
# =====================================================================
def alasan_achievement(a_cur, a_prev, g_real, g_target):
    if a_prev is None or g_real is None or g_target is None:
        return ""
    if abs(a_cur - a_prev) < 0.0005:
        return " achievement relatif sama dengan periode pembanding."
    naik = a_cur > a_prev
    if g_real < 0 and g_target < 0:
        why = ("penurunan realisasi lebih kecil dari penurunan target" if naik
               else "realisasi turun lebih besar dari penurunan target")
    elif g_real < 0 <= g_target:
        why = "realisasi turun sementara target naik"
    elif g_real >= 0 and g_target >= 0:
        why = ("realisasi naik lebih besar dari kenaikan target" if naik
               else "kenaikan target lebih besar dari kenaikan realisasi")
    else:
        why = "realisasi naik sementara target turun"
    arah = "naik" if naik else "turun"
    return f" achievement {arah} dari {pct(a_prev)} ke {pct(a_cur)} karena {why}."


# =====================================================================
# BUILDER UTAMA
# =====================================================================
def build_report_pptx(df, start, end, template_path=DEFAULT_TEMPLATE,
                      prev_range=None, target_df=None):
    """
    df          : DataFrame transaksi (SEMUA KPI, tanpa filter SCO), kolom: Date, SCO, KPI, Revenue,
                  Customer, Payment_Method.
    start, end  : rentang periode laporan (date/Timestamp).
    prev_range  : (start, end) pembanding; None -> otomatis (bulan sebelumnya).
    target_df   : DataFrame tabel `target` (bulan, target_revenue) atau None.
    return      : bytes file .pptx
    """
    MISSING.clear()
    WARNINGS.clear()
    d = prepare(df)
    cur_p = Period(start, end)
    prv_p = Period(*prev_range) if prev_range else default_prev(cur_p)
    if not prv_p.is_month:
        prv_p.abbr = "Pembanding"
    cur_df, prv_df = slice_period(d, cur_p), slice_period(d, prv_p)
    if cur_df.empty:
        raise ValueError("Tidak ada data transaksi pada periode yang dipilih.")

    C, P = summarize(cur_df), summarize(prv_df)
    T_cur, T_prv = target_for(target_df, cur_p), target_for(target_df, prv_p)
    both_month = cur_p.is_month and prv_p.is_month
    g_rev = growth(C["rev"], P["rev"])

    prs = Presentation(template_path)
    # PENTING: jangan hapus / clone ulang slide tambahan di sini.
    # Slide khusus dalam template menyimpan rotasi shape yang dipakai Morph byObject.
    # build_extra_slides() akan memperbarui kontennya secara langsung.

    # ---------- footer (!!meta) & cover (!!period) di semua slide ----------
    subtitle = f"KP GRAND TARUMA  |  {cur_p.long} (PEMBANDING {prv_p.long})"
    for s in prs.slides:
        meta = maybe(s, "!!meta", "TextBox 6")
        if meta is not None:
            set_lines(meta, [subtitle])
        per = maybe(s, "!!period", "Text 3")
        if per is not None and per.has_text_frame and per.text_frame.text.strip().upper().startswith("PERIODE"):
            set_lines(per, [f"Periode {cur_p.long}"])

    # ---------- 1. TARGET VS REALISASI ----------
    s = find_slide(prs, "REVENUE VS TARGET – SUMMARY")
    if s is not None:
        ach = C["rev"] / T_cur if T_cur else None
        ach_p = P["rev"] / T_prv if T_prv else None
        sel = C["rev"] - T_cur if T_cur else None
        c1, c2, c3 = cards(s)[:3]
        set_lines(c1, [f"Target Revenue {cur_p.card}", rp(T_cur) if T_cur else "-"])
        set_lines(c2, [f"Realisasi Revenue {cur_p.card}", rp(C["rev"])])
        if T_cur:
            set_lines(c3, ["Achievement vs Target", pct(ach),
                           f"{'Surplus' if sel >= 0 else 'Kurang'} Rp {num(abs(sel))}"])
        else:
            set_lines(c3, ["Achievement vs Target", "-", "Target belum diisi di database"])
        set_chart(one(s, "!!chart", "Chart"), [prv_p.card, cur_p.card], [
            ("Target", [round(T_prv / 1e6, 3) if T_prv else None, round(T_cur / 1e6, 3) if T_cur else None]),
            ("Realisasi", [round(P["rev"] / 1e6, 3), round(C["rev"] / 1e6, 3)])])
        set_table(one(s, "!!table", "Tabel Target vs Realisasi"), [
            ["Target", num(T_prv) if T_prv else "-", num(T_cur) if T_cur else "-"],
            ["Realisasi", num(P["rev"]), num(C["rev"])],
            ["Selisih", num(P["rev"] - T_prv) if T_prv else "-", num(sel) if T_cur else "-"],
            ["Achievement", pct(ach_p), pct(ach)]], has_total=False,
            header=["Rupiah", prv_p.card, cur_p.card])
        if T_cur:
            if sel >= 0:
                k1 = f"Realisasi {cur_p.card} melampaui target {num(abs(ach - 1) * 100, 1)}% (Rp {num(sel)})."
            else:
                k1 = f"Realisasi {cur_p.card} belum mencapai target; kurang {num((1 - ach) * 100, 1)}% (Rp {num(abs(sel))})."
            alasan = alasan_achievement(ach, ach_p, g_rev, growth(T_cur, T_prv))
            lines = [k1] + ([f"Dibanding {prv_p.card},{alasan}"] if alasan else [])
        else:
            lines = ["Target revenue belum diisi di database (tabel `target`), jadi achievement belum bisa dihitung."]
        set_lines(one(s, "!!note", "TextBox 18"), lines)

    # ---------- 2. HARIAN KUMULATIF ----------
    s = find_slide(prs, "REVENUE VS TARGET – TOTALLY")
    if s is not None:
        days = list(pd.date_range(cur_p.start, cur_p.end))
        daily = cur_df.groupby("_day")["Revenue"].sum().reindex(days, fill_value=0.0)
        cum = daily.cumsum()
        n = len(days)
        pace = [(T_cur * (i + 1) / n) if T_cur else None for i in range(n)]
        multi_bulan = days[0].month != days[-1].month
        cats = [f"{x.day}/{x.month}" if multi_bulan else str(x.day) for x in days]
        set_chart_title(one(s, "!!chart", "Chart"), f"Revenue kumulatif {cur_p.card} vs pace target (Rp juta)")
        set_chart(one(s, "!!chart", "Chart"), cats, [
            ("Realisasi kumulatif", [round(v / 1e6, 4) for v in cum]),
            ("Target (pace linier)", [round(v / 1e6, 4) if v is not None else None for v in pace])])
        card = cards(s)[0]
        if T_cur:
            hit = [i for i, v in enumerate(cum) if v >= T_cur]
            if hit:
                x = days[hit[0]]
                set_lines(card, ["Target tercapai pada", f"Tanggal {x.day} {BULAN3[x.month - 1]}",
                                 f"Kumulatif {rp_jt(cum.iloc[hit[0]])}"])
            else:
                set_lines(card, ["Target tercapai pada", "Belum tercapai", f"Kumulatif {rp_jt(cum.iloc[-1])}"])
        else:
            set_lines(card, ["Target tercapai pada", "-", "Target belum diisi"])
        chunks = [days[i:i + 7] for i in range(0, n, 7)]
        if len(chunks) > 4:
            chunks = chunks[:3] + [sum(chunks[3:], [])]
        rows = []
        for k, ch in enumerate(chunks, start=1):
            rv = daily.loc[ch].sum()
            vs = rv / (T_cur * len(ch) / n) if T_cur else None
            rows.append([f"Minggu {k} ({ch[0].day}–{ch[-1].day})", num(rv / 1e6, 1), pct(vs, 0) if vs else "-"])
        rows.append(["Total", num(C["rev"] / 1e6, 1), pct(C["rev"] / T_cur, 0) if T_cur else "-"])
        set_table(one(s, "!!table", "Tabel Mingguan"), rows)
        aktif = daily[daily > 0]
        if len(aktif):
            hi, lo = aktif.idxmax(), aktif.idxmin()
            f = lambda x: f"{x.day} {BULAN3[x.month - 1]}"
            set_lines(one(s, "!!note", "TextBox 16"), [f"Hari tertinggi: {f(hi)} ({rp_jt(aktif[hi], 2)}).",
                                         f"Hari terendah: {f(lo)} ({rp_jt(aktif[lo], 2)})."])

    # ---------- 3. PERTUMBUHAN ----------
    s = find_slide(prs, "PERTUMBUHAN REVENUE")
    if s is not None:
        label_g = "Pertumbuhan MoM" if both_month else "Pertumbuhan vs Pembanding"
        set_lines(one(s, "!!title", "TextBox 5"), [(f"Pertumbuhan Revenue – {prv_p.card} ke {cur_p.card} (MoM)" if both_month
                                      else "Pertumbuhan Revenue – Pembanding ke Periode")])
        c1, c2, c3 = cards(s)[:3]
        set_lines(c1, [f"Revenue {prv_p.card}", rp(P["rev"])])
        set_lines(c2, [f"Revenue {cur_p.card}", rp(C["rev"])])
        beda = C["rev"] - P["rev"]
        set_lines(c3, [label_g, pct(g_rev, sign=True), f"Selisih {selisih_rp(beda)}"])
        set_chart_title(one(s, "!!chart", "Chart"), f"Revenue {prv_p.abbr} vs {cur_p.abbr} (Rp juta)")
        set_chart(one(s, "!!chart", "Chart"), ["Total"] + SEGMEN, [
            (prv_p.abbr, [round(x / 1e6, 4) for x in [P["rev"]] + [P["seg_rev"][g] for g in SEGMEN]]),
            (cur_p.abbr, [round(x / 1e6, 4) for x in [C["rev"]] + [C["seg_rev"][g] for g in SEGMEN]])])
        rows = [[g, num(P["seg_rev"][g]), num(C["seg_rev"][g]), pct(growth(C["seg_rev"][g], P["seg_rev"][g]), sign=True)]
                for g in SEGMEN]
        rows.append(["Total", num(P["rev"]), num(C["rev"]), pct(g_rev, sign=True)])
        set_table(one(s, "!!table", "Tabel Growth"), rows, header=["Segmen", prv_p.card, cur_p.card, "Growth"])
        g_ship, g_avg = growth(C["ship"], P["ship"]), growth(C["avg"], P["avg"])
        l1 = f"Jumlah shipment: {num(P['ship'])} → {num(C['ship'])} ({pct(g_ship, sign=True)})."
        if g_avg is not None and abs(g_avg) <= 0.03:
            pemicu = "penurunan" if (g_rev or 0) < 0 else "kenaikan"
            l2 = (f"Rata-rata revenue/shipment relatif stabil: Rp {num(P['avg'])} → Rp {num(C['avg'])}, "
                  f"sehingga {pemicu} dipicu oleh volume.")
        else:
            l2 = (f"Rata-rata revenue/shipment berubah {pct(g_avg, sign=True)}: Rp {num(P['avg'])} → Rp {num(C['avg'])}, "
                  f"jadi perubahan revenue dipengaruhi nilai per shipment (tarif/mix layanan), bukan hanya volume.")
        set_lines(one(s, "!!note", "TextBox 18"), [l1, l2])

    # ---------- 4. SEGMEN ----------
    s = find_slide(prs, "BREAKDOWN REVENUE PER SEGMEN")
    if s is not None:
        set_lines(one(s, "!!title", "TextBox 5"), [f"Breakdown Revenue per Segmen – {cur_p.card}"])
        set_chart_title(one(s, "!!chart", "Chart"), f"Kontribusi revenue {cur_p.card}")
        set_chart(one(s, "!!chart", "Chart"), SEGMEN, [(f"Revenue {cur_p.abbr}", [round(C["seg_rev"][g] / 1e6, 4) for g in SEGMEN])])
        tot, tship = C["rev"], C["ship"]

        def row(label, rv, sh):
            return [label, num(sh), num(rv), pct(rv / tot if tot else 0), num(rv / sh if sh else 0)]
        rows = [row("Cash Basis", C["seg_rev"]["Cash Basis"], C["seg_ship"]["Cash Basis"]),
                row("   – Cash", C["sub_rev"].get("Cash", 0), C["sub_ship"].get("Cash", 0)),
                row("   – e-Payment", C["sub_rev"].get("e-Payment", 0), C["sub_ship"].get("e-Payment", 0)),
                row("Cashless", C["seg_rev"]["Cashless"], C["seg_ship"]["Cashless"]),
                row("COD Ongkir", C["seg_rev"]["COD Ongkir"], C["seg_ship"]["COD Ongkir"]),
                row("Total", tot, tship)]
        set_table(one(s, "!!table", "Tabel Segmen"), rows)
        lines = ["Cash Basis = pembayaran Cash + e-Payment (tanpa COD Ongkir)."]
        cl = {k: v for k, v in C["sub_rev"].items() if k not in ("Cash", "e-Payment", "COD Ongkir")}
        if cl and C["seg_rev"]["Cashless"] > 0:
            top = max(cl, key=cl.get)
            lines.append(f"Cashless didominasi {top}: {rp(cl[top])} ({num(cl[top] / C['seg_rev']['Cashless'] * 100, 0)}% dari Cashless).")
        else:
            lines.append("Tidak ada transaksi Cashless pada periode ini.")
        lines.append(f"COD Ongkir: {num(C['seg_ship']['COD Ongkir'])} shipment, {rp(C['seg_rev']['COD Ongkir'])}.")
        set_lines(one(s, "!!note", "TextBox 15"), lines)

    # ---------- 5. PRODUKTIVITAS SCO ----------
    s = find_slide(prs, "PRODUCTIVITY")
    sco_list = sorted(set(cur_df["SCO"].dropna()) | set(prv_df["SCO"].dropna()))
    if s is not None:
        e_c = cur_df.groupby("SCO").size().reindex(sco_list, fill_value=0)
        e_p = prv_df.groupby("SCO").size().reindex(sco_list, fill_value=0)
        r_c = cur_df.groupby("SCO")["Revenue"].sum().reindex(sco_list, fill_value=0.0)
        aktif = int((e_c > 0).sum())
        c1, c2, c3 = cards(s)[:3]
        set_lines(c1, [f"Total Entry {cur_p.card}", num(C["ship"]),
                       f"{prv_p.card} {num(P['ship'])} ({pct(growth(C['ship'], P['ship']), sign=True)})"])
        set_lines(c2, ["Rata-rata Entry per Hari", num(C["ship"] / cur_p.days),
                       f"{prv_p.card} {num(P['ship'] / prv_p.days)} / hari"])
        set_lines(c3, ["Entry per SCO (rata-rata)", num(C["ship"] / aktif) if aktif else "-", f"{aktif} SCO aktif"])
        set_chart(one(s, "!!chart", "Chart"), sco_list, [(prv_p.abbr, [int(x) for x in e_p]), (cur_p.abbr, [int(x) for x in e_c])])
        rows = [[sc, num(e_p[sc]), num(e_c[sc]), pct(growth(e_c[sc], e_p[sc]), 0, sign=True),
                 f"{num(r_c[sc] / 1000)} rb", num(e_c[sc] / cur_p.days)] for sc in sco_list]
        rows.append(["Total", num(P["ship"]), num(C["ship"]), pct(growth(C["ship"], P["ship"]), 0, sign=True),
                     f"{num(C['rev'] / 1000)} rb", num(C["ship"] / cur_p.days)])
        set_table(one(s, "!!table", "Tabel SCO"), rows, header=["SCO", f"Entry {prv_p.abbr}", f"Entry {cur_p.abbr}", "Δ",
                                                    f"Revenue {cur_p.abbr}", "Entry/hari"])
        if len(sco_list) and r_c.max() > 0:
            hi, lo = r_c.idxmax(), r_c.idxmin()
            set_lines(one(s, "!!note", "TextBox 18"), [f"Revenue tertinggi {cur_p.card}: {hi} ({rp_jt(r_c[hi])}); terendah: {lo} ({rp_jt(r_c[lo])})."])

    # ---------- 6. NEW MEMBER (kosong, diisi manual) ----------
    s = find_slide(prs, "PENCAPAIAN NEW MEMBER")
    if s is not None:
        c1, c2 = cards(s)[:2]
        set_lines(c1, [f"Total New Member {cur_p.card}", "-", f"{prv_p.card}: isi manual"])
        set_lines(c2, [f"Total 2 Periode ({prv_p.abbr} + {cur_p.abbr})", "-", "Isi manual"])
        set_chart(one(s, "!!chart", "Chart"), sco_list, [(prv_p.card, [0] * len(sco_list)), (cur_p.card, [0] * len(sco_list))])
        rows = [[sc, "", "", ""] for sc in sco_list] + [["Total", "", "", ""]]
        set_table(one(s, "!!table", "Tabel New Member"), rows, header=["SCO", prv_p.card, cur_p.card, "Δ"])
        set_lines(one(s, "!!note", "TextBox 18"), ["Isi data & insight new member secara manual (klik chart > Edit Data untuk mengisi grafik)."])

    # ---------- 7 & 8. TOP 20 ----------
    def top20_slide(prefix, kpi_key, kpi_label, tbl_legacy):
        s = find_slide(prs, prefix)
        if s is None:
            return None
        c = cur_df[cur_df["_kpi"] == kpi_key]
        p_ = prv_df[prv_df["_kpi"] == kpi_key]
        tot_kpi = float(c["Revenue"].sum())
        cc = c[c["_cust_ok"]]
        g = (cc.groupby("Customer").agg(rev=("Revenue", "sum"), n=("Revenue", "size"))
               .sort_values("rev", ascending=False).head(20))
        prev_map = p_[p_["_cust_ok"]].groupby("Customer")["Revenue"].sum().to_dict()
        rows = []
        for i, (name, r) in enumerate(g.iterrows(), start=1):
            pr = prev_map.get(name, 0.0)
            gr = "Baru" if pr == 0 else pct((r["rev"] - pr) / pr, 0, sign=True)
            rows.append([str(i), str(name), num(pr), num(r["rev"]), gr, num(r["n"]),
                         pct(r["rev"] / tot_kpi if tot_kpi else 0)])
        if not rows:
            rows = [["1", "(tidak ada data customer)", "", "", "", "", ""]]
        set_table(one(s, "!!table", tbl_legacy), rows, has_total=False,
                  header=["No", "Customer", f"Rev {prv_p.abbr}", f"Rev {cur_p.abbr}", "Growth", "Shpmt", "Share"])
        top_sum, top5 = float(g["rev"].sum()), float(g["rev"].head(5).sum())
        n_c, n_p = int(cc["Customer"].nunique()), int(p_[p_["_cust_ok"]]["Customer"].nunique())
        k1, k2, k3 = cards(s)[:3]
        set_lines(k1, ["Total Top 20", rp_jt(top_sum), f"{num(top_sum / tot_kpi * 100 if tot_kpi else 0, 1)}% dari revenue {kpi_label}"])
        set_lines(k2, [f"Customer aktif {cur_p.abbr}", num(n_c), f"{prv_p.card}: {num(n_p)}"])
        set_lines(k3, ["Top 5 customer", f"{num(top5 / tot_kpi * 100 if tot_kpi else 0, 1)}%", f"dari revenue {kpi_label.title()}"])
        set_lines(one(s, "!!note", "TextBox 17"), [f'Growth = Rev {cur_p.abbr} vs Rev {prv_p.abbr}; "Baru" = belum bertransaksi di {prv_p.card}.'])
        return {"share": top_sum / tot_kpi if tot_kpi else 0, "n_c": n_c}

    top20_slide("TOP 20 CUSTOMER CASHLESS", "cashless", "CASHLESS", "Tabel Top 20 CASHLESS")
    top_cash = top20_slide("TOP 20 CUSTOMER CASH", "cash", "CASH", "Tabel Top 20 CASH")

    # ---------- 9. HIGHLIGHT ----------
    s = find_slide(prs, "HIGHLIGHT")
    if s is not None:
        cs = cards(s)
        items = []
        if T_cur:
            ach = C["rev"] / T_cur
            sel = C["rev"] - T_cur
            items.append(["Achievement target", pct(ach),
                          f"Realisasi {rp_jt(C['rev'])} vs target {rp_jt(T_cur)}, {'surplus' if sel >= 0 else 'kurang'} {rp_jt(abs(sel))}."])
        else:
            items.append(["Achievement target", "-", "Target belum diisi di database."])
        g_ship, g_avg = growth(C["ship"], P["ship"]), growth(C["avg"], P["avg"])
        stab = "stabil" if (g_avg is not None and abs(g_avg) <= 0.03) else f"berubah {pct(g_avg, sign=True)}"
        items.append([f"Revenue vs {prv_p.card}", pct(g_rev, sign=True),
                      f"{'Turun' if (g_rev or 0) < 0 else 'Naik'} dari {rp_jt(P['rev'])}; shipment {pct(g_ship, sign=True)} dan rata-rata Rp/shipment {stab}."])
        gs = {g: growth(C["seg_rev"][g], P["seg_rev"][g]) for g in SEGMEN}
        valid = {g: v for g, v in gs.items() if v is not None}
        naik = {g: v for g, v in valid.items() if v > 0}
        turun = {g: v for g, v in valid.items() if v < 0}
        if naik:
            best = max(naik, key=naik.get)
            items.append([f"{best} tumbuh", pct(naik[best], sign=True),
                          ("Satu-satunya segmen naik: " if len(naik) == 1 else "Segmen dengan kenaikan tertinggi: ")
                          + f"{rp_jt(P['seg_rev'][best])} → {rp_jt(C['seg_rev'][best])}."])
        else:
            items.append(["Tidak ada segmen naik", "-", "Semua segmen turun / tidak berubah dibanding pembanding."])
        if turun:
            worst = min(turun, key=turun.get)

            def subs(df_):
                x = df_[df_["_seg"] == worst]
                return x.groupby("_sub")["Revenue"].sum().to_dict()
            sc_, sp_ = subs(cur_df), subs(prv_df)
            diff = {k: sc_.get(k, 0) - sp_.get(k, 0) for k in set(sc_) | set(sp_)}
            drv = min(diff, key=diff.get) if diff else None
            if drv is not None and diff[drv] < 0 and len(diff) > 1:
                gdrv = growth(sc_.get(drv, 0), sp_.get(drv, 0))
                gtxt = f"{drv} {pct(gdrv, sign=True)} " if gdrv is not None else f"{drv} "
                desc = f"{gtxt}({rp_jt(sp_.get(drv, 0))} → {rp_jt(sc_.get(drv, 0))}) jadi penyebab utama."
            else:
                desc = f"Turun dari {rp_jt(P['seg_rev'][worst])} ke {rp_jt(C['seg_rev'][worst])}."
            items.append([f"{worst} turun", pct(turun[worst], sign=True), desc])
        else:
            items.append(["Tidak ada segmen turun", "-", "Semua segmen naik / tidak berubah dibanding pembanding."])
        if top_cash:
            sh = top_cash["share"]
            risk = "rendah" if sh < 0.30 else ("sedang" if sh < 0.50 else "tinggi")
            items.append(["Top 20 Customer Cash", pct(sh),
                          f"{'Basis customer Cash tersebar' if risk == 'rendah' else 'Revenue Cash cukup terkonsentrasi'} "
                          f"({num(top_cash['n_c'])} customer aktif), risiko konsentrasi {risk}."])
        else:
            items.append(["Top 20 Customer Cash", "-", "Tidak ada data customer."])
        daily2 = cur_df.groupby("_day")["Revenue"].sum()
        daily2 = daily2[daily2 > 0]
        if len(daily2):
            hi, lo = daily2.idxmax(), daily2.idxmin()
            f = lambda x: f"{x.day} {BULAN3[x.month - 1]}"
            rentang = (daily2.max() - daily2.min()) / daily2.mean() if daily2.mean() else 0
            fl = "lebar" if rentang > 1.0 else ("moderat" if rentang > 0.5 else "sempit")
            items.append(["Hari revenue tertinggi", f(hi), f"{rp_jt(daily2[hi], 2)}; terendah {f(lo)} {rp_jt(daily2[lo], 2)}. Fluktuasi harian {fl}."])
        else:
            items.append(["Hari revenue tertinggi", "-", "Tidak ada data harian."])
        for c, it in zip(cs, items):
            set_lines(c, it)

    # ---------- 10. PROBLEM SOLVING (kosong, diisi manual) ----------
    s = find_slide(prs, "PROBLEM SOLVING")
    if s is not None:
        tshape = one(s, "!!table", "Tabel Problem Solving")
        if not isinstance(tshape, _Dummy):
            n_body = len(tshape.table.rows) - 1
            set_table(tshape, [[str(i), "", "", ""] for i in range(1, n_body + 1)], has_total=False)

    # ---------- SLIDE TAMBAHAN (isi slide khusus template tanpa mengubah desain/rotasinya) ----------
    build_extra_slides(prs, dict(d=d, cur_p=cur_p, prv_p=prv_p, cur_df=cur_df, prv_df=prv_df, C=C, P=P))
    _ensure_all_slides_have_transition(prs)   # ← safety net: paksa semua slide punya transisi Morph
    renumber_pages(prs)
    _verify_all_slides_have_transition(prs)   # ← verifikasi + catat di WARNINGS kalau ada yang hilang

    # ---------- pengaman: jangan diam-diam keluarin PPT lama ----------
    if MISSING:
        raise ValueError("Template tidak cocok dengan kode export. Shape berikut tidak ditemukan: "
                         + "; ".join(sorted(set(MISSING))))

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# =====================================================================
# SLIDE TAMBAHAN (8 slide khusus template; diisi langsung agar rotasi Morph tetap utuh)
# ---------------------------------------------------------------------
# Prinsip:
#   - Slide lama TIDAK diubah/dihapus. Slide baru = salinan slide lama (desain, logo, warna, transisi Morph
#     ikut template yang dipilih, jadi otomatis jalan di semua template) lalu isinya diganti.
#   - Kalau satu slide tambahan gagal dibuat, slide itu dilewati + muncul peringatan di WARNINGS,
#     slide lain & slide lama tetap jadi (export tidak ikut gagal).
# =====================================================================
from pptx.opc.constants import RELATIONSHIP_TYPE as _RT
from pptx.parts.chart import ChartPart as _ChartPart
from pptx.dml.color import RGBColor as _RGB
from pptx.oxml.ns import qn as _qn

# namespace markup-compatibility: Morph disimpan PowerPoint sebagai <mc:AlternateContent>
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"

WARNINGS = []

HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
C_GREEN, C_RED = "1E9E5A", "E0121F"

# Kode cabang tujuan Cashless -> kota (disalin dari clean_destination di app.py). Tambah di sini kalau ada kode baru.
DEST_CODE_MAP = {
    'CGK': 'Jakarta', 'BKI': 'Bekasi', 'BOO': 'Bogor', 'DPK': 'Depok', 'TGR': 'Tangerang',
    'BDO': 'Bandung', 'SMI': 'Sukabumi', 'SOC': 'Solo', 'SRG': 'Semarang', 'JOG': 'Yogyakarta',
    'SUB': 'Surabaya', 'MLG': 'Malang', 'DPS': 'Bali', 'KNO': 'Medan', 'MES': 'Medan',
    'PDG': 'Padang', 'PKU': 'Pekanbaru', 'PLM': 'Palembang', 'BPN': 'Balikpapan',
    'BJM': 'Banjarmasin', 'PNK': 'Pontianak', 'UPG': 'Makassar', 'MDC': 'Manado',
    'BTJ': 'Banda Aceh', 'MGL': 'Magelang', 'TKG': 'Bandar Lampung', 'CBN': 'Cirebon',
    'KDI': 'Kendari', 'AMQ': 'Ambon', 'DJJ': 'Jayapura', 'TRK': 'Tarakan',
}


class _Skip(Exception):
    """Slide tambahan sengaja dilewati karena datanya memang tidak ada (bukan error)."""


# ---------- duplikasi slide ----------------------------------------------
def _clone_chart_part(old):
    pkg = old.package
    new = _ChartPart.load(pkg.next_partname("/ppt/charts/chart%d.xml"), old.content_type, pkg, old.blob)
    ext = new._element.find(_qn("c:externalData"))
    if ext is not None:
        new._element.remove(ext)
    xl = old.chart_workbook.xlsx_part
    if xl is not None:
        new.chart_workbook.update_from_xlsx_blob(xl.blob)
    return new


def _is_transition_el(el):
    """True kalau elemen adalah transisi: <p:transition> biasa, atau <mc:AlternateContent> yang membungkusnya (Morph)."""
    if el.tag == _qn("p:transition"):
        return True
    if el.tag == _MC + "AlternateContent":
        return el.find(".//" + _qn("p:transition")) is not None
    return False


def _copy_transition(src, new):
    """
    Salin transisi (termasuk Morph) + timing dari slide sumber ke slide baru.
    - Handle <p:transition> biasa
    - Handle <mc:AlternateContent> yang membungkus <p:transition> (Morph di PPT 2016+)
    - Handle <p:timing> (animation timing)
    - Kalau src tidak punya transisi, dicatat di WARNINGS (TIDAK silent)
    """
    if src is None:
        WARNINGS.append("clone_slide: slide sumber None (tidak ada transisi yang disalin).")
        return

    trans = None
    timing = None
    for el in src._element:
        if trans is None and _is_transition_el(el):
            trans = el
        elif timing is None and el.tag == _qn("p:timing"):
            timing = el
        if trans is not None and timing is not None:
            break

    # buang transisi/timing bawaan slide baru (kalau ada)
    for el in list(new._element):
        if _is_transition_el(el) or el.tag == _qn("p:timing"):
            new._element.remove(el)

    anchor = new._element.find(_qn("p:clrMapOvr"))
    if anchor is None:
        anchor = new._element.cSld

    if trans is not None:
        clone = copy.deepcopy(trans)
        anchor.addnext(clone)
        anchor = clone
    else:
        WARNINGS.append(
            f"clone_slide: slide sumber '{slide_title(src)}' tidak punya transisi. "
            f"Slide baru akan kosong transisi (akan di-fix oleh safety net)."
        )

    if timing is not None:
        clone_t = copy.deepcopy(timing)
        anchor.addnext(clone_t)


def clone_slide(prs, src):
    new = prs.slides.add_slide(src.slide_layout)
    for shp in list(new.shapes):
        shp._element.getparent().remove(shp._element)
    bg = src._element.cSld.find(_qn("p:bg"))
    if bg is not None:
        new._element.cSld.insert(0, copy.deepcopy(bg))
    rid_map = {}
    for rel in list(src.part.rels.values()):
        if rel.reltype in (_RT.SLIDE_LAYOUT, _RT.NOTES_SLIDE):
            continue
        if rel.reltype == _RT.CHART:
            rid_map[rel.rId] = new.part.relate_to(_clone_chart_part(rel.target_part), _RT.CHART)
        elif rel.is_external:
            rid_map[rel.rId] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            rid_map[rel.rId] = new.part.relate_to(rel.target_part, rel.reltype)
    tree = new.shapes._spTree
    for el in src.shapes._spTree:
        if el.tag in (_qn("p:nvGrpSpPr"), _qn("p:grpSpPr")):
            continue
        tree.append(copy.deepcopy(el))
    rns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    for el in tree.iter():
        for k, v in list(el.attrib.items()):
            if k.startswith(rns) and v in rid_map:
                el.set(k, rid_map[v])
    _copy_transition(src, new)   # salin transisi Morph dari slide sumber
    return new


def _get_extra_template_slide(prs, title_prefix, fallback_src):
    """Pakai slide tambahan asli dari template bila tersedia.

    Jangan menggantinya dengan clone slide lain: bentuk dekoratif pada template
    punya state rotasi yang sengaja berbeda antar-slide untuk Morph byObject.
    Clone fallback hanya dipakai bila template memang tidak menyediakan slide itu.
    """
    existing = find_slide(prs, title_prefix)
    if existing is not None:
        return existing
    if fallback_src is None:
        raise _Skip(f"slide template '{title_prefix}' tidak ada dan slide fallback tidak tersedia")
    return clone_slide(prs, fallback_src)


def _slide_index(prs, slide):
    for i, s in enumerate(prs.slides):
        if s.slide_id == slide.slide_id:
            return i
    return -1


def _move_slide(prs, slide, idx):
    lst = prs.slides._sldIdLst
    el = [x for x in lst if x.id == slide.slide_id][0]
    lst.remove(el)
    lst.insert(idx, el)


def _drop_slide(prs, slide):
    lst = prs.slides._sldIdLst
    el = [x for x in lst if x.id == slide.slide_id][0]
    prs.part.drop_rel(el.rId)
    lst.remove(el)


# ---------- safety net transisi -----------------------------------------
def _ensure_all_slides_have_transition(prs):
    """
    Safety net: pastikan SEMUA slide punya transisi (Morph).
    Kalau ada slide yang transisinya hilang (mis. clone_slide gagal copy,
    atau rename_slide_parts bikin part rusak), ambil transisi dari slide
    referensi pertama yang punya morph, lalu copy ke slide yang belum punya.
    """
    ref_trans = None
    ref_title = None
    for s in prs.slides:
        for el in s._element:
            if _is_transition_el(el):
                ref_trans = el
                ref_title = slide_title(s)
                break
        if ref_trans is not None:
            break

    if ref_trans is None:
        WARNINGS.append(
            "PERINGATAN BESAR: Tidak ada slide punya transisi di template. "
            "Cek template_hexhive.pptx — minimal 1 slide harus punya Morph."
        )
        return

    fixed = 0
    for s in prs.slides:
        has_trans = any(_is_transition_el(el) for el in s._element)
        if has_trans:
            continue
        clone = copy.deepcopy(ref_trans)
        anchor = s._element.find(_qn("p:clrMapOvr"))
        if anchor is None:
            anchor = s._element.cSld
        anchor.addnext(clone)
        fixed += 1

    if fixed > 0:
        WARNINGS.append(
            f"Safety net: transisi Morph ditambahkan otomatis ke {fixed} slide "
            f"(referensi: '{ref_title}')."
        )


def _verify_all_slides_have_transition(prs, filename_hint=""):
    """Debug: cek semua slide punya transisi. Return list slide yang hilang (harus kosong)."""
    missing = []
    for i, s in enumerate(prs.slides, start=1):
        if not any(_is_transition_el(el) for el in s._element):
            missing.append((i, slide_title(s)))
    if missing:
        detail = ", ".join(f"slide {i} '{t}'" for i, t in missing)
        WARNINGS.append(
            f"VERIFIKASI: {len(missing)} slide TANPA transisi setelah safety net: {detail}. "
            f"Cek manual di PowerPoint."
        )
    return missing


# ---------- helper tampilan -------------------------------------------------
def _fit_font(tshape, row_h):
    """Kecilkan font tabel kalau tinggi baris tidak cukup (tidak pernah membesarkan)."""
    tbl = tshape.table
    try:
        c = tbl.cell(min(1, len(tbl.rows) - 1), 0)
        mt, mb = c.margin_top, c.margin_bottom
    except Exception:
        mt = mb = 45720
    max_pt = (row_h - mt - mb) / 1.22 / 12700
    for tag in ("rPr", "endParaRPr"):
        for e in tbl._tbl.iter(_A + tag):
            sz = e.get("sz")
            if sz and int(sz) / 100 > max_pt:
                e.set("sz", str(max(700, int(max_pt * 100 // 50 * 50))))


def fit_table(tshape, bottom, note=None, note_h=0, gap=100000, max_h=None):
    """Atur tinggi baris supaya tabel (+ kotak catatan di bawahnya) muat sampai batas `bottom`."""
    tbl = tshape.table
    n = len(tbl.rows)
    avail = bottom - tshape.top - ((note_h + gap) if note is not None else 0)
    h0 = tbl.rows[0].height
    h = int(min(max_h or h0, avail / n))
    for r in tbl.rows:
        r.height = h
    tshape.height = h * n
    _fit_font(tshape, h)
    if note is not None:
        note.top = int(tshape.top + h * n + gap)
        note.height = int(max(bottom - note.top, note_h))


def _bottom(chart_shape):
    return int(chart_shape.top + chart_shape.height)


def _run_color(par, hex_):
    for r in par.runs:
        r.font.color.rgb = _RGB.from_string(hex_)


def _card_value_color(card, hex_):
    pars = card.text_frame.paragraphs
    if len(pars) > 1:
        _run_color(pars[1], hex_)


def _copy_value_color(src, dst):
    """Samakan warna angka card `dst` dengan card `src` (card ke-3 di template asli berwarna merah/hijau)."""
    try:
        sp, dp = src.text_frame.paragraphs[1], dst.text_frame.paragraphs[1]
        sf = sp.runs[0]._r.find(_A + "rPr").find(_A + "solidFill")
        dr = dp.runs[0]._r.find(_A + "rPr")
        old = dr.find(_A + "solidFill")
        if old is not None:
            dr.remove(old)
        if sf is not None:
            dr.insert(0, copy.deepcopy(sf))
    except Exception:
        pass


def _color_cell(tshape, row, col, hex_):
    for p in tshape.table.cell(row, col).text_frame.paragraphs:
        _run_color(p, hex_)


def _palette_from_doughnut(chart_shape, n):
    """Warna slice mengikuti warna asli template (3 warna pertama), sisanya versi lebih terang."""
    ser = chart_shape.chart.plots[0].series[0]._element
    base = []
    for dpt in ser.findall(_qn("c:dPt")):
        v = dpt.find(".//" + _A + "srgbClr")
        if v is not None:
            base.append(v.get("val"))
    for dpt in ser.findall(_qn("c:dPt")):
        ser.remove(dpt)
    if not base:
        base = ["1E3378", "E0121F", "4A6FD0"]
    cols = []
    for i in range(n):
        b = base[i % len(base)]
        if i < len(base):
            cols.append(b)
        else:
            k = i // len(base)
            f = min(0.25 + 0.2 * k, 0.75)
            r, g, bl = (int(b[j:j + 2], 16) for j in (0, 2, 4))
            cols.append("%02X%02X%02X" % tuple(int(c + (255 - c) * f) for c in (r, g, bl)))
    pts = chart_shape.chart.plots[0].series[0].points
    for i, hx in enumerate(cols):
        pts[i].format.fill.solid()
        pts[i].format.fill.fore_color.rgb = _RGB.from_string(hx)


def _ab(p, prev=False):
    """Singkatan periode untuk header kolom sempit. Bulan penuh -> 'Nov'; rentang tanggal -> 'Pemb.' / 'Per.'."""
    return p.abbr if p.is_month else ("Pemb." if prev else "Per.")


def _title(s, text):
    set_lines(one(s, "!!title", "TextBox 5"), [text])


def _col(df, name, default=0):
    return df[name] if name in df.columns else pd.Series(default, index=df.index)


# =====================================================================
# SLIDE 1: TREN REVENUE BULANAN
# =====================================================================
def _x_tren(prs, X):
    d, cur_p = X["d"], X["cur_p"]
    m = d[d["_day"] <= cur_p.end]
    g = m.groupby(m["Date"].dt.to_period("M")).agg(rev=("Revenue", "sum"), n=("Revenue", "size")).tail(12)
    if len(g) < 2:
        raise _Skip("butuh minimal 2 bulan data")
    multi = g.index[0].year != g.index[-1].year
    yy = lambda p: f" {str(p.year)[2:]}" if multi else ""
    short = [BULAN3[p.month - 1] + yy(p) for p in g.index]
    full = [BULAN[p.month - 1] + yy(p) for p in g.index]
    n = len(g)
    rev = g["rev"].astype(float).tolist()
    cnt = g["n"].astype(int).tolist()
    tot, avg = sum(rev), sum(rev) / n
    ib, iw = int(np.argmax(rev)), int(np.argmin(rev))
    rank = sum(1 for v in rev if v > rev[-1]) + 1
    vs_avg = growth(rev[-1], sum(rev[:-1]) / (n - 1))

    s = _get_extra_template_slide(prs, "TREN REVENUE BULANAN", X["src"]["growth"])
    _title(s, f"Tren Revenue Bulanan – {short[0]} s/d {short[-1]}")
    c1, c2, c3 = cards(s)[:3]
    set_lines(c1, [f"Total Revenue {n} Bulan", rp(tot)])
    set_lines(c2, ["Rata-rata Revenue per Bulan", rp(avg)])
    set_lines(c3, ["Bulan Tertinggi", full[ib], rp_jt(rev[ib])])
    _copy_value_color(c1, c3)

    ch = one(s, "!!chart", "Chart")
    set_chart_title(ch, "Revenue per bulan (Rp juta) – bulan laporan disorot")
    set_chart(ch, short, [
        ("Bulan sebelumnya", [round(v / 1e6, 2) if i < n - 1 else None for i, v in enumerate(rev)]),
        ("Bulan laporan", [round(v / 1e6, 2) if i == n - 1 else None for i, v in enumerate(rev)])])
    try:
        ch.chart.plots[0].overlap = 100
        ch.chart.value_axis.minimum_scale = 0      # batang selalu mulai dari 0 (jangan dipotong)
    except Exception:
        pass

    show = list(range(max(0, n - 7), n))
    rows = [[full[i], num(cnt[i]), num(rev[i]), pct(growth(rev[i], rev[i - 1]) if i > 0 else None, sign=True)] for i in show]
    rows.append([f"Total {len(show)} bln", num(sum(cnt[i] for i in show)), num(sum(rev[i] for i in show)), "-"])
    tb = one(s, "!!table", "Tabel Growth")
    set_table(tb, rows, header=["Bulan", "Shipment", "Revenue (Rp)", "MoM"])

    l1 = (f"Revenue {full[-1]} peringkat {rank} dari {n} bulan, "
          f"{pct(vs_avg, sign=True)} dibanding rata-rata bulan sebelumnya." if vs_avg is not None else
          f"Revenue {full[-1]} peringkat {rank} dari {n} bulan.")
    l2 = f"Tertinggi {full[ib]} ({rp_jt(rev[ib])}), terendah {full[iw]} ({rp_jt(rev[iw])})."
    lines = [l1, l2]
    if not cur_p.is_month:
        lines.append(f"Catatan: bulan terakhir berisi data s/d {cur_p.end.day} {BULAN3[cur_p.end.month - 1]}.")
    note = one(s, "!!note", "TextBox 18")
    set_lines(note, lines)
    fit_table(tb, _bottom(ch), note, note_h=720000)
    return s


# =====================================================================
# SLIDE 2: LAYANAN & METODE PEMBAYARAN
# =====================================================================
def _x_layanan(prs, X):
    cur_df, prv_df, cur_p, prv_p, C, P = (X[k] for k in ("cur_df", "prv_df", "cur_p", "prv_p", "C", "P"))
    if "Service" not in cur_df.columns:
        raise _Skip("kolom Service tidak ada")

    def agg(df):
        sv = df["Service"].astype(str).str.strip().str.upper().replace({"": "-", "NAN": "-", "NONE": "-", "0": "-"})
        return df.assign(_sv=sv).groupby("_sv").agg(rev=("Revenue", "sum"), n=("Revenue", "size"))
    a, b = agg(cur_df), agg(prv_df)
    if a.empty:
        raise _Skip("tidak ada data layanan")
    a = a.sort_values("rev", ascending=False)
    top = a.head(5)
    rest = a.iloc[5:]
    tot, tship = C["rev"], C["ship"]

    s = _get_extra_template_slide(prs, "LAYANAN & METODE PEMBAYARAN", X["src"]["segmen"])
    _title(s, f"Layanan & Metode Pembayaran – {cur_p.card}")
    ch = one(s, "!!chart", "Chart")
    labels = [("(Tanpa kode)" if k == "-" else k) for k in top.index]
    vals = [round(v / 1e6, 4) for v in top["rev"]]
    if len(rest):
        labels.append("Lainnya")
        vals.append(round(rest["rev"].sum() / 1e6, 4))
    set_chart_title(ch, f"Porsi revenue per layanan {cur_p.card}")
    set_chart(ch, labels, [(f"Revenue {cur_p.abbr}", vals)])
    _palette_from_doughnut(ch, len(labels))

    rowf = lambda lb, rv, sh: [lb, num(sh), num(rv), pct(rv / tot if tot else 0), num(rv / sh if sh else 0)]
    rows = [rowf(("(Tanpa kode)" if k == "-" else k), r.rev, r.n) for k, r in top.iterrows()]
    if len(rest):
        rows.append(rowf("Lainnya", rest["rev"].sum(), rest["n"].sum()))
    rows.append(rowf("Total", tot, tship))
    tb = one(s, "!!table", "Tabel Segmen")
    set_table(tb, rows, header=["Layanan", "Shipment", "Revenue (Rp)", "Share", "Rp/shipment"])

    # metode pembayaran (share revenue)
    pm = cur_df["Payment_Method"].astype(str).str.strip().str.title() if "Payment_Method" in cur_df else pd.Series("-", index=cur_df.index)
    pm = pm.replace({"0": "Lainnya", "": "Lainnya", "Nan": "Lainnya"})
    pg = cur_df.assign(_pm=pm).groupby("_pm")["Revenue"].sum().sort_values(ascending=False)
    ptxt = " · ".join(f"{k} {pct(v / tot if tot else 0)}" for k, v in pg.head(4).items())
    lines = [f"Metode bayar (share revenue): {ptxt}."]
    # layanan dengan pergeseran share terbesar
    if P["rev"] and len(b):
        sa = a["rev"] / tot if tot else a["rev"] * 0
        sb = b["rev"] / P["rev"]
        idx = sa.index.union(sb.index)
        diff = (sa.reindex(idx).fillna(0) - sb.reindex(idx).fillna(0)).drop(labels=["-"], errors="ignore")
        if len(diff):
            k = diff.abs().idxmax()
            lines.append(f"Dibanding {prv_p.card}, share {k} {'naik' if diff[k] > 0 else 'turun'} {num(abs(diff[k]) * 100, 1)} poin.")
    lines.append("Kode layanan sesuai sistem (REG, YES, CTC, JTR, dst).")
    note = one(s, "!!note", "TextBox 15")
    set_lines(note, lines)
    fit_table(tb, _bottom(ch), note, note_h=1000000)
    return s


# =====================================================================
# SLIDE 3: ASURANSI PENGIRIMAN (Cash)
# =====================================================================
def _x_asuransi(prs, X):
    cur_df, prv_df, cur_p, prv_p = X["cur_df"], X["prv_df"], X["cur_p"], X["prv_p"]
    if "Insurance" not in cur_df.columns:
        raise _Skip("kolom Insurance tidak ada")
    ins = lambda df: pd.to_numeric(df["Insurance"], errors="coerce").fillna(0)
    cc, pc = cur_df[cur_df["_kpi"] == "cash"], prv_df[prv_df["_kpi"] == "cash"]
    ci, pi = ins(cc), ins(pc)
    if ci.sum() <= 0 and pi.sum() <= 0:
        raise _Skip("tidak ada premi asuransi")
    n_c, n_p = int((ci > 0).sum()), int((pi > 0).sum())
    prem_c, prem_p = float(ci.sum()), float(pi.sum())
    avg_c = prem_c / n_c if n_c else 0
    avg_p = prem_p / n_p if n_p else 0
    pct_c = n_c / len(cc) if len(cc) else 0
    pct_p = n_p / len(pc) if len(pc) else 0

    s = _get_extra_template_slide(prs, "ASURANSI PENGIRIMAN", X["src"]["prod"])
    _title(s, f"Asuransi Pengiriman (Cash) – {cur_p.card}")
    c1, c2, c3 = cards(s)[:3]
    set_lines(c1, [f"Resi Berasuransi {cur_p.card}", num(n_c),
                   f"{pct(pct_c)} dari {num(len(cc))} resi Cash · {prv_p.card}: {pct(pct_p)}"])
    set_lines(c2, ["Total Premi Asuransi", rp(prem_c),
                   f"{prv_p.card} {rp_jt(prem_p)} ({pct(growth(prem_c, prem_p), sign=True)})"])
    set_lines(c3, ["Rata-rata Premi / Resi Berasuransi", rp(avg_c), f"{prv_p.card}: {rp(avg_p)}"])

    def per_sco(df, i):
        x = df.assign(_i=i)
        return (x.groupby("SCO").agg(prem=("_i", "sum"), n=("_i", lambda v: int((v > 0).sum())), tot=("_i", "size")))
    ac, ap = per_sco(cc, ci), per_sco(pc, pi)
    scos = sorted(set(ac.index) | set(ap.index), key=lambda k: -(ac["prem"].get(k, 0)))
    g = lambda t, k, col: float(t[col].get(k, 0)) if len(t) else 0.0
    ch = one(s, "!!chart", "Chart")
    set_chart_title(ch, "Total premi asuransi per SCO (Rp ribu)")
    set_chart(ch, scos, [(prv_p.abbr, [round(g(ap, k, "prem") / 1e3, 1) for k in scos]),
                         (cur_p.abbr, [round(g(ac, k, "prem") / 1e3, 1) for k in scos])])
    rows = []
    for k in scos:
        nc_, np_ = int(g(ac, k, "n")), int(g(ap, k, "n"))
        rows.append([k, num(np_), num(nc_), pct(growth(nc_, np_), 0, sign=True),
                     f"{num(g(ac, k, 'prem') / 1000)} rb", pct(nc_ / g(ac, k, "tot") if g(ac, k, "tot") else 0, 0)])
    rows.append(["Total", num(n_p), num(n_c), pct(growth(n_c, n_p), 0, sign=True), f"{num(prem_c / 1000)} rb", pct(pct_c, 0)])
    tb = one(s, "!!table", "Tabel SCO")
    set_table(tb, rows, header=["SCO", f"Resi {_ab(prv_p, True)}", f"Resi {_ab(cur_p)}", "Δ", f"Premi {_ab(cur_p)}", "% Resi"])
    lines = []
    if len(ac) and ac["prem"].max() > 0:
        hi = ac["prem"].idxmax()
        pr = (ac["n"] / ac["tot"]).idxmax()
        lines.append(f"Premi tertinggi: {hi} ({rp_jt(ac['prem'][hi], 2)}); % resi berasuransi tertinggi: {pr} ({pct(ac['n'][pr] / ac['tot'][pr])}).")
    lines.append("Asuransi hanya tercatat pada KPI Cash.")
    note = one(s, "!!note", "TextBox 18")
    set_lines(note, lines)
    fit_table(tb, _bottom(ch), note, note_h=620000)
    return s


# =====================================================================
# SLIDE 4: HARI MASUK & PRODUKTIVITAS HARIAN SCO (Cash)
# =====================================================================
def _x_harimasuk(prs, X):
    cur_df, prv_df, cur_p, prv_p = X["cur_df"], X["prv_df"], X["cur_p"], X["prv_p"]
    cc, pc = cur_df[cur_df["_kpi"] == "cash"], prv_df[prv_df["_kpi"] == "cash"]
    if cc.empty:
        raise _Skip("tidak ada data Cash")

    def per(df):
        return df.groupby("SCO").agg(hari=("_day", "nunique"), n=("Revenue", "size"), rev=("Revenue", "sum"))
    a, b = per(cc), per(pc)
    scos = sorted(a.index, key=lambda k: -a["rev"][k] / max(a["hari"][k], 1))
    rpd = lambda t, k: (t["rev"][k] / t["hari"][k]) if k in t.index and t["hari"][k] else 0.0
    ept = lambda t, k: (t["n"][k] / t["hari"][k]) if k in t.index and t["hari"][k] else 0.0
    H_c, H_p = int(a["hari"].sum()), int(b["hari"].sum())
    ent_c, ent_p = a["n"].sum() / H_c, (b["n"].sum() / H_p if H_p else 0)
    rev_c, rev_p = a["rev"].sum() / H_c, (b["rev"].sum() / H_p if H_p else 0)

    s = _get_extra_template_slide(prs, "HARI MASUK & PRODUKTIVITAS", X["src"]["prod"])
    _title(s, f"Hari Masuk & Produktivitas SCO (Cash) – {cur_p.card}")
    c1, c2, c3 = cards(s)[:3]
    set_lines(c1, ["Total Hari Masuk SCO", num(H_c), f"{len(a)} SCO · {prv_p.card}: {num(H_p)} hari"])
    set_lines(c2, ["Rata-rata Shipment / Hari", num(ent_c, 1), f"{prv_p.card}: {num(ent_p, 1)} / hari"])
    set_lines(c3, ["Rata-rata Revenue / Hari", rp(rev_c), f"{prv_p.card}: {rp(rev_p)}"])
    ch = one(s, "!!chart", "Chart")
    set_chart_title(ch, "Rata-rata revenue per hari masuk (Rp ribu)")
    set_chart(ch, scos, [(prv_p.abbr, [round(rpd(b, k) / 1e3, 1) for k in scos]),
                         (cur_p.abbr, [round(rpd(a, k) / 1e3, 1) for k in scos])])
    rows = []
    for k in scos:
        hp = int(b["hari"][k]) if k in b.index else 0
        rows.append([k, num(hp), num(a["hari"][k]), num(ept(a, k), 1), f"{num(rpd(a, k) / 1000)} rb",
                     pct(growth(rpd(a, k), rpd(b, k)), 0, sign=True)])
    rows.append(["Total", num(H_p), num(H_c), num(ent_c, 1), f"{num(rev_c / 1000)} rb", pct(growth(rev_c, rev_p), 0, sign=True)])
    tb = one(s, "!!table", "Tabel SCO")
    set_table(tb, rows, header=["SCO", f"Hari {_ab(prv_p, True)}", f"Hari {_ab(cur_p)}", "Shpmt/hr", "Rev/hari", "Δ Rev/hr"])
    hi, lo = scos[0], scos[-1]
    lines = [f"Rev/hari tertinggi: {hi} ({rp_jt(rpd(a, hi), 2)}); terendah: {lo} ({rp_jt(rpd(a, lo), 2)})."]
    lines.append("Hari masuk = hari yang punya transaksi Cash.")
    note = one(s, "!!note", "TextBox 18")
    set_lines(note, lines)
    fit_table(tb, _bottom(ch), note, note_h=620000)
    return s


# =====================================================================
# SLIDE 5: KONTRIBUSI REVENUE PER SCO
# =====================================================================
def _x_kontribusi(prs, X):
    cur_df, cur_p, C = X["cur_df"], X["cur_p"], X["C"]
    if cur_df.empty or C["rev"] <= 0:
        raise _Skip("tidak ada revenue")
    g = cur_df.groupby("SCO").agg(rev=("Revenue", "sum"), n=("Revenue", "size")).sort_values("rev", ascending=False)
    mix = cur_df.pivot_table(index="SCO", columns="_seg", values="Revenue", aggfunc="sum", fill_value=0)
    tot, tship = C["rev"], C["ship"]

    s = _get_extra_template_slide(prs, "KONTRIBUSI REVENUE PER SCO", X["src"]["segmen"])
    _title(s, f"Kontribusi Revenue per SCO – {cur_p.card}")
    ch = one(s, "!!chart", "Chart")
    set_chart_title(ch, f"Porsi revenue per SCO {cur_p.card}")
    set_chart(ch, list(g.index), [(f"Revenue {cur_p.abbr}", [round(v / 1e6, 4) for v in g["rev"]])])
    _palette_from_doughnut(ch, len(g))
    rows = [[k, num(r.n), num(r.rev), pct(r.rev / tot), num(r.rev / r.n if r.n else 0)] for k, r in g.iterrows()]
    rows.append(["Total", num(tship), num(tot), "100,0%", num(tot / tship if tship else 0)])
    tb = one(s, "!!table", "Tabel Segmen")
    set_table(tb, rows, header=["SCO", "Shipment", "Revenue (Rp)", "Share", "Rp/shipment"])

    top = g.index[0]
    lines = [f"{top} kontributor terbesar: {pct(g['rev'].iloc[0] / tot)} dari revenue."]
    if len(g) > 1:
        lines[0] = lines[0][:-1] + f" (selisih ke {g.index[1]}: {rp_jt(g['rev'].iloc[0] - g['rev'].iloc[1])})."
    cl = {k: (mix.loc[k, "Cashless"] / g["rev"][k]) if "Cashless" in mix.columns and g["rev"][k] else 0 for k in g.index}
    if cl and max(cl.values()) > 0:
        kc = max(cl, key=cl.get)
        lines.append(f"Porsi Cashless tertinggi: {kc} ({pct(cl[kc])} dari revenue-nya).")
    ap = g["rev"] / g["n"]
    lines.append(f"Rp/shipment tertinggi: {ap.idxmax()} (Rp {num(ap.max())}).")
    note = one(s, "!!note", "TextBox 15")
    set_lines(note, lines)
    fit_table(tb, _bottom(ch), note, note_h=1000000)
    return s


# =====================================================================
# SLIDE 6: POLA OPERASIONAL (hari & jam tersibuk)
# =====================================================================
def _x_pola(prs, X):
    cur_df, prv_df, cur_p, prv_p, C = X["cur_df"], X["prv_df"], X["cur_p"], X["prv_p"], X["C"]
    hrs_c = cur_df["Date"].dt.hour.value_counts().sort_index()
    if len(hrs_c) < 2:
        raise _Skip("data jam tidak tersedia")
    hrs_p = prv_df["Date"].dt.hour.value_counts().sort_index()
    allh = list(range(int(min(hrs_c.index.min(), hrs_p.index.min() if len(hrs_p) else 99)),
                      int(max(hrs_c.index.max(), hrs_p.index.max() if len(hrs_p) else -1)) + 1))
    # buang jam ujung yang hampir kosong (<0.3% total) supaya grafik tidak melebar
    thr = 0.003 * len(cur_df)
    while len(allh) > 2 and hrs_c.get(allh[0], 0) < thr and hrs_p.get(allh[0], 0) < thr:
        allh.pop(0)
    while len(allh) > 2 and hrs_c.get(allh[-1], 0) < thr and hrs_p.get(allh[-1], 0) < thr:
        allh.pop()
    tot = len(cur_df)
    pk = max(allh, key=lambda h: hrs_c.get(h, 0))
    best3, best3_h = 0, allh[0]
    for h in allh:
        v = sum(hrs_c.get(h + k, 0) for k in range(3))
        if v > best3:
            best3, best3_h = v, h
    dow = cur_df["Date"].dt.dayofweek.value_counts().reindex(range(7), fill_value=0)

    s = _get_extra_template_slide(prs, "POLA OPERASIONAL", X["src"]["totally"])
    _title(s, f"Pola Operasional – Hari & Jam Tersibuk ({cur_p.card})")
    ch = one(s, "!!chart", "Chart")
    set_chart_title(ch, f"Shipment per jam – {cur_p.abbr} vs {prv_p.abbr}")
    set_chart(ch, [f"{h:02d}:00" for h in allh], [
        (cur_p.abbr, [int(hrs_c.get(h, 0)) for h in allh]),
        (prv_p.abbr, [int(hrs_p.get(h, 0)) for h in allh])])
    try:
        ch.chart.category_axis.axis_title.text_frame.text = "Jam operasional"
    except Exception:
        pass
    set_lines(cards(s)[0], ["Jam tersibuk", f"{pk:02d}:00 – {pk + 1:02d}:00",
                            f"{num(hrs_c.get(pk, 0))} shipment ({pct(hrs_c.get(pk, 0) / tot)} dari total)"])
    rows = [[HARI[i], num(dow[i]), pct(dow[i] / tot)] for i in range(7)]
    rows.append(["Total", num(tot), "100,0%"])
    tb = one(s, "!!table", "Tabel Mingguan")
    set_table(tb, rows, header=["Hari", "Shipment", "Share"])
    hi, lo = int(dow.idxmax()), int(dow.idxmin())
    lines = [f"Hari tersibuk: {HARI[hi]} ({num(dow[hi])} shipment); tersepi: {HARI[lo]} ({num(dow[lo])}).",
             f"3 jam puncak ({best3_h:02d}:00–{best3_h + 3:02d}:00) memuat {pct(best3 / tot, 0)} shipment; "
             f"dasar untuk atur shift & jadwal penjemputan."]
    note = one(s, "!!note", "TextBox 16")
    set_lines(note, lines)
    fit_table(tb, _bottom(ch), note, note_h=900000)
    return s


# =====================================================================
# SLIDE 7: CUSTOMER BARU vs HILANG
# =====================================================================
def _x_churn(prs, X):
    cur_df, prv_df, cur_p, prv_p, C, P = (X[k] for k in ("cur_df", "prv_df", "cur_p", "prv_p", "C", "P"))
    if prv_df.empty:
        raise _Skip("tidak ada periode pembanding")

    def per(df):
        x = df[df["_cust_ok"]]
        return x.groupby("Customer").agg(rev=("Revenue", "sum"), n=("Revenue", "size"))
    a, b = per(cur_df), per(prv_df)
    new_i, lost_i, kept_i = a.index.difference(b.index), b.index.difference(a.index), a.index.intersection(b.index)
    new, lost = a.loc[new_i].sort_values("rev", ascending=False), b.loc[lost_i].sort_values("rev", ascending=False)

    s = _get_extra_template_slide(prs, "CUSTOMER BARU VS HILANG", X["src"]["top20cash"])
    _title(s, f"Customer Baru vs Hilang – {prv_p.card} ke {cur_p.card}")
    k1, k2, k3 = cards(s)[:3]
    set_lines(k1, ["Customer Baru", num(len(new_i)), f"Revenue {rp_jt(new['rev'].sum())} (belum order di {prv_p.abbr})"])
    set_lines(k2, ["Customer Hilang", num(len(lost_i)), f"Revenue {prv_p.abbr} {rp_jt(lost['rev'].sum())} (tidak lanjut)"])
    set_lines(k3, ["Customer Bertahan", num(len(kept_i)), f"{pct(len(kept_i) / len(b) if len(b) else 0)} dari customer {prv_p.abbr}"])
    _card_value_color(k1, C_GREEN)
    _card_value_color(k2, C_RED)

    rows = []
    for i, (nm, r) in enumerate(lost.head(10).iterrows(), start=1):
        rows.append([str(i), str(nm), num(r.rev), "0", "Hilang", num(r.n), pct(r.rev / P["rev"] if P["rev"] else 0)])
    nh = len(rows)
    for i, (nm, r) in enumerate(new.head(10).iterrows(), start=1):
        rows.append([str(i), str(nm), "0", num(r.rev), "Baru", num(r.n), pct(r.rev / C["rev"] if C["rev"] else 0)])
    if not rows:
        raise _Skip("tidak ada customer baru/hilang")
    tb = one(s, "!!table", "Tabel Top 20 CASH")
    set_table(tb, rows, has_total=False,
              header=["No", "Customer", f"Rev {_ab(prv_p, True)}", f"Rev {_ab(cur_p)}", "Status", "Shpmt", "Share"])
    for i in range(len(rows)):
        _color_cell(tb, i + 1, 4, C_RED if i < nh else C_GREEN)
    set_lines(one(s, "!!note", "TextBox 17"),
              [f'Hilang = order di {prv_p.card} tapi tidak di {cur_p.card}; Baru = kebalikannya. '
               f'Top 10 tiap kelompok menurut revenue; Share = % dari revenue periodenya.'])
    return s


# =====================================================================
# SLIDE 8: TOP DESTINASI
# =====================================================================
def _clean_dest(v, kpi):
    if pd.isna(v) or str(v).strip() in ("", "-"):
        return None
    t = str(v).strip().upper()
    if kpi == "cashless":
        return DEST_CODE_MAP.get(t[:3], t[:3])
    return t.split(",")[0].strip().title()


def _x_destinasi(prs, X):
    cur_df, prv_df, cur_p, prv_p = X["cur_df"], X["prv_df"], X["cur_p"], X["prv_p"]
    if "Destination" not in cur_df.columns:
        raise _Skip("kolom Destination tidak ada")

    def dest(df, kpi):
        x = df[df["_kpi"] == kpi]
        return x.assign(_d=x["Destination"].map(lambda v: _clean_dest(v, kpi))).dropna(subset=["_d"]) \
                .groupby("_d").agg(n=("Revenue", "size"), rev=("Revenue", "sum"))
    ca, cb = dest(cur_df, "cash"), dest(prv_df, "cash")
    la, lb = dest(cur_df, "cashless"), dest(prv_df, "cashless")
    if ca.empty and la.empty:
        raise _Skip("tidak ada data destinasi")
    ca = ca.sort_values("n", ascending=False)
    la = la.sort_values("n", ascending=False)

    s = _get_extra_template_slide(prs, "TOP DESTINASI PENGIRIMAN", X["src"]["prod"])
    _title(s, f"Top Destinasi Pengiriman – {cur_p.card}")
    k1, k2, k3 = cards(s)[:3]
    top10 = ca["n"].head(10).sum() / ca["n"].sum() if ca["n"].sum() else 0
    set_lines(k1, ["Destinasi Unik (Cash)", num(len(ca)), f"{prv_p.card}: {num(len(cb))} destinasi"])
    set_lines(k2, ["Top 10 Destinasi Cash", pct(top10), "dari total shipment Cash"])
    if len(la):
        set_lines(k3, ["Kota Tujuan Cashless", num(len(la)), f"Terbesar: {la.index[0]} ({pct(la['n'].iloc[0] / la['n'].sum())})"])
    else:
        set_lines(k3, ["Kota Tujuan Cashless", "-", "Tidak ada data"])

    ch = one(s, "!!chart", "Chart")
    t8 = ca.head(8)
    set_chart_title(ch, "Top 8 destinasi Cash (kecamatan) – jumlah shipment")
    set_chart(ch, list(t8.index), [(prv_p.abbr, [int(cb["n"].get(k, 0)) for k in t8.index]),
                                   (cur_p.abbr, [int(v) for v in t8["n"]])])

    tb = one(s, "!!table", "Tabel SCO")
    tot_l = la["n"].sum() if len(la) else 0
    rev_l = la["rev"].sum() if len(la) else 0
    rows = []
    for k, r in la.head(6).iterrows():
        pn = int(lb["n"].get(k, 0))
        rows.append([k, num(pn), num(r.n), pct(growth(r.n, pn), 0, sign=True), f"{num(r.rev / 1000)} rb", pct(r.n / tot_l)])
    if len(la) > 6:
        rest = la.iloc[6:]
        pn = int(lb["n"].sum() - sum(lb["n"].get(k, 0) for k in la.head(6).index)) if len(lb) else 0
        rows.append(["Lainnya", num(pn), num(rest["n"].sum()), pct(growth(rest["n"].sum(), pn), 0, sign=True),
                     f"{num(rest['rev'].sum() / 1000)} rb", pct(rest["n"].sum() / tot_l)])
    if not rows:
        rows = [["-", "", "", "", "", ""]]
    else:
        rows.append(["Total", num(lb["n"].sum() if len(lb) else 0), num(tot_l),
                     pct(growth(tot_l, lb["n"].sum() if len(lb) else 0), 0, sign=True), f"{num(rev_l / 1000)} rb", "100%"])
    set_table(tb, rows, header=["Kota (Cashless)", f"Shpmt {_ab(prv_p, True)}", f"Shpmt {_ab(cur_p)}", "Δ", f"Rev {_ab(cur_p)}", "Share"])
    lines = ["Destinasi Cash: " + ", ".join(f"{k} ({num(v)})" for k, v in ca["n"].head(3).items()) + "."]
    lines.append("Cashless: kode cabang tujuan dipetakan ke kota; kode yang belum terpetakan tampil apa adanya.")
    note = one(s, "!!note", "TextBox 18")
    set_lines(note, lines)
    fit_table(tb, _bottom(ch), note, note_h=760000)
    return s


# =====================================================================
# PENYUSUN SLIDE TAMBAHAN
# =====================================================================
_EXTRA_PLAN = [
    # (nama, fungsi, anchor posisi, sumber fallback, prefix slide khusus di template)
    ("Tren revenue bulanan", _x_tren, "PERTUMBUHAN REVENUE", "growth", "TREN REVENUE BULANAN"),
    ("Layanan & metode pembayaran", _x_layanan, "BREAKDOWN REVENUE PER SEGMEN", "segmen", "LAYANAN & METODE PEMBAYARAN"),
    ("Asuransi pengiriman", _x_asuransi, "BREAKDOWN REVENUE PER SEGMEN", "prod", "ASURANSI PENGIRIMAN"),
    ("Hari masuk & produktivitas SCO", _x_harimasuk, "PRODUCTIVITY", "prod", "HARI MASUK & PRODUKTIVITAS"),
    ("Kontribusi revenue per SCO", _x_kontribusi, "PRODUCTIVITY", "segmen", "KONTRIBUSI REVENUE PER SCO"),
    ("Pola operasional (hari & jam)", _x_pola, "PRODUCTIVITY", "totally", "POLA OPERASIONAL"),
    ("Customer baru vs hilang", _x_churn, "TOP 20 CUSTOMER CASHLESS", "top20cash", "CUSTOMER BARU VS HILANG"),
    ("Top destinasi", _x_destinasi, "TOP 20 CUSTOMER CASHLESS", "prod", "TOP DESTINASI PENGIRIMAN"),
]


# Prefix halaman analisis tambahan. Dipakai untuk menemukan slide khusus di setiap template.
_EXTRA_TITLE_PREFIX = ("TREN REVENUE BULANAN", "LAYANAN & METODE PEMBAYARAN", "ASURANSI PENGIRIMAN",
                       "HARI MASUK & PRODUKTIVITAS", "KONTRIBUSI REVENUE PER SCO", "POLA OPERASIONAL",
                       "CUSTOMER BARU VS HILANG", "TOP DESTINASI PENGIRIMAN")


def purge_old_extras(prs):
    """Kompatibilitas untuk pemanggil lama. Slide tambahan tidak boleh dihapus.

    Versi lama menghapus halaman asli lalu membuat clone slide lain. Itu membuat
    rotasi shape pada beberapa template salah. Kini halaman tersebut diperbarui
    langsung melalui build_extra_slides().
    """
    return 0


def build_extra_slides(prs, X):
    """Perbarui slide tambahan yang sudah ada di template; clone hanya sebagai fallback."""
    X["src"] = {"growth": find_slide(prs, "PERTUMBUHAN REVENUE"),
                "segmen": find_slide(prs, "BREAKDOWN REVENUE PER SEGMEN"),
                "prod": find_slide(prs, "PRODUCTIVITY"),
                "totally": find_slide(prs, "REVENUE VS TARGET – TOTALLY"),
                "top20cash": find_slide(prs, "TOP 20 CUSTOMER CASH")}
    placed = {}
    for name, fn, anchor, need, target_prefix in _EXTRA_PLAN:
        n0, m0, ok = len(prs.slides), len(MISSING), False
        # Simpan referensi slide tujuan asli. Bila data tidak cukup / shape tidak cocok,
        # slide ini dihapus agar konten periode lama tidak tertinggal di hasil export.
        original_target = find_slide(prs, target_prefix)
        try:
            if X["src"][need] is None and original_target is None:
                raise _Skip("slide acuan dan slide khusus tidak ada di template")
            slide = fn(prs, X)
            if len(MISSING) > m0:
                raise ValueError("shape template tidak ditemukan: " + "; ".join(MISSING[m0:]))
            at = find_slide(prs, anchor)
            base = _slide_index(prs, at) if at is not None else len(prs.slides) - 2
            k = placed.get(anchor, 0)
            _move_slide(prs, slide, max(base, 0) + 1 + k)
            placed[anchor] = k + 1
            ok = True
        except _Skip as e:
            WARNINGS.append(f"Slide '{name}' dilewati: {e}.")
        except Exception as e:
            WARNINGS.append(f"Slide '{name}' gagal dibuat ({type(e).__name__}: {e}).")
        finally:
            del MISSING[m0:]
            if not ok:
                if original_target is not None:
                    try:
                        _drop_slide(prs, original_target)
                    except Exception:
                        pass
                # Bersihkan hanya slide fallback yang baru ditambahkan.
                while len(prs.slides) > n0:
                    _drop_slide(prs, prs.slides[len(prs.slides) - 1])


def renumber_pages(prs):
    """Nomor halaman statis di template (mis. '04') disamakan dengan urutan slide sebenarnya."""
    H = prs.slide_height
    for i, s in enumerate(prs.slides, start=1):
        for sh in s.shapes:
            if sh.has_text_frame and re.fullmatch(r"\d{1,2}", sh.text_frame.text.strip()) and sh.top > H * 0.9:
                set_lines(sh, [f"{i:02d}"])
