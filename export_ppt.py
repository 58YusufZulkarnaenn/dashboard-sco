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

    # ---------- pengaman: jangan diam-diam keluarin PPT lama ----------
    if MISSING:
        raise ValueError("Template tidak cocok dengan kode export. Shape berikut tidak ditemukan: "
                         + "; ".join(sorted(set(MISSING))))

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
