"""Semua slide builder."""
import pandas as pd
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

from ppt_brand import (
    SLIDE_W, SLIDE_H, NAVY, NAVY_DARK, NAVY_LIGHT, RED, GOLD, WHITE, BLACK,
    GREY_TEXT, GREY_LIGHT, GREY_MUTED, LIGHT_BLUE, GREEN_UP, RED_DOWN,
    format_month_id, format_rupiah, format_number, format_pct,
    add_background, add_rect, add_rounded_rect, add_text,
    add_header_bar, add_footer, add_kpi_card, add_picture,
    draw_logo_circle,
)
import ppt_charts as ch

IDX = {"cover": 1, "summary": 4, "cumulative": 5, "mom": 6, "segment": 7,
       "productivity": 8, "new_member": 9, "top_cash": 10, "top_cashless": 11,
       "highlight": 12, "problem": 13, "closing": 14}


# ===== helper =====

def _subtitle_standard(rd) -> str:
    return (f"KP GRAND TARUMA  |  {format_month_id(rd.curr_month).upper()} "
            f"(PEMBANDING {format_month_id(rd.prev_month).upper()})")


def _table(slide, left, top, width, height, data_2d: list,
           col_widths: list = None, header_color: str = NAVY,
           alt_row_color: str = GREY_LIGHT, header_text_color: str = WHITE,
           font_size: int = 9, header_font_size: int = 9):
    """Draw a simple table."""
    rows = len(data_2d)
    cols = len(data_2d[0]) if rows > 0 else 0
    if rows == 0 or cols == 0:
        return None

    shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    tbl = shape.table

    if col_widths:
        total_w = sum(col_widths)
        for i, w in enumerate(col_widths):
            tbl.columns[i].width = int(width * w / total_w)

    for r_idx, row_data in enumerate(data_2d):
        for c_idx, val in enumerate(row_data):
            cell = tbl.cell(r_idx, c_idx)
            cell.text = str(val) if val is not None else ""
            cell.margin_left = Inches(0.05)
            cell.margin_right = Inches(0.05)
            cell.margin_top = Inches(0.02)
            cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE

            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.RIGHT
                for run in p.runs:
                    if r_idx == 0:
                        run.font.size = Pt(header_font_size)
                        run.font.bold = True
                        run.font.color.rgb = _rgb(header_text_color)
                        run.font.name = "Calibri"
                    else:
                        run.font.size = Pt(font_size)
                        run.font.color.rgb = _rgb(BLACK)
                        run.font.name = "Calibri"

            cell.fill.solid()
            if r_idx == 0:
                cell.fill.fore_color.rgb = _rgb(header_color)
            elif r_idx % 2 == 0:
                cell.fill.fore_color.rgb = _rgb(alt_row_color)
            else:
                cell.fill.fore_color.rgb = _rgb(WHITE)

    return tbl


def _rgb(h):
    from ppt_brand import rgb
    return rgb(h)


def _insight_bar(slide, text: str, top, color: str = NAVY):
    """Colored bar with insight text."""
    add_rounded_rect(slide, Inches(0.4), top, SLIDE_W - Inches(0.8), Inches(0.55),
                     NAVY_LIGHT, NAVY_LIGHT, radius=0.1)
    add_rect(slide, Inches(0.4), top, Inches(0.06), Inches(0.55), color)
    add_text(slide, Inches(0.6), top + Inches(0.08),
             SLIDE_W - Inches(1.0), Inches(0.4),
             text, size=10, color=NAVY, bold=False,
             anchor=MSO_ANCHOR.MIDDLE)


def _placeholder_block(slide, title: str, note: str):
    """Grey placeholder."""
    add_rounded_rect(slide, Inches(1.5), Inches(2.3), SLIDE_W - Inches(3),
                     Inches(2.8), GREY_LIGHT, GREY_MUTED, radius=0.05)
    add_text(slide, Inches(1.5), Inches(2.7), SLIDE_W - Inches(3), Inches(0.6),
             title, size=18, bold=True, color=GREY_MUTED,
             align=PP_ALIGN.CENTER)
    add_text(slide, Inches(1.5), Inches(3.4), SLIDE_W - Inches(3), Inches(1.2),
             note, size=11, color=GREY_MUTED, align=PP_ALIGN.CENTER)


# ===== SLIDES =====

def slide_cover(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, NAVY)

    # Red accent bar (horizontal, right side)
    add_rect(slide, 0, Inches(4.2), SLIDE_W, Inches(0.9), RED)

    # Logo circle
    draw_logo_circle(slide, Inches(0.6), Inches(0.6), Inches(1.6), logo_bytes)

    # Kicker text
    add_text(slide, Inches(0.8), Inches(2.8), Inches(11.7), Inches(0.4),
             "LAPORAN KINERJA BULANAN SCO", size=14, bold=True,
             color=GOLD, align=PP_ALIGN.LEFT)

    # Main title
    add_text(slide, Inches(0.8), Inches(3.3), Inches(11.7), Inches(0.9),
             "Rekap & Analisis Performa KP GRAND TARUMA",
             size=32, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # Period
    period_text = (f"Periode {format_month_id(rd.curr_month)}  —  "
                   f"Pembanding {format_month_id(rd.prev_month)}")
    add_text(slide, Inches(0.8), Inches(5.3), Inches(11.7), Inches(0.5),
             period_text, size=14, italic=True, color=LIGHT_BLUE)

    # Bottom small note
    add_text(slide, Inches(0.8), Inches(6.7), Inches(11.7), Inches(0.4),
             "Connecting Happiness", size=11, bold=True, color=WHITE)
    return slide


def slide_summary(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Revenue vs Target - Summary", _subtitle_standard(rd))

    # Left: KPI cards (4 stacked)
    left_x = Inches(0.4)
    top_y = Inches(1.5)
    card_w = Inches(3.0)
    card_h = Inches(1.15)
    gap = Inches(0.15)

    cards = [
        ("Target Revenue", "[ ISI MANUAL ]", f"{format_month_id(rd.curr_month)}", GREY_MUTED),
        ("Realisasi Revenue", format_rupiah(rd.revenue_curr, abbreviated=False), f"{rd.shipments_curr} shipment", NAVY),
        ("Achievement vs Target", "[ ISI MANUAL ]", "—", GREY_MUTED),
        ("Selisih vs Target", "[ ISI MANUAL ]", "—", GREY_MUTED),
    ]
    for i, (label, val, sub, vc) in enumerate(cards):
        add_kpi_card(slide, left_x, top_y + (card_h + gap) * i,
                     card_w, card_h, label, val, sub, value_color=vc)

    # Right: comparison table prev vs curr
    right_x = Inches(3.7)
    right_w = SLIDE_W - Inches(4.1)
    add_text(slide, right_x, Inches(1.5), right_w, Inches(0.4),
             "Perbandingan Realisasi", size=13, bold=True, color=NAVY)

    prev_rev = rd.revenue_prev
    curr_rev = rd.revenue_curr
    delta = curr_rev - prev_rev
    growth = (delta / prev_rev * 100) if prev_rev > 0 else 0.0

    table_data = [
        ["", format_month_id(rd.prev_month), format_month_id(rd.curr_month)],
        ["Target", "—", "—"],
        ["Realisasi", format_rupiah(prev_rev, abbreviated=False), format_rupiah(curr_rev, abbreviated=False)],
        ["Selisih", "—", format_rupiah(delta, abbreviated=False)],
        ["Achievement", "—", "—"],
        ["Growth MoM", "—", format_pct(growth)],
    ]
    _table(slide, right_x, Inches(2.0), right_w, Inches(2.6), table_data,
           col_widths=[1.2, 1.5, 1.5], font_size=10, header_font_size=10)

    # Bottom insights
    lines = [
        f"• Realisasi {format_month_id(rd.curr_month)}: {format_rupiah(curr_rev, abbreviated=False)}.",
        f"• Dibandingkan {format_month_id(rd.prev_month)}: "
        f"{'naik' if delta >= 0 else 'turun'} {format_rupiah(abs(delta), abbreviated=False)} ({format_pct(growth)}).",
        "• Target belum diinput — silakan isi manual di kotak kosong di atas.",
    ]
    add_text(slide, Inches(3.7), Inches(4.9), SLIDE_W - Inches(4.1), Inches(1.5),
             "\n".join(lines), size=10, color=GREY_TEXT)

    add_footer(slide, IDX["summary"])


def slide_cumulative(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Revenue Kumulatif Harian", _subtitle_standard(rd))

    # Chart
    if not rd.daily_curr.empty:
        png = ch.cumulative_line(rd.daily_curr, figsize=(12, 3.8))
        add_picture(slide, png, Inches(0.4), Inches(1.5), width=SLIDE_W - Inches(0.8))
    else:
        add_text(slide, Inches(0.4), Inches(2.5), SLIDE_W - Inches(0.8), Inches(1),
                 "Tidak ada data harian", size=14, color=GREY_MUTED, align=PP_ALIGN.CENTER)

    # Weekly breakdown table
    if not rd.daily_curr.empty:
        df = rd.daily_curr.copy()
        df["week"] = pd.cut(df["Date_Only"].apply(lambda d: d.day),
                            bins=[0, 7, 14, 21, 31],
                            labels=["Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4"])
        weekly = df.groupby("week", observed=True).agg(
            Revenue=("Revenue", "sum"),
            Cum=("CumulativeRevenue", "last"),
        ).reset_index()

        table_data = [["Periode", "Revenue Minggu Ini", "Kumulatif"]]
        for _, row in weekly.iterrows():
            table_data.append([
                str(row["week"]),
                format_rupiah(float(row["Revenue"]), abbreviated=False),
                format_rupiah(float(row["Cum"]), abbreviated=False),
            ])
        table_data.append([
            "Total",
            format_rupiah(rd.revenue_curr, abbreviated=False),
            format_rupiah(rd.revenue_curr, abbreviated=False),
        ])
        _table(slide, Inches(0.4), Inches(5.6), SLIDE_W - Inches(0.8), Inches(1.3),
               table_data, col_widths=[1.5, 2, 2], font_size=10)

    # Insight bar
    if rd.highest_day and rd.lowest_day:
        insight = (f"📌 Hari tertinggi: {rd.highest_day['date'].strftime('%d %b')} "
                   f"({format_rupiah(rd.highest_day['revenue'], abbreviated=False)})  ·  "
                   f"Hari terendah: {rd.lowest_day['date'].strftime('%d %b')} "
                   f"({format_rupiah(rd.lowest_day['revenue'], abbreviated=False)})")
        _insight_bar(slide, insight, Inches(5.15))

    add_footer(slide, IDX["cumulative"])


def slide_mom(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Pertumbuhan Revenue - {format_month_id(rd.prev_month)} ke {format_month_id(rd.curr_month)} (MoM)",
                   _subtitle_standard(rd))

    # 4 KPI cards top
    prev_rev = rd.revenue_prev
    curr_rev = rd.revenue_curr
    delta = curr_rev - prev_rev
    growth = (delta / prev_rev * 100) if prev_rev > 0 else 0.0
    growth_color = GREEN_UP if delta >= 0 else RED_DOWN

    card_w = Inches(2.95)
    card_h = Inches(1.0)
    gap = Inches(0.15)
    top_y = Inches(1.5)
    xs = [Inches(0.4) + (card_w + gap) * i for i in range(4)]

    add_kpi_card(slide, xs[0], top_y, card_w, card_h,
                 f"Revenue {format_month_id(rd.prev_month)}",
                 format_rupiah(prev_rev, abbreviated=False), None)
    add_kpi_card(slide, xs[1], top_y, card_w, card_h,
                 f"Revenue {format_month_id(rd.curr_month)}",
                 format_rupiah(curr_rev, abbreviated=False), None)
    add_kpi_card(slide, xs[2], top_y, card_w, card_h,
                 "Pertumbuhan MoM",
                 format_pct(growth), None, value_color=growth_color)
    add_kpi_card(slide, xs[3], top_y, card_w, card_h,
                 "Selisih",
                 format_rupiah(delta, abbreviated=False), None,
                 value_color=growth_color)

    # Chart
    if not rd.segment_top_curr.empty and not rd.segment_top_prev.empty:
        png = ch.mom_grouped_bar(rd.segment_top_curr, rd.segment_top_prev,
                                 format_month_id(rd.curr_month),
                                 format_month_id(rd.prev_month),
                                 figsize=(7, 3.2))
        add_picture(slide, png, Inches(0.4), Inches(2.8), width=Inches(7.0))

    # Table segmen
    if not rd.segment_top_curr.empty:
        table_data = [["Segmen", format_month_id(rd.prev_month), format_month_id(rd.curr_month), "Growth"]]
        for seg in ["Cash Basis", "Cashless", "COD Ongkir"]:
            vc = float(rd.segment_top_curr[rd.segment_top_curr["Segment"] == seg]["Revenue"].sum())
            vp = float(rd.segment_top_prev[rd.segment_top_prev["Segment"] == seg]["Revenue"].sum())
            if vp > 0:
                g = f"{(vc - vp) / vp * 100:+.1f}%".replace(".", ",")
            elif vc > 0:
                g = "Baru"
            else:
                g = "—"
            table_data.append([seg, format_rupiah(vp, abbreviated=False),
                               format_rupiah(vc, abbreviated=False), g])
        table_data.append(["Total", format_rupiah(prev_rev, abbreviated=False),
                           format_rupiah(curr_rev, abbreviated=False), format_pct(growth)])

        _table(slide, Inches(7.6), Inches(2.8), SLIDE_W - Inches(8.0), Inches(2.0),
               table_data, col_widths=[1.5, 1.3, 1.3, 0.9], font_size=9)

    # Insight bar
    delta_ship = rd.shipments_curr - rd.shipments_prev
    avg_curr = (curr_rev / rd.shipments_curr) if rd.shipments_curr else 0
    avg_prev = (prev_rev / rd.shipments_prev) if rd.shipments_prev else 0
    insight = (f"📦 Shipment: {format_number(rd.shipments_prev)} → {format_number(rd.shipments_curr)} "
               f"({delta_ship:+d})  ·  Rata-rata revenue/shipment: "
               f"{format_rupiah(avg_prev, abbreviated=False)} → {format_rupiah(avg_curr, abbreviated=False)}")
    _insight_bar(slide, insight, Inches(5.2))

    add_footer(slide, IDX["mom"])


def slide_segment(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Breakdown Revenue per Segmen - {format_month_id(rd.curr_month)}",
                   _subtitle_standard(rd))

    # Donut chart kiri
    if not rd.segment_top_curr.empty:
        png = ch.donut_chart(rd.segment_top_curr, figsize=(5.5, 5.0))
        add_picture(slide, png, Inches(0.4), Inches(1.5), width=Inches(5.5))

    # Tabel kanan
    if not rd.segment_top_curr.empty:
        total_rev = rd.revenue_curr
        st = rd.segment_top_curr.set_index("Segment")
        dt = rd.segment_detail_curr.set_index("Segment")

        def row(seg_name, indent=False, is_bold=False, rev=None, shp=None):
            if rev is None and seg_name in st.index:
                rev = float(st.loc[seg_name, "Revenue"])
                shp = int(st.loc[seg_name, "Shipments"])
            rev = rev or 0
            shp = shp or 0
            share = (rev / total_rev * 100) if total_rev else 0
            rps = (rev / shp) if shp else 0
            prefix = "   – " if indent else ""
            return [
                f"{prefix}{seg_name}",
                format_number(shp),
                format_rupiah(rev, abbreviated=False),
                f"{share:.1f}%".replace(".", ","),
                format_rupiah(rps, abbreviated=False),
            ]

        table_data = [["Segmen", "Shipment", "Revenue (Rp)", "Share", "Rp/shipment"]]

        # Cash Basis + sub (Cash, e-Payment)
        table_data.append(row("Cash Basis"))
        if "Cash" in dt.index:
            table_data.append(row("Cash", indent=True,
                                  rev=float(dt.loc["Cash", "Revenue"]),
                                  shp=int(dt.loc["Cash", "Shipments"])))
        if "e-Payment" in dt.index:
            table_data.append(row("e-Payment", indent=True,
                                  rev=float(dt.loc["e-Payment", "Revenue"]),
                                  shp=int(dt.loc["e-Payment", "Shipments"])))

        # Cashless + breakdown method
        table_data.append(row("Cashless"))
        if not rd.cashless_by_method.empty:
            for _, r in rd.cashless_by_method.head(3).iterrows():
                share = (r["Revenue"] / total_rev * 100) if total_rev else 0
                rps = (r["Revenue"] / r["Shipments"]) if r["Shipments"] else 0
                table_data.append([
                    f"   – {r['Method']}",
                    format_number(int(r["Shipments"])),
                    format_rupiah(float(r["Revenue"]), abbreviated=False),
                    f"{share:.1f}%".replace(".", ","),
                    format_rupiah(rps, abbreviated=False),
                ])

        # COD
        table_data.append(row("COD Ongkir"))

        # Total
        table_data.append([
            "Total",
            format_number(rd.shipments_curr),
            format_rupiah(rd.revenue_curr, abbreviated=False),
            "100,0%",
            format_rupiah(rd.revenue_curr / rd.shipments_curr if rd.shipments_curr else 0, abbreviated=False),
        ])

        _table(slide, Inches(6.2), Inches(1.5), SLIDE_W - Inches(6.6), Inches(4.5),
               table_data, col_widths=[1.8, 1.0, 1.5, 0.8, 1.2],
               font_size=9, header_font_size=9)

    # Footnotes
    notes = []
    notes.append("• Cash Basis = pembayaran Cash + e-Payment (tanpa COD Ongkir).")
    if not rd.cashless_by_method.empty:
        top_method = rd.cashless_by_method.iloc[0]
        cashless_total = rd.cashless_by_method["Revenue"].sum()
        pct = (top_method["Revenue"] / cashless_total * 100) if cashless_total else 0
        notes.append(f"• Cashless didominasi {top_method['Method']}: "
                     f"{format_rupiah(float(top_method['Revenue']), abbreviated=False)} "
                     f"({pct:.1f}% dari Cashless).".replace(".", ","))
    cod_rev = float(rd.segment_top_curr[rd.segment_top_curr["Segment"] == "COD Ongkir"]["Revenue"].sum())
    cod_shp = int(rd.segment_top_curr[rd.segment_top_curr["Segment"] == "COD Ongkir"]["Shipments"].sum())
    notes.append(f"• COD Ongkir: {cod_shp} shipment, {format_rupiah(cod_rev, abbreviated=False)}.")

    add_text(slide, Inches(6.2), Inches(6.1), SLIDE_W - Inches(6.6), Inches(1.0),
             "\n".join(notes), size=9, color=GREY_TEXT)

    add_footer(slide, IDX["segment"])


def slide_productivity(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Productivity - KPI Entry per SCO", _subtitle_standard(rd))

    # KPI cards (3 top)
    import calendar
    n_days = calendar.monthrange(rd.curr_month.year, rd.curr_month.month)[1]
    entry_per_day = rd.shipments_curr / n_days if n_days else 0
    prev_entry_per_day = rd.shipments_prev / n_days if n_days else 0
    n_sco = rd.sco_curr["SCO"].nunique() if not rd.sco_curr.empty else 0

    card_w = Inches(3.95)
    card_h = Inches(1.05)
    gap = Inches(0.15)
    top_y = Inches(1.5)

    add_kpi_card(slide, Inches(0.4), top_y, card_w, card_h,
                 f"Total Entry {format_month_id(rd.curr_month)}",
                 format_number(rd.shipments_curr),
                 f"{format_month_id(rd.prev_month)}: {format_number(rd.shipments_prev)}")
    add_kpi_card(slide, Inches(0.4) + card_w + gap, top_y, card_w, card_h,
                 "Rata-rata Entry per Hari",
                 f"{entry_per_day:.0f}",
                 f"{format_month_id(rd.prev_month)}: {prev_entry_per_day:.0f}")
    add_kpi_card(slide, Inches(0.4) + (card_w + gap) * 2, top_y, card_w, card_h,
                 "SCO Aktif", f"{n_sco}", f"Entry per SCO (rata-rata)")

    # Per-SCO table
    if not rd.sco_curr.empty:
        merged = rd.sco_curr.merge(
            rd.sco_prev[["SCO", "Shipments"]].rename(columns={"Shipments": "PrevEntry"}),
            on="SCO", how="left",
        ).fillna({"PrevEntry": 0})
        merged["PrevEntry"] = merged["PrevEntry"].astype(int)
        merged["Delta"] = merged["Shipments"] - merged["PrevEntry"]
        merged["EntryPerDay"] = (merged["Shipments"] / n_days).round(1) if n_days else 0
        merged = merged.sort_values("Shipments", ascending=False)

        table_data = [["SCO", "Entry Prev", "Entry Curr", "Δ", "Revenue Curr", "Entry/hari"]]
        for _, r in merged.iterrows():
            delta_str = f"{r['Delta']:+d}"
            revenue_str = format_rupiah(float(r["Revenue"]) / 1_000, abbreviated=False).replace("Rp ", "") + " rb"
            table_data.append([
                r["SCO"],
                format_number(int(r["PrevEntry"])),
                format_number(int(r["Shipments"])),
                delta_str,
                revenue_str,
                f"{r['EntryPerDay']:.0f}",
            ])
        table_data.append([
            "Total",
            format_number(rd.shipments_prev),
            format_number(rd.shipments_curr),
            f"{rd.shipments_curr - rd.shipments_prev:+d}",
            format_rupiah(rd.revenue_curr / 1_000, abbreviated=False).replace("Rp ", "") + " rb",
            f"{entry_per_day:.0f}",
        ])

        _table(slide, Inches(0.4), Inches(3.0), SLIDE_W - Inches(0.8), Inches(3.0),
               table_data, col_widths=[1.3, 1.0, 1.0, 0.7, 1.3, 0.9], font_size=10)

        # Insight
        if len(merged) > 0:
            top_sco = merged.iloc[0]
            insight = (f"🏆 Revenue tertinggi {format_month_id(rd.curr_month)}: "
                       f"{top_sco['SCO']} ({format_rupiah(float(top_sco['Revenue']), abbreviated=False)})")
            _insight_bar(slide, insight, Inches(6.2))

    add_footer(slide, IDX["productivity"])


def slide_new_member(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Pencapaian New Member", _subtitle_standard(rd))

    _placeholder_block(
        slide,
        "Data New Member — Silakan Isi Manual",
        "Data new member berasal dari sistem terpisah.\n"
        "Silakan isi tabel/catatan berikut sesuai data dari tim terkait:\n\n"
        "• Total new member bulan ini\n"
        "• Perbandingan dengan bulan sebelumnya\n"
        "• Breakdown per SCO (jika ada)",
    )

    add_footer(slide, IDX["new_member"])


def _slide_top_customer(prs, rd, logo_bytes, segment: str, page_idx: int):
    is_cash = segment == "Cash Basis"
    seg_label = "CASH" if is_cash else "CASHLESS"
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Top 20 Customer {seg_label}", _subtitle_standard(rd))

    top = rd.top_cash if is_cash else rd.top_cashless

    if top is None or top.empty:
        _placeholder_block(
            slide,
            f"Tidak ada data customer {seg_label}",
            "Silakan isi manual atau periksa kembali data sumber.",
        )
        add_footer(slide, page_idx)
        return

    # Table
    table_data = [["No", "Customer", "Rev Prev", "Rev Curr", "Growth", "Shipment", "Share"]]
    for _, r in top.iterrows():
        table_data.append([
            str(int(r["No"])),
            str(r["Customer"])[:35],
            format_rupiah(float(r["RevPrev"]), abbreviated=False),
            format_rupiah(float(r["RevCurr"]), abbreviated=False),
            str(r["Growth"]),
            format_number(int(r["Shipments"])),
            f"{r['Share']:.1f}%".replace(".", ","),
        ])

    _table(slide, Inches(0.4), Inches(1.5), SLIDE_W - Inches(0.8), Inches(4.2),
           table_data, col_widths=[0.4, 3.0, 1.2, 1.2, 0.9, 0.9, 0.8], font_size=8, header_font_size=8)

    # Footer metrics
    seg_df_curr = rd.df_curr[rd.df_curr["_TopSegment"] == segment]
    seg_rev_curr = float(seg_df_curr["Revenue"].sum()) if not seg_df_curr.empty else 0
    top20_rev = float(top["RevCurr"].sum())
    top20_share = (top20_rev / seg_rev_curr * 100) if seg_rev_curr else 0
    active_cust = seg_df_curr["Customer"].nunique() if not seg_df_curr.empty else 0
    top5_share = (float(top.head(5)["RevCurr"].sum()) / seg_rev_curr * 100) if seg_rev_curr else 0

    seg_df_prev = rd.df_prev[rd.df_prev["_TopSegment"] == segment] if not rd.df_prev.empty else pd.DataFrame()
    active_cust_prev = seg_df_prev["Customer"].nunique() if not seg_df_prev.empty else 0

    metric_w = Inches(2.9)
    metric_h = Inches(0.85)
    metrics = [
        ("Total Top 20", format_rupiah(top20_rev, abbreviated=False),
         f"{top20_share:.1f}% dari revenue {seg_label}".replace(".", ",")),
        ("Customer Aktif", format_number(active_cust),
         f"{format_month_id(rd.prev_month)}: {format_number(active_cust_prev)}"),
        ("Top 5 Customer", f"{top5_share:.1f}%".replace(".", ","),
         f"dari revenue {seg_label}"),
    ]
    for i, (label, val, sub) in enumerate(metrics):
        add_kpi_card(slide, Inches(0.4) + (metric_w + Inches(0.1)) * i,
                     Inches(5.95), metric_w, metric_h, label, val, sub)

    add_text(slide, Inches(0.4), Inches(6.9), SLIDE_W - Inches(0.8), Inches(0.3),
             "Growth = Rev Curr vs Rev Prev; \"Baru\" = belum bertransaksi di bulan pembanding.",
             size=8, italic=True, color=GREY_MUTED)

    add_footer(slide, page_idx)


def slide_top_cash(prs, rd, logo_bytes):
    _slide_top_customer(prs, rd, logo_bytes, "Cash Basis", IDX["top_cash"])


def slide_top_cashless(prs, rd, logo_bytes):
    _slide_top_customer(prs, rd, logo_bytes, "Cashless", IDX["top_cashless"])


def slide_highlight(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Highlight", _subtitle_standard(rd))

    # 2x3 grid of highlight boxes
    cells = []

    # 1. Achievement target (placeholder)
    cells.append(("Achievement Target", "[ ISI MANUAL ]",
                  f"Realisasi {format_rupiah(rd.revenue_curr, abbreviated=False)}. "
                  f"Silakan isi target & achievement."))

    # 2. Revenue vs prev
    delta = rd.revenue_curr - rd.revenue_prev
    growth = (delta / rd.revenue_prev * 100) if rd.revenue_prev > 0 else 0
    cells.append((f"Revenue vs {format_month_id(rd.prev_month)}",
                  format_pct(growth),
                  f"{format_rupiah(rd.revenue_prev, abbreviated=False)} → "
                  f"{format_rupiah(rd.revenue_curr, abbreviated=False)}"))

    # 3. Top growth segment
    if rd.top_growth_segment:
        seg = rd.top_growth_segment["segment"]
        gr = rd.top_growth_segment["growth"]
        gr_text = format_pct(gr) if gr != float("inf") else "Baru"
        cells.append((f"Segmen Tumbuh", f"{seg}  {gr_text}",
                      "Satu-satunya yang naik" if gr > 0 else "Kenaikan tertinggi"))

    # 4. Worst segment
    if rd.worst_segment:
        seg = rd.worst_segment["segment"]
        gr = rd.worst_segment["growth"]
        cells.append((f"Segmen Turun", f"{seg}  {format_pct(gr)}",
                      "Perlu perhatian khusus"))

    # 5. Top 20 customer concentration
    if not rd.top_cash.empty:
        seg_rev = float(rd.df_curr[rd.df_curr["_TopSegment"] == "Cash Basis"]["Revenue"].sum())
        top20_share = (float(rd.top_cash["RevCurr"].sum()) / seg_rev * 100) if seg_rev else 0
        active = rd.df_curr[rd.df_curr["_TopSegment"] == "Cash Basis"]["Customer"].nunique()
        cells.append(("Top 20 Customer Cash", f"{top20_share:.1f}%".replace(".", ","),
                      f"Basis {format_number(active)} customer aktif"))

    # 6. Best day
    if rd.highest_day:
        d = rd.highest_day["date"]
        cells.append((f"Hari Revenue Tertinggi",
                      f"{d.strftime('%d %b')}",
                      format_rupiah(rd.highest_day["revenue"], abbreviated=False)))

    # Draw 2x3 grid
    box_w = (SLIDE_W - Inches(0.8) - Inches(0.2) * 2) / 3
    box_h = Inches(2.2)
    gap_x = Inches(0.2)
    gap_y = Inches(0.2)
    start_x = Inches(0.4)
    start_y = Inches(1.7)

    for i, (label, val, sub) in enumerate(cells[:6]):
        row, col = divmod(i, 3)
        x = start_x + (box_w + gap_x) * col
        y = start_y + (box_h + gap_y) * row
        add_rounded_rect(slide, x, y, box_w, box_h, NAVY_LIGHT, NAVY_LIGHT, radius=0.08)
        add_rect(slide, x, y, box_w, Inches(0.06), NAVY)
        add_text(slide, x + Inches(0.2), y + Inches(0.2),
                 box_w - Inches(0.3), Inches(0.4),
                 label.upper(), size=10, bold=True, color=NAVY)
        add_text(slide, x + Inches(0.2), y + Inches(0.7),
                 box_w - Inches(0.3), Inches(0.7),
                 val, size=20, bold=True, color=NAVY)
        add_text(slide, x + Inches(0.2), y + Inches(1.5),
                 box_w - Inches(0.3), Inches(0.6),
                 sub, size=9, color=GREY_TEXT)

    add_footer(slide, IDX["highlight"])


def slide_problem_solving(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Problem Solving", _subtitle_standard(rd))

    # Empty table header for manual input
    table_data = [["No", "Problem", "Data / Fakta", "Solusi"]]
    for i in range(1, 6):
        table_data.append([str(i), "", "", ""])

    _table(slide, Inches(0.4), Inches(1.5), SLIDE_W - Inches(0.8), Inches(4.5),
           table_data, col_widths=[0.4, 2.5, 3.0, 3.0], font_size=11, header_font_size=11)

    add_text(slide, Inches(0.4), Inches(6.2), SLIDE_W - Inches(0.8), Inches(0.5),
             "Silakan isi problem, data/fakta pendukung, dan solusi sesuai analisis manual.",
             size=10, italic=True, color=GREY_MUTED)

    add_footer(slide, IDX["problem"])


def slide_closing(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, NAVY)

    add_text(slide, Inches(1), Inches(2.5), SLIDE_W - Inches(2), Inches(1.5),
             "Terima Kasih", size=54, bold=True, color=WHITE,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, Inches(1), Inches(4.1), SLIDE_W - Inches(2), Inches(0.5),
             "Connecting Happiness", size=16, color=GOLD,
             align=PP_ALIGN.CENTER, bold=True)
    add_text(slide, Inches(1), Inches(6.2), SLIDE_W - Inches(2), Inches(0.4),
             f"Laporan Kinerja {format_month_id(rd.curr_month)}  ·  KP Grand Taruma",
             size=11, color=LIGHT_BLUE, align=PP_ALIGN.CENTER, italic=True)
