import pandas as pd
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from ppt_brand import *
import ppt_charts as ch

IDX = {"cover": 1, "summary": 4, "cumulative": 5, "mom": 6, "segment": 7, "productivity": 8, "new_member": 9, "top_cash": 10, "top_cashless": 11, "highlight": 12, "problem": 13, "closing": 14}

def _subtitle_standard(rd) -> str:
    return f"KP GRAND TARUMA  |  {format_month_id(rd.curr_month).upper()} (PEMBANDING {format_month_id(rd.prev_month).upper()})"

def _table(slide, left, top, width, height, data_2d: list, col_widths: list = None, header_color: str = NAVY, alt_row_color: str = GREY_LIGHT, header_text_color: str = WHITE, font_size: int = 9, header_font_size: int = 9):
    rows, cols = len(data_2d), len(data_2d[0])
    if rows == 0 or cols == 0: return
    shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    tbl = shape.table
    if col_widths:
        total_w = sum(col_widths)
        for i, w in enumerate(col_widths): tbl.columns[i].width = int(width * w / total_w)

    for r_idx, row_data in enumerate(data_2d):
        for c_idx, val in enumerate(row_data):
            cell = tbl.cell(r_idx, c_idx)
            cell.text = str(val) if val is not None else ""
            cell.margin_left, cell.margin_right = Inches(0.05), Inches(0.05)
            cell.margin_top, cell.margin_bottom = Inches(0.02), Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.RIGHT
                for run in p.runs:
                    if r_idx == 0:
                        run.font.size, run.font.bold = Pt(header_font_size), True
                        run.font.color.rgb, run.font.name = rgb(header_text_color), "Calibri"
                    else:
                        run.font.size, run.font.color.rgb, run.font.name = Pt(font_size), rgb(BLACK), "Calibri"
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(header_color) if r_idx == 0 else (rgb(alt_row_color) if r_idx % 2 == 0 else rgb(WHITE))

def _rgb(h):
    from ppt_brand import rgb
    return rgb(h)

def _insight_bar(slide, text: str, top, theme: dict):
    add_rounded_rect(slide, Inches(0.4), top, SLIDE_W - Inches(0.8), Inches(0.55), NAVY_LIGHT, NAVY_LIGHT, radius=0.1)
    add_rect(slide, Inches(0.4), top, Inches(0.06), Inches(0.55), theme["primary"])
    add_text(slide, Inches(0.6), top + Inches(0.08), SLIDE_W - Inches(1.0), Inches(0.4), text, size=10, color=NAVY, bold=False, anchor=MSO_ANCHOR.MIDDLE)

def _placeholder_block(slide, title: str, note: str):
    add_rounded_rect(slide, Inches(1.5), Inches(2.3), SLIDE_W - Inches(3), Inches(2.8), GREY_LIGHT, GREY_MUTED, radius=0.05)
    add_text(slide, Inches(1.5), Inches(2.7), SLIDE_W - Inches(3), Inches(0.6), title, size=18, bold=True, color=GREY_MUTED, align=PP_ALIGN.CENTER)
    add_text(slide, Inches(1.5), Inches(3.4), SLIDE_W - Inches(3), Inches(1.2), note, size=11, color=GREY_MUTED, align=PP_ALIGN.CENTER)

# ===== SLIDES =====

def slide_cover(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, NAVY)
    add_rect(slide, 0, Inches(4.2), SLIDE_W, Inches(0.9), RED)
    draw_logo_circle(slide, Inches(0.6), Inches(0.6), Inches(1.6), logo_bytes)
    add_text(slide, Inches(0.8), Inches(2.8), Inches(11.7), Inches(0.4), "LAPORAN KINERJA BULANAN SCO", size=14, bold=True, color=GOLD, align=PP_ALIGN.LEFT)
    add_text(slide, Inches(0.8), Inches(3.3), Inches(11.7), Inches(0.9), "Rekap & Analisis Performa KP GRAND TARUMA", size=32, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    add_text(slide, Inches(0.8), Inches(5.3), Inches(11.7), Inches(0.5), f"Periode {format_month_id(rd.curr_month)}  —  Pembanding {format_month_id(rd.prev_month)}", size=14, italic=True, color=LIGHT_BLUE)

def slide_summary(prs, rd, logo_bytes, theme, num_fmt):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Revenue vs Target - Summary", _subtitle_standard(rd))
    left_x, top_y, card_w, card_h, gap = Inches(0.4), Inches(1.5), Inches(3.0), Inches(1.15), Inches(0.15)
    
    abbr = (num_fmt == "abbr")
    cards = [
        ("Target Revenue", "[ ISI MANUAL ]", f"{format_month_id(rd.curr_month)}", GREY_MUTED),
        ("Realisasi Revenue", format_rupiah(rd.revenue_curr, abbreviated=abbr), f"{rd.shipments_curr} shipment", theme["primary"]),
        ("Achievement vs Target", "[ ISI MANUAL ]", "—", GREY_MUTED),
        ("Selisih vs Target", "[ ISI MANUAL ]", "—", GREY_MUTED),
    ]
    for i, (label, val, sub, vc) in enumerate(cards):
        add_kpi_card(slide, left_x, top_y + (card_h + gap) * i, card_w, card_h, label, val, sub, value_color=vc)

    right_x, right_w = Inches(3.7), SLIDE_W - Inches(4.1)
    add_text(slide, right_x, Inches(1.5), right_w, Inches(0.4), "Perbandingan Realisasi", size=13, bold=True, color=theme["primary"])
    prev_rev, curr_rev = rd.revenue_prev, rd.revenue_curr
    delta, growth = curr_rev - prev_rev, ((curr_rev - prev_rev) / prev_rev * 100 if prev_rev > 0 else 0.0)
    table_data = [
        ["", format_month_id(rd.prev_month), format_month_id(rd.curr_month)],
        ["Target", "—", "—"],
        ["Realisasi", format_rupiah(prev_rev, abbreviated=abbr), format_rupiah(curr_rev, abbreviated=abbr)],
        ["Selisih", "—", format_rupiah(delta, abbreviated=abbr)],
        ["Achievement", "—", "—"],
        ["Growth MoM", "—", format_pct(growth)],
    ]
    _table(slide, right_x, Inches(2.0), right_w, Inches(2.6), table_data, col_widths=[1.2, 1.5, 1.5], font_size=10, header_color=theme["primary"])
    
    add_text(slide, right_x, Inches(4.9), right_w, Inches(1.5), f"• Realisasi {format_month_id(rd.curr_month)}: {format_rupiah(curr_rev, abbreviated=False)}.\n• {'Naik' if delta >= 0 else 'Turun'} {format_rupiah(abs(delta), abbreviated=False)} ({format_pct(growth)}).\n• Target manual.", size=10, color=GREY_TEXT)
    add_footer(slide, IDX["summary"])

def slide_cumulative(prs, rd, logo_bytes, theme, chart_type, num_fmt):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Revenue Kumulatif Harian", _subtitle_standard(rd))
    if not rd.daily_curr.empty:
        png = ch.cumulative_chart(rd.daily_curr, chart_type, theme, figsize=(12, 3.8))
        add_picture(slide, png, Inches(0.4), Inches(1.5), width=SLIDE_W - Inches(0.8))
        
        df = rd.daily_curr.copy()
        df["week"] = pd.cut(df["Date_Only"].apply(lambda d: d.day), bins=[0, 7, 14, 21, 31], labels=["Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4"])
        weekly = df.groupby("week", observed=True).agg(Revenue=("Revenue", "sum"), Cum=("CumulativeRevenue", "last")).reset_index()
        
        abbr = (num_fmt == "abbr")
        table_data = [["Periode", "Revenue Minggu Ini", "Kumulatif"]]
        for _, row in weekly.iterrows():
            table_data.append([str(row["week"]), format_rupiah(float(row["Revenue"]), abbreviated=abbr), format_rupiah(float(row["Cum"]), abbreviated=abbr)])
        table_data.append(["Total", format_rupiah(rd.revenue_curr, abbreviated=abbr), format_rupiah(rd.revenue_curr, abbreviated=abbr)])
        _table(slide, Inches(0.4), Inches(5.6), SLIDE_W - Inches(0.8), Inches(1.3), table_data, col_widths=[1.5, 2, 2], font_size=10, header_color=theme["primary"])

    if rd.highest_day and rd.lowest_day:
        insight = f"📌 Tertinggi: {rd.highest_day['date'].strftime('%d %b')} ({format_rupiah(rd.highest_day['revenue'], abbreviated=False)})  ·  Terendah: {rd.lowest_day['date'].strftime('%d %b')} ({format_rupiah(rd.lowest_day['revenue'], abbreviated=False)})"
        _insight_bar(slide, insight, Inches(5.15), theme)
    add_footer(slide, IDX["cumulative"])

def slide_mom(prs, rd, logo_bytes, theme, num_fmt):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Pertumbuhan Revenue (MoM)", _subtitle_standard(rd))
    
    prev_rev, curr_rev = rd.revenue_prev, rd.revenue_curr
    delta, growth = curr_rev - prev_rev, ((curr_rev - prev_rev) / prev_rev * 100 if prev_rev > 0 else 0.0)
    growth_color = GREEN_UP if delta >= 0 else RED_DOWN
    abbr = (num_fmt == "abbr")

    card_w, card_h, gap, top_y = Inches(2.95), Inches(1.0), Inches(0.15), Inches(1.5)
    xs = [Inches(0.4) + (card_w + gap) * i for i in range(4)]
    add_kpi_card(slide, xs[0], top_y, card_w, card_h, f"Revenue {format_month_id(rd.prev_month)}", format_rupiah(prev_rev, abbreviated=abbr), value_color=theme["primary"])
    add_kpi_card(slide, xs[1], top_y, card_w, card_h, f"Revenue {format_month_id(rd.curr_month)}", format_rupiah(curr_rev, abbreviated=abbr), value_color=theme["primary"])
    add_kpi_card(slide, xs[2], top_y, card_w, card_h, "Pertumbuhan MoM", format_pct(growth), value_color=growth_color)
    add_kpi_card(slide, xs[3], top_y, card_w, card_h, "Selisih", format_rupiah(delta, abbreviated=abbr), value_color=growth_color)

    if not rd.segment_top_curr.empty:
        png = ch.mom_grouped_bar(rd.segment_top_curr, rd.segment_top_prev, format_month_id(rd.curr_month), format_month_id(rd.prev_month), theme, figsize=(7, 3.2))
        add_picture(slide, png, Inches(0.4), Inches(2.8), width=Inches(7.0))

        table_data = [["Segmen", "Prev", "Curr", "Growth"]]
        for seg in ["Cash Basis", "Cashless", "COD Ongkir"]:
            vc = float(rd.segment_top_curr[rd.segment_top_curr["Segment"] == seg]["Revenue"].sum())
            vp = float(rd.segment_top_prev[rd.segment_top_prev["Segment"] == seg]["Revenue"].sum())
            g = f"{(vc - vp) / vp * 100:+.1f}%".replace(".", ",") if vp > 0 else ("Baru" if vc > 0 else "—")
            table_data.append([seg, format_rupiah(vp, abbreviated=abbr), format_rupiah(vc, abbreviated=abbr), g])
        table_data.append(["Total", format_rupiah(prev_rev, abbreviated=abbr), format_rupiah(curr_rev, abbreviated=abbr), format_pct(growth)])
        _table(slide, Inches(7.6), Inches(2.8), SLIDE_W - Inches(8.0), Inches(2.0), table_data, col_widths=[1.5, 1.3, 1.3, 0.9], font_size=9, header_color=theme["primary"])

    delta_ship = rd.shipments_curr - rd.shipments_prev
    avg_curr, avg_prev = (curr_rev / rd.shipments_curr if rd.shipments_curr else 0), (prev_rev / rd.shipments_prev if rd.shipments_prev else 0)
    _insight_bar(slide, f"📦 Shipment: {format_number(rd.shipments_prev)} → {format_number(rd.shipments_curr)} ({delta_ship:+d})  ·  Avg Rev/Shipment: {format_rupiah(avg_prev, abbreviated=abbr)} → {format_rupiah(avg_curr, abbreviated=abbr)}", Inches(5.2), theme)
    add_footer(slide, IDX["mom"])

def slide_segment(prs, rd, logo_bytes, theme, num_fmt):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Breakdown Revenue per Segmen", _subtitle_standard(rd))
    
    if not rd.segment_top_curr.empty:
        png = ch.donut_chart(rd.segment_top_curr, theme, figsize=(5.5, 5.0))
        add_picture(slide, png, Inches(0.4), Inches(1.5), width=Inches(5.5))

        total_rev, st, dt = rd.revenue_curr, rd.segment_top_curr.set_index("Segment"), rd.segment_detail_curr.set_index("Segment")
        abbr = (num_fmt == "abbr")
        
        def row(seg_name, indent=False, rev=None, shp=None):
            if rev is None and seg_name in st.index: rev, shp = float(st.loc[seg_name, "Revenue"]), int(st.loc[seg_name, "Shipments"])
            rev, shp = rev or 0, shp or 0
            share = (rev / total_rev * 100) if total_rev else 0
            return [f"{'   – ' if indent else ''}{seg_name}", format_number(shp), format_rupiah(rev, abbreviated=abbr), f"{share:.1f}%".replace(".", ","), format_rupiah(rev / shp if shp else 0, abbreviated=abbr)]

        table_data = [["Segmen", "Shpmt", "Revenue", "Share", "Rp/shpmt"], row("Cash Basis")]
        if "Cash" in dt.index: table_data.append(row("Cash", indent=True, rev=float(dt.loc["Cash", "Revenue"]), shp=int(dt.loc["Cash", "Shipments"])))
        if "e-Payment" in dt.index: table_data.append(row("e-Payment", indent=True, rev=float(dt.loc["e-Payment", "Revenue"]), shp=int(dt.loc["e-Payment", "Shipments"])))
        
        table_data.append(row("Cashless"))
        if not rd.cashless_by_method.empty:
            for _, r in rd.cashless_by_method.head(3).iterrows():
                table_data.append([f"   – {r['Method']}", format_number(int(r["Shipments"])), format_rupiah(float(r["Revenue"]), abbreviated=abbr), f"{(r['Revenue']/total_rev*100):.1f}%", format_rupiah(r["Revenue"]/r["Shipments"] if r["Shipments"] else 0, abbreviated=abbr)])
        table_data.append(row("COD Ongkir"))
        table_data.append(["Total", format_number(rd.shipments_curr), format_rupiah(rd.revenue_curr, abbreviated=abbr), "100,0%", format_rupiah(rd.revenue_curr / rd.shipments_curr if rd.shipments_curr else 0, abbreviated=abbr)])
        
        _table(slide, Inches(6.2), Inches(1.5), SLIDE_W - Inches(6.6), Inches(4.5), table_data, col_widths=[1.8, 0.8, 1.5, 0.8, 1.2], font_size=9, header_color=theme["primary"])

    add_footer(slide, IDX["segment"])

def slide_productivity(prs, rd, logo_bytes, theme, num_fmt):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Productivity - KPI Entry per SCO", _subtitle_standard(rd))
    
    import calendar
    n_days = calendar.monthrange(rd.curr_month.year, rd.curr_month.month)[1]
    abbr = (num_fmt == "abbr")
    
    add_kpi_card(slide, Inches(0.4), Inches(1.5), Inches(3.95), Inches(1.05), f"Total Entry {format_month_id(rd.curr_month)}", format_number(rd.shipments_curr), f"Prev: {format_number(rd.shipments_prev)}", value_color=theme["primary"])
    add_kpi_card(slide, Inches(4.5), Inches(1.5), Inches(3.95), Inches(1.05), "Rata-rata Entry/Hari", f"{rd.shipments_curr / n_days:.0f}", f"Prev: {rd.shipments_prev / n_days:.0f}", value_color=theme["primary"])
    add_kpi_card(slide, Inches(8.6), Inches(1.5), Inches(3.95), Inches(1.05), "SCO Aktif", f"{rd.sco_curr['SCO'].nunique() if not rd.sco_curr.empty else 0}", "Entry per SCO (rata-rata)", value_color=theme["primary"])

    if not rd.sco_curr.empty:
        merged = rd.sco_curr.merge(rd.sco_prev[["SCO", "Shipments"]].rename(columns={"Shipments": "PrevEntry"}), on="SCO", how="left").fillna({"PrevEntry": 0})
        merged["PrevEntry"] = merged["PrevEntry"].astype(int)
        merged["Delta"] = merged["Shipments"] - merged["PrevEntry"]
        merged["EntryPerDay"] = (merged["Shipments"] / n_days).round(1) if n_days else 0
        merged = merged.sort_values("Shipments", ascending=False)

        table_data = [["SCO", "Entry Prev", "Entry Curr", "Δ", "Revenue Curr", "Entry/hari"]]
        for _, r in merged.iterrows():
            table_data.append([r["SCO"], format_number(int(r["PrevEntry"])), format_number(int(r["Shipments"])), f"{r['Delta']:+d}", format_rupiah(r["Revenue"], abbreviated=abbr), f"{r['EntryPerDay']:.0f}"])
        table_data.append(["Total", format_number(rd.shipments_prev), format_number(rd.shipments_curr), f"{rd.shipments_curr - rd.shipments_prev:+d}", format_rupiah(rd.revenue_curr, abbreviated=abbr), f"{rd.shipments_curr / n_days:.0f}"])
        _table(slide, Inches(0.4), Inches(3.0), SLIDE_W - Inches(0.8), Inches(3.0), table_data, col_widths=[1.3, 1.0, 1.0, 0.7, 1.3, 0.9], font_size=10, header_color=theme["primary"])
    add_footer(slide, IDX["productivity"])

def slide_new_member(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Pencapaian New Member", _subtitle_standard(rd))
    _placeholder_block(slide, "Data New Member — Silakan Isi Manual", "Data new member berasal dari sistem terpisah.\nSilakan isi tabel/catatan berikut sesuai data dari tim terkait:\n\n• Total new member bulan ini\n• Perbandingan dengan bulan sebelumnya\n• Breakdown per SCO (jika ada)")
    add_footer(slide, IDX["new_member"])

def _slide_top_customer(prs, rd, logo_bytes, segment: str, page_idx: int, theme, num_fmt):
    seg_label = "CASH" if segment == "Cash Basis" else "CASHLESS"
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Top 20 Customer {seg_label}", _subtitle_standard(rd))
    top = rd.top_cash if segment == "Cash Basis" else rd.top_cashless
    if top is None or top.empty:
        _placeholder_block(slide, f"Tidak ada data customer {seg_label}", "Silakan isi manual atau periksa kembali data sumber.")
        add_footer(slide, page_idx)
        return

    abbr = (num_fmt == "abbr")
    table_data = [["No", "Customer", "Rev Prev", "Rev Curr", "Growth", "Shipment", "Share"]]
    for _, r in top.iterrows():
        table_data.append([str(int(r["No"])), str(r["Customer"])[:35], format_rupiah(float(r["RevPrev"]), abbreviated=abbr), format_rupiah(float(r["RevCurr"]), abbreviated=abbr), str(r["Growth"]), format_number(int(r["Shipments"])), f"{r['Share']:.1f}%".replace(".", ",")])
    _table(slide, Inches(0.4), Inches(1.5), SLIDE_W - Inches(0.8), Inches(4.2), table_data, col_widths=[0.4, 3.0, 1.2, 1.2, 0.9, 0.9, 0.8], font_size=8, header_color=theme["primary"])

    seg_df_curr = rd.df_curr[rd.df_curr["_TopSegment"] == segment]
    seg_rev_curr = float(seg_df_curr["Revenue"].sum()) if not seg_df_curr.empty else 0
    top20_rev = float(top["RevCurr"].sum())
    top20_share = (top20_rev / seg_rev_curr * 100) if seg_rev_curr else 0
    active_cust = seg_df_curr["Customer"].nunique() if not seg_df_curr.empty else 0
    top5_share = (float(top.head(5)["RevCurr"].sum()) / seg_rev_curr * 100) if seg_rev_curr else 0
    seg_df_prev = rd.df_prev[rd.df_prev["_TopSegment"] == segment] if not rd.df_prev.empty else pd.DataFrame()
    active_cust_prev = seg_df_prev["Customer"].nunique() if not seg_df_prev.empty else 0

    metrics = [("Total Top 20", format_rupiah(top20_rev, abbreviated=abbr), f"{top20_share:.1f}% dari rev {seg_label}"), ("Customer Aktif", format_number(active_cust), f"Prev: {format_number(active_cust_prev)}"), ("Top 5 Customer", f"{top5_share:.1f}%".replace(".", ","), f"dari rev {seg_label}")]
    for i, (label, val, sub) in enumerate(metrics):
        add_kpi_card(slide, Inches(0.4) + (Inches(2.9) + Inches(0.1)) * i, Inches(5.95), Inches(2.9), Inches(0.85), label, val, sub, value_color=theme["primary"])
    add_footer(slide, page_idx)

def slide_top_cash(prs, rd, logo_bytes, theme, num_fmt):
    _slide_top_customer(prs, rd, logo_bytes, "Cash Basis", IDX["top_cash"], theme, num_fmt)

def slide_top_cashless(prs, rd, logo_bytes, theme, num_fmt):
    _slide_top_customer(prs, rd, logo_bytes, "Cashless", IDX["top_cashless"], theme, num_fmt)

def slide_highlight(prs, rd, logo_bytes, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Highlight", _subtitle_standard(rd))
    cells = [("Achievement Target", "[ ISI MANUAL ]", f"Realisasi {format_rupiah(rd.revenue_curr, abbreviated=False)}.")]
    delta = rd.revenue_curr - rd.revenue_prev
    growth = (delta / rd.revenue_prev * 100) if rd.revenue_prev > 0 else 0
    cells.append((f"Revenue vs {format_month_id(rd.prev_month)}", format_pct(growth), f"{format_rupiah(rd.revenue_prev, abbreviated=False)} → {format_rupiah(rd.revenue_curr, abbreviated=False)}"))
    if rd.top_growth_segment: cells.append(("Segmen Tumbuh", f"{rd.top_growth_segment['segment']}  {format_pct(rd.top_growth_segment['growth'])}", "Satu-satunya yang naik" if rd.top_growth_segment['growth'] > 0 else "Kenaikan tertinggi"))
    if rd.worst_segment: cells.append(("Segmen Turun", f"{rd.worst_segment['segment']}  {format_pct(rd.worst_segment['growth'])}", "Perlu perhatian khusus"))
    if not rd.top_cash.empty:
        seg_rev = float(rd.df_curr[rd.df_curr["_TopSegment"] == "Cash Basis"]["Revenue"].sum())
        top20_share = (float(rd.top_cash["RevCurr"].sum()) / seg_rev * 100) if seg_rev else 0
        cells.append(("Top 20 Cust Cash", f"{top20_share:.1f}%".replace(".", ","), f"Basis {format_number(rd.df_curr[rd.df_curr['_TopSegment'] == 'Cash Basis']['Customer'].nunique())} aktif"))
    if rd.highest_day: cells.append(("Hari Revenue Tertinggi", f"{rd.highest_day['date'].strftime('%d %b')}", format_rupiah(rd.highest_day["revenue"], abbreviated=False)))

    box_w, box_h, gap_x, gap_y, start_x, start_y = (SLIDE_W - Inches(0.8) - Inches(0.2) * 2) / 3, Inches(2.2), Inches(0.2), Inches(0.2), Inches(0.4), Inches(1.7)
    for i, (label, val, sub) in enumerate(cells[:6]):
        row, col = divmod(i, 3)
        x, y = start_x + (box_w + gap_x) * col, start_y + (box_h + gap_y) * row
        add_rounded_rect(slide, x, y, box_w, box_h, NAVY_LIGHT, NAVY_LIGHT, radius=0.08)
        add_rect(slide, x, y, box_w, Inches(0.06), theme["primary"])
        add_text(slide, x + Inches(0.2), y + Inches(0.2), box_w - Inches(0.3), Inches(0.4), label.upper(), size=10, bold=True, color=theme["primary"])
        add_text(slide, x + Inches(0.2), y + Inches(0.7), box_w - Inches(0.3), Inches(0.7), val, size=20, bold=True, color=NAVY)
        add_text(slide, x + Inches(0.2), y + Inches(1.5), box_w - Inches(0.3), Inches(0.6), sub, size=9, color=GREY_TEXT)
    add_footer(slide, IDX["highlight"])

def slide_problem_solving(prs, rd, logo_bytes, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Problem Solving", _subtitle_standard(rd))
    table_data = [["No", "Problem", "Data / Fakta", "Solusi"]] + [[str(i), "", "", ""] for i in range(1, 6)]
    _table(slide, Inches(0.4), Inches(1.5), SLIDE_W - Inches(0.8), Inches(4.5), table_data, col_widths=[0.4, 2.5, 3.0, 3.0], font_size=11, header_color=theme["primary"])
    add_text(slide, Inches(0.4), Inches(6.2), SLIDE_W - Inches(0.8), Inches(0.5), "Silakan isi problem, data/fakta pendukung, dan solusi sesuai analisis manual.", size=10, italic=True, color=GREY_MUTED)
    add_footer(slide, IDX["problem"])

def slide_closing(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, NAVY)
    add_text(slide, Inches(1), Inches(2.5), SLIDE_W - Inches(2), Inches(1.5), "Terima Kasih", size=54, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, Inches(1), Inches(4.1), SLIDE_W - Inches(2), Inches(0.5), "Connecting Happiness", size=16, color=GOLD, align=PP_ALIGN.CENTER, bold=True)
    add_text(slide, Inches(1), Inches(6.2), SLIDE_W - Inches(2), Inches(0.4), f"Laporan Kinerja {format_month_id(rd.curr_month)}  ·  KP Grand Taruma", size=11, color=LIGHT_BLUE, align=PP_ALIGN.CENTER, italic=True)
