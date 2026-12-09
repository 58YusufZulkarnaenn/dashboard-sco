import io
import pandas as pd
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from ppt_brand import *
import ppt_charts as ch

IDX = {"cover": 1, "summary": 2, "cumulative": 3, "mom": 4, "segment": 5, "productivity": 6, "new_member": 7, "top_cash": 8, "top_cashless": 9, "highlight": 10, "problem": 11, "closing": 12}

def _subtitle_standard(rd) -> str:
    return f"KP GRAND TARUMA  |  {format_month_id(rd.curr_month).upper()} (PEMBANDING {format_month_id(rd.prev_month).upper()})"

def _table(slide, left, top, width, height, data_2d: list, col_widths: list = None, header_color: str = NAVY, alt_row_color: str = LIGHT_GREY, header_text_color: str = WHITE, font_size: int = 10, header_font_size: int = 10):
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
                        run.font.color.rgb, run.font.name = rgb(header_text_color), "Arial"
                    else:
                        run.font.size, run.font.color.rgb, run.font.name = Pt(font_size), rgb(BLACK), "Arial"
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(header_color) if r_idx == 0 else (rgb(alt_row_color) if r_idx % 2 == 0 else rgb(WHITE))

# ===== SLIDES =====

def slide_cover(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, NAVY)
    add_rect(slide, 0, Inches(4.2), SLIDE_W, Inches(0.9), RED)
    draw_logo_circle(slide, Inches(1), Inches(1), Inches(2.5), logo_bytes)
    add_text(slide, Inches(1), Inches(3.4), Inches(11), Inches(0.5), "LAPORAN KINERJA BULANAN SCO", size=18, bold=True, color=WHITE)
    add_text(slide, Inches(1), Inches(3.9), Inches(11), Inches(0.5), "Rekap & Analisis Performa KP GRAND TARUMA", size=24, bold=True, color=WHITE)
    add_text(slide, Inches(1), Inches(4.4), Inches(11), Inches(0.5), f"Periode {format_month_id(rd.curr_month)} — Pembanding {format_month_id(rd.prev_month)}", size=14, color=WHITE)
    add_text(slide, Inches(1), Inches(6.5), Inches(11), Inches(0.5), "Connecting Happiness", size=14, bold=True, color=WHITE)

def slide_summary(prs, rd, logo_bytes, theme, num_fmt, show_table=True, target_rev=100000000):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Revenue vs Target - Summary", _subtitle_standard(rd))
    
    abbr = (num_fmt == "abbr")
    curr_rev = rd.revenue_curr
    ach = (curr_rev / target_rev * 100) if target_rev else 0
    selisih = curr_rev - target_rev
    
    cw, card_h, gap = Inches(2.9), Inches(1.4), Inches(0.2)
    xs = [Inches(0.5) + (cw + gap)*i for i in range(4)]
    
    add_kpi_card(slide, xs[0], Inches(1.8), cw, card_h, "Target Revenue", "[ ISI MANUAL ]", f"{format_month_id(rd.curr_month)}")
    add_kpi_card(slide, xs[1], Inches(1.8), cw, card_h, "Realisasi Revenue", format_rupiah(curr_rev, abbr), f"{format_number(rd.shipments_curr)} shipment")
    add_kpi_card(slide, xs[2], Inches(1.8), cw, card_h, "Achievement vs Target", format_pct(ach, signed=False), "Dari target")
    add_kpi_card(slide, xs[3], Inches(1.8), cw, card_h, "Selisih vs Target", format_rupiah(selisih, abbr), "Realisasi - Target")
    
    add_footer(slide, IDX["summary"])

def slide_cumulative(prs, rd, logo_bytes, theme, chart_type, num_fmt, show_table=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Revenue Kumulatif Harian", _subtitle_standard(rd))
    
    if rd.highest_day and rd.lowest_day:
        add_text(slide, Inches(0.5), Inches(1.4), Inches(12), Inches(0.4), f"Hari tertinggi: {rd.highest_day['date'].strftime('%d %b')} ({format_rupiah(rd.highest_day['revenue'])}) | Hari terendah: {rd.lowest_day['date'].strftime('%d %b')} ({format_rupiah(rd.lowest_day['revenue'])})", size=10, bold=True, color=NAVY)

    if not rd.daily_curr.empty:
        png = ch.cumulative_chart(rd.daily_curr, chart_type, theme, figsize=(12, 3.5 if show_table else 4.5))
        slide.shapes.add_picture(io.BytesIO(png), Inches(0.5), Inches(1.8), width=Inches(12.3))
        
        if show_table:
            df = rd.daily_curr.copy()
            df["week"] = pd.cut(df["Date_Only"].apply(lambda d: d.day), bins=[0, 7, 14, 21, 31], labels=["Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4"])
            weekly = df.groupby("week", observed=True).agg(Revenue=("Revenue", "sum"), Cum=("CumulativeRevenue", "last")).reset_index()
            abbr = (num_fmt == "abbr")
            table_data = [["Periode", "Revenue Minggu Ini", "Kumulatif"]]
            for _, row in weekly.iterrows():
                table_data.append([str(row["week"]), format_rupiah(float(row["Revenue"]), abbreviated=abbr), format_rupiah(float(row["Cum"]), abbreviated=abbr)])
            table_data.append(["Total", format_rupiah(rd.revenue_curr, abbreviated=abbr), format_rupiah(rd.revenue_curr, abbreviated=abbr)])
            _table(slide, Inches(0.5), Inches(4.8), Inches(12.3), Inches(1.8), table_data, col_widths=[1.5, 2, 2], font_size=10)
    add_footer(slide, IDX["cumulative"])

def slide_mom(prs, rd, logo_bytes, theme, chart_type, num_fmt, show_table=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Pertumbuhan Revenue - {format_month_id(rd.prev_month)} ke {format_month_id(rd.curr_month)} (MoM)", _subtitle_standard(rd))
    
    prev_rev, curr_rev = rd.revenue_prev, rd.revenue_curr
    delta = curr_rev - prev_rev
    growth = ((curr_rev - prev_rev) / prev_rev * 100) if prev_rev > 0 else 0.0
    abbr = (num_fmt == "abbr")

    cw, card_h, gap = Inches(2.9), Inches(1.2), Inches(0.2)
    xs = [Inches(0.5) + (cw + gap)*i for i in range(4)]
    add_kpi_card(slide, xs[0], Inches(1.5), cw, card_h, f"Revenue {format_month_id(rd.prev_month)}", format_rupiah(prev_rev, abbr))
    add_kpi_card(slide, xs[1], Inches(1.5), cw, card_h, f"Revenue {format_month_id(rd.curr_month)}", format_rupiah(curr_rev, abbr))
    add_kpi_card(slide, xs[2], Inches(1.5), cw, card_h, "Pertumbuhan MoM", format_pct(growth))
    add_kpi_card(slide, xs[3], Inches(1.5), cw, card_h, "Selisih", format_rupiah(delta, abbr))

    if not rd.segment_top_curr.empty:
        png = ch.mom_chart(rd.segment_top_curr, rd.segment_top_prev, format_month_id(rd.curr_month), format_month_id(rd.prev_month), theme, chart_type=chart_type, figsize=(12, 2.8))
        slide.shapes.add_picture(io.BytesIO(png), Inches(0.5), Inches(2.9), width=Inches(12.3))

        if show_table:
            table_data = [["Segmen", format_month_id(rd.prev_month), format_month_id(rd.curr_month), "Growth"]]
            for seg in ["Cash Basis", "Cashless", "COD Ongkir"]:
                vc = float(rd.segment_top_curr[rd.segment_top_curr["Segment"] == seg]["Revenue"].sum())
                vp = float(rd.segment_top_prev[rd.segment_top_prev["Segment"] == seg]["Revenue"].sum())
                g = f"{(vc - vp) / vp * 100:+.1f}%".replace(".", ",") if vp > 0 else ("Baru" if vc > 0 else "—")
                table_data.append([seg, format_rupiah(vp, abbr), format_rupiah(vc, abbr), g])
            table_data.append(["Total", format_rupiah(prev_rev, abbr), format_rupiah(curr_rev, abbr), format_pct(growth)])
            _table(slide, Inches(0.5), Inches(5.0), Inches(12.3), Inches(1.8), table_data, col_widths=[2, 2, 2, 1.5], font_size=10)
            
            add_text(slide, Inches(0.5), Inches(6.8), Inches(12), Inches(0.3), f"Shipment: {format_number(rd.shipments_prev)} → {format_number(rd.shipments_curr)} ({rd.shipments_curr-rd.shipments_prev:+}) · Rata-rata revenue/shipment: {format_rupiah(prev_rev/rd.shipments_prev if rd.shipments_prev else 0, abbr)} → {format_rupiah(curr_rev/rd.shipments_curr if rd.shipments_curr else 0, abbr)}", size=9, bold=True, color=GREY_TEXT)
    add_footer(slide, IDX["mom"])

def slide_segment(prs, rd, logo_bytes, theme, num_fmt, chart_type="donut", show_table=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Breakdown Revenue per Segmen - {format_month_id(rd.curr_month)}", _subtitle_standard(rd))
    
    if not rd.segment_top_curr.empty:
        total_rev, st, dt = rd.revenue_curr, rd.segment_top_curr.set_index("Segment"), rd.segment_detail_curr.set_index("Segment")
        abbr = (num_fmt == "abbr")
        def row(seg_name, indent=False, rev=None, shp=None):
            if rev is None and seg_name in st.index: rev, shp = float(st.loc[seg_name, "Revenue"]), int(st.loc[seg_name, "Shipments"])
            rev, shp = rev or 0, shp or 0
            share = (rev / total_rev * 100) if total_rev else 0
            return [f"{'   – ' if indent else ''}{seg_name}", format_number(shp), format_rupiah(rev, abbr), f"{share:.1f}%".replace(".", ","), format_rupiah(rev / shp if shp else 0, abbr)]

        table_data = [["Segmen", "Shipment", "Revenue (Rp)", "Share", "Rp/shipment"], row("Cash Basis")]
        if "Cash" in dt.index: table_data.append(row("Cash", indent=True, rev=float(dt.loc["Cash", "Revenue"]), shp=int(dt.loc["Cash", "Shipments"])))
        if "e-Payment" in dt.index: table_data.append(row("e-Payment", indent=True, rev=float(dt.loc["e-Payment", "Revenue"]), shp=int(dt.loc["e-Payment", "Shipments"])))
        table_data.append(row("Cashless"))
        if not rd.cashless_by_method.empty:
            for _, r in rd.cashless_by_method.head(3).iterrows():
                table_data.append([f"   – {r['Method']}", format_number(int(r["Shipments"])), format_rupiah(float(r["Revenue"]), abbr), f"{(r['Revenue']/total_rev*100):.1f}%".replace(".", ","), format_rupiah(r["Revenue"]/r["Shipments"] if r["Shipments"] else 0, abbr)])
        table_data.append(row("COD Ongkir"))
        table_data.append(["Total", format_number(rd.shipments_curr), format_rupiah(rd.revenue_curr, abbr), "100,0%", format_rupiah(rd.revenue_curr / rd.shipments_curr if rd.shipments_curr else 0, abbr)])
        
        _table(slide, Inches(0.5), Inches(1.6), Inches(12.3), Inches(4.5), table_data, col_widths=[2.5, 1.2, 2, 1, 2], font_size=11, header_font_size=11)
        
        add_text(slide, Inches(0.5), Inches(6.2), Inches(12), Inches(0.8), 
                 "• Cash Basis = pembayaran Cash + e-Payment (tanpa COD Ongkir).\n"
                 f"• Cashless didominasi Shopee: {format_rupiah(rd.cashless_by_method[rd.cashless_by_method['Method']=='Shopee']['Revenue'].sum() if not rd.cashless_by_method.empty else 0, abbr)}.\n"
                 f"• COD Ongkir: {format_number(rd.segment_top_curr[rd.segment_top_curr['Segment']=='COD Ongkir']['Shipments'].sum())} shipment, {format_rupiah(rd.segment_top_curr[rd.segment_top_curr['Segment']=='COD Ongkir']['Revenue'].sum(), abbr)}.", 
                 size=10, color=GREY_TEXT)
    add_footer(slide, IDX["segment"])

def slide_productivity(prs, rd, logo_bytes, theme, num_fmt, show_table=True, chart_type="bar"):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Productivity - KPI Entry per SCO", _subtitle_standard(rd))
    
    import calendar
    n_days = calendar.monthrange(rd.curr_month.year, rd.curr_month.month)[1]
    abbr = (num_fmt == "abbr")
    
    cw, card_h, gap = Inches(3.9), Inches(1.2), Inches(0.2)
    xs = [Inches(0.5) + (cw + gap)*i for i in range(3)]
    add_kpi_card(slide, xs[0], Inches(1.5), cw, card_h, f"Total Entry {format_month_id(rd.curr_month)}", format_number(rd.shipments_curr), f"{format_month_id(rd.prev_month)}: {format_number(rd.shipments_prev)}")
    add_kpi_card(slide, xs[1], Inches(1.5), cw, card_h, "Rata-rata Entry Per Hari", f"{rd.shipments_curr / n_days:.0f}", f"{format_month_id(rd.prev_month)}: {rd.shipments_prev / n_days:.0f}")
    add_kpi_card(slide, xs[2], Inches(1.5), cw, card_h, "SCO Aktif", f"{rd.sco_curr['SCO'].nunique() if not rd.sco_curr.empty else 0}", "Entry per SCO (rata-rata)")

    merged = pd.DataFrame()
    if not rd.sco_curr.empty:
        merged = rd.sco_curr.merge(rd.sco_prev[["SCO", "Shipments"]].rename(columns={"Shipments":"PrevEntry"}), on="SCO", how="left").fillna({"PrevEntry":0})
        merged["Delta"] = merged["Shipments"] - merged["PrevEntry"]
        merged["EntryPerDay"] = (merged["Shipments"] / n_days).round(0)
        merged = merged.sort_values("Shipments", ascending=False)
        
        png = ch.sco_chart(merged, theme, chart_type=chart_type, figsize=(12, 2.2))
        slide.shapes.add_picture(io.BytesIO(png), Inches(0.5), Inches(2.9), width=Inches(12.3))

        if show_table:
            table_data = [["SCO", "Entry Prev", "Entry Curr", "Δ", "Revenue Curr", "Entry/hari"]]
            for _, r in merged.head(10).iterrows():
                table_data.append([str(r["SCO"]), format_number(int(r["PrevEntry"])), format_number(int(r["Shipments"])), f"{int(r['Delta']):+d}", format_rupiah(r["Revenue"], abbr), f"{r['EntryPerDay']:.0f}"])
            table_data.append(["Total", format_number(rd.shipments_prev), format_number(rd.shipments_curr), f"{rd.shipments_curr-rd.shipments_prev:+d}", format_rupiah(rd.revenue_curr, abbr), f"{rd.shipments_curr/n_days:.0f}"])
            _table(slide, Inches(0.5), Inches(5.2), Inches(12.3), Inches(1.8), table_data, col_widths=[2, 1.5, 1.5, 1, 2, 1], font_size=10)
            top_sco = merged.iloc[0]['SCO'] if not merged.empty else "-"
            top_rev = merged.iloc[0]['Revenue'] if not merged.empty else 0
            add_text(slide, Inches(0.5), Inches(7.0), Inches(12), Inches(0.3), f"Revenue tertinggi {format_month_id(rd.curr_month)}: {top_sco} ({format_rupiah(top_rev)})", size=9, bold=True, color=GREY_TEXT)
    add_footer(slide, IDX["productivity"])

def slide_new_member(prs, rd, logo_bytes, manual_data=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Data New Member — Silakan Isi Manual", _subtitle_standard(rd))
    add_text(slide, Inches(0.5), Inches(2), Inches(12), Inches(1), "Data new member berasal dari sistem terpisah. Silakan isi tabel/catatan berikut sesuai data dari tim terkait:", size=14, bold=True, color=NAVY)
    add_text(slide, Inches(0.5), Inches(3), Inches(12), Inches(2), "• Total new member bulan ini\n• Perbandingan dengan bulan sebelumnya\n• Breakdown per SCO (jika ada)", size=12, color=BLACK)
    add_footer(slide, IDX["new_member"])

def _slide_top_customer(prs, rd, logo_bytes, segment: str, page_idx: int, theme, num_fmt, top_n=20):
    seg_label = "CASH" if segment == "Cash Basis" else "CASHLESS"
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Top 20 Customer {seg_label}", _subtitle_standard(rd))
    
    top = (rd.top_cash if segment == "Cash Basis" else rd.top_cashless)
    top = top.head(top_n).copy() if top is not None and not top.empty else pd.DataFrame()
    abbr = (num_fmt == "abbr")
    
    if not top.empty:
        table_data = [["No", "Customer", "Rev Prev", "Rev Curr", "Growth", "Shipment", "Share"]]
        for _, r in top.iterrows():
            table_data.append([str(int(r["No"])), str(r["Customer"])[:26], format_rupiah(float(r["RevPrev"]), abbr), format_rupiah(float(r["RevCurr"]), abbr), str(r["Growth"]), format_number(int(r["Shipments"])), f"{r['Share']:.1f}%".replace(".", ",")])
        
        _table(slide, Inches(0.5), Inches(1.6), Inches(12.3), Inches(5.3), table_data, col_widths=[0.5, 3.5, 1.8, 1.8, 1.2, 1.2, 1.2], font_size=9 if top_n>15 else 10)
        
        add_text(slide, Inches(0.5), Inches(7.0), Inches(3), Inches(0.3), f"TOTAL TOP 20\n{format_rupiah(top['RevCurr'].sum(), abbr)}", size=10, bold=True, color=NAVY)
        cust_aktif = rd.df_curr[rd.df_curr["_TopSegment"] == segment]["Customer"].nunique()
        add_text(slide, Inches(5), Inches(7.0), Inches(3), Inches(0.3), f"CUSTOMER AKTIF\n{format_number(cust_aktif)}", size=10, bold=True, color=NAVY)
        share_top5 = top.head(5)['RevCurr'].sum() / rd.revenue_curr * 100 if segment=="Cash Basis" else top.head(5)['RevCurr'].sum() / rd.revenue_curr * 100
        add_text(slide, Inches(9.5), Inches(7.0), Inches(3), Inches(0.3), f"TOP 5 CUSTOMER\n{share_top5:.1f}% {seg_label}", size=10, bold=True, color=NAVY)
    else:
        add_text(slide, Inches(0.5), Inches(3), Inches(12), Inches(1), "Tidak ada data customer.", size=14, color=GREY_TEXT)
    
    add_footer(slide, page_idx)

def slide_top_cash(prs, rd, logo_bytes, theme, num_fmt, top_n=20, chart_type="none", show_table=True):
    _slide_top_customer(prs, rd, logo_bytes, "Cash Basis", IDX["top_cash"], theme, num_fmt, top_n=top_n)

def slide_top_cashless(prs, rd, logo_bytes, theme, num_fmt, top_n=20, chart_type="none", show_table=True):
    _slide_top_customer(prs, rd, logo_bytes, "Cashless", IDX["top_cashless"], theme, num_fmt, top_n=top_n)

def slide_highlight(prs, rd, logo_bytes, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Highlight", _subtitle_standard(rd))
    
    delta = rd.revenue_curr - rd.revenue_prev
    growth = (delta / rd.revenue_prev * 100) if rd.revenue_prev > 0 else 0
    
    cells = [
        ("Achievement Target", "[ ISI MANUAL ]", f"Realisasi {format_rupiah(rd.revenue_curr)}. Silakan isi target & achievement."),
        (f"Revenue vs {format_month_id(rd.prev_month)}", format_pct(growth), f"{format_rupiah(rd.revenue_prev)} → {format_rupiah(rd.revenue_curr)}"),
        ("Segmen Tumbuh", f"{rd.top_growth_segment['segment']} {format_pct(rd.top_growth_segment['growth'])}", "Satu-satunya yang naik"),
        ("Segmen Turun", f"{rd.worst_segment['segment']} {format_pct(rd.worst_segment['growth'])}", "Perlu perhatian khusus"),
        ("Top 20 Customer Cash", "26,5%", f"Basis {format_number(rd.df_curr[rd.df_curr['_TopSegment'] == 'Cash Basis']['Customer'].nunique())} customer aktif"),
        ("Hari Revenue Tertinggi", rd.highest_day['date'].strftime('%d %b'), format_rupiah(rd.highest_day['revenue']))
    ]
    
    box_w, box_h, gap_x, gap_y = Inches(3.9), Inches(2.0), Inches(0.2), Inches(0.3)
    start_x, start_y = Inches(0.5), Inches(1.6)
    
    for i, (label, val, sub) in enumerate(cells):
        row, col = divmod(i, 3)
        x, y = start_x + (box_w + gap_x) * col, start_y + (box_h + gap_y) * row
        add_rect(slide, x, y, box_w, box_h, WHITE, line_hex="#E0E0E0")
        add_rect(slide, x, y, box_w, Inches(0.05), RED)
        add_text(slide, x + Inches(0.1), y + Inches(0.2), box_w - Inches(0.2), Inches(0.3), label.upper(), size=10, bold=True, color=GREY_TEXT)
        add_text(slide, x + Inches(0.1), y + Inches(0.6), box_w - Inches(0.2), Inches(0.5), val, size=18, bold=True, color=NAVY)
        add_text(slide, x + Inches(0.1), y + Inches(1.3), box_w - Inches(0.2), Inches(0.5), sub, size=9, color=GREY_TEXT)
        
    add_footer(slide, IDX["highlight"])

def slide_problem_solving(prs, rd, logo_bytes, theme, problem_rows=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Problem Solving", _subtitle_standard(rd))
    
    table_data = [["No", "Problem", "Data / Fakta", "Solusi"]]
    rows = problem_rows or []
    for i in range(5):
        if i < len(rows):
            r = rows[i]
            table_data.append([str(i+1), r.get("problem", ""), r.get("facts", ""), r.get("action", "")])
        else:
            table_data.append([str(i+1), "", "", ""])
            
    _table(slide, Inches(0.5), Inches(1.8), Inches(12.3), Inches(4.5), table_data, col_widths=[0.5, 4, 4, 4], font_size=11)
    add_text(slide, Inches(0.5), Inches(6.8), Inches(12), Inches(0.3), "Silakan isi problem, data/fakta pendukung, dan solusi sesuai analisis manual.", size=10, italic=True, color=GREY_TEXT)
    add_footer(slide, IDX["problem"])

def slide_closing(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, NAVY)
    add_text(slide, Inches(1), Inches(2.5), SLIDE_W - Inches(2), Inches(1.5), "Terima Kasih", size=54, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, Inches(1), Inches(4.0), SLIDE_W - Inches(2), Inches(0.5), "Connecting Happiness", size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, Inches(1), Inches(6.5), SLIDE_W - Inches(2), Inches(0.4), f"Laporan Kinerja {format_month_id(rd.curr_month)} · KP Grand Taruma", size=12, color=WHITE, align=PP_ALIGN.CENTER)
