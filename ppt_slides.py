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

def slide_summary(prs, rd, logo_bytes, theme, num_fmt, show_table=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Executive Summary", _subtitle_standard(rd))
    abbr = (num_fmt == "abbr")
    avg = rd.revenue_curr / rd.shipments_curr if rd.shipments_curr else 0
    delta = rd.revenue_curr - rd.revenue_prev
    growth = (delta / rd.revenue_prev * 100) if rd.revenue_prev else 0
    growth_label = format_pct(growth) if rd.revenue_prev else ("Baru" if rd.revenue_curr > 0 else "—")
    cards = [
        ("Total Revenue", format_rupiah(rd.revenue_curr, abbreviated=abbr), f"MoM {growth_label}", theme["primary"] if delta >= 0 else RED_DOWN),
        ("Total Shipment", format_number(rd.shipments_curr), f"Prev: {format_number(rd.shipments_prev)}", theme["primary"]),
        ("Average Revenue / Shipment", format_rupiah(avg, abbreviated=abbr), "Nilai rata-rata per shipment", theme["primary"]),
        ("Customer Aktif", format_number(rd.active_cust_curr), f"Prev: {format_number(rd.active_cust_prev)}", theme["primary"]),
    ]
    card_w, card_h, gap = Inches(3.0), Inches(1.25), Inches(.15)
    for i, (label, value, sub, color) in enumerate(cards):
        add_kpi_card(slide, Inches(.4)+(card_w+gap)*i, Inches(1.55), card_w, card_h, label, value, sub, value_color=color)
    growth_note = format_pct(growth, signed=False) if rd.revenue_prev else "basis pembanding 0; growth tidak dapat dihitung"
    delta_text = f"Revenue {'naik' if delta >= 0 else 'turun'} {format_rupiah(abs(delta), abbreviated=abbr)} ({growth_note}). "
    if rd.top_growth_segment:
        delta_text += f"Segmen dengan pertumbuhan relatif tertinggi: {rd.top_growth_segment['segment']}. "
    if rd.highest_day:
        delta_text += f"Hari revenue tertinggi: {rd.highest_day['date'].strftime('%d %B')} ({format_rupiah(rd.highest_day['revenue'], abbreviated=abbr)})."
    _insight_bar(slide, delta_text, Inches(3.05), theme)
    if show_table:
        table_data = [["Metrik", format_month_id(rd.prev_month), format_month_id(rd.curr_month), "Perubahan"],
            ["Revenue", format_rupiah(rd.revenue_prev, abbreviated=abbr), format_rupiah(rd.revenue_curr, abbreviated=abbr), growth_label],
            ["Shipment", format_number(rd.shipments_prev), format_number(rd.shipments_curr), f"{rd.shipments_curr-rd.shipments_prev:+,}".replace(",", ".")],
            ["Customer Aktif", format_number(rd.active_cust_prev), format_number(rd.active_cust_curr), f"{rd.active_cust_curr-rd.active_cust_prev:+,}".replace(",", ".")],
            ["Berat (kg)", format_number(int(rd.weight_prev)), format_number(int(rd.weight_curr)), f"{rd.weight_curr-rd.weight_prev:+,.0f}".replace(",", ".")]]
        _table(slide, Inches(.4), Inches(3.9), SLIDE_W-Inches(.8), Inches(2.35), table_data, col_widths=[1.4, 2.2, 2.2, 1.4], font_size=10, header_color=theme["primary"])
    add_footer(slide, IDX["summary"])

def slide_cumulative(prs, rd, logo_bytes, theme, chart_type, num_fmt, show_table=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Revenue Kumulatif Harian", _subtitle_standard(rd))
    
    chart_h = Inches(3.8) if show_table else Inches(5.0)
    if not rd.daily_curr.empty:
        png = ch.cumulative_chart(rd.daily_curr, chart_type, theme, figsize=(12, 3.8 if show_table else 5))
        add_picture(slide, png, Inches(0.4), Inches(1.5), width=SLIDE_W - Inches(0.8), height=chart_h)
        
        if show_table:
            df = rd.daily_curr.copy()
            df["week"] = pd.cut(df["Date_Only"].apply(lambda d: d.day), bins=[0, 7, 14, 21, 31], labels=["Minggu 1", "Minggu 2", "Minggu 3", "Minggu 4"])
            weekly = df.groupby("week", observed=True).agg(Revenue=("Revenue", "sum"), Cum=("CumulativeRevenue", "last")).reset_index()
            abbr = (num_fmt == "abbr")
            table_data = [["Periode", "Revenue Minggu Ini", "Kumulatif"]]
            for _, row in weekly.iterrows():
                table_data.append([str(row["week"]), format_rupiah(float(row["Revenue"]), abbreviated=abbr), format_rupiah(float(row["Cum"]), abbreviated=abbr)])
            table_data.append(["Total", format_rupiah(rd.revenue_curr, abbreviated=abbr), format_rupiah(rd.revenue_curr, abbreviated=abbr)])
            _table(slide, Inches(0.4), Inches(5.5), SLIDE_W - Inches(0.8), Inches(1.1), table_data, col_widths=[1.5, 2, 2], font_size=9, header_color=theme["primary"])
    add_footer(slide, IDX["cumulative"])

def slide_mom(prs, rd, logo_bytes, theme, chart_type, num_fmt, show_table=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Pertumbuhan Revenue (MoM)", _subtitle_standard(rd))
    
    prev_rev, curr_rev = rd.revenue_prev, rd.revenue_curr
    delta, growth = curr_rev - prev_rev, ((curr_rev - prev_rev) / prev_rev * 100 if prev_rev > 0 else 0.0)
    growth_color = GREEN_UP if delta >= 0 else RED_DOWN
    growth_label = format_pct(growth) if prev_rev > 0 else ("Baru" if curr_rev > 0 else "—")
    abbr = (num_fmt == "abbr")

    card_w, card_h, gap, top_y = Inches(2.95), Inches(1.0), Inches(0.15), Inches(1.5)
    xs = [Inches(0.4) + (card_w + gap) * i for i in range(4)]
    add_kpi_card(slide, xs[0], top_y, card_w, card_h, f"Revenue {format_month_id(rd.prev_month)}", format_rupiah(prev_rev, abbreviated=abbr), value_color=theme["primary"])
    add_kpi_card(slide, xs[1], top_y, card_w, card_h, f"Revenue {format_month_id(rd.curr_month)}", format_rupiah(curr_rev, abbreviated=abbr), value_color=theme["primary"])
    add_kpi_card(slide, xs[2], top_y, card_w, card_h, "Pertumbuhan MoM", growth_label, value_color=growth_color)
    add_kpi_card(slide, xs[3], top_y, card_w, card_h, "Selisih", format_rupiah(delta, abbreviated=abbr), value_color=growth_color)

    chart_w = Inches(7.0) if show_table else SLIDE_W - Inches(0.8)
    if not rd.segment_top_curr.empty:
        png = ch.mom_chart(rd.segment_top_curr, rd.segment_top_prev, format_month_id(rd.curr_month), format_month_id(rd.prev_month), theme, chart_type=chart_type, figsize=(7, 3.2) if show_table else (10, 4.5))
        add_picture(slide, png, Inches(0.4), Inches(2.8), width=chart_w)

        if show_table:
            table_data = [["Segmen", "Prev", "Curr", "Growth"]]
            for seg in ["Cash Basis", "Cashless", "COD Ongkir"]:
                vc = float(rd.segment_top_curr[rd.segment_top_curr["Segment"] == seg]["Revenue"].sum())
                vp = float(rd.segment_top_prev[rd.segment_top_prev["Segment"] == seg]["Revenue"].sum())
                g = f"{(vc - vp) / vp * 100:+.1f}%".replace(".", ",") if vp > 0 else ("Baru" if vc > 0 else "—")
                table_data.append([seg, format_rupiah(vp, abbreviated=abbr), format_rupiah(vc, abbreviated=abbr), g])
            table_data.append(["Total", format_rupiah(prev_rev, abbreviated=abbr), format_rupiah(curr_rev, abbreviated=abbr), growth_label])
            _table(slide, Inches(7.6), Inches(2.8), SLIDE_W - Inches(8.0), Inches(2.0), table_data, col_widths=[1.5, 1.3, 1.3, 0.9], font_size=9, header_color=theme["primary"])
    add_footer(slide, IDX["mom"])

def slide_segment(prs, rd, logo_bytes, theme, num_fmt, chart_type="donut", show_table=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Breakdown Revenue per Segmen", _subtitle_standard(rd))
    
    chart_w = Inches(5.5) if show_table else SLIDE_W - Inches(0.8)
    if not rd.segment_top_curr.empty:
        png = ch.segment_chart(rd.segment_top_curr, theme, chart_type=chart_type, figsize=(5.5, 5.0) if show_table else (10, 5))
        add_picture(slide, png, Inches(0.4), Inches(1.5), width=chart_w)

        if show_table:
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

def slide_productivity(prs, rd, logo_bytes, theme, num_fmt, show_table=True, chart_type="horizontal bar"):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Productivity - KPI Entry per SCO", _subtitle_standard(rd))
    import calendar
    n_days = calendar.monthrange(rd.curr_month.year, rd.curr_month.month)[1]
    abbr = (num_fmt == "abbr")
    add_kpi_card(slide, Inches(.4), Inches(1.35), Inches(3.95), Inches(.95), "Total Entry", format_number(rd.shipments_curr), f"Prev: {format_number(rd.shipments_prev)}", value_color=theme["primary"])
    add_kpi_card(slide, Inches(4.5), Inches(1.35), Inches(3.95), Inches(.95), "Rata-rata Entry/Hari", f"{rd.shipments_curr / n_days:.1f}", f"Basis {n_days} hari kalender", value_color=theme["primary"])
    add_kpi_card(slide, Inches(8.6), Inches(1.35), Inches(3.95), Inches(.95), "SCO Aktif", f"{rd.sco_curr['SCO'].nunique() if not rd.sco_curr.empty else 0}", "SCO dengan transaksi", value_color=theme["primary"])
    merged = pd.DataFrame()
    if not rd.sco_curr.empty:
        merged = rd.sco_curr.merge(rd.sco_prev[["SCO", "Shipments"]].rename(columns={"Shipments":"PrevEntry"}), on="SCO", how="left").fillna({"PrevEntry":0})
        merged["PrevEntry"] = merged["PrevEntry"].astype(int)
        merged["Delta"] = merged["Shipments"] - merged["PrevEntry"]
        merged["EntryPerDay"] = (merged["Shipments"] / n_days).round(1) if n_days else 0
        merged = merged.sort_values("Shipments", ascending=False)
    if chart_type != "none" and not merged.empty:
        png = ch.sco_chart(merged, theme, chart_type=chart_type, figsize=(11, 2.4 if show_table else (11, 4.2)))
        add_picture(slide, png, Inches(.5), Inches(2.45), width=SLIDE_W-Inches(1), height=Inches(2.2 if show_table else 3.8))
    if show_table and not merged.empty:
        table_data = [["SCO", "Entry Prev", "Entry Curr", "Δ", "Revenue Curr", "Entry/Hari"]]
        for _, r in merged.head(10).iterrows():
            table_data.append([str(r["SCO"]), format_number(int(r["PrevEntry"])), format_number(int(r["Shipments"])), f"{int(r['Delta']):+d}", format_rupiah(r["Revenue"], abbreviated=abbr), f"{r['EntryPerDay']:.1f}"])
        table_data.append(["Total", format_number(rd.shipments_prev), format_number(rd.shipments_curr), f"{rd.shipments_curr-rd.shipments_prev:+d}", format_rupiah(rd.revenue_curr, abbreviated=abbr), f"{rd.shipments_curr/n_days:.1f}"])
        _table(slide, Inches(.4), Inches(4.85 if chart_type != "none" else 2.65), SLIDE_W-Inches(.8), Inches(1.65 if chart_type != "none" else 3.6), table_data, col_widths=[1.3,1,1,.7,1.5,1], font_size=9, header_color=theme["primary"])
    elif merged.empty:
        _placeholder_block(slide, "Data SCO belum tersedia", "Periksa kolom SCO pada data sumber.")
    add_footer(slide, IDX["productivity"])

def slide_new_member(prs, rd, logo_bytes, manual_data=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Pencapaian New Member", _subtitle_standard(rd))
    data = manual_data or {}
    curr = int(data.get("current", 0) or 0); prev = int(data.get("previous", 0) or 0)
    delta = curr-prev; growth = (delta/prev*100) if prev else 0
    growth_label = format_pct(growth) if prev else ("Baru" if curr > 0 else "—")
    add_kpi_card(slide, Inches(.6), Inches(1.55), Inches(3.8), Inches(1.25), "New Member Bulan Ini", format_number(curr), f"Periode {format_month_id(rd.curr_month)}", value_color=NAVY)
    add_kpi_card(slide, Inches(4.75), Inches(1.55), Inches(3.8), Inches(1.25), "Bulan Sebelumnya", format_number(prev), format_month_id(rd.prev_month), value_color=NAVY)
    add_kpi_card(slide, Inches(8.9), Inches(1.55), Inches(3.8), Inches(1.25), "Growth", growth_label, f"Selisih {delta:+,}".replace(",", "."), value_color=GREEN_UP if delta >= 0 else RED_DOWN)
    note = str(data.get("note", "")).strip()
    if note: _insight_bar(slide, note, Inches(3.05), THEMES["jne"])
    sco_rows = data.get("sco", []) or []
    if sco_rows:
        table_data=[["SCO", "New Member"]]
        for row in sco_rows:
            if str(row.get("sco", "")).strip(): table_data.append([row.get("sco"), format_number(int(row.get("count",0) or 0))])
        _table(slide, Inches(.6), Inches(3.85 if note else 3.2), SLIDE_W-Inches(1.2), Inches(2.5), table_data, col_widths=[3,1], font_size=10)
    else:
        _placeholder_block(slide, "Breakdown per SCO belum diisi", "Input total New Member dan catatan tetap ditampilkan. Tambahkan rincian per SCO dari panel PPT Report bila tersedia.")
    add_footer(slide, IDX["new_member"])

def _slide_top_customer(prs, rd, logo_bytes, segment: str, page_idx: int, theme, num_fmt, top_n=20, chart_type="none", show_table=True):
    seg_label = "CASH" if segment == "Cash Basis" else "CASHLESS"
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, f"Top {top_n} Customer {seg_label}", _subtitle_standard(rd))
    top = (rd.top_cash if segment == "Cash Basis" else rd.top_cashless)
    top = top.head(top_n).copy() if top is not None and not top.empty else pd.DataFrame()
    if top.empty:
        _placeholder_block(slide, f"Tidak ada data customer {seg_label}", "Data customer pada periode ini belum tersedia.")
    else:
        abbr = (num_fmt == "abbr")
        if chart_type != "none":
            png = ch.customer_chart(top, theme, chart_type=chart_type, figsize=(5.0, 4.6))
            add_picture(slide, png, Inches(.35), Inches(1.55), width=Inches(5.0), height=Inches(4.8))
        if show_table:
            table_data = [["No", "Customer", "Rev Prev", "Rev Curr", "Growth", "Shpmt", "Share"]]
            for _, r in top.iterrows():
                table_data.append([str(int(r["No"])), str(r["Customer"])[:26], format_rupiah(float(r["RevPrev"]), abbreviated=abbr), format_rupiah(float(r["RevCurr"]), abbreviated=abbr), str(r["Growth"]), format_number(int(r["Shipments"])), f"{r['Share']:.1f}%".replace(".", ",")])
            if chart_type == "none":
                _table(slide, Inches(.4), Inches(1.5), SLIDE_W-Inches(.8), Inches(5.55), table_data, col_widths=[.4,2.8,1.2,1.2,.8,.8,.8], font_size=8 if top_n>20 else 9, header_color=theme["primary"])
            else:
                _table(slide, Inches(5.45), Inches(1.5), SLIDE_W-Inches(5.8), Inches(5.55), table_data, col_widths=[.35,2.0,1.0,1.0,.7,.65,.65], font_size=7, header_color=theme["primary"])
    add_footer(slide, page_idx)


def slide_top_cash(prs, rd, logo_bytes, theme, num_fmt, top_n=20, chart_type="none", show_table=True):
    _slide_top_customer(prs, rd, logo_bytes, "Cash Basis", IDX["top_cash"], theme, num_fmt, top_n=top_n, chart_type=chart_type, show_table=show_table)


def slide_top_cashless(prs, rd, logo_bytes, theme, num_fmt, top_n=20, chart_type="none", show_table=True):
    _slide_top_customer(prs, rd, logo_bytes, "Cashless", IDX["top_cashless"], theme, num_fmt, top_n=top_n, chart_type=chart_type, show_table=show_table)

def slide_highlight(prs, rd, logo_bytes, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Highlight", _subtitle_standard(rd))
    cells = [("Total Revenue", format_rupiah(rd.revenue_curr, abbreviated=False), f"{format_number(rd.shipments_curr)} shipment tercatat.")]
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

def slide_problem_solving(prs, rd, logo_bytes, theme, problem_rows=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, WHITE)
    add_header_bar(slide, "Problem Solving & Action Plan", _subtitle_standard(rd))
    rows = problem_rows or []
    table_data = [["No", "Problem", "Data / Fakta", "Akar Masalah", "Action Plan", "PIC / Status"]]
    for i, row in enumerate(rows, 1):
        vals = [row.get("problem", ""), row.get("facts", ""), row.get("cause", ""), row.get("action", ""), f"{row.get('pic','')}\n{row.get('status','')}\n{row.get('due','')}"]
        table_data.append([str(i)] + vals)
    if len(table_data) == 1:
        table_data += [[str(i), "", "", "", "", ""] for i in range(1, 5)]
    _table(slide, Inches(.35), Inches(1.55), SLIDE_W-Inches(.7), Inches(4.95), table_data, col_widths=[.35,1.7,2.0,1.7,2.2,1.2], font_size=8, header_font_size=8, header_color=theme["primary"])
    add_text(slide, Inches(.4), Inches(6.55), SLIDE_W-Inches(.8), Inches(.3), "Fokus: masalah berbasis fakta, tindakan terukur, PIC, dan tenggat penyelesaian.", size=9, italic=True, color=GREY_MUTED)
    add_footer(slide, IDX["problem"])

def slide_closing(prs, rd, logo_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_background(slide, NAVY)
    add_text(slide, Inches(1), Inches(2.5), SLIDE_W - Inches(2), Inches(1.5), "Terima Kasih", size=54, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, Inches(1), Inches(4.1), SLIDE_W - Inches(2), Inches(0.5), "Connecting Happiness", size=16, color=GOLD, align=PP_ALIGN.CENTER, bold=True)
    add_text(slide, Inches(1), Inches(6.2), SLIDE_W - Inches(2), Inches(0.4), f"Laporan Kinerja {format_month_id(rd.curr_month)}  ·  KP Grand Taruma", size=11, color=LIGHT_BLUE, align=PP_ALIGN.CENTER, italic=True)
