from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import io

# WARNA BRAND BARU SESUAI TEMPLATE LO
NAVY = "#1B2A47"
RED = "#D82B2B"
LIGHT_GREY = "#F4F5F7"
WHITE = "#FFFFFF"
BLACK = "#000000"

# Variabel ini dibutuhin sama ppt_charts.py biar gak error
GREY_TEXT = "#666666"
GREY_MUTED = "#999999"
LIGHT_BLUE = "#A0B0C0"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

def rgb(hex_str):
    hex_str = hex_str.lstrip("#")
    return RGBColor.from_string(hex_str)

def format_rupiah(val, abbreviated=False):
    if abbreviated:
        if abs(val) >= 1e9: return f"Rp {val/1e9:.1f} M"
        if abs(val) >= 1e6: return f"Rp {val/1e6:.1f} jt"
        if abs(val) >= 1e3: return f"Rp {val/1e3:.0f} rb"
    return f"Rp {val:,.0f}".replace(",", ".")

def format_number(val):
    return f"{val:,.0f}".replace(",", ".")

def format_pct(val, signed=True):
    if signed:
        return f"{val:+.1f}%".replace(".", ",")
    return f"{val:.1f}%".replace(".", ",")

def format_month_id(p):
    bulan = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
    return f"{bulan[p.month-1]} {p.year}"

def add_background(slide, color_hex):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb(color_hex)
    bg.line.fill.background()
    slide.shapes._spTree.remove(bg._element)
    slide.shapes._spTree.insert(2, bg._element)

def add_rect(slide, left, top, width, height, fill_hex, line_hex=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill_hex)
    if line_hex:
        shape.line.color.rgb = rgb(line_hex)
    else:
        shape.line.fill.background()
    return shape

def add_text(slide, left, top, width, height, text, size=12, bold=False, color=NAVY, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    p.text = text
    for run in p.runs:
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = rgb(color)
        run.font.name = "Arial"
    return tb

def add_header_bar(slide, title, subtitle):
    add_rect(slide, 0, 0, SLIDE_W, Inches(1.1), NAVY)
    add_rect(slide, 0, Inches(1.1), SLIDE_W, Inches(0.05), RED)
    add_text(slide, Inches(0.5), Inches(0.2), SLIDE_W - Inches(1), Inches(0.6), title.upper(), size=20, bold=True, color=WHITE)
    add_text(slide, Inches(0.5), Inches(0.7), SLIDE_W - Inches(1), Inches(0.4), subtitle, size=10, color=WHITE)

def add_footer(slide, page_num):
    add_text(slide, Inches(0.5), SLIDE_H - Inches(0.5), Inches(5), Inches(0.3), "Connecting Happiness", size=10, bold=True, color=NAVY)
    add_text(slide, SLIDE_W - Inches(1.5), SLIDE_H - Inches(0.5), Inches(1), Inches(0.3), str(page_num), size=10, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)

def add_kpi_card(slide, left, top, width, height, label, value, sub=""):
    add_rect(slide, left, top, width, height, WHITE, line_hex="#E0E0E0")
    add_rect(slide, left, top, width, Inches(0.05), RED)
    add_text(slide, left + Inches(0.1), top + Inches(0.15), width - Inches(0.2), Inches(0.3), label.upper(), size=9, bold=True, color=GREY_TEXT)
    add_text(slide, left + Inches(0.1), top + Inches(0.45), width - Inches(0.2), Inches(0.4), value, size=16, bold=True, color=NAVY)
    if sub:
        add_text(slide, left + Inches(0.1), top + Inches(0.85), width - Inches(0.2), Inches(0.3), sub, size=9, color=GREY_TEXT)

def draw_logo_circle(slide, left, top, size, logo_bytes):
    if logo_bytes:
        slide.shapes.add_picture(io.BytesIO(logo_bytes), left, top, size, size)
