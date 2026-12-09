"""Konstanta brand JNE + primitive shapes untuk PPT."""
import io
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ===== DIMENSI 16:9 =====
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

# ===== WARNA JNE =====
NAVY        = "#1B3B6F"
NAVY_DARK   = "#0F2A54"
NAVY_LIGHT  = "#E8EDF5"
RED         = "#E31E24"
GOLD        = "#F0B41F"
WHITE       = "#FFFFFF"
BLACK       = "#000000"
GREY_TEXT   = "#4B5563"
GREY_LIGHT  = "#F3F4F6"
GREY_MUTED  = "#9CA3AF"
LIGHT_BLUE  = "#B8C8E0"
GREEN_UP    = "#16A34A"
RED_DOWN    = "#DC2626"

# ===== FONT =====
FONT_TITLE = "Calibri"
FONT_BODY  = "Calibri"

# ===== BULAN INDONESIA =====
MONTHS_ID = [
    "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember"
]


def rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def format_month_id(period) -> str:
    """pd.Period → 'November 2026'."""
    return f"{MONTHS_ID[period.month - 1]} {period.year}"


def format_rupiah(val: float, abbreviated: bool = True) -> str:
    if abbreviated:
        if abs(val) >= 1_000_000_000:
            return f"Rp {val/1_000_000_000:.1f} M"
        if abs(val) >= 1_000_000:
            return f"Rp {val/1_000_000:.2f} jt".replace(".", ",")
        if abs(val) >= 1_000:
            return f"Rp {val/1_000:.0f} rb"
        return f"Rp {val:.0f}"
    return f"Rp {val:,.0f}".replace(",", ".")


def format_number(val: int) -> str:
    return f"{int(val):,}".replace(",", ".")


def format_pct(val: float, signed: bool = True) -> str:
    if signed:
        return f"{val:+.1f}%".replace(".", ",")
    return f"{val:.1f}%".replace(".", ",")


# ===== PRIMITIVES =====

def add_background(slide, color: str = WHITE):
    """Full-bleed solid background."""
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb(color)
    bg.line.fill.background()
    # Bring to back
    sp_tree = slide.shapes._spTree
    sp_tree.remove(bg._element)
    sp_tree.insert(2, bg._element)
    return bg


def add_rect(slide, left, top, width, height, color: str, line_color: str = None):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(color)
    if line_color:
        shp.line.color.rgb = rgb(line_color)
        shp.line.width = Pt(1)
    else:
        shp.line.fill.background()
    return shp


def add_rounded_rect(slide, left, top, width, height, color: str,
                     line_color: str = None, radius: float = 0.08):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(color)
    if line_color:
        shp.line.color.rgb = rgb(line_color)
        shp.line.width = Pt(1)
    else:
        shp.line.fill.background()
    try:
        shp.adjustments[0] = radius
    except Exception:
        pass
    return shp


def add_text(slide, left, top, width, height, text: str,
             size: int = 12, bold: bool = False, color: str = BLACK,
             align=PP_ALIGN.LEFT, font: str = FONT_BODY,
             anchor=MSO_ANCHOR.TOP, italic: bool = False):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    try:
        tf.vertical_anchor = anchor
    except Exception:
        pass
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = font
    run.font.color.rgb = rgb(color)
    return tb


def add_text_multiline(slide, left, top, width, height, lines: list,
                       size: int = 11, color: str = BLACK,
                       line_spacing: float = 1.15, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.color.rgb = rgb(color)
        run.font.name = FONT_BODY
    return tb


def add_picture(slide, png_bytes: bytes, left, top, width=None, height=None):
    return slide.shapes.add_picture(io.BytesIO(png_bytes), left, top, width=width, height=height)


# ===== HEADER & FOOTER =====

def add_header_bar(slide, title: str, subtitle: str = None):
    """Standard navy header + subtitle below."""
    # Navy bar
    bar_h = Inches(0.85)
    add_rect(slide, 0, 0, SLIDE_W, bar_h, NAVY)
    # Red accent stripe
    add_rect(slide, 0, bar_h, SLIDE_W, Inches(0.04), RED)
    # Title
    add_text(slide, Inches(0.4), Inches(0.1), Inches(12.5), Inches(0.7),
             title.upper(), size=20, bold=True, color=WHITE,
             anchor=MSO_ANCHOR.MIDDLE)
    # Subtitle
    if subtitle:
        add_text(slide, Inches(0.4), Inches(0.95), Inches(12.5), Inches(0.3),
                 subtitle, size=10, bold=False, color=NAVY, italic=True)


def add_footer(slide, page_num: int):
    """Footer with 'Connecting Happiness' + page number."""
    bar_h = Inches(0.35)
    bar_top = SLIDE_H - bar_h
    add_rect(slide, 0, bar_top, SLIDE_W, bar_h, NAVY)
    add_text(slide, Inches(0.4), bar_top + Inches(0.05), Inches(6), Inches(0.28),
             "Connecting Happiness", size=10, bold=True, color=WHITE,
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, SLIDE_W - Inches(1.2), bar_top + Inches(0.05), Inches(0.8), Inches(0.28),
             f"{page_num:02d}", size=11, bold=True, color=WHITE,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


def add_kpi_card(slide, left, top, width, height, label: str, value: str,
                 sub: str = None, value_color: str = NAVY):
    """Card with label above, big value, optional sub below."""
    add_rounded_rect(slide, left, top, width, height, WHITE, NAVY_LIGHT, radius=0.1)
    # Left accent bar
    add_rect(slide, left, top, Inches(0.06), height, NAVY)
    # Label
    add_text(slide, left + Inches(0.15), top + Inches(0.1),
             width - Inches(0.25), Inches(0.3),
             label.upper(), size=9, bold=True, color=GREY_TEXT)
    # Value
    add_text(slide, left + Inches(0.15), top + Inches(0.4),
             width - Inches(0.25), Inches(0.5),
             value, size=18, bold=True, color=value_color)
    # Sub
    if sub:
        add_text(slide, left + Inches(0.15), top + height - Inches(0.35),
                 width - Inches(0.25), Inches(0.3),
                 sub, size=9, color=GREY_MUTED)


# ===== LOGO EXTRACTION =====

def load_jne_logo() -> bytes | None:
    """Extract JNE logo from template_laporan.pptx if available."""
    try:
        for path in ("template_laporan.pptx", "assets/jne_logo.png"):
            if not os.path.exists(path):
                continue
            if path.endswith(".png"):
                with open(path, "rb") as f:
                    return f.read()
            prs = Presentation(path)
            for slide in prs.slides:
                for shape in slide.shapes:
                    if shape.shape_type == 13:  # PICTURE
                        try:
                            return shape.image.blob
                        except Exception:
                            continue
        return None
    except Exception:
        return None


def draw_logo_circle(slide, left, top, size, logo_bytes: bytes | None = None):
    """Circle with logo image or fallback 'JNE EXPRESS' text."""
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, size, size)
    circle.fill.solid()
    circle.fill.fore_color.rgb = rgb(WHITE)
    circle.line.color.rgb = rgb(RED)
    circle.line.width = Pt(3)

    if logo_bytes:
        try:
            padding = Inches(0.1)
            slide.shapes.add_picture(
                io.BytesIO(logo_bytes),
                left + padding, top + padding,
                width=size - padding * 2, height=size - padding * 2,
            )
            return
        except Exception:
            pass

    # Fallback text
    tf = circle.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = "JNE"
    run.font.size = Pt(int(size.inches * 18))
    run.font.bold = True
    run.font.color.rgb = rgb(RED)
    run.font.name = FONT_TITLE

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    run2 = p2.add_run()
    run2.text = "EXPRESS"
    run2.font.size = Pt(int(size.inches * 7))
    run2.font.bold = True
    run2.font.color.rgb = rgb(NAVY)
    run2.font.name = FONT_TITLE
