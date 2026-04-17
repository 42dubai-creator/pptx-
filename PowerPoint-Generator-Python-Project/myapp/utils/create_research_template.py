"""
Script to create a professional research PowerPoint template.
Run once to generate the template file.
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
import copy
from lxml import etree
import os

# Colors
DARK_NAVY   = RGBColor(0x0A, 0x1F, 0x44)   # deep navy
GOLD        = RGBColor(0xC9, 0xA0, 0x2C)   # academic gold
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY  = RGBColor(0xF2, 0xF4, 0xF8)
MID_GRAY    = RGBColor(0x8A, 0x9B, 0xC0)
ACCENT_BLUE = RGBColor(0x1A, 0x5F, 0x9E)

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)


def set_bg(slide, color: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, color: RGBColor, transparency=0):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height
    )
    shape.line.fill.background()
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = color
    if transparency:
        fill.fore_color.theme_color = None
    return shape


def add_text(slide, text, left, top, width, height,
             font_name="Calibri", font_size=24, bold=False,
             color=WHITE, align=PP_ALIGN.LEFT, italic=False):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def build_template():
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H

    blank = prs.slide_layouts[6]  # completely blank

    # ── Slide 1 : Title slide ──────────────────────────────────────────────
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, DARK_NAVY)

    # left accent bar
    add_rect(s1, Inches(0), Inches(0), Inches(0.35), SLIDE_H, GOLD)

    # top thin line
    add_rect(s1, Inches(0.35), Inches(0), SLIDE_W - Inches(0.35), Inches(0.06), GOLD)

    # bottom bar
    add_rect(s1, Inches(0), SLIDE_H - Inches(1.1), SLIDE_W, Inches(1.1), ACCENT_BLUE)

    # university / institution placeholder
    add_text(s1, "Research Presentation", Inches(1), Inches(0.3),
             Inches(10), Inches(0.5), font_size=11, color=GOLD, italic=True)

    # main title placeholder  (layout idx 0 → title)
    add_text(s1, "Presentation Title", Inches(1), Inches(1.8),
             Inches(11), Inches(1.8), font_name="Calibri Light",
             font_size=40, bold=True, color=WHITE)

    # subtitle / author
    add_text(s1, "Author Name  |  Institution  |  Year",
             Inches(1), Inches(3.8), Inches(10), Inches(0.6),
             font_size=16, color=GOLD)

    # decorative horizontal rule
    add_rect(s1, Inches(1), Inches(4.55), Inches(5), Inches(0.04), GOLD)

    # bottom bar text
    add_text(s1, "Confidential – For Academic Use Only",
             Inches(0.5), SLIDE_H - Inches(0.85), Inches(8), Inches(0.5),
             font_size=10, color=WHITE, italic=True)

    # ── Slide 2 : Content slide ────────────────────────────────────────────
    s2 = prs.slides.add_slide(blank)
    set_bg(s2, DARK_NAVY)

    # left accent bar
    add_rect(s2, Inches(0), Inches(0), Inches(0.35), SLIDE_H, GOLD)

    # header band
    add_rect(s2, Inches(0.35), Inches(0), SLIDE_W - Inches(0.35), Inches(1.25), ACCENT_BLUE)

    # slide title placeholder
    add_text(s2, "Slide Title", Inches(0.6), Inches(0.2),
             Inches(11), Inches(0.9), font_name="Calibri Light",
             font_size=28, bold=True, color=WHITE)

    # gold underline
    add_rect(s2, Inches(0.6), Inches(1.15), Inches(4), Inches(0.05), GOLD)

    # content area placeholder
    add_text(s2, "• Content goes here\n• Second point\n• Third point",
             Inches(0.6), Inches(1.4), Inches(11.8), Inches(5.5),
             font_size=18, color=LIGHT_GRAY)

    # bottom bar
    add_rect(s2, Inches(0), SLIDE_H - Inches(0.45), SLIDE_W, Inches(0.45), ACCENT_BLUE)
    add_text(s2, "Research Presentation",
             Inches(0.5), SLIDE_H - Inches(0.42), Inches(6), Inches(0.38),
             font_size=9, color=GOLD, italic=True)

    out_path = os.path.join(os.path.dirname(__file__),
                            '..', 'static', 'presentations', 'research.pptx')
    prs.save(out_path)
    print(f"Template saved → {out_path}")


if __name__ == "__main__":
    build_template()
