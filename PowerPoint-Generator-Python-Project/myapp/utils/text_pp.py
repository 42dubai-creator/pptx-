import io
import os
import re

import requests
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
from urllib.parse import quote_plus
from dotenv import load_dotenv

# Resolve paths relative to this file so the app works regardless of cwd
_BASE_DIR   = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # myapp/
dir_path    = os.path.join(_BASE_DIR, 'static', 'presentations')
_GEN_DIR    = os.path.join(_BASE_DIR, 'generated')

load_dotenv()
API_KEY = os.getenv('PEXELS_API_KEY')

# ── Color palettes for research template ──────────────────────────────────────
DARK_NAVY   = RGBColor(0x0A, 0x1F, 0x44)
GOLD        = RGBColor(0xC9, 0xA0, 0x2C)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY  = RGBColor(0xF2, 0xF4, 0xF8)
ACCENT_BLUE = RGBColor(0x1A, 0x5F, 0x9E)


def parse_response(response):
    """Parse GPT response into list of {title, content, keyword} dicts."""
    slides = re.split(r'\n{2,}', response.strip())
    slides_content = []
    for slide in slides:
        if not slide.strip():
            continue
        lines = slide.strip().split('\n')

        # Extract title
        title_line = lines[0]
        if ': ' in title_line:
            title = title_line.split(': ', 1)[1].strip()
        else:
            title = title_line.strip()

        # Extract keyword
        keyword = "presentation"
        keyword_idx = None
        for i, line in enumerate(lines):
            if re.match(r'keywords?:', line, re.IGNORECASE):
                keyword_idx = i
                parts = line.split(':', 1)
                if len(parts) > 1 and parts[1].strip():
                    keyword = parts[1].strip()
                elif i + 1 < len(lines):
                    keyword = lines[i + 1].strip()
                break

        # Extract content (everything between title and keyword line)
        content_lines = []
        for i, line in enumerate(lines[1:], start=1):
            if keyword_idx is not None and i >= keyword_idx:
                break
            if re.match(r'content:', line, re.IGNORECASE):
                continue
            if line.strip():
                content_lines.append(line.strip())
        content = '\n'.join(content_lines)

        if title:
            slides_content.append({'title': title, 'content': content, 'keyword': keyword})

    return slides_content


def search_pexels_images(keyword):
    if not API_KEY:
        return None
    query = quote_plus(keyword.lower())
    url = f'https://api.pexels.com/v1/search?query={query}&per_page=1'
    headers = {'Authorization': API_KEY}
    try:
        response = requests.get(url, headers=headers, timeout=10)
        data = response.json()
        if data.get('photos'):
            return data['photos'][0]['src']['medium']
    except Exception:
        pass
    return None


def delete_first_two_slides(presentation):
    for slide_id in [1, 0]:
        if slide_id < len(presentation.slides):
            xml_slides = presentation.slides._sldIdLst
            slides = list(xml_slides)
            xml_slides.remove(slides[slide_id])


# ── Research template helpers ─────────────────────────────────────────────────

def _add_rect(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.line.fill.background()
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    return shape


def _add_text_box(slide, text, left, top, width, height,
                  font_name="Calibri", font_size=18, bold=False,
                  color=WHITE, italic=False, word_wrap=True):
    from pptx.enum.text import PP_ALIGN
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = word_wrap
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def _build_research_slide(prs, title_text, content_text, slide_num, total):
    """Add a single content slide using the research visual style."""
    from pptx.util import Inches as I
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)

    W = prs.slide_width
    H = prs.slide_height

    # Background
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = DARK_NAVY

    # Left accent bar
    _add_rect(slide, I(0), I(0), I(0.35), H, GOLD)

    # Header band
    _add_rect(slide, I(0.35), I(0), W - I(0.35), I(1.25), ACCENT_BLUE)

    # Slide title
    _add_text_box(slide, title_text, I(0.6), I(0.18),
                  I(11.5), I(0.9), font_name="Calibri Light",
                  font_size=26, bold=True, color=WHITE)

    # Gold underline
    _add_rect(slide, I(0.6), I(1.15), I(4.5), I(0.05), GOLD)

    # Content
    _add_text_box(slide, content_text, I(0.6), I(1.35),
                  I(11.8), I(5.6), font_size=17, color=LIGHT_GRAY)

    # Bottom bar
    _add_rect(slide, I(0), H - I(0.45), W, I(0.45), ACCENT_BLUE)

    # Slide number
    _add_text_box(slide, f"{slide_num} / {total}",
                  W - I(1.5), H - I(0.42), I(1.3), I(0.38),
                  font_size=9, color=GOLD)

    return slide


def _build_research_title_slide(prs, presentation_title, presenter_name):
    from pptx.util import Inches as I
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)

    W = prs.slide_width
    H = prs.slide_height

    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = DARK_NAVY

    _add_rect(slide, I(0), I(0), I(0.35), H, GOLD)
    _add_rect(slide, I(0.35), I(0), W - I(0.35), I(0.06), GOLD)
    _add_rect(slide, I(0), H - I(1.1), W, I(1.1), ACCENT_BLUE)

    _add_text_box(slide, "Research Presentation",
                  I(1), I(0.3), I(10), I(0.5),
                  font_size=11, color=GOLD, italic=True)

    _add_text_box(slide, presentation_title,
                  I(1), I(1.8), I(11), I(1.8),
                  font_name="Calibri Light", font_size=38,
                  bold=True, color=WHITE)

    _add_text_box(slide, presenter_name,
                  I(1), I(3.8), I(10), I(0.6),
                  font_size=16, color=GOLD)

    _add_rect(slide, I(1), I(4.55), I(5), I(0.04), GOLD)

    _add_text_box(slide, "Academic Research Presentation",
                  I(0.5), H - I(0.85), I(8), I(0.5),
                  font_size=10, color=WHITE, italic=True)

    return slide


# ── Main create_ppt function ──────────────────────────────────────────────────

def create_ppt(slides_content, template_choice, presentation_title,
               presenter_name, insert_image):

    if template_choice == 'research':
        _create_research_ppt(slides_content, presentation_title,
                             presenter_name, insert_image)
        return

    if template_choice == 'minimal_white':
        _create_minimal_ppt(slides_content, presentation_title,
                            presenter_name, insert_image)
        return

    # ── Original templates (simple / bright_modern / dark_modern) ────────────
    template_path = os.path.join(dir_path, f"{template_choice}.pptx")
    prs = Presentation(template_path)

    title_slide_layout = prs.slide_layouts[0]
    content_slide_layout = prs.slide_layouts[1]

    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    title.text = presentation_title
    subtitle = slide.placeholders[1]
    subtitle.text = f"Presented by {presenter_name}"

    if template_choice == 'dark_modern':
        for para in title.text_frame.paragraphs:
            for run in para.runs:
                run.font.name = 'Times New Roman'
                run.font.color.rgb = RGBColor(255, 165, 0)
    elif template_choice == 'bright_modern':
        for para in title.text_frame.paragraphs:
            for run in para.runs:
                run.font.name = 'Arial'
                run.font.color.rgb = RGBColor(255, 20, 147)

    for slide_content in slides_content:
        slide = prs.slides.add_slide(content_slide_layout)
        for ph in slide.placeholders:
            if ph.placeholder_format.type == 1:
                ph.text = slide_content['title']
                if template_choice == 'dark_modern':
                    for para in ph.text_frame.paragraphs:
                        for run in para.runs:
                            run.font.name = 'Times New Roman'
                            run.font.color.rgb = RGBColor(255, 165, 0)
            elif ph.placeholder_format.type == 7:
                ph.text = slide_content['content']
                if template_choice == 'dark_modern':
                    for para in ph.text_frame.paragraphs:
                        for run in para.runs:
                            run.font.name = 'Times New Roman'
                            run.font.color.rgb = RGBColor(255, 255, 255)

        if insert_image:
            image_url = search_pexels_images(slide_content['keyword'])
            if image_url:
                image_data = requests.get(image_url).content
                image_stream = io.BytesIO(image_data)
                slide_width = Inches(20)
                slide_height = Inches(15)
                image_width = Inches(8)
                image_height = Inches(5)
                left = slide_width - image_width
                top = slide_height - image_height - Inches(4)
                slide.shapes.add_picture(image_stream, left, top,
                                         width=image_width, height=image_height)

    # Credits slide
    slide = prs.slides.add_slide(content_slide_layout)
    _set_credits_slide(slide, template_choice)

    delete_first_two_slides(prs)
    os.makedirs(_GEN_DIR, exist_ok=True)
    prs.save(os.path.join(_GEN_DIR, 'generated_presentation.pptx'))


def _create_research_ppt(slides_content, presentation_title,
                         presenter_name, insert_image):
    from pptx.util import Inches as I
    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)

    total = len(slides_content) + 1  # +1 for title

    _build_research_title_slide(prs, presentation_title, presenter_name)

    for idx, sc in enumerate(slides_content, start=1):
        content_text = sc['content']
        slide = _build_research_slide(prs, sc['title'], content_text, idx, total)

        if insert_image:
            image_url = search_pexels_images(sc['keyword'])
            if image_url:
                try:
                    image_data = requests.get(image_url, timeout=10).content
                    image_stream = io.BytesIO(image_data)
                    slide.shapes.add_picture(
                        image_stream,
                        I(9.5), I(1.4), I(3.5), I(4.5)
                    )
                except Exception:
                    pass

    # References / Thank you slide
    ref_slide = _build_research_slide(
        prs, "References & Acknowledgements",
        "• Images sourced from Pexels (pexels.com)\n"
        "• Generated with AI-powered Research Presentation Tool",
        total, total
    )

    prs.save(os.path.join(_GEN_DIR, 'generated_presentation.pptx'))


def _set_credits_slide(slide, template_choice):
    for ph in slide.placeholders:
        if ph.placeholder_format.type == 1:
            ph.text = "Credits"
            if template_choice == 'dark_modern':
                for para in ph.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.color.rgb = RGBColor(255, 165, 0)
            elif template_choice == 'bright_modern':
                for para in ph.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.name = 'Arial'
                        run.font.color.rgb = RGBColor(255, 20, 147)
        elif ph.placeholder_format.type == 7:
            ph.text = "Images provided by Pexels: https://www.pexels.com"
            if template_choice == 'dark_modern':
                for para in ph.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.color.rgb = RGBColor(255, 255, 255)


# ── Minimal White template ────────────────────────────────────────────────────
_MW_DEEP_BLUE  = RGBColor(0x1B, 0x2A, 0x4A)
_MW_TEAL       = RGBColor(0x00, 0x8B, 0x8B)
_MW_WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
_MW_LIGHT      = RGBColor(0xF7, 0xF9, 0xFC)
_MW_DARK_TEXT  = RGBColor(0x1B, 0x2A, 0x4A)
_MW_GRAY_TEXT  = RGBColor(0x55, 0x65, 0x7A)


def _build_minimal_title_slide(prs, presentation_title, presenter_name):
    from pptx.util import Inches as I
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    W, H = prs.slide_width, prs.slide_height

    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = _MW_WHITE

    # Left deep-blue panel
    _add_rect(slide, I(0), I(0), I(5.2), H, _MW_DEEP_BLUE)
    # Teal accent strip
    _add_rect(slide, I(5.2), I(0), I(0.12), H, _MW_TEAL)

    # Title on left panel
    _add_text_box(slide, presentation_title,
                  I(0.4), I(1.5), I(4.5), I(3.5),
                  font_name="Calibri Light", font_size=32,
                  bold=True, color=_MW_WHITE)

    # Teal underline
    _add_rect(slide, I(0.4), I(5.2), I(3.5), I(0.07), _MW_TEAL)

    # Author on left panel
    _add_text_box(slide, presenter_name,
                  I(0.4), I(5.4), I(4.5), I(0.6),
                  font_size=14, color=_MW_TEAL)

    # Right side label
    _add_text_box(slide, "RESEARCH PRESENTATION",
                  I(5.6), I(0.4), I(7.5), I(0.5),
                  font_size=10, color=_MW_GRAY_TEXT, italic=True)

    # Decorative circles on right
    _add_rect(slide, I(10.5), I(1.5), I(2.5), I(2.5), _MW_LIGHT)
    _add_rect(slide, I(11.0), I(2.0), I(1.5), I(1.5), RGBColor(0xE0, 0xEA, 0xF6))

    return slide


def _build_minimal_content_slide(prs, title_text, content_text, slide_num, total):
    from pptx.util import Inches as I
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    W, H = prs.slide_width, prs.slide_height

    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = _MW_WHITE

    # Top header bar
    _add_rect(slide, I(0), I(0), W, I(1.1), _MW_DEEP_BLUE)
    # Teal left accent
    _add_rect(slide, I(0), I(0), I(0.12), H, _MW_TEAL)

    # Title in header
    _add_text_box(slide, title_text,
                  I(0.3), I(0.12), I(11.5), I(0.85),
                  font_name="Calibri Light", font_size=24,
                  bold=True, color=_MW_WHITE)

    # Teal underline below header
    _add_rect(slide, I(0.12), I(1.1), I(5), I(0.05), _MW_TEAL)

    # Content area
    _add_text_box(slide, content_text,
                  I(0.3), I(1.25), I(12.8), I(5.8),
                  font_size=16, color=_MW_DARK_TEXT)

    # Bottom bar
    _add_rect(slide, I(0), H - I(0.4), W, I(0.4), _MW_LIGHT)
    _add_text_box(slide, f"Slide {slide_num} of {total}",
                  W - I(1.8), H - I(0.38), I(1.6), I(0.35),
                  font_size=9, color=_MW_GRAY_TEXT)

    return slide


def _create_minimal_ppt(slides_content, presentation_title, presenter_name, insert_image):
    from pptx.util import Inches as I
    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)

    total = len(slides_content) + 1

    _build_minimal_title_slide(prs, presentation_title, presenter_name)

    for idx, sc in enumerate(slides_content, start=1):
        slide = _build_minimal_content_slide(prs, sc['title'], sc['content'], idx, total)
        if insert_image:
            image_url = search_pexels_images(sc['keyword'])
            if image_url:
                try:
                    image_data = requests.get(image_url, timeout=10).content
                    image_stream = io.BytesIO(image_data)
                    slide.shapes.add_picture(image_stream, I(9.5), I(1.3), I(3.5), I(4.5))
                except Exception:
                    pass

    _build_minimal_content_slide(
        prs, "Thank You",
        "• Questions & Discussion\n• Contact: " + presenter_name,
        total, total
    )

    os.makedirs(_GEN_DIR, exist_ok=True)
    prs.save(os.path.join(_GEN_DIR, 'generated_presentation.pptx'))
