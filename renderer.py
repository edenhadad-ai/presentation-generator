"""
Renderer — converts SlideSpec objects into a pixel-accurate .pptx file.

Coordinates: all positions are in EMU, derived from the design_system constants.
The renderer is purely deterministic — no randomness, no AI calls.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Optional

from lxml import etree
from pptx import Presentation
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE, MSO_ANCHOR
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Pt, Emu

import design_system as DS
from design_system import px
from schemas import CardSpec, LayoutType, PresentationSpec, SlideSpec


# ─────────────────────────────────────────────────────────────────────────────
# Low-level helpers
# ─────────────────────────────────────────────────────────────────────────────

def _remove_border(shape) -> None:
    """Remove the border/outline from any shape."""
    sp = shape._element
    spPr = sp.find(qn("a:spPr"))
    if spPr is None:
        spPr = sp.spPr

    # Remove any existing ln element
    for ln in spPr.findall(qn("a:ln")):
        spPr.remove(ln)

    # Insert a:ln with a:noFill — no border
    ln_xml = (
        '<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        "<a:noFill/>"
        "</a:ln>"
    )
    spPr.append(parse_xml(ln_xml))


def _set_rounded_rect_radius(shape, radius_px: float) -> None:
    """
    Set the corner radius of a rounded-rectangle shape.
    radius_px: desired radius in pixels.
    adj = radius / (min_dimension_px / 2)  clamped to [0, 0.5]
    """
    w_px = shape.width  / DS.EMU_PER_PX
    h_px = shape.height / DS.EMU_PER_PX
    min_dim = min(w_px, h_px)
    adj = min(radius_px / (min_dim / 2), 0.5)
    shape.adjustments[0] = adj


def _add_image_with_radius(slide, image_path: str,
                           left: int, top: int, width: int, height: int,
                           radius_px: float = DS.IMAGE_RADIUS_PX):
    """Add a picture clipped to a rounded rectangle."""
    pic = slide.shapes.add_picture(image_path, left, top, width, height)

    # Clip picture to rounded rectangle by replacing geometry in spPr
    spPr = pic._element.find(qn("p:spPr"))
    if spPr is None:
        # Pictures use pic:spPr
        spPr = pic._element.find(qn("pic:spPr"))

    # Compute adj value: radius / (min_dim_px / 2) * 50000 (OOXML units)
    min_dim_px = min(width / DS.EMU_PER_PX, height / DS.EMU_PER_PX)
    adj_val = int(min(radius_px / (min_dim_px / 2), 0.5) * 100000)

    # Remove any existing prstGeom
    for geom in spPr.findall(qn("a:prstGeom")):
        spPr.remove(geom)

    geom_xml = (
        '<a:prstGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        f' prst="roundRect">'
        f'<a:avLst><a:gd name="adj" fmla="val {adj_val}"/></a:avLst>'
        "</a:prstGeom>"
    )
    spPr.insert(0, parse_xml(geom_xml))
    return pic


def _add_image_placeholder(slide, left: int, top: int, width: int, height: int,
                            label: str = "Image") -> None:
    """Gray rectangle shown when no image file is available."""
    shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    _set_rounded_rect_radius(shape, DS.IMAGE_RADIUS_PX)
    _remove_border(shape)
    shape.fill.solid()
    shape.fill.fore_color.rgb = DS.COLOR_GRAY_LIGHT

    tf = shape.text_frame
    tf.auto_size = None
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = label
    run.font.name = DS.FONT_BODY
    run.font.size = DS.BODY_SIZE
    run.font.color.rgb = DS.COLOR_BLACK


# ─────────────────────────────────────────────────────────────────────────────
# Text helpers
# ─────────────────────────────────────────────────────────────────────────────

def _add_text_box(
    slide,
    text: str,
    left: int,
    top: int,
    width: int,
    height: int,
    font_name: str = DS.FONT_BODY,
    font_size: Pt = DS.BODY_SIZE,
    bold: bool = False,
    color=None,
    alignment: PP_ALIGN = PP_ALIGN.LEFT,
    line_spacing: float = DS.BODY_LINE_SPACING,
    char_spacing: Optional[int] = None,
    all_caps: bool = False,
):
    """
    Add a text box and return the shape.
    char_spacing: in 100ths of a point (e.g. 128 = 1.28 pt extra spacing).
    """
    color = color or DS.COLOR_BLACK
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None

    p = tf.paragraphs[0]
    p.alignment = alignment
    if line_spacing:
        p.line_spacing = line_spacing

    run = p.add_run()
    run.text = text.upper() if all_caps else text

    font = run.font
    font.name = font_name
    font.size = font_size
    font.bold = bold
    font.color.rgb = color

    if char_spacing is not None:
        rPr = run._r.get_or_add_rPr()
        rPr.set("spc", str(char_spacing))

    return txBox


def _add_micro_label(slide, text: str, left: int, top: int, width: int) -> int:
    """Render a micro label (ALL CAPS overline). Returns the bottom y."""
    box = _add_text_box(
        slide, text,
        left=left, top=top, width=width, height=px(30),
        font_name=DS.FONT_MICRO,
        font_size=DS.MICRO_SIZE,
        all_caps=True,
        char_spacing=DS.MICRO_CHAR_SPACING,
        line_spacing=1.0,
    )
    return top + px(30)


def _add_h1(slide, text: str, left: int, top: int, width: int,
             height: int = px(160)) -> int:
    """Render an H1 heading. Returns the bottom y."""
    box = _add_text_box(
        slide, text,
        left=left, top=top, width=width, height=height,
        font_name=DS.FONT_H1,
        font_size=DS.H1_SIZE,
        line_spacing=DS.H1_LINE_SPACING,
    )
    return top + height


def _add_h2(slide, text: str, left: int, top: int, width: int,
             height: int = px(80)) -> int:
    """Render an H2 heading. Returns the bottom y."""
    box = _add_text_box(
        slide, text,
        left=left, top=top, width=width, height=height,
        font_name=DS.FONT_H2,
        font_size=DS.H2_SIZE,
        line_spacing=DS.H2_LINE_SPACING,
    )
    return top + height


def _add_body(slide, text: str, left: int, top: int, width: int,
              height: int = px(200)) -> int:
    """Render body text. Returns the bottom y."""
    box = _add_text_box(
        slide, text,
        left=left, top=top, width=width, height=height,
        font_name=DS.FONT_BODY,
        font_size=DS.BODY_SIZE,
        line_spacing=DS.BODY_LINE_SPACING,
    )
    return top + height


def _add_bullet_list(slide, bullets: list[str],
                     left: int, top: int, width: int) -> int:
    """
    Render a checkmark bullet list.
    Each item: thin ✓ + text, one text box per item.
    Returns the bottom y of the last item.
    """
    y = top
    checkmark = "\u2713"   # ✓  thin checkmark

    for bullet in bullets:
        line_height = px(40)

        # Checkmark glyph
        ck_box = _add_text_box(
            slide, checkmark,
            left=left, top=y, width=px(36), height=line_height,
            font_name=DS.FONT_BODY,
            font_size=DS.BODY_SIZE,
            line_spacing=1.4,
        )

        # Bullet text
        _add_text_box(
            slide, bullet,
            left=left + px(44), top=y,
            width=width - px(44), height=line_height,
            font_name=DS.FONT_BODY,
            font_size=DS.BODY_SIZE,
            line_spacing=1.4,
        )

        y += line_height + DS.SPACING_BULLET_LINES

    return y


# ─────────────────────────────────────────────────────────────────────────────
# Card helper
# ─────────────────────────────────────────────────────────────────────────────

def _add_card(slide, spec: CardSpec,
              left: int, top: int, width: int, height: int) -> None:
    """
    Render a single card:
      - Rounded white rectangle, no border, no shadow
      - Icon placeholder top-left (40px from edges)
      - Heading + body anchored toward lower two-thirds
    """
    # Card background
    card_shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    _set_rounded_rect_radius(card_shape, DS.CARD_RADIUS_PX)
    _remove_border(card_shape)
    card_shape.fill.solid()
    card_shape.fill.fore_color.rgb = DS.CARD_FILL

    # Icon placeholder (thin outlined square as stand-in)
    icon_left = left + DS.CARD_ICON_LEFT
    icon_top  = top  + DS.CARD_ICON_TOP
    icon_box  = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        icon_left, icon_top, DS.CARD_ICON_SIZE, DS.CARD_ICON_SIZE,
    )
    icon_box.fill.background()       # transparent fill
    icon_box.line.color.rgb = DS.COLOR_BLACK
    icon_box.line.width = Pt(1.5)
    # Shrink radius so icon frame is nearly square
    _set_rounded_rect_radius(icon_box, 4)

    # Icon label (tiny text inside frame)
    _add_text_box(
        slide, spec.icon_label[:3].upper(),
        left=icon_left, top=icon_top,
        width=DS.CARD_ICON_SIZE, height=DS.CARD_ICON_SIZE,
        font_size=Pt(8), alignment=PP_ALIGN.CENTER, line_spacing=1.0,
    )

    # Text area starts after the icon + minimum 120px vertical space
    text_top = top + DS.CARD_PADDING + DS.CARD_ICON_SIZE + px(80)
    text_left = left + DS.CARD_PADDING
    text_width = width - DS.CARD_PADDING * 2
    remaining_height = (top + height) - text_top - DS.CARD_PADDING

    # Card heading
    heading_height = px(50)
    _add_text_box(
        slide, spec.heading,
        left=text_left, top=text_top,
        width=text_width, height=heading_height,
        font_name=DS.FONT_H2,
        font_size=Pt(22),
        line_spacing=1.2,
    )

    # Card body
    body_top = text_top + heading_height + px(12)
    body_height = remaining_height - heading_height - px(12)
    _add_text_box(
        slide, spec.body,
        left=text_left, top=body_top,
        width=text_width, height=max(body_height, px(80)),
        font_name=DS.FONT_BODY,
        font_size=Pt(18),
        line_spacing=1.4,
    )


# ─────────────────────────────────────────────────────────────────────────────
# Background & logo
# ─────────────────────────────────────────────────────────────────────────────

def _set_background(slide, background: str) -> None:
    xml_str = DS.BACKGROUND_XML.get(background, DS.BG_GRADIENT_XML)
    cSld = slide._element.find(qn("p:cSld"))

    # Remove existing bg element if present
    for existing in cSld.findall(qn("p:bg")):
        cSld.remove(existing)

    spTree = cSld.find(qn("p:spTree"))
    idx = list(cSld).index(spTree)
    cSld.insert(idx, parse_xml(xml_str))


def _add_logo(slide, logo_path: Optional[str]) -> None:
    """Place the logo at its fixed position outside the content grid."""
    if logo_path and Path(logo_path).exists():
        slide.shapes.add_picture(
            logo_path,
            DS.LOGO_LEFT, DS.LOGO_TOP,
            DS.LOGO_WIDTH,
        )
    else:
        # Placeholder: wordmark text
        _add_text_box(
            slide, "LOGO",
            left=DS.LOGO_LEFT, top=DS.LOGO_TOP,
            width=DS.LOGO_WIDTH, height=px(40),
            font_name=DS.FONT_H2,
            font_size=Pt(18),
            bold=True,
            line_spacing=1.0,
        )


def _add_notes(slide, notes: str) -> None:
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = notes


# ─────────────────────────────────────────────────────────────────────────────
# Layout renderers
# ─────────────────────────────────────────────────────────────────────────────

def _render_title(slide, spec: SlideSpec) -> None:
    """
    Title / hero slide.
    Vertical center of content area holds the H1.
    Optional micro label above, body below.
    """
    # Vertically center the text block in the content area
    text_block_height = px(200)
    y = DS.CONTENT_TOP + (DS.CONTENT_HEIGHT - text_block_height) // 2

    if spec.micro_label:
        y = _add_micro_label(slide, spec.micro_label,
                              DS.CONTENT_LEFT, y, DS.CONTENT_WIDTH)
        y += DS.SPACING_MICRO_TO_HEADING

    y = _add_h1(slide, spec.heading,
                left=DS.CONTENT_LEFT, top=y,
                width=DS.CONTENT_WIDTH, height=px(140))
    y += DS.SPACING_H1_TO_BODY

    if spec.subheading:
        y = _add_h2(slide, spec.subheading,
                    left=DS.CONTENT_LEFT, top=y,
                    width=DS.CONTENT_WIDTH)
        y += DS.SPACING_H2_TO_BODY

    if spec.body:
        _add_body(slide, spec.body,
                  left=DS.CONTENT_LEFT, top=y,
                  width=px(900))   # constrain width for readability


def _render_section_header(slide, spec: SlideSpec) -> None:
    """
    Chapter-divider slide. H1 centered horizontally in the content area,
    placed in the upper-middle vertical zone.
    """
    y = DS.CONTENT_TOP + px(120)

    if spec.micro_label:
        y = _add_micro_label(slide, spec.micro_label,
                              DS.CONTENT_LEFT, y, DS.CONTENT_WIDTH)
        y += DS.SPACING_MICRO_TO_HEADING

    y = _add_h1(slide, spec.heading,
                left=DS.CONTENT_LEFT, top=y,
                width=DS.CONTENT_WIDTH, height=px(140))

    if spec.body:
        y += DS.SPACING_H1_TO_BODY
        _add_body(slide, spec.body,
                  left=DS.CONTENT_LEFT, top=y,
                  width=px(800))


def _render_bullet_list(slide, spec: SlideSpec) -> None:
    """H2 heading + checkmark bullet list."""
    y = DS.CONTENT_TOP

    if spec.micro_label:
        y = _add_micro_label(slide, spec.micro_label,
                              DS.CONTENT_LEFT, y, DS.CONTENT_WIDTH)
        y += DS.SPACING_MICRO_TO_HEADING

    y = _add_h2(slide, spec.heading,
                left=DS.CONTENT_LEFT, top=y, width=DS.CONTENT_WIDTH)
    y += DS.SPACING_H2_TO_BODY

    if spec.body:
        y = _add_body(slide, spec.body,
                      left=DS.CONTENT_LEFT, top=y,
                      width=DS.CONTENT_WIDTH, height=px(60))
        y += px(24)

    bullets = spec.bullet_points or []
    _add_bullet_list(slide, bullets,
                     left=DS.CONTENT_LEFT, top=y,
                     width=DS.CONTENT_WIDTH)


def _render_three_cards(slide, spec: SlideSpec) -> None:
    """H2 heading + three equal cards in a row."""
    y = DS.CONTENT_TOP

    if spec.micro_label:
        y = _add_micro_label(slide, spec.micro_label,
                              DS.CONTENT_LEFT, y, DS.CONTENT_WIDTH)
        y += DS.SPACING_MICRO_TO_HEADING

    y = _add_h2(slide, spec.heading,
                left=DS.CONTENT_LEFT, top=y, width=DS.CONTENT_WIDTH)
    y += DS.SPACING_HEADING_TO_CARDS

    cards = (spec.cards or [])[:3]
    n = max(len(cards), 1)
    total_gap = DS.CARD_GAP * (n - 1)
    card_width = (DS.CONTENT_WIDTH - total_gap) // n
    card_height = DS.CONTENT_BOTTOM - y - px(20)

    for i, card in enumerate(cards):
        card_left = DS.CONTENT_LEFT + i * (card_width + DS.CARD_GAP)
        _add_card(slide, card, card_left, y, card_width, card_height)


def _render_two_cards(slide, spec: SlideSpec) -> None:
    """H2 heading + two wider cards in a row."""
    y = DS.CONTENT_TOP

    if spec.micro_label:
        y = _add_micro_label(slide, spec.micro_label,
                              DS.CONTENT_LEFT, y, DS.CONTENT_WIDTH)
        y += DS.SPACING_MICRO_TO_HEADING

    y = _add_h2(slide, spec.heading,
                left=DS.CONTENT_LEFT, top=y, width=DS.CONTENT_WIDTH)
    y += DS.SPACING_HEADING_TO_CARDS

    cards = (spec.cards or [])[:2]
    n = max(len(cards), 1)
    total_gap = DS.CARD_GAP * (n - 1)
    card_width = (DS.CONTENT_WIDTH - total_gap) // n
    card_height = DS.CONTENT_BOTTOM - y - px(20)

    for i, card in enumerate(cards):
        card_left = DS.CONTENT_LEFT + i * (card_width + DS.CARD_GAP)
        _add_card(slide, card, card_left, y, card_width, card_height)


def _render_two_columns(slide, spec: SlideSpec) -> None:
    """H2 heading + two text columns below."""
    y = DS.CONTENT_TOP

    if spec.micro_label:
        y = _add_micro_label(slide, spec.micro_label,
                              DS.CONTENT_LEFT, y, DS.CONTENT_WIDTH)
        y += DS.SPACING_MICRO_TO_HEADING

    y = _add_h2(slide, spec.heading,
                left=DS.CONTENT_LEFT, top=y, width=DS.CONTENT_WIDTH)
    y += DS.SPACING_H2_TO_BODY

    col_width = (DS.CONTENT_WIDTH - DS.SPACING_BETWEEN_COLUMNS) // 2
    col_height = DS.CONTENT_BOTTOM - y

    columns = spec.columns or []
    for i, col in enumerate(columns[:2]):
        col_left = DS.CONTENT_LEFT + i * (col_width + DS.SPACING_BETWEEN_COLUMNS)

        # Column heading
        sub_y = _add_h2(slide, col.heading,
                        left=col_left, top=y,
                        width=col_width, height=px(60))
        sub_y += DS.SPACING_H2_TO_BODY

        _add_body(slide, col.body,
                  left=col_left, top=sub_y,
                  width=col_width,
                  height=col_height - px(60) - DS.SPACING_H2_TO_BODY)


def _render_split(slide, spec: SlideSpec, image_left: bool) -> None:
    """
    Split layout: photo on one side, text directly on background on the other.
    Text must NOT be in a card — it sits on the background.
    Image: full slide height, 50% width.
    """
    image_width = px(900)   # ~47% of 1920px
    gap = px(60)

    if image_left:
        img_left  = 0
        text_left = image_width + gap
    else:
        text_left = DS.CONTENT_LEFT
        img_left  = DS.SLIDE_WIDTH - image_width

    text_width = DS.CONTENT_RIGHT - text_left if image_left else (img_left - gap - DS.CONTENT_LEFT)
    text_width = max(text_width, px(400))

    # Render image or placeholder
    image_path = spec.image_path
    if image_path and Path(image_path).exists():
        _add_image_with_radius(slide, image_path,
                               img_left, 0,
                               image_width, DS.SLIDE_HEIGHT,
                               radius_px=0)   # edge-to-edge, no radius on full bleed
    else:
        _add_image_placeholder(slide, img_left, 0,
                               image_width, DS.SLIDE_HEIGHT,
                               label=spec.image_path or "Photo")

    # Text block — floats on background, vertically centered
    text_block_h = px(400)
    y = DS.CONTENT_TOP + (DS.CONTENT_HEIGHT - text_block_h) // 2
    y = max(y, DS.CONTENT_TOP)

    if spec.micro_label:
        y = _add_micro_label(slide, spec.micro_label,
                              text_left, y, text_width)
        y += DS.SPACING_MICRO_TO_HEADING

    y = _add_h2(slide, spec.heading,
                left=text_left, top=y,
                width=text_width, height=px(90))
    y += DS.SPACING_H2_TO_BODY

    if spec.body:
        _add_body(slide, spec.body,
                  left=text_left, top=y,
                  width=text_width, height=px(200))


def _render_full_quote(slide, spec: SlideSpec) -> None:
    """Large centered pull quote."""
    quote_width = px(1200)
    x = (DS.SLIDE_WIDTH - quote_width) // 2
    y = DS.CONTENT_TOP + px(100)

    if spec.micro_label:
        _add_micro_label(slide, spec.micro_label,
                         x, y, quote_width)
        y += px(50)

    # Opening quotation mark
    _add_text_box(
        slide, "\u201C",
        left=x, top=y, width=px(80), height=px(80),
        font_name=DS.FONT_H1,
        font_size=Pt(72),
        line_spacing=1.0,
    )
    y += px(60)

    # Quote body rendered as H1
    _add_h1(slide, spec.heading,
            left=x, top=y,
            width=quote_width, height=px(220))
    y += px(240)

    if spec.body:
        _add_text_box(
            slide, spec.body,
            left=x, top=y, width=quote_width, height=px(60),
            font_name=DS.FONT_MICRO,
            font_size=DS.MICRO_SIZE,
            all_caps=True,
            char_spacing=DS.MICRO_CHAR_SPACING,
            line_spacing=1.0,
        )


# ─────────────────────────────────────────────────────────────────────────────
# Dispatch table
# ─────────────────────────────────────────────────────────────────────────────

_LAYOUT_RENDERERS = {
    LayoutType.TITLE:            _render_title,
    LayoutType.SECTION_HEADER:   _render_section_header,
    LayoutType.BULLET_LIST:      _render_bullet_list,
    LayoutType.THREE_CARDS:      _render_three_cards,
    LayoutType.TWO_CARDS:        _render_two_cards,
    LayoutType.TWO_COLUMNS:      _render_two_columns,
    LayoutType.SPLIT_IMAGE_LEFT: lambda s, spec: _render_split(s, spec, image_left=True),
    LayoutType.SPLIT_IMAGE_RIGHT:lambda s, spec: _render_split(s, spec, image_left=False),
    LayoutType.FULL_QUOTE:       _render_full_quote,
}


# ─────────────────────────────────────────────────────────────────────────────
# Public API
# ─────────────────────────────────────────────────────────────────────────────

def render_slide(prs: Presentation, spec: SlideSpec,
                 logo_path: Optional[str] = None) -> None:
    """Add one slide to an existing Presentation object."""
    blank_layout = prs.slide_layouts[6]   # truly blank layout
    slide = prs.slides.add_slide(blank_layout)

    _set_background(slide, spec.background)
    _add_logo(slide, logo_path)

    renderer = _LAYOUT_RENDERERS.get(spec.layout)
    if renderer:
        renderer(slide, spec)
    else:
        # Fallback: render as title
        _render_title(slide, spec)

    if spec.notes:
        _add_notes(slide, spec.notes)


def render_presentation(prs_spec: PresentationSpec,
                        output_path: str,
                        logo_path: Optional[str] = None) -> str:
    """
    Render a full presentation from a PresentationSpec.

    Args:
        prs_spec:    AI-generated presentation specification.
        output_path: Destination file path (will be .pptx).
        logo_path:   Optional path to logo.png.

    Returns:
        Absolute path to the written .pptx file.
    """
    prs = Presentation()

    # Set canvas to 1920 × 1080 px
    prs.slide_width  = Emu(DS.SLIDE_WIDTH)
    prs.slide_height = Emu(DS.SLIDE_HEIGHT)

    for spec in prs_spec.slides:
        render_slide(prs, spec, logo_path=logo_path)

    output_path = str(output_path)
    if not output_path.endswith(".pptx"):
        output_path += ".pptx"

    os.makedirs(Path(output_path).parent, exist_ok=True)
    prs.save(output_path)
    return os.path.abspath(output_path)
