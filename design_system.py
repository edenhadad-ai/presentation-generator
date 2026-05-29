"""
Design System — immutable constants.
AI never touches this file. The renderer reads it as ground truth.

Canvas: 1920 × 1080 px at 96 DPI
All EMU values derived from px: 1 px = 9525 EMU (914400 EMU/in ÷ 96 px/in)
"""

from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor

# ─────────────────────────────────────────────────────────────────────────────
# Canvas
# ─────────────────────────────────────────────────────────────────────────────

SLIDE_WIDTH_PX  = 1920
SLIDE_HEIGHT_PX = 1080
EMU_PER_PX      = 9525  # 914400 / 96


def px(n: float) -> int:
    """Convert a pixel value from the design spec to EMU."""
    return int(n * EMU_PER_PX)


SLIDE_WIDTH  = px(SLIDE_WIDTH_PX)
SLIDE_HEIGHT = px(SLIDE_HEIGHT_PX)

# ─────────────────────────────────────────────────────────────────────────────
# Content Grid / Margins
# ─────────────────────────────────────────────────────────────────────────────

MARGIN_TOP    = px(120)
MARGIN_BOTTOM = px(100)
MARGIN_LEFT   = px(180)
MARGIN_RIGHT  = px(180)

CONTENT_LEFT   = MARGIN_LEFT
CONTENT_TOP    = MARGIN_TOP
CONTENT_WIDTH  = SLIDE_WIDTH  - MARGIN_LEFT - MARGIN_RIGHT
CONTENT_HEIGHT = SLIDE_HEIGHT - MARGIN_TOP  - MARGIN_BOTTOM
CONTENT_RIGHT  = SLIDE_WIDTH  - MARGIN_RIGHT
CONTENT_BOTTOM = SLIDE_HEIGHT - MARGIN_BOTTOM

# ─────────────────────────────────────────────────────────────────────────────
# Logo  (lives outside the content grid, anchored to slide edge)
# ─────────────────────────────────────────────────────────────────────────────

LOGO_LEFT  = px(60)
LOGO_TOP   = px(50)
LOGO_WIDTH = px(130)   # 120–140 px spec

# ─────────────────────────────────────────────────────────────────────────────
# Color Palette
# ─────────────────────────────────────────────────────────────────────────────

COLOR_NAVY        = RGBColor(0x09, 0x09, 0x42)   # buttons / footer only
COLOR_PURPLE_SOFT = RGBColor(0xE4, 0xE4, 0xFB)   # gradient top stop
COLOR_GRAY_LIGHT  = RGBColor(0xF9, 0xF9, 0xF9)   # background variant
COLOR_BLACK       = RGBColor(0x00, 0x00, 0x00)   # all text
COLOR_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)

# ─────────────────────────────────────────────────────────────────────────────
# Typography
# ─────────────────────────────────────────────────────────────────────────────

FONT_H1    = "Plus Jakarta Sans Light"   # Light weight variant
FONT_H2    = "Plus Jakarta Sans"         # Regular
FONT_BODY  = "Plus Jakarta Sans"
FONT_MICRO = "Plus Jakarta Sans Medium"  # Medium weight

# Fallback (when Plus Jakarta Sans is not installed)
FONT_FALLBACK = "Calibri"

H1_SIZE   = Pt(68)    # 64–72 pt spec
H2_SIZE   = Pt(38)    # 36–42 pt spec
BODY_SIZE = Pt(22)    # 22–24 pt spec
MICRO_SIZE = Pt(16)

H1_LINE_SPACING   = 1.12   # 110–115%
H2_LINE_SPACING   = 1.20   # 120%
BODY_LINE_SPACING = 1.40   # 140%

# Letter spacing for micro label: +8% of 16pt = 1.28pt = 128 in 100ths-of-pt
MICRO_CHAR_SPACING = 128

# ─────────────────────────────────────────────────────────────────────────────
# Card System
# ─────────────────────────────────────────────────────────────────────────────

CARD_PADDING     = px(40)
CARD_GAP         = px(50)   # horizontal gap between cards
CARD_ICON_TOP    = px(40)   # icon distance from card top
CARD_ICON_LEFT   = px(40)   # icon distance from card left
CARD_ICON_SIZE   = px(40)   # icon bounding box
CARD_RADIUS_PX   = 20       # corner radius in px (converted per-shape dynamically)
CARD_FILL        = COLOR_WHITE

# Image corner radius
IMAGE_RADIUS_PX = 24

# ─────────────────────────────────────────────────────────────────────────────
# Spacing
# ─────────────────────────────────────────────────────────────────────────────

SPACING_MICRO_TO_HEADING   = px(20)
SPACING_H1_TO_BODY         = px(36)   # 32–40 px spec
SPACING_H2_TO_BODY         = px(32)
SPACING_HEADING_TO_CARDS   = px(60)
SPACING_BETWEEN_SECTIONS   = px(100)  # 80–120 px spec
SPACING_BETWEEN_COLUMNS    = px(70)   # 60–80 px spec
SPACING_BULLET_LINES       = px(18)   # 16–20 px spec
SPACING_AFTER_CHECKMARK    = px(16)

# ─────────────────────────────────────────────────────────────────────────────
# Background XML templates  (injected directly into slide XML)
# ─────────────────────────────────────────────────────────────────────────────

_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

BG_GRADIENT_XML = (
    f'<p:bg xmlns:p="{_NS_P}" xmlns:a="{_NS_A}">'
    '<p:bgPr>'
    '<a:gradFill>'
    '<a:gsLst>'
    '<a:gs pos="0">'
    '<a:srgbClr val="E4E4FB">'
    '<a:alpha val="50000"/>'   # 50% opacity
    '</a:srgbClr>'
    '</a:gs>'
    '<a:gs pos="100000">'
    '<a:srgbClr val="FFFFFF"/>'
    '</a:gs>'
    '</a:gsLst>'
    '<a:lin ang="5400000" scaled="0"/>'   # 90° = top-to-bottom
    '</a:gradFill>'
    '</p:bgPr>'
    '</p:bg>'
)

BG_WHITE_XML = (
    f'<p:bg xmlns:p="{_NS_P}" xmlns:a="{_NS_A}">'
    '<p:bgPr>'
    '<a:solidFill>'
    '<a:srgbClr val="FFFFFF"/>'
    '</a:solidFill>'
    '</p:bgPr>'
    '</p:bg>'
)

BG_LIGHT_GRAY_XML = (
    f'<p:bg xmlns:p="{_NS_P}" xmlns:a="{_NS_A}">'
    '<p:bgPr>'
    '<a:solidFill>'
    '<a:srgbClr val="F9F9F9"/>'
    '</a:solidFill>'
    '</p:bgPr>'
    '</p:bg>'
)

BACKGROUND_XML = {
    "gradient":   BG_GRADIENT_XML,
    "white":      BG_WHITE_XML,
    "light_gray": BG_LIGHT_GRAY_XML,
}
