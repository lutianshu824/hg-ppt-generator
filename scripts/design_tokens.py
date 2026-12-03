"""Design tokens — the single source for colour, stroke, radius, spacing, grid and type.

Every drawing module imports from here. No literal hex / pt / px design value
belongs anywhere else: a number that appears twice in two files is a number that
will drift.

Why a token file at all: the previous pages were drawn with whatever hex the
author remembered — five fills, hairline strokes at four widths, and corner radii
expressed as a *ratio* of the shape's short side, so the same 0.09 gave a 4.9px
radius on a short card and a 9px radius on a tall one. Nothing could be tuned
globally, and nothing read as one system.

Units: px on a 1280 × 720 canvas (1 px = 9525 EMU), pt for type and stroke.
"""
from pptx.dml.color import RGBColor
from pptx.util import Emu, Pt

# ---------------------------------------------------------------- canvas
CANVAS_W, CANVAS_H = 1280, 720
PX = 9525


def E(px):
    """px on the 1280×720 canvas → EMU."""
    return Emu(int(round(px * PX)))


# ---------------------------------------------------------------- grid
# 12 columns, 72px margins, 16px gutters → 80px columns.
# 72 + 12×80 + 11×16 + 72 = 1280 exactly.
COLS = 12
MARGIN_X = 72
GUTTER = 16
COL_W = 80

CONTENT_TOP = 176        # first baseline of body content, below the chrome block
CONTENT_BOTTOM = 640     # last usable content edge
BAND_TOP = 168           # the tinted content ground, full bleed
BAND_BOTTOM = 640
BASELINE_Y = 648         # 0.75pt ground rule: the page's horizon
FOOTER_Y = 664           # section label / page number


def col_x(index):
    """Left edge of column `index` (0-based)."""
    return MARGIN_X + index * (COL_W + GUTTER)


def span_w(count):
    """Width of `count` columns including the gutters between them."""
    return count * COL_W + (count - 1) * GUTTER


def col_right(index):
    """Right edge of column `index` (0-based)."""
    return col_x(index) + COL_W


CONTENT_W = span_w(COLS)          # 1136
CONTENT_L = MARGIN_X              # 72
CONTENT_R = CANVAS_W - MARGIN_X   # 1208
CONTENT_CX = CANVAS_W / 2         # 640
CONTENT_CY = (CONTENT_TOP + CONTENT_BOTTOM) / 2   # 408
CONTENT_H = CONTENT_BOTTOM - CONTENT_TOP          # 464


def vcenter(block_h, top=CONTENT_TOP, bottom=CONTENT_BOTTOM):
    """Top edge that centres a block of `block_h` inside the content band."""
    return top + max(0.0, (bottom - top - block_h) / 2)


# ---------------------------------------------------------------- colour
# Neutral ramp: warm-leaning greys so they sit with the 海光 red instead of
# fighting it. Surfaces step down this ramp; nothing is drawn with a border
# where a tonal step can carry the separation.
#
# 400 is the structural-line tone and has to clear 3:1 against the ground — a
# connector at 1.3:1 is not a line, it is a rumour. 500 is the secondary-text
# tone and has to clear 4.5:1. Both were lighter once; the QA gate caught it.
# 500 is the secondary-text tone. It has to clear 4.5:1 on the ground (#F4F1F1),
# not just on white: the previous #8A8282 measured 3.34:1 there and the QA gate
# caught it. #6E6868 lands at 4.87:1 on the ground, 5.46:1 on white.
NEUTRAL = {
    0: "FFFFFF",
    50: "FAFAFA",
    100: "F4F1F1",
    200: "E7E2E2",
    300: "D8D1D1",
    400: "8F8787",
    500: "6E6868",
    700: "4D4747",
    900: "262626",
}

# Brand ramp: 700 is the only red allowed on a page. 900/500/200/50 exist so a
# sequence can be shown as a tonal progression instead of an arbitrary
# red/grey alternation that implies a meaning the data does not have.
BRAND = {
    900: "800020",
    700: "B01F24",
    500: "C9595D",
    200: "E8C9CA",
    50: "F7F2F2",
}

WHITE = NEUTRAL[0]
INK = NEUTRAL[900]
BODY = NEUTRAL[700]
MUTED = NEUTRAL[500]
HAIRLINE = NEUTRAL[300]
RED = BRAND[700]

# Surfaces. The rule is one tonal step from the ground you sit on, never an
# outline: a card is a step, and a step reads as a plane.
#
# Measured on a white page, `#F7F2F2` came out at 1.11:1 and its `#DDD6D6`
# border at 1.43:1 — the container layer was invisible. A tinted ground with
# white cards is the fix: the figure is *lighter* than its ground, and the
# ground is large enough to act as a reference. `#FAFAFA` was tried first and
# did not register; `#EEEAEA` read as washed out.
SURFACE = {
    "page": NEUTRAL[0],
    "ground": NEUTRAL[100],     # the full-bleed content band
    "raised": NEUTRAL[0],       # a card on the ground — lighter than its ground
    "inset": NEUTRAL[200],      # a recessed region on the ground
    "on_page": NEUTRAL[100],    # a card on the bare white page
    "accent": BRAND[50],        # the one warm card on a page
    "focus": BRAND[700],        # the one thing the page is about
}

# Sequential ramp for segments that are ordered but not individually meaningful
# (donut / sunburst / funnel / pyramid). Monotonic, so colour encodes position.
SEQUENCE = [BRAND[200], BRAND[500], BRAND[700]]
SEQUENCE_LONG = ["F0DCDD", "E3BFC1", "D39EA1", "C9595D", "B01F24", "8E1A1E", "800020", "6B0019"]

# ---------------------------------------------------------------- stroke
# Three weights, no more. The previous deck drew 97% of its lines at ≤1.25pt,
# which is why nothing had a hierarchy.
STROKE = {
    "emphasis": 3.0,    # the one path that carries the page's argument
    "structure": 1.5,   # rails, dividers, group outlines, connectors
    "detail": 0.75,     # leaders, ticks, ground rule, table row separators
}

# ---------------------------------------------------------------- radius
# Absolute px, not a ratio. `radius_adj` converts to python-pptx's
# short-side-relative adjustment at call time.
RADIUS = {
    "tag": 4,
    "card": 10,
    "pill": 999,
}


def radius_adj(width, height, radius):
    """python-pptx rounded-rectangle adjustment for an absolute px radius."""
    short = max(1.0, min(width, height))
    return min(0.5, radius / short)


# ---------------------------------------------------------------- spacing
# Within a group ≤12; between groups ≥24.
SPACE = {"xs": 4, "sm": 8, "md": 12, "lg": 16, "xl": 24, "2xl": 32, "3xl": 48}

# ---------------------------------------------------------------- type
TYPE = {
    "display": 32,
    "title": 28,
    "subtitle": 13,
    "lead": 18,
    "label": 15,
    "body": 13,
    "detail": 12,
    "caption": 11,
    "micro": 10,        # the floor; anything smaller is a split-page signal
}
LINE_SPACING = 1.25
FONT_LATIN = "Arial"
FONT_CJK = "Microsoft YaHei"

# Optical compensation: a circle of the same bounding box reads smaller than a
# square. Scale circular glyphs up so a row of mixed icons looks even.
OPTICAL_CIRCLE = 1.06


# ---------------------------------------------------------------- colour maths
def _channel(value):
    value /= 255.0
    return value / 12.92 if value <= 0.03928 else ((value + 0.055) / 1.055) ** 2.4


def luminance(hex_color):
    h = hex_color.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * _channel(r) + 0.7152 * _channel(g) + 0.0722 * _channel(b)


def contrast(foreground, background):
    """WCAG 2.x contrast ratio between two hex colours."""
    a, b = luminance(foreground), luminance(background)
    hi, lo = max(a, b), min(a, b)
    return (hi + 0.05) / (lo + 0.05)


def readable_on(background):
    """Ink colour for text on `background` — white on brand, near-black else."""
    return WHITE if contrast(WHITE, background) >= contrast(INK, background) else INK


def rgb(hex_color):
    """Hex string or RGBColor → RGBColor. Callers mix both; normalise here so a
    type error never surfaces halfway through drawing a page."""
    if isinstance(hex_color, RGBColor):
        return hex_color
    return RGBColor.from_string(hex_color.lstrip("#").upper())


def pt(value):
    return Pt(value)


# ---------------------------------------------------------------- shape hygiene
def strip_style(shape):
    """Drop the theme `<p:style>` block so only the explicit fill/line/effects count.

    `shadow.inherit = False` writes an empty `<a:effectLst/>`, but the shape's
    `<p:style><a:effectRef idx="2">` still asks the theme for a shadow, and
    LibreOffice honours that reference over the empty list — every icon and card
    came out with a drop shadow. Removing the style block is the only fix that
    survives both renderers.
    """
    element = shape._element
    style = element.find(
        "{http://schemas.openxmlformats.org/presentationml/2006/main}style"
    )
    if style is not None:
        element.remove(style)
    shape.shadow.inherit = False
    return shape
