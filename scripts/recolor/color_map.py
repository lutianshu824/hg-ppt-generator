#!/usr/bin/env python3
"""Shared color classification + mapping for icon/iconfont chromatic cleanup.

Extracted from recolor_ppt.py so extract_subset.py can reuse the same rules
without depending on the full recolor pipeline.
"""

# ===== Standard 5-color palette =====
PALETTE = {
    'primary':    'B01F24',
    'deep_black': '262626',
    'gray1':      '727272',
    'gray2':      'B5B5B5',
    'gray3':      'D3D6D9',
    'white':      'FFFFFF',
}
# Backward-compat aliases
PALETTE['text_body']      = PALETTE['deep_black']
PALETTE['text_secondary'] = PALETTE['gray1']
PALETTE['gray_blue']      = PALETTE['gray2']
PALETTE['gray_mid']       = PALETTE['gray2']
PALETTE['card_bg']        = PALETTE['gray3']
PALETTE['page_bg_alt']    = PALETTE['gray3']

COLOR_TARGETS = {
    'very_dark':    '262626',
    'dark':         'B01F24',
    'mid':          'B01F24',
    'bright':       'B01F24',
    'light':        'D3D6D9',
    'desaturated':  'B5B5B5',
}


def parse_hex(c):
    return int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)


def hsl_metrics(c):
    """Return (lum, saturation_proxy) where sat_proxy = max-min channel."""
    try:
        r, g, b = parse_hex(c)
        return (r + g + b) / 3, max(r, g, b) - min(r, g, b)
    except Exception:
        return 0, 0


def is_near_white(c):
    try:
        r, g, b = parse_hex(c)
        return r + g + b >= 720
    except Exception:
        return False


def is_near_black(c):
    try:
        r, g, b = parse_hex(c)
        return r + g + b <= 90
    except Exception:
        return False


def is_gray(c):
    try:
        r, g, b = parse_hex(c)
        return max(r, g, b) - min(r, g, b) <= 20
    except Exception:
        return False


def _hue_angle(r, g, b):
    """Compute HSL hue angle [0, 360)."""
    max_c = max(r, g, b)
    min_c = min(r, g, b)
    chroma = max_c - min_c
    if chroma == 0:
        return 0
    if max_c == r:
        hue = 60 * ((g - b) / chroma)
        if hue < 0:
            hue += 360
    elif max_c == g:
        hue = 60 * ((b - r) / chroma) + 120
    else:
        hue = 60 * ((r - g) / chroma) + 240
    return hue


def is_red_family(c):
    """Red family via hue angle. Reds: 340°-20° — covers all brightness variants
    of the brand-red axis (dark maroon through bright pink), excludes oranges/golds/russets.

    The tight range means vermilion-orange (#F3792E at ~23°) and gold (#BF914D at ~36°)
    are correctly classified as non-red and get remapped."""
    try:
        r, g, b = parse_hex(c)
        max_c = max(r, g, b)
        min_c = min(r, g, b)
        if max_c - min_c < 5:  # near-gray
            return False
        if max_c != r:  # not red-dominant — skip green, blue, purple, etc.
            return False
        hue = _hue_angle(r, g, b)
        return hue >= 340 or hue <= 20
    except Exception:
        return False


def is_brand_red(c):
    """Check if color is close enough to brand red #B01F24 or its derived shades."""
    c = c.upper()
    if c in ('B01F24', 'B12023', 'B12317', 'C00000', '870002'):
        return True
    try:
        r, g, b = parse_hex(c)
        if r > 100 and g < 60 and b < 60 and r > g + 40 and r > b + 40:
            return True
    except Exception:
        pass
    return False


def is_chromatic_non_red(c):
    """Non-red chromatic — needs remapping. Excludes white/black/gray/red-family."""
    if is_near_white(c) or is_near_black(c) or is_gray(c) or is_red_family(c):
        return False
    return True


def classify_color(c):
    """Classify by luminance+saturation → red-family target. Hue-agnostic."""
    lum, sat = hsl_metrics(c)
    if lum < 40:
        return 'very_dark'
    if sat < 30:
        return 'desaturated'
    if lum > 210:
        return 'light'
    return 'mid'


def map_color(c):
    """Map one color hex → target hex (nuanced 5-palette: red/black/gray)."""
    c = c.upper()
    if not is_chromatic_non_red(c):
        return None
    category = classify_color(c)
    return COLOR_TARGETS[category].upper()


def map_icon_color(c):
    """Map icon color → brand red only (no gray targets).

    For icons the rule is strict: red-on-white or white-on-red.
    White/black/gray/red-family are preserved as-is.
    All other chromatic colors → #B01F24.
    """
    c = c.upper()
    if not is_chromatic_non_red(c):
        return None
    return 'B01F24'


# ===== Red-shade derivation (for recolor_ppt.py backward compat) =====

def derive_red(factor):
    """Derive brightness variant from #B01F24. factor: -1=black, 0=base, +1=white."""
    c = PALETTE['primary']
    r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
    if factor > 0:
        r = int(r + (255 - r) * factor)
        g = int(g + (255 - g) * factor)
        b = int(b + (255 - b) * factor)
    elif factor < 0:
        f = 1 + factor
        r = int(r * f); g = int(g * f); b = int(b * f)
    return f'{r:02X}{g:02X}{b:02X}'


RED_SHADES = {
    'very_dark':  derive_red(-0.55),
    'dark':       derive_red(-0.30),
    'mid':        PALETTE['primary'],
    'bright':     derive_red(+0.20),
    'light':      derive_red(+0.55),
    'very_light': derive_red(+0.80),
}

DARK_RED_FILLS = {
    RED_SHADES['very_dark'].upper(),
    RED_SHADES['dark'].upper(),
    RED_SHADES['mid'].upper(),
}
