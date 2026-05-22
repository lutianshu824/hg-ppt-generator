#!/usr/bin/env python3
"""
Post-recolor normalization: force ALL colors into the 6-color standard palette.

Palette:
  primary_red  = B01F24  (fills >20% area, accent shapes)
  deep_black   = 262626  (body text, thin borders)
  gray1        = 727272  (secondary text)
  gray2        = B5B5B5  (borders, lines)
  gray3        = D3D6D9  (card backgrounds)
  bg_white     = FFFFFF  (page background)

Rules:
  - Any red hue (340-20°) → nearest standard red shade
  - Any near-black (lum<=30) → 262626
  - Any near-white (lum>=230) → FFFFFF
  - Any gray → nearest standard gray by luminance
  - Any other chromatic → B01F24 (icons, accents)
"""
import os, sys, re, shutil, zipfile, tempfile, glob

PALETTE = {
    'red_dark':    '8B1A1A',  # very dark red (≈30% lum)
    'red_mid':     'B01F24',  # brand red (≈45% lum)
    'red_bright':  'C84040',  # bright red (≈55% lum)
    'black':       '262626',
    'gray1':       '727272',
    'gray2':       'B5B5B5',
    'gray3':       'D3D6D9',
    'white':       'FFFFFF',
}

def parse_hex(c):
    return int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)

def lum(c):
    r, g, b = parse_hex(c)
    return (r + g + b) / 3

def sat(c):
    r, g, b = parse_hex(c)
    return max(r, g, b) - min(r, g, b)

def hue_angle(r, g, b):
    mx, mn = max(r, g, b), min(r, g, b)
    if mx == mn:
        return 0
    if mx == r:
        h = 60 * ((g - b) / (mx - mn))
        return h + 360 if h < 0 else h
    if mx == g:
        return 60 * ((b - r) / (mx - mn)) + 120
    return 60 * ((r - g) / (mx - mn)) + 240

def is_red(c):
    """Red hue range 340-20°"""
    r, g, b = parse_hex(c)
    if r <= g or r <= b:
        return False
    if sat(c) < 5:
        return False
    h = hue_angle(r, g, b)
    return h >= 340 or h <= 20

def normalize_srgb(c):
    """Normalize one srgbClr value to standard palette."""
    c = c.upper()
    if c in PALETTE.values():
        return None  # already standard

    l = lum(c)
    s = sat(c)

    # Near-black → 262626
    if l <= 35:
        return PALETTE['black']

    # Near-white → FFFFFF
    if l >= 230:
        return PALETTE['white']

    # Red family → nearest standard red
    if is_red(c):
        if l < 60:
            return PALETTE['red_dark']
        elif l < 110:
            return PALETTE['red_mid']
        else:
            return PALETTE['red_bright']

    # Gray (low saturation) → nearest standard gray
    if s <= 25:
        if l < 60:
            return PALETTE['black']
        elif l < 105:
            return PALETTE['gray1']
        elif l < 155:
            return PALETTE['gray2']
        elif l < 210:
            return PALETTE['gray3']
        else:
            return PALETTE['white']

    # Other chromatic → brand red
    if l < 60:
        return PALETTE['red_dark']
    elif l < 140:
        return PALETTE['red_mid']
    else:
        return PALETTE['red_bright']


def normalize_pptx(input_pptx, output_pptx):
    """Normalize all srgbClr values in a PPTX."""
    tmpdir = tempfile.mkdtemp(prefix='norm_')

    with zipfile.ZipFile(input_pptx, 'r') as z:
        z.extractall(tmpdir)

    count = 0
    for root, _, files in os.walk(tmpdir):
        for f in files:
            if not f.endswith('.xml') and not f.endswith('.rels'):
                continue
            fpath = os.path.join(root, f)
            content = open(fpath, 'r', encoding='utf-8', errors='replace').read()

            def replace_srgb(m):
                nonlocal count
                orig = m.group(1).upper()
                new = normalize_srgb(orig)
                if new and new != orig:
                    count += 1
                    return f'val="{new}"'
                return m.group(0)

            new_content = re.sub(r'val="([A-Fa-f0-9]{6})"', replace_srgb, content)
            if new_content != content:
                open(fpath, 'w', encoding='utf-8').write(new_content)

    if os.path.exists(output_pptx):
        os.remove(output_pptx)
    with zipfile.ZipFile(output_pptx, 'w', zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(tmpdir):
            for f in files:
                full = os.path.join(root, f)
                arc = os.path.relpath(full, tmpdir)
                zf.write(full, arc)

    shutil.rmtree(tmpdir)
    print(f"  Normalized {count} color occurrences → standard palette")
    return count


def main():
    if len(sys.argv) < 2:
        print("Usage: normalize_colors.py <input.pptx> [output.pptx]")
        print("  If output omitted, overwrites input")
        return 1

    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else src
    normalize_pptx(src, dst)
    return 0


if __name__ == '__main__':
    sys.exit(main())
