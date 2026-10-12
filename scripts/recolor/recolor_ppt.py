#!/usr/bin/env python3
"""
PPT 换色子技能 (hg-ppt-generator subskill)

将"深色底+白字"或任意配色的 PPT 模板转换为 hg-ppt-generator 标准配色（白底+深红主色）。

Pipeline:
  1. unpack PPTX → XML
  2. 移除全屏背景图片（每页+布局）
  3. 修复 master clrMap（bg1↔dk1 swap → 标准）
  4. 强制每页 bg = 纯白 #FFFFFF
  5. 移除指定位置 logo（如右上角 HAIC logo）
  6. 文字白色→#262626（保护 rPr/defRPr/endParaRPr）
  7. 彩色族→红族映射（按色相/明度分类，目标色见 color_map.COLOR_TARGETS）
  8. 形状白色填充/边框/渐变端点 → CoolGray3 #D3D6D9 卡片底（保留 alpha 子节点）
  9. 大型深色卡片 → 同上灰卡（可选）
 10. 大阴影 alpha 降低（可选）
 11. pack → 新 PPTX

用法:
  python recolor_ppt.py <input.pptx> <output.pptx> [--config config.json]
"""
import re, glob, os, shutil, sys, json, argparse, subprocess, tempfile
from xml.etree import ElementTree as ET

# Import shared color classification from sibling module
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from color_map import (
    PALETTE, COLOR_TARGETS, parse_hex, hsl_metrics,
    is_near_white, is_near_black, is_gray, is_red_family,
    is_chromatic_non_red, classify_color,
    derive_red, RED_SHADES, DARK_RED_FILLS,
)

# ===== Steps =====

def unpack(pptx_path, out_dir):
    """Unpack PPTX using zipfile."""
    import zipfile
    os.makedirs(out_dir, exist_ok=True)
    with zipfile.ZipFile(pptx_path, 'r') as z:
        z.extractall(out_dir)

def pack(unpacked_dir, output_pptx):
    """Pack back to PPTX."""
    import zipfile
    if os.path.exists(output_pptx):
        os.remove(output_pptx)
    with zipfile.ZipFile(output_pptx, 'w', zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(unpacked_dir):
            for f in files:
                full = os.path.join(root, f)
                arc = os.path.relpath(full, unpacked_dir)
                zf.write(full, arc)

def get_slide_size(base):
    """Read slide cx/cy from presentation.xml."""
    t = open(f'{base}/ppt/presentation.xml').read()
    m = re.search(r'<p:sldSz cx="(\d+)" cy="(\d+)"', t)
    return int(m.group(1)), int(m.group(2))

def remove_fullslide_bg_pics(base, cx, cy):
    """Remove p:pic shapes covering >=95% of slide (likely bg images).
    Applies to slides + layouts + masters."""
    n = 0
    for f in (sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml'))):
        t = open(f).read()
        def repl(m):
            block = m.group(0)
            ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', block)
            if ext:
                ex, ey = int(ext.group(1)), int(ext.group(2))
                if ex >= cx * 0.95 and ey >= cy * 0.95:
                    return ''
            return block
        new = re.sub(r'<p:pic>.*?</p:pic>', repl, t, flags=re.S)
        if new != t:
            open(f, 'w').write(new); n += 1
    return n

def remove_bg_blipfills(base):
    """Remove blipFill / picture references from <p:bg> elements in masters/layouts/slides.
    Forces bg to be color-fill only (will be overwritten by force_white_bg later)."""
    n = 0
    for f in (sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml'))):
        t = open(f).read()
        # Replace any <p:bg>...blipFill...</p:bg> with white solid bg
        def repl(m):
            block = m.group(0)
            if '<a:blipFill' in block or '<p:bgPr' in block and '<a:blip ' in block:
                return '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            return block
        new = re.sub(r'<p:bg>.*?</p:bg>', repl, t, flags=re.S)
        if new != t:
            open(f, 'w').write(new); n += 1
    return n

def remove_logo_at(base, off_x, off_y, ext_cx, ext_cy, tol=50000):
    """Remove p:pic matching given position/size (e.g., top-right logo)."""
    n = 0
    for f in (sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml'))):
        t = open(f).read()
        def repl(m):
            b = m.group(0)
            off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"', b)
            ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', b)
            if off and ext:
                ox, oy = int(off.group(1)), int(off.group(2))
                ex, ey = int(ext.group(1)), int(ext.group(2))
                if (abs(ox - off_x) < tol and abs(oy - off_y) < tol and
                    abs(ex - ext_cx) < tol and abs(ey - ext_cy) < tol):
                    return ''
            return b
        new = re.sub(r'<p:pic>.*?</p:pic>', repl, t, flags=re.S)
        if new != t:
            open(f, 'w').write(new); n += 1
    return n

def fix_master_clrmap(base):
    """Fix master clrMap bg1↔dk1 swap → standard."""
    n = 0
    for f in sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml')):
        t = open(f).read()
        nt = t.replace(
            '<p:clrMap bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"',
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"')
        if nt != t:
            open(f, 'w').write(nt); n += 1
    return n

def force_white_bg(base, include_masters=True, include_layouts=True):
    """Force explicit <p:bg> white solidFill on slides (+ optionally layouts + masters).
    Strips any existing <p:bg> first."""
    WHITE_BG = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
    targets = sorted(glob.glob(f'{base}/ppt/slides/slide*.xml'))
    if include_layouts:
        targets += sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml'))
    if include_masters:
        targets += sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml'))
    n = 0
    for f in targets:
        t = open(f).read()
        t2 = re.sub(r'<p:bg>.*?</p:bg>', '', t, flags=re.S)
        t2 = re.sub(r'(<p:cSld[^>]*>)', r'\1' + WHITE_BG, t2, count=1)
        if t2 != t:
            open(f, 'w').write(t2); n += 1
    return n

def purge_template_bg(base, cx, cy):
    """Pre-recolor sanity: scrub every bg source so output is guaranteed pure white.
    Step order matters — clears bg pics + blipFills, then forces white bg everywhere."""
    n_pics = remove_fullslide_bg_pics(base, cx, cy)
    n_blip = remove_bg_blipfills(base)
    n_white = force_white_bg(base, include_masters=True, include_layouts=True)
    return n_pics, n_blip, n_white

def fix_text_white_to_dark(base, target='262626'):
    """In rPr/defRPr/endParaRPr: replace near-white solidFill → target dark color."""
    n = 0
    def fix_sf(block):
        def fix(m):
            sf = m.group(0)
            sm = re.search(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', sf)
            if sm and is_near_white(sm.group(1)):
                return f'<a:solidFill><a:srgbClr val="{target}"/></a:solidFill>'
            sysm = re.search(r'<a:sysClr val="(window|background)"', sf)
            if sysm:
                return f'<a:solidFill><a:srgbClr val="{target}"/></a:solidFill>'
            if re.search(r'<a:schemeClr val="(bg1|lt1)"', sf):
                return f'<a:solidFill><a:srgbClr val="{target}"/></a:solidFill>'
            return sf
        return re.sub(r'<a:solidFill>.*?</a:solidFill>', fix, block, flags=re.S)

    for f in (sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml'))):
        t = open(f).read()
        nt = t
        for tag in ('rPr', 'defRPr', 'endParaRPr'):
            nt = re.sub(rf'<a:{tag}\b[^/>]*>.*?</a:{tag}>', lambda m: fix_sf(m.group(0)), nt, flags=re.S)
        if nt != t:
            open(f, 'w').write(nt); n += 1
    return n

def map_chromatic_to_red(base):
    """
    Build color mapping: any chromatic non-red color → red family.
    Preserves: white/near-white, black/near-black, gray, red-family.
    Handles: blue/cyan/green/purple/yellow/orange/teal/magenta/etc.
    """
    mapping = {}
    files = (sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')) +
             sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml')) +
             sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml')) +
             sorted(glob.glob(f'{base}/ppt/theme/theme*.xml')))
    for f in files:
        for c in re.findall(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', open(f).read()):
            c = c.upper()
            if is_chromatic_non_red(c) and c not in mapping:
                mapping[c] = COLOR_TARGETS[classify_color(c)]
    n = 0
    for f in files:
        t = open(f).read(); o = t
        for old, new in mapping.items():
            t = re.sub(rf'<a:srgbClr val="{old}"', f'<a:srgbClr val="{new}"', t, flags=re.IGNORECASE)
            t = re.sub(rf'lastClr="{old}"', f'lastClr="{new}"', t, flags=re.IGNORECASE)
        if t != o:
            open(f, 'w').write(t); n += 1
    return len(mapping), n

# Backward-compat alias
map_blue_to_red = map_chromatic_to_red

def whites_in_shapes_to_pink(base, target='D3D6D9'):
    """
    Convert white fills/borders/gradient stops in shape contexts → CoolGray3.
    CRITICAL: preserve <a:alpha>/<a:lumMod> children (transparent highlights → must stay transparent).
    Excludes rPr/defRPr/endParaRPr (text colors).
    """
    def make_replacement(inner):
        children = re.findall(r'<a:(?:alpha|lumMod|lumOff|tint|shade|satMod)\s+val="\d+"\s*/>', inner or '')
        if children:
            return f'<a:srgbClr val="{target}">{"".join(children)}</a:srgbClr>'
        return f'<a:srgbClr val="{target}"/>'

    def fix_block(block):
        ph = []
        def stash(m):
            ph.append(m.group(0)); return f'__PH{len(ph)-1}__'
        body = block
        # Stash text-color blocks
        for tag in ('rPr', 'defRPr', 'endParaRPr'):
            body = re.sub(r'<a:' + tag + r'\b[^/>]*/>', stash, body)
            body = re.sub(r'<a:' + tag + r'\b[^>]*>.*?</a:' + tag + r'>', stash, body, flags=re.S)

        # srgbClr near-white paired form (with children — preserve alpha)
        def fix_srgb_paired(m):
            return make_replacement(m.group(2)) if is_near_white(m.group(1)) else m.group(0)
        body = re.sub(r'<a:srgbClr val="([0-9A-Fa-f]{6})"\s*>(.*?)</a:srgbClr>', fix_srgb_paired, body, flags=re.S)
        # Self-closed srgbClr near-white
        body = re.sub(r'<a:srgbClr val="([0-9A-Fa-f]{6})"\s*/>',
            lambda m: f'<a:srgbClr val="{target}"/>' if is_near_white(m.group(1)) else m.group(0), body)

        # sysClr paired (preserve children including alpha)
        def fix_sysclr_paired(m):
            val_m = re.search(r'val="([^"]+)"', m.group(0))
            val = val_m.group(1) if val_m else ''
            lc = re.search(r'lastClr="([0-9A-Fa-f]{6})"', m.group(0))
            if val in ('window', 'background') or (lc and is_near_white(lc.group(1))):
                return make_replacement(m.group(1))
            return m.group(0)
        body = re.sub(r'<a:sysClr\b[^>]*>(.*?)</a:sysClr>', fix_sysclr_paired, body, flags=re.S)
        # sysClr self-closed
        def fix_sysclr_self(m):
            val_m = re.search(r'val="([^"]+)"', m.group(0))
            val = val_m.group(1) if val_m else ''
            lc = re.search(r'lastClr="([0-9A-Fa-f]{6})"', m.group(0))
            if val in ('window', 'background') or (lc and is_near_white(lc.group(1))):
                return f'<a:srgbClr val="{target}"/>'
            return m.group(0)
        body = re.sub(r'<a:sysClr\b[^/>]*/>', fix_sysclr_self, body)

        # schemeClr bg1/lt1 paired/self-closed
        def fix_scheme_paired(m):
            return make_replacement(m.group(2))
        body = re.sub(r'<a:schemeClr val="(bg1|lt1)"\s*>(.*?)</a:schemeClr>', fix_scheme_paired, body, flags=re.S)
        body = re.sub(r'<a:schemeClr val="(bg1|lt1)"\s*/>', f'<a:srgbClr val="{target}"/>', body)

        for i, p in enumerate(ph):
            body = body.replace(f'__PH{i}__', p)
        return body

    n = 0
    for f in (sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml'))):
        t = open(f).read(); o = t
        t = re.sub(r'<p:sp>.*?</p:sp>', lambda m: fix_block(m.group(0)), t, flags=re.S)
        t = re.sub(r'<p:grpSp>.*?</p:grpSp>', lambda m: fix_block(m.group(0)), t, flags=re.S)
        if t != o:
            open(f, 'w').write(t); n += 1
    return n

def is_dark_red(c):
    """判定颜色是否属于"深红族"（背景填充时文字应白色）。
    包含派生深红 + 任何 R>G+30 且 G/B<100 且 lum<140 的真深红。"""
    c = c.upper()
    if c in DARK_RED_FILLS:
        return True
    try:
        r, g, b = parse_hex(c)
        if r > g + 30 and r > b + 30 and g < 100 and b < 100:
            lum = (r + g + b) / 3
            return lum < 140
    except: pass
    return False

def darken_text_on_light_bg(base, target='262626', lum_threshold=180):
    """对填充为浅色（lum>=lum_threshold）的形状，把内部 txBody 文字颜色强制改深色。
    覆盖 solidFill + 渐变全浅色。"""
    def is_shape_light(sppr_inner):
        s_clean = re.sub(r'<a:extLst>.*?</a:extLst>', '', sppr_inner, flags=re.S)
        sf = re.search(r'<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"', s_clean)
        if sf:
            try:
                r, g, b = parse_hex(sf.group(1))
                if (r + g + b) / 3 >= lum_threshold:
                    return True
            except: pass
        gf = re.search(r'<a:gradFill[^>]*>(.*?)</a:gradFill>', s_clean, re.S)
        if gf:
            stops = re.findall(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', gf.group(1))
            if stops and all(((sum(parse_hex(s)) / 3) >= lum_threshold) for s in stops):
                return True
        return False

    def darken_txbody(sp):
        tb_m = re.search(r'<p:txBody>.*?</p:txBody>', sp, re.S)
        if not tb_m: return sp
        tb = tb_m.group(0); new_tb = tb
        for tag in ('rPr', 'defRPr', 'endParaRPr'):
            def fix(m):
                block = m.group(0)
                # only darken if current text fill is NOT already a dark color
                cur = re.search(r'<a:solidFill>.*?<a:srgbClr val="([0-9A-Fa-f]{6})"', block, re.S)
                if cur:
                    try:
                        rr, gg, bb = parse_hex(cur.group(1))
                        if (rr + gg + bb) / 3 < 90:  # already dark
                            return block
                    except: pass
                return re.sub(
                    r'<a:solidFill>.*?</a:solidFill>',
                    f'<a:solidFill><a:srgbClr val="{target}"/></a:solidFill>',
                    block, flags=re.S)
            new_tb = re.sub(rf'<a:{tag}\b[^/>]*>.*?</a:{tag}>', fix, new_tb, flags=re.S)
        return sp.replace(tb, new_tb)

    def process_sp(sp):
        sppr_m = re.search(r'<p:spPr>(.*?)</p:spPr>', sp, re.S)
        if not sppr_m: return sp
        if is_shape_light(sppr_m.group(1)):
            return darken_txbody(sp)
        return sp

    n = 0
    for f in (sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml'))):
        t = open(f).read(); o = t
        t = re.sub(r'<p:sp>.*?</p:sp>', lambda m: process_sp(m.group(0)), t, flags=re.S)
        if t != o:
            open(f, 'w').write(t); n += 1
    return n

def force_yahei_font(base):
    """统一字体为微软雅黑（与 hg-ppt-generator 规范一致）。
    替换 <a:latin/ea/cs typeface=...> 在 rPr/defRPr/endParaRPr 内。"""
    YAHEI = '&#24494;&#36719;&#38597;&#40657;'  # 微软雅黑 (XML 实体编码)
    def fix_block(block):
        for tag in ('latin', 'ea', 'cs'):
            # 简单替换 typeface 值（保留其他属性）
            block = re.sub(
                rf'<a:{tag}\s+typeface="[^"]*"',
                f'<a:{tag} typeface="{YAHEI}"',
                block)
        return block
    n = 0
    for f in (sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml'))):
        t = open(f).read(); o = t
        for tag in ('rPr', 'defRPr', 'endParaRPr'):
            t = re.sub(rf'<a:{tag}\b[^/>]*>.*?</a:{tag}>',
                       lambda m: fix_block(m.group(0)), t, flags=re.S)
        if t != o:
            open(f, 'w').write(t); n += 1
    return n

def wcag_luminance(hex6):
    """WCAG 相对亮度 [0.0–1.0]。"""
    r, g, b = parse_hex(hex6)
    def chan(v):
        v /= 255
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    return 0.2126 * chan(r) + 0.7152 * chan(g) + 0.0722 * chan(b)

def wcag_contrast(c1, c2):
    """计算 WCAG 相对对比度 (1.0-21.0)。"""
    try:
        l1, l2 = wcag_luminance(c1), wcag_luminance(c2)
        lighter, darker = max(l1, l2), min(l1, l2)
        return (lighter + 0.05) / (darker + 0.05)
    except: return None

# 默认 SchemeClr→hex 映射（五级色板）
DEFAULT_SCHEME = {
    'tx1': '262626', 'tx2': '727272', 'bg1': 'FFFFFF', 'bg2': 'D3D6D9',
    'dk1': '262626', 'dk2': '727272', 'lt1': 'FFFFFF', 'lt2': 'D3D6D9',
    'accent1': 'B01F24', 'accent2': 'B01F24', 'accent3': 'B01F24',
    'accent4': 'B01F24', 'accent5': 'B01F24', 'accent6': 'B01F24',
    'hlink': 'B01F24', 'folHlink': 'B01F24',
}

def _load_theme_scheme(base):
    """从 theme1.xml 读 schemeClr→hex 映射，回退默认。"""
    sch = dict(DEFAULT_SCHEME)
    p = f'{base}/ppt/theme/theme1.xml'
    if not os.path.exists(p): return sch
    try:
        x = open(p).read()
        # dk1/lt1/dk2/lt2 in clrScheme 映射 tx1/bg1/tx2/bg2
        for m in re.finditer(r'<a:(dk1|lt1|dk2|lt2|accent[1-6]|hlink|folHlink)>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"', x):
            tag, val = m.group(1), m.group(2).upper()
            mp = {'dk1':'tx1','lt1':'bg1','dk2':'tx2','lt2':'bg2'}.get(tag, tag)
            sch[mp] = val
            sch[tag] = val
    except Exception: pass
    return sch

def _effective_bg(sppr_inner, scheme):
    """返回 shape 的有效背景色（hex）。
    - solidFill srgb / schemeClr → 直接解析
    - gradFill → 取所有 stop 中 **WCAG 亮度最高** 的颜色（文字通常落在浅色那端）
    - 无 fill 或不透明 → None
    """
    s_clean = re.sub(r'<a:extLst>.*?</a:extLst>', '', sppr_inner, flags=re.S)
    sf = re.search(r'<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"', s_clean)
    if sf: return sf.group(1).upper()
    ssch = re.search(r'<a:solidFill>\s*<a:schemeClr val="(\w+)"', s_clean)
    if ssch: return scheme.get(ssch.group(1), 'FFFFFF').upper()
    gf = re.search(r'<a:gradFill[^>]*>(.*?)</a:gradFill>', s_clean, re.S)
    if gf:
        block = gf.group(1)
        cols = []
        for st in re.finditer(r'<a:gs[^>]*>(.*?)</a:gs>', block, re.S):
            inner = st.group(1)
            sr = re.search(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', inner)
            sc = re.search(r'<a:schemeClr val="(\w+)"', inner)
            if sr: cols.append(sr.group(1).upper())
            elif sc: cols.append(scheme.get(sc.group(1), 'FFFFFF').upper())
        if cols:
            try:
                return max(cols, key=wcag_luminance)
            except Exception:
                return cols[0]
    return None

def readability_audit(base, min_contrast=4.5):
    """扫描所有 sp，对每个有 txBody 的形状提取背景色+文字色，计算 WCAG 对比度。
    Gradient 背景使用 **最亮 stop**（占视觉主导面积，文字多落于此），避免把 pos=0 起点
    当作有效背景导致误判（典型坑：渐变起点 #B01F24 + 末端 #EAEBEE，简单取 srgb 第一项
    会把 bg 当 B01F24 → 白字翻 → 浅粉卡片上不可读）。
    text 支持 srgbClr 与 schemeClr (解析 theme)。"""
    scheme = _load_theme_scheme(base)
    warnings = []
    for f in sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')):
        t = open(f).read()
        slide_name = os.path.basename(f)
        for m in re.finditer(r'<p:sp>.*?</p:sp>', t, re.S):
            sp = m.group(0)
            sppr_m = re.search(r'<p:spPr>(.*?)</p:spPr>', sp, re.S)
            if not sppr_m: continue
            bg = _effective_bg(sppr_m.group(1), scheme)
            if not bg: continue  # transparent shape — skip
            tb_m = re.search(r'<p:txBody>.*?</p:txBody>', sp, re.S)
            if not tb_m: continue
            tb = tb_m.group(0)
            for run in re.finditer(r'<a:r>(.*?)</a:r>', tb, re.S):
                rb = run.group(1)
                tc_srgb = re.search(r'<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"', rb)
                tc_sch = re.search(r'<a:solidFill>\s*<a:schemeClr val="(\w+)"', rb)
                if tc_srgb: fg = tc_srgb.group(1).upper()
                elif tc_sch: fg = scheme.get(tc_sch.group(1), '262626').upper()
                else: continue
                txt_m = re.search(r'<a:t>([^<]*)</a:t>', rb)
                txt_sample = txt_m.group(1)[:30] if txt_m else ''
                cr = wcag_contrast(fg, bg)
                if cr and cr < min_contrast:
                    n_m = re.search(r'<p:cNvPr id="\d+" name="([^"]+)"', sp)
                    warnings.append({
                        'slide': slide_name,
                        'shape': n_m.group(1) if n_m else '?',
                        'bg': f'#{bg}',
                        'fg': f'#{fg}',
                        'contrast': round(cr, 2),
                        'text_sample': txt_sample,
                    })
    return warnings

def auto_text_contrast(base, dark_text='262626', light_text='FFFFFF',
                       dark_lum_max=110, light_lum_min=130):
    """对每个 sp，按"有效背景"明度自动决定文字色：
       bg 明度 <= dark_lum_max  → 白字
       bg 明度 >= light_lum_min → 深字
       否则（中间灰区，可读性不确定）→ 不动

    **有效背景**: solidFill 取本色；gradFill 取**最亮 stop**（占视觉主导面积，文字多
    落在浅色那端）。旧实现取 stops 平均明度，导致 B01F24→EAEBEE 渐变被判为中明度
    （白字+深字都不强制），结果白字漂浮在浅粉卡上不可读。新实现按最亮 stop 判定后，
    这类卡片会被识别为浅色 → 强制深字。"""
    scheme = _load_theme_scheme(base)
    def effective_bg_lum(sppr_inner):
        bg = _effective_bg(sppr_inner, scheme)
        if not bg: return None
        try:
            r, g, b = parse_hex(bg)
            return (r + g + b) / 3
        except: return None

    def set_txt_color(sp, color):
        tb_m = re.search(r'<p:txBody>.*?</p:txBody>', sp, re.S)
        if not tb_m: return sp
        tb = tb_m.group(0); new_tb = tb
        for tag in ('rPr', 'defRPr', 'endParaRPr'):
            def fix(m):
                block = m.group(0)
                return re.sub(
                    r'<a:solidFill>.*?</a:solidFill>',
                    f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>',
                    block, flags=re.S)
            new_tb = re.sub(rf'<a:{tag}\b[^/>]*>.*?</a:{tag}>', fix, new_tb, flags=re.S)
        return sp.replace(tb, new_tb)

    def process_sp(sp):
        sppr_m = re.search(r'<p:spPr>(.*?)</p:spPr>', sp, re.S)
        if not sppr_m: return sp
        lum = effective_bg_lum(sppr_m.group(1))
        if lum is None: return sp
        if lum <= dark_lum_max:
            return set_txt_color(sp, light_text)
        if lum >= light_lum_min:
            return set_txt_color(sp, dark_text)
        return sp

    n = 0
    for f in (sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml')) +
              sorted(glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml'))):
        t = open(f).read(); o = t
        t = re.sub(r'<p:sp>.*?</p:sp>', lambda m: process_sp(m.group(0)), t, flags=re.S)
        if t != o:
            open(f, 'w').write(t); n += 1
    return n

# 旧函数保留为别名（向后兼容）
def whiten_text_on_dark_red(base):
    return auto_text_contrast(base)

def reduce_shadow_alpha(base, max_alpha=8000):
    """For large outerShdw with high alpha, reduce to make less dark."""
    n = 0
    for f in sorted(glob.glob(f'{base}/ppt/slides/slide*.xml')):
        t = open(f).read(); o = t
        def fix(m):
            block = m.group(0)
            am = re.search(r'<a:alpha val="(\d+)"', block)
            if am and int(am.group(1)) > max_alpha:
                return re.sub(r'<a:alpha val="\d+"', f'<a:alpha val="{max_alpha}"', block)
            return block
        t = re.sub(r'<a:outerShdw[^>]*>.*?</a:outerShdw>', fix, t, flags=re.S)
        if t != o:
            open(f, 'w').write(t); n += 1
    return n

def validate_xml(base):
    """Check all XML files parse correctly."""
    bad = []
    for f in (glob.glob(f'{base}/ppt/slides/slide*.xml') +
              glob.glob(f'{base}/ppt/slideLayouts/slideLayout*.xml') +
              glob.glob(f'{base}/ppt/slideMasters/slideMaster*.xml')):
        try: ET.parse(f)
        except Exception as e: bad.append((f, str(e)))
    return bad

# ===== Main pipeline =====

def recolor(input_pptx, output_pptx, config=None):
    """
    Recolor PPT pipeline.

    config dict (all optional):
      remove_bg_pics: bool (default True)
      logo: dict {off_x, off_y, ext_cx, ext_cy} to remove (default None)
      force_white_bg: bool (default True)
      blue_to_red: bool (default True)
      whites_to_pink: bool (default True)
      pink_color: str (default 'D3D6D9')  # CoolGray3
      reduce_shadows: bool (default True)
      max_shadow_alpha: int (default 8000)
    """
    cfg = config or {}
    workdir = tempfile.mkdtemp(prefix='recolor_')
    base = workdir

    print(f'[1/8] Unpack → {workdir}')
    unpack(input_pptx, base)
    cx, cy = get_slide_size(base)

    print(f'[2/8] Fix master clrMap')
    fix_master_clrmap(base)

    # === Pre-recolor: scrub ALL bg sources → pure white ===
    if cfg.get('purge_bg', True):
        npics, nblip, nwhite = purge_template_bg(base, cx, cy)
        print(f'[3/8] Purged template bg: {npics} full-slide pics, {nblip} blipFill bgs, {nwhite} files forced white')
    elif cfg.get('force_white_bg', True):
        n = force_white_bg(base)
        print(f'[3/8] Forced white bg on {n} slides')

    logo = cfg.get('logo')
    if logo:
        n = remove_logo_at(base, logo['off_x'], logo['off_y'], logo['ext_cx'], logo['ext_cy'])
        print(f'[4/8] Removed logo from {n} files')

    print(f'[5/8] Text white → #262626')
    fix_text_white_to_dark(base, target=PALETTE['text_body'])

    if cfg.get('blue_to_red', True) or cfg.get('chromatic_to_red', True):
        ncolors, nfiles = map_chromatic_to_red(base)
        print(f'[6/8] Mapped {ncolors} chromatic colors → red family in {nfiles} files')

    if cfg.get('whites_to_card', True) or cfg.get('whites_to_pink'):
        # 严格 8 色：白色形状默认转浅灰卡片底 #D5D6DA（非浅粉）
        target = cfg.get('whites_target', PALETTE['card_bg'])
        n = whites_in_shapes_to_pink(base, target=target)
        print(f'[7/9] Shapes white → #{target} in {n} files')

    if cfg.get('auto_text_contrast', True):
        n = auto_text_contrast(base,
                               dark_text=PALETTE['text_body'],
                               dark_lum_max=cfg.get('dark_lum_max', 110),
                               light_lum_min=cfg.get('light_lum_min', 130))
        print(f'[8a] Auto text contrast (bg-aware) in {n} files')

    if cfg.get('force_yahei', True):
        n = force_yahei_font(base)
        print(f'[8b] Forced 微软雅黑 font in {n} files')

    if cfg.get('reduce_shadows', True):
        max_a = cfg.get('max_shadow_alpha', 8000)
        n = reduce_shadow_alpha(base, max_alpha=max_a)
        print(f'[9] Reduced shadow alpha (max {max_a}) in {n} files')

    if cfg.get('readability_audit', True):
        warns = readability_audit(base, min_contrast=cfg.get('min_contrast', 4.5))
        print(f'[10] Readability audit: {len(warns)} low-contrast warnings')
        for w in warns[:20]:
            print(f"     ⚠ {w['slide']} {w['shape'][:40]}: text {w['fg']} on bg {w['bg']} contrast={w['contrast']}  \"{w['text_sample']}\"")
        if len(warns) > 20:
            print(f"     (+{len(warns)-20} more)")

    bad = validate_xml(base)
    if bad:
        print(f'❌ XML errors: {len(bad)}')
        for b in bad: print(' ', b)
        raise RuntimeError('XML validation failed')

    print(f'Packing → {output_pptx}')
    pack(base, output_pptx)
    shutil.rmtree(workdir)
    print(f'✅ Done: {output_pptx}')

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('input', help='input PPTX')
    ap.add_argument('output', help='output PPTX')
    ap.add_argument('--config', help='JSON config file (optional)')
    args = ap.parse_args()
    cfg = json.load(open(args.config)) if args.config else None
    recolor(args.input, args.output, cfg)

if __name__ == '__main__':
    main()
