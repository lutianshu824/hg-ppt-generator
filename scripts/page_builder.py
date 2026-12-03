#!/usr/bin/env python3
"""
page_builder — hand-build a single PPTX content page 1:1 from a 1280x720 HTML preview.

Mode: when a GeoKit recipe doesn't fit (dense bespoke pages —
KPI dashboards, comparison columns, logo grids, case studies), design the page as
an HTML preview (1280x720) for user confirmation, then mirror it here pixel-for-pixel.

Coordinate rule: EMU = px * 9525  (96dpi; 1280px=12192000EMU, 720px=6858000EMU).
So HTML px coords map directly — no rescale math.

Workflow (proven on 仿真大会 deck, 2026-06):
  1. Build HTML preview (Chart.js for charts) -> user confirms.
  2. Charts -> matplotlib PNG (donut/grouped-bar/line/gauge), facecolor = box bg.
  3. Build page with P helper below on grey template layout 11 (2_自定义版式).
  4. QA: soffice --headless --convert-to pdf -> pdftoppm -png -> Read the PNG,
     crop regions to verify text fit (pills/badges, wraps).
  5. Output single-page pptx only (do NOT merge into the big deck unless asked).

Palette (海光): RED #B01F24 (main), DRED #800020 (labels), card #F7F2F2,
  box #FAF5F5, KPI/strip highlight pink #FFD9DB, gray text #727272/#9A9A9A,
  underline #E6D5D6. Sidebar + bottom strip = solid RED.

Honest data: label real values, don't round a -7.1% into "持平".
Humanizer: all CJK prose must pass humanizer-zh BEFORE filling.
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from PIL import Image

import design_tokens as T
from design_tokens import E, strip_style

PX = 9525

# Palette — the legacy names stay because hand-built pages and recolored decks
# still reference them, but every value now comes from design_tokens so a change
# there reaches both page paths.
RED=T.rgb(T.RED); DRED=T.rgb(T.BRAND[900]); WHITE=T.rgb(T.WHITE)
INK=T.rgb(T.INK); GRAY=T.rgb(T.MUTED); LGRAY=T.rgb(T.NEUTRAL[400])
MGRAY=T.rgb(T.NEUTRAL[700]); CARDBG=T.rgb(T.SURFACE["ground"]); BOXBG=T.rgb(T.NEUTRAL[50])
PINK=T.rgb(T.BRAND[200]); UNDER=T.rgb(T.NEUTRAL[200]); ICBG=T.rgb(T.BRAND[500])
REDBG=T.rgb(T.BRAND[50]); BOXHEX='#'+T.NEUTRAL[50]

from paths import GREY_TEMPLATE
DEFAULT_TEMPLATE=GREY_TEMPLATE
CONTENT_LAYOUT=11  # 2_自定义版式 (0 placeholders) in 海光灰底模板

def vw(s, size=8.5):
    """Approx text width in px at font `size` (pt). CJK~1.05*size, ascii~0.6*size.
    Use for sizing pills/badges so text doesn't wrap or overflow."""
    return sum((1.05*size) if ord(c) > 0x2e80 else (0.6*size) for c in s)

def blank_slide(template=DEFAULT_TEMPLATE, layout=CONTENT_LAYOUT, ground="vector"):
    """Return (prs, slide): one blank content slide, template slides removed.

    ground="vector" (default) hides the master's photo backdrop and paints the
    token page colour, so hand-built pages and GeoKit pages share one identity.
    ground="template" keeps the grey template's city backdrop for decks that
    were designed around it.
    """
    prs = Presentation(template)
    while len(prs.slides) > 0:
        rId = prs.slides._sldIdLst[0].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        if rId: prs.part.drop_rel(rId)
        prs.slides._sldIdLst.remove(prs.slides._sldIdLst[0])
    s = prs.slides.add_slide(prs.slide_layouts[layout])
    for sh in list(s.shapes): sh._element.getparent().remove(sh._element)
    if ground == "vector":
        s._element.set("showMasterSp", "0")
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = T.rgb(T.SURFACE["page"])
    return prs, s

def _col(value):
    """Accept a hex string or an RGBColor. Tokens hand out hex, hand-built pages
    hand out RGBColor, and a type error deep inside a draw call is a bad place
    to discover which one a caller used."""
    return value if isinstance(value, RGBColor) else T.rgb(value)


class P:
    """Thin python-pptx wrapper, all coords in 1280x720 px (EMU=px*9525)."""
    def __init__(self, slide): self.s = slide
    def rect(self,x,y,w,h,fill=None,line=None,lw=None,rounded=False,oval=False,radius=None):
        """`radius` is absolute px. The old `rounded=True` used python-pptx's
        default 0.16667 of the short side, which turned a 480x300 card into a
        50px blob; a ratio is not a design token."""
        shp=MSO_SHAPE.OVAL if oval else (MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE)
        sh=self.s.shapes.add_shape(shp,E(x),E(y),E(w),E(h)); strip_style(sh)
        if rounded and not oval:
            px = T.RADIUS["card"] if radius is None else radius
            sh.adjustments[0]=T.radius_adj(w,h,px)
        if fill is not None: sh.fill.solid(); sh.fill.fore_color.rgb=_col(fill)
        else: sh.fill.background()
        if line is not None: sh.line.color.rgb=_col(line); sh.line.width=Pt(lw or T.STROKE["structure"])
        else: sh.line.fill.background()
        return sh
    def line(self,x1,y1,x2,y2,color=None,weight="structure",dashed=False):
        """Native connector — crisper than a 1px rectangle at any zoom."""
        c=self.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,E(x1),E(y1),E(x2),E(y2))
        strip_style(c)
        c.line.color.rgb=_col(color if color is not None else T.NEUTRAL[300])
        c.line.width=Pt(T.STROKE[weight])
        if dashed:
            from pptx.enum.dml import MSO_LINE_DASH_STYLE
            c.line.dash_style=MSO_LINE_DASH_STYLE.DASH
        return c
    def tb(self,x,y,w,h,anchor=None):
        t=self.s.shapes.add_textbox(E(x),E(y),E(w),E(h)); tf=t.text_frame; tf.word_wrap=True
        tf.margin_left=0;tf.margin_right=0;tf.margin_top=0;tf.margin_bottom=0
        if anchor: tf.vertical_anchor=anchor
        return tf
    def runs(self,tf,parts,align=PP_ALIGN.LEFT,space=None,first=True):
        """parts=[(text,size,bold,color),...] -> one paragraph (multi-run)."""
        p=tf.paragraphs[0] if (first and tf.paragraphs[0].text=='' and not tf.paragraphs[0].runs) else tf.add_paragraph()
        p.alignment=align
        if space: p.line_spacing=space
        for txt,sz,bd,col in parts:
            r=p.add_run(); r.text=txt; r.font.size=Pt(sz); r.font.bold=bd; r.font.color.rgb=col; r.font.name=T.FONT_CJK
        return p
    def para(self,x,y,w,h,txt,size,bold,color,align=PP_ALIGN.LEFT,space=None,anchor=None):
        return self.runs(self.tb(x,y,w,h,anchor),[(txt,size,bold,color)],align,space)
    def pill(self,x,y,text,size,fill,textcol,h=17,padx=9,align_right=None,bold=True):
        """Rounded pill auto-sized to text. align_right: right edge x (right-justify)."""
        w=vw(text,size)+padx*2
        px=(align_right-w) if align_right is not None else x
        self.rect(px,y,w,h,fill=fill,rounded=True,radius=h/2)
        self.para(px,y,w,h,text,size,bold,textcol,align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
        return w
    def pic_cover(self,path,x,y,w,h):
        """Fill box, center-crop to cover (like CSS object-fit:cover)."""
        iw,ih=Image.open(path).size; ir=iw/ih; br=w/h
        pc=self.s.shapes.add_picture(path,E(x),E(y),E(w),E(h))
        if ir>br: t=(1-br/ir)/2; pc.crop_left=t; pc.crop_right=t
        else: t=(1-ir/br)/2; pc.crop_top=t; pc.crop_bottom=t
        return pc
    def pic_contain(self,path,cx,cy,boxw,boxh):
        """Fit inside box preserving aspect, centered (like object-fit:contain). For logos."""
        iw,ih=Image.open(path).size; sc=min(boxw/iw, boxh/ih)
        w=iw*sc; h=ih*sc
        return self.s.shapes.add_picture(path,E(cx+(boxw-w)/2),E(cy+(boxh-h)/2),E(w),E(h))

# Grey house template, content layout 2_自定义版式, shape 矩形 4 (EMU).
TITLE_SIGNATURE_EMU = (0, 164637, 143339, 627739)


def title_signature(p):
    """Restore the fixed signature on a slide that hides inherited layout shapes."""
    bar = p.rect(0, 0, 1, 1, fill=RED)
    bar.left, bar.top, bar.width, bar.height = map(Emu, TITLE_SIGNATURE_EMU)
    bar.name = "Hygon Title Signature"
    return bar


def chrome(p, title, sub=None, page_no=None, section=None):
    """The one page frame. Both page paths call this, so a deck that mixes
    GeoKit pages and hand-built pages still reads as one deck.

    Before: geometry_page drew a 29pt black title with no footer, page_builder
    drew a 21pt red title with a sidebar and a page number, and mixing the two
    modes produced a deck that looked like two decks.
    """
    title_signature(p)
    p.para(T.MARGIN_X, 17, T.CONTENT_W - 120, 66, title, T.TYPE["title"], True, INK,
           anchor=MSO_ANCHOR.MIDDLE)
    if sub:
        p.para(T.MARGIN_X, 92, T.CONTENT_W - 120, 24, sub, T.TYPE["subtitle"], False, GRAY)
    # Ground rule: turns the empty strip under the content into a horizon the
    # composition stands on, instead of an unfinished bottom edge.
    p.line(T.CONTENT_L, T.BASELINE_Y, T.CONTENT_R, T.BASELINE_Y,
           color=T.rgb(T.NEUTRAL[200]), weight="detail")
    if section:
        p.para(T.CONTENT_L, T.FOOTER_Y, 600, 20, section, T.TYPE["caption"], False, GRAY)
    if page_no is not None:
        p.para(T.CONTENT_R - 80, T.FOOTER_Y, 80, 20, str(page_no), T.TYPE["caption"], True,
               GRAY, align=PP_ALIGN.RIGHT)


def header(p, title, sub, pn, sidebar_label=None):
    """Backwards-compatible wrapper. The old sidebar is gone: a red column down
    the left edge fought the title signature and cost 54px of content width."""
    chrome(p, title, sub, page_no=pn, section="/".join(sidebar_label) if sidebar_label else None)

def red_strip(p, x, y, w, h, label, body_builder):
    """Bottom red strip with translucent label pill; body_builder(start_x) draws content."""
    p.rect(x,y,w,h,fill=RED,rounded=True)
    lw=vw(label,9.5)+24
    p.rect(x+18,y+(h-26)/2,lw,26,fill=ICBG,rounded=True)
    p.para(x+18,y+(h-26)/2,lw,26,label,9.5,True,WHITE,align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
    body_builder(x+18+lw+16)

def extract_assets(src_pptx, slide_idx, out_dir, min_w_mm=0, kind='pic'):
    """Harvest reusable images (logos/photos) from a source deck slide.
    Returns list of saved paths. kind='pic' extracts pictures > min_w_mm wide."""
    os.makedirs(out_dir, exist_ok=True)
    prs=Presentation(src_pptx); s=prs.slides[slide_idx]; out=[]; n=0
    for sh in s.shapes:
        if sh.shape_type==13:  # PICTURE
            if Emu(sh.width).mm < min_w_mm: continue
            im=sh.image; fn=os.path.join(out_dir,f'asset_{n}.{im.ext}')
            open(fn,'wb').write(im.blob); out.append(fn); n+=1
    return out

# ---- matplotlib chart helpers (PNG, blended with box bg) ----
# CJK font candidates in preference order. matplotlib does NOT error when the
# family is absent — it quietly falls back to a font with no CJK glyphs and the
# labels render as tofu boxes. So: resolve an installed candidate, verify the
# glyphs actually differ, and fail loudly rather than ship boxes.
# Override with HGPPT_MPL_FONT=<family> if your CJK font is not listed.
CJK_FONT_CANDIDATES = ('Microsoft YaHei', 'Arial Unicode MS', 'Noto Sans CJK SC',
                       'Source Han Sans SC', 'PingFang SC', 'SimHei', 'WenQuanYi Zen Hei')
_CJK_GLYPHS_OK = False   # set once the glyph self-check has passed

# Font files to register when a family is missing from matplotlib's index.
# matplotlib does not reliably pick up per-user fonts, and the house font is
# 微软雅黑 — without this, the first *indexed* candidate wins and chart text
# silently diverges from the deck's font.
CJK_FONT_FILES = (
    os.path.expanduser('~/Library/Fonts/msyh.ttf'),
    os.path.expanduser('~/Library/Fonts/msyhbd.ttf'),
    '/Library/Fonts/msyh.ttf',
    '/usr/share/fonts/truetype/msttcorefonts/msyh.ttf',
    '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
)


def _register_cjk_font_files():
    from matplotlib import font_manager
    for path in CJK_FONT_FILES:
        if os.path.exists(path):
            try:
                font_manager.fontManager.addfont(path)
            except Exception:
                pass


def _resolve_cjk_font():
    from matplotlib import font_manager
    override = os.environ.get('HGPPT_MPL_FONT')
    if override:
        return override
    _register_cjk_font_files()
    installed = {f.name for f in font_manager.fontManager.ttflist}
    for name in CJK_FONT_CANDIDATES:
        if name in installed:
            return name
    return None


def _assert_cjk_glyphs(family):
    """Two different 汉字 must measure differently; identical boxes = tofu.

    Takes the family string, not plt.rcParams['font.family'] — matplotlib
    normalises that setting to a list, which findfont() cannot hash.
    """
    global _CJK_GLYPHS_OK
    if _CJK_GLYPHS_OK:
        return
    from PIL import ImageFont
    from matplotlib import font_manager
    path = font_manager.findfont(font_manager.FontProperties(family=family),
                                 fallback_to_default=True)
    try:
        font = ImageFont.truetype(path, 24)
    except Exception:
        return
    if font.getbbox('永') == font.getbbox('国'):
        raise RuntimeError(
            f"CJK glyph self-check failed: {path} renders different 汉字 as the "
            f"same shape (tofu). Charts would look fine in code and be unreadable "
            f"in the deck. Install a CJK font or set HGPPT_MPL_FONT=<family>."
        )
    _CJK_GLYPHS_OK = True


def _mpl():
    try:
        import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
    except ImportError:
        raise RuntimeError(
            "The chart_* helpers (matplotlib PNG previews) need matplotlib, which "
            "is an optional dependency: pip install matplotlib\n"
            "Final decks must use native pptx charts anyway (SKILL.md rule 5) — "
            "matplotlib is only for the HTML/render preview path."
        )
    family = _resolve_cjk_font()
    if family is None:
        raise RuntimeError(
            "No CJK font found. Tried: " + ", ".join(CJK_FONT_CANDIDATES) +
            ". Chart labels would render as boxes — install one of these, or set "
            "HGPPT_MPL_FONT=<family> to point at the font you do have."
        )
    plt.rcParams['font.family'] = family
    plt.rcParams['axes.unicode_minus'] = False
    _assert_cjk_glyphs(family)
    return plt

def chart_donut(out, value, rest=None, center=None, size_in=1.04, dpi=220,
                colors=('#B01F24','#D3D6D9'), cutout=0.66, bg=BOXHEX):
    """Donut/gauge. value+rest, optional center text (e.g. '98.7%')."""
    plt=_mpl(); rest=(100-value) if rest is None else rest
    fig,ax=plt.subplots(figsize=(size_in,size_in),dpi=dpi); fig.patch.set_facecolor(bg)
    ax.pie([value,rest],colors=list(colors),startangle=90,counterclock=False,
           wedgeprops=dict(width=1-cutout,edgecolor=bg,linewidth=1))
    if center: ax.text(0,0,center,ha='center',va='center',fontsize=15,fontweight='bold',color='#B01F24')
    ax.set(aspect='equal'); fig.tight_layout(pad=0); fig.savefig(out,facecolor=bg); plt.close(); return out

def chart_bars(out, cats, values, colors=None, baseline=None, fmt='{:.2f}×',
               figsize=(7.0,1.5), dpi=150, ymax=None, bg=BOXHEX):
    """Vertical bars with value labels. colors: list per bar. baseline: dashed y line."""
    plt=_mpl(); fig,ax=plt.subplots(figsize=figsize,dpi=dpi); fig.patch.set_facecolor(bg); ax.set_facecolor(bg)
    cols=colors or ['#B01F24']*len(values)
    ax.bar(range(len(cats)),values,0.62,color=cols)
    for i,v in enumerate(values): ax.text(i,v+(max(values)*0.02),fmt.format(v),ha='center',va='bottom',fontsize=8.5,color='#B01F24',fontweight='bold')
    if baseline is not None: ax.axhline(baseline,color='#9a9a9a',lw=0.7,ls='--',zorder=0)
    ax.set_ylim(0, ymax or max(values)*1.18); ax.set_xticks(range(len(cats))); ax.set_xticklabels(cats,fontsize=9.5,color='#262626')
    ax.tick_params(axis='y',labelsize=8,colors='#9a9a9a')
    for s in ['top','right']: ax.spines[s].set_visible(False)
    for s in ['left','bottom']: ax.spines[s].set_color('#ddd')
    fig.tight_layout(pad=0.3); fig.savefig(out,facecolor=bg); plt.close(); return out

def chart_lines(out, x, series, figsize=(4.16,1.42), dpi=150, bg=BOXHEX):
    """series=[(label,values,color,dashed?),...]. Lower-is-better runtime lines etc."""
    plt=_mpl(); fig,ax=plt.subplots(figsize=figsize,dpi=dpi); fig.patch.set_facecolor(bg); ax.set_facecolor(bg)
    for label,vals,color,*dash in series:
        ax.plot(x,vals,color=color,lw=2.3,marker='o',ms=4,label=label,ls='--' if (dash and dash[0]) else '-')
    ax.tick_params(labelsize=8,colors='#727272')
    for s in ['top','right']: ax.spines[s].set_visible(False)
    for s in ['left','bottom']: ax.spines[s].set_color('#ddd')
    ax.grid(axis='y',color='#eee',lw=0.6); ax.set_axisbelow(True)
    ax.legend(fontsize=8,frameon=False,loc='upper right')
    fig.tight_layout(pad=0.3); fig.savefig(out,facecolor=bg); plt.close(); return out

def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text=text

# QA after save:
#   soffice --headless --convert-to pdf --outdir /tmp out.pptx
#   pdftoppm -png -r 200 /tmp/out.pdf /tmp/q   # then Read /tmp/q-1.png, crop to verify
