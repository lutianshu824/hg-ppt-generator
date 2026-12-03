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
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image

PX = 9525
def E(px): return Emu(int(px * PX))

# palette
RED=RGBColor(0xB0,0x1F,0x24); DRED=RGBColor(0x80,0x00,0x20); WHITE=RGBColor(0xFF,0xFF,0xFF)
INK=RGBColor(0x26,0x26,0x26); GRAY=RGBColor(0x72,0x72,0x72); LGRAY=RGBColor(0x9A,0x9A,0x9A)
MGRAY=RGBColor(0x55,0x55,0x55); CARDBG=RGBColor(0xF7,0xF2,0xF2); BOXBG=RGBColor(0xFA,0xF5,0xF5)
PINK=RGBColor(0xFF,0xD9,0xDB); UNDER=RGBColor(0xE6,0xD5,0xD6); ICBG=RGBColor(0xC7,0x3A,0x3F)
REDBG=RGBColor(0xFB,0xEA,0xEA); BOXHEX='#FAF5F5'

from paths import GREY_TEMPLATE
DEFAULT_TEMPLATE=GREY_TEMPLATE
CONTENT_LAYOUT=11  # 2_自定义版式 (0 placeholders) in 海光灰底模板

def vw(s, size=8.5):
    """Approx text width in px at font `size` (pt). CJK~1.05*size, ascii~0.6*size.
    Use for sizing pills/badges so text doesn't wrap or overflow."""
    return sum((1.05*size) if ord(c) > 0x2e80 else (0.6*size) for c in s)

def blank_slide(template=DEFAULT_TEMPLATE, layout=CONTENT_LAYOUT):
    """Return (prs, slide): a single blank content slide on the grey template
    (keeps the template background image). All template slides removed first."""
    prs = Presentation(template)
    while len(prs.slides) > 0:
        rId = prs.slides._sldIdLst[0].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        if rId: prs.part.drop_rel(rId)
        prs.slides._sldIdLst.remove(prs.slides._sldIdLst[0])
    s = prs.slides.add_slide(prs.slide_layouts[layout])
    for sh in list(s.shapes): sh._element.getparent().remove(sh._element)
    return prs, s

class P:
    """Thin python-pptx wrapper, all coords in 1280x720 px (EMU=px*9525)."""
    def __init__(self, slide): self.s = slide
    def rect(self,x,y,w,h,fill=None,line=None,lw=1.0,rounded=False,oval=False):
        shp=MSO_SHAPE.OVAL if oval else (MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE)
        sh=self.s.shapes.add_shape(shp,E(x),E(y),E(w),E(h)); sh.shadow.inherit=False
        if fill is not None: sh.fill.solid(); sh.fill.fore_color.rgb=fill
        else: sh.fill.background()
        if line is not None: sh.line.color.rgb=line; sh.line.width=Pt(lw)
        else: sh.line.fill.background()
        return sh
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
            r=p.add_run(); r.text=txt; r.font.size=Pt(sz); r.font.bold=bd; r.font.color.rgb=col; r.font.name='Microsoft YaHei'
        return p
    def para(self,x,y,w,h,txt,size,bold,color,align=PP_ALIGN.LEFT,space=None,anchor=None):
        return self.runs(self.tb(x,y,w,h,anchor),[(txt,size,bold,color)],align,space)
    def pill(self,x,y,text,size,fill,textcol,h=17,padx=9,align_right=None,bold=True):
        """Rounded pill auto-sized to text. align_right: right edge x (right-justify)."""
        w=vw(text,size)+padx*2
        px=(align_right-w) if align_right is not None else x
        self.rect(px,y,w,h,fill=fill,rounded=True)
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


def header(p, title, sub, pn, sidebar_label):
    """Standard 海光 page chrome: title(21pt red)+sub(10pt gray)+red bar +
    page-number top-right + red vertical sidebar."""
    p.para(43,22,800,34,title,21,True,RED)
    p.para(43,57,800,20,sub,10,False,GRAY)
    p.rect(43,80,54,5,fill=RED)
    p.para(1168,24,92,24,pn,11,True,RGBColor(0xB5,0xB5,0xB5),align=PP_ALIGN.RIGHT)
    p.rect(24,100,30,556,fill=RED)
    p.para(24,108,30,540,'\n'.join(sidebar_label),12,True,WHITE,align=PP_ALIGN.CENTER,space=1.0,anchor=MSO_ANCHOR.TOP)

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
