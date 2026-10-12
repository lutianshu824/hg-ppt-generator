#!/usr/bin/env python3
"""
ppt_geometry.py — 参数化几何 shape 生成器（hg-ppt-generator 几何组件库）

来源：对模板池 101 页 DNAPPT 母版逐 shape 拆解 + 解析推导 + 渲染验证（原型参数与构造法
见 SKILL.md references/02-GeoKit几何配方.md）。
全部输出**矢量 prstGeom shape**，非 table/色块。颜色默认走技能标准色 #B01F24，可传参覆盖。

⚠ 关键内置修复：python-pptx 写 blockArc/弧/扇角度 adjustment 用错单位(×100000)，
   OOXML 角度单位是 ×60000。本模块绕过 .adjustments 直接写 gd（见 _set_blockarc）。

用法：
    from ppt_geometry import GeoKit
    kit = GeoKit()                         # 默认海光红 #B01F24
    kit.donut(slide, cx=640, cy=400, outer_r=170, n=6)
    kit.funnel(slide, cx=300, top_y=120, n=4)
    kit.sunburst(slide, cx=640, cy=600, r=300, n=8)   # 半圆
    kit.cylinder_stack(slide, cx=640, top_y=120, n=3)
    kit.hub(slide, cx=640, cy=360)
    kit.mountain(slide); kit.ladder(slide)
坐标单位 px（1280×720 画布基准），内部 ×9525 转 EMU。
"""
import math, os, re, sys, atexit, tempfile
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from PIL import Image as _PIL

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from paths import ICON_DIR, FRAMEWORK_ARCHETYPE

PX = 9525
def E(px): return Emu(int(round(px * PX)))
def _rgb(h): return RGBColor.from_string(h.lstrip('#'))
def _is_light(h):
    h=h.lstrip('#'); r,g,b=int(h[0:2],16),int(h[2:4],16),int(h[4:6],16)
    return (0.299*r+0.587*g+0.114*b) > 150   # 亮底→图标用红，暗底→白

# ---- iconfont 素材库（DNAPPT 模板抽取 324 图标，已统一标准红，详 assets/icons/）----
_ICON_CACHE = {}
# Names requested but absent from assets/icons. Collected and reported once at
# exit: a missing icon draws nothing and raises nothing, so without this the
# only symptom is a diagram that is quietly emptier than intended.
_MISSING_ICONS = set()


def _flush_missing_icons():
    if _MISSING_ICONS:
        print(
            f"WARNING: {len(_MISSING_ICONS)} icon(s) not found in {ICON_DIR} — "
            f"those nodes were drawn without an icon: "
            + ", ".join(sorted(_MISSING_ICONS)),
            file=sys.stderr,
        )


atexit.register(_flush_missing_icons)
def _tinted_icon(path, hexcol):
    """把单色图标重着成 hexcol（叠红底用白、叠白底用红）。缓存临时 PNG。"""
    key=(path, hexcol)
    if key in _ICON_CACHE and os.path.exists(_ICON_CACHE[key]): return _ICON_CACHE[key]
    h=hexcol.lstrip('#'); rgb=(int(h[0:2],16),int(h[2:4],16),int(h[4:6],16))
    im=_PIL.open(path).convert("RGBA")
    im.putdata([(rgb[0],rgb[1],rgb[2],a) if a>=8 else (0,0,0,0) for (r,g,b,a) in im.getdata()])
    tmp=tempfile.NamedTemporaryFile(suffix=".png", delete=False); im.save(tmp.name)
    _ICON_CACHE[key]=tmp.name; return tmp.name
def icon_list():
    """列出可用图标文件名。"""
    return sorted(f for f in os.listdir(ICON_DIR) if f.endswith(".png")) if os.path.isdir(ICON_DIR) else []

# 海光/DNAPPT 标准色板
RED   = "B01F24"  # 主色 (skill 口径; DNAPPT 版用 A32D2D)
INK   = "262626"
DKGRY = "727272"
MIDGY = "B5B5B5"
LTGRY = "D3D6D9"
WHITE = "FFFFFF"

class GeoKit:
    def __init__(self, primary=RED, light=LTGRY, ink=INK, white=WHITE):
        self.primary=primary; self.light=light; self.ink=ink; self.white=white

    # ---------- 内部工具 ----------
    def _solid(self, sh, hexcol):
        sh.fill.solid(); sh.fill.fore_color.rgb=_rgb(hexcol); sh.line.fill.background()
    def _noline(self, sh): sh.line.fill.background()

    def _icon(self, slide, cx, cy, size, icon, tint="FFFFFF", badge=False):
        """嵌图标。icon=assets/icons 文件名或绝对路径。tint 重着色(红底默认白/白底传红)。
        badge=True 加白色圆底(白底+红图标 DNAPPT 风)。"""
        if not icon: return None
        path = icon if os.path.isabs(icon) else os.path.join(ICON_DIR, icon)
        if not os.path.exists(path):
            _MISSING_ICONS.add(os.path.basename(icon))
            return None
        if badge:
            b=slide.shapes.add_shape(MSO_SHAPE.OVAL, E(cx-size*0.72),E(cy-size*0.72),E(size*1.44),E(size*1.44))
            self._solid(b, self.white)
            tint = tint or self.primary
        src = _tinted_icon(path, tint) if tint else path
        return slide.shapes.add_picture(src, E(cx-size/2), E(cy-size/2), E(size), E(size))

    def _set_blockarc(self, sh, start_deg, end_deg, inner_frac):
        """直接写 gd：角度×60000，内径比×100000。绕过 python-pptx 角度 bug。"""
        geom = sh._element.find('.//'+qn('a:prstGeom'))
        av = geom.find(qn('a:avLst'))
        for gd in list(av): av.remove(gd)
        def addgd(name, val):
            g = av.makeelement(qn('a:gd'), {'name':name,'fmla':f'val {int(round(val))}'})
            av.append(g)
        addgd('adj1', start_deg*60000)
        addgd('adj2', end_deg*60000)
        addgd('adj3', inner_frac*100000)

    # ---------- 1. 甜甜圈环 (验证✅ s54) ----------
    def donut(self, slide, cx, cy, outer_r, n=6, inner_frac=0.52, gap_deg=3,
              colors=None, hub=True, start_top=True, icons=None, icon_size=44):
        """N 等分扇环。colors=填充色列表(循环)。icons=每段图标文件名列表(嵌段中心，自动反白/红)。"""
        colors = colors or [self.primary, self.light]
        side = outer_r*2; left, top = cx-outer_r, cy-outer_r
        base = -90 if start_top else 0   # -90°=12点钟
        mid_r = outer_r*(1+inner_frac)/2
        shapes=[]
        for k in range(n):
            a0 = base + k*360/n + gap_deg/2
            a1 = base + (k+1)*360/n - gap_deg/2
            col = colors[k % len(colors)]
            sh = slide.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, E(left),E(top),E(side),E(side))
            self._set_blockarc(sh, a0, a1, inner_frac)
            self._solid(sh, col)
            shapes.append(sh)
            if icons:
                ic = icons[k % len(icons)]
                ma = math.radians(base + (k+0.5)*360/n)
                ix, iy = cx+mid_r*math.cos(ma), cy+mid_r*math.sin(ma)
                tint = self.primary if _is_light(col) else self.white
                self._icon(slide, ix, iy, icon_size, ic, tint=tint)
        if hub:
            self._concentric(slide, cx, cy, outer_r*inner_frac*1.04)
        return shapes

    # ---------- 2. 半圆 sunburst (验证✅ s3) ----------
    def sunburst(self, slide, cx, cy, r, n=8, inner_frac=0.45, gap_deg=2,
                 colors=None, span_deg=180, start_deg=180, icons=None, icon_size=40):
        """半圆(默认180°)分 N 扇。正角系：0°=3点钟,顺时针+；
        start_deg=180(9点钟)扫 span 到 360(经顶 270 到 3点钟)=向上开口扇。
        ⚠ 用正角[180,360]，勿用≤-180负角(LibreOffice 会绕成整圈)。"""
        colors = colors or [self.primary, self.light]
        side=r*2; left,top=cx-r, cy-r
        mid_r = r*(1+inner_frac)/2
        shapes=[]
        step=span_deg/n
        for k in range(n):
            a0 = start_deg + k*step + gap_deg/2
            a1 = start_deg + (k+1)*step - gap_deg/2
            col = colors[k % len(colors)]
            sh = slide.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, E(left),E(top),E(side),E(side))
            self._set_blockarc(sh, a0, a1, inner_frac)
            self._solid(sh, col)
            shapes.append(sh)
            if icons:
                ma = math.radians(start_deg + (k+0.5)*step)
                ix, iy = cx+mid_r*math.cos(ma), cy+mid_r*math.sin(ma)
                tint = self.primary if _is_light(col) else self.white
                self._icon(slide, ix, iy, icon_size, icons[k % len(icons)], tint=tint)
        return shapes

    def _concentric(self, slide, cx, cy, r):
        """中心同心三层：白 / 红描边 / 红实心。"""
        def oval(rad, fill, stroke=None):
            o=slide.shapes.add_shape(MSO_SHAPE.OVAL, E(cx-rad),E(cy-rad),E(rad*2),E(rad*2))
            if fill: o.fill.solid(); o.fill.fore_color.rgb=_rgb(fill)
            else: o.fill.background()
            if stroke: o.line.color.rgb=_rgb(stroke); o.line.width=Pt(1.5)
            else: o.line.fill.background()
            return o
        oval(r, self.white)
        oval(r*0.84, None, stroke=self.primary)
        oval(r*0.58, self.primary)

    # ---------- 3. 垂直漏斗 (验证✅ s14) ----------
    def funnel(self, slide, cx, top_y, n=4, top_w=240, bot_w=70, height=300,
               band_gap=6, colors=None, stem=True):
        """N 层 trapezoid 逐层收窄。freeform polygon。"""
        colors = colors or [self.primary, "C0524F"]
        def hw(y): return (top_w + (bot_w-top_w)*(y-top_y)/height)/2
        bh=height/n
        shapes=[]
        for i in range(n):
            yt=top_y+i*bh; yb=yt+bh-band_gap
            tw=hw(yt); bw=hw(yb)
            sh=self._polygon(slide, [(cx-tw,yt),(cx+tw,yt),(cx+bw,yb),(cx-bw,yb)])
            self._solid(sh, colors[i % len(colors)])
            shapes.append(sh)
        if stem:
            sy=top_y+height
            st=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, E(cx-bot_w/2),E(sy),E(bot_w),E(36))
            self._solid(st, self.primary); shapes.append(st)
        return shapes

    # ---------- 4. 倒金字塔 (s36) ----------
    def pyramid_inverted(self, slide, cx, top_y, n=3, top_w=300, height=240, gap=6, colors=None):
        colors = colors or [self.primary, self.light]
        bh=height/n
        shapes=[]
        for i in range(n):
            yt=top_y+i*bh; yb=yt+bh-gap
            tw=(top_w*(n-i)/n)/2; bw=(top_w*(n-i-1)/n)/2 if i<n-1 else top_w*0.06
            sh=self._polygon(slide,[(cx-tw,yt),(cx+tw,yt),(cx+bw,yb),(cx-bw,yb)])
            self._solid(sh, colors[i % len(colors)]); shapes.append(sh)
        return shapes

    # ---------- 5. 堆叠圆柱 (s7) ----------
    def cylinder_stack(self, slide, cx, top_y, n=3, w=300, body_h=90, gap=14, colors=None):
        """每层 = rect 柱身 + 上下扁 ellipse 盖(比0.19)。"""
        colors = colors or [self.primary, "8B1A1F", "C0524F"]
        cap_h=w*0.19
        shapes=[]
        y=top_y
        for i in range(n):
            col=colors[i % len(colors)]
            body=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, E(cx-w/2),E(y),E(w),E(body_h))
            self._solid(body,col)
            bot=slide.shapes.add_shape(MSO_SHAPE.OVAL, E(cx-w/2),E(y+body_h-cap_h/2),E(w),E(cap_h)); self._solid(bot,col)
            top=slide.shapes.add_shape(MSO_SHAPE.OVAL, E(cx-w/2),E(y-cap_h/2),E(w),E(cap_h))
            top.fill.solid(); top.fill.fore_color.rgb=_rgb(col)
            top.line.color.rgb=_rgb(self.white); top.line.width=Pt(1)
            shapes += [body,bot,top]
            y += body_h + gap
        return shapes

    # ---------- 6. 中心辐射 hub (s46) ----------
    def hub(self, slide, cx, cy, n_per_side=4, card_w=235, card_h=80,
            margin=60, slide_w=1280, ring_outer=200):
        """中心同心圆 + 左右双列 roundRect 卡 + 红点连接。"""
        # center concentric
        for rad,fill,stroke in [(ring_outer/2,self.white,None),
                                (ring_outer*0.62/2,self.primary,None),
                                (ring_outer*0.34/2,self.white,None)]:
            o=slide.shapes.add_shape(MSO_SHAPE.OVAL, E(cx-rad),E(cy-rad),E(rad*2),E(rad*2))
            o.fill.solid(); o.fill.fore_color.rgb=_rgb(fill); self._noline(o)
        # cards
        avail_top=cy-ring_outer; rows=n_per_side; pitch=(ring_outer*2.0)/rows if rows else 0
        ys=[cy-ring_outer+ i*( (ring_outer*2)/max(rows-1,1) ) for i in range(rows)] if rows>1 else [cy]
        shapes=[]
        for col_x in (margin, slide_w-margin-card_w):
            for yy in ys:
                c=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, E(col_x),E(yy-card_h/2),E(card_w),E(card_h))
                c.fill.background(); c.line.color.rgb=_rgb(self.primary); c.line.width=Pt(1.25)
                shapes.append(c)
                dotx = col_x+card_w+10 if col_x<cx else col_x-20
                dot=slide.shapes.add_shape(MSO_SHAPE.OVAL, E(dotx),E(yy-10),E(20),E(20)); self._solid(dot,self.primary)
        return shapes

    # ---------- 7. 分层山峰 (s42) ----------
    def mountain(self, slide, cx=640, base_y=680, width=1280, height=440, layers=2, colors=None):
        colors = colors or [self.primary, "8B1A1F"]  # 红 + 深红内层(仿 grad accent2→accent1)
        shapes=[]
        for i in range(layers):
            w=width*(1-0.08*i); h=height*(1-0.06*i)
            apex=(cx, base_y-h); l=(cx-w/2, base_y); r=(cx+w/2, base_y)
            sh=self._polygon(slide,[apex,r,l]); self._solid(sh, colors[i%len(colors)])
            shapes.append(sh)
        return shapes

    # ---------- 8. 对角阶梯 (s6) ----------
    def ladder(self, slide, x0=80, y0=560, n=5, x_step=234, y_step=-58, node_d=88,
               colors=None, icons=None, icon_size=46):
        """节点沿 −13.9° 上升线 (默认步距 234 / 降 58)。icons=每节点白图标。"""
        col=self.primary
        shapes=[]
        for i in range(n):
            x=x0+i*x_step; y=y0+i*y_step
            node=slide.shapes.add_shape(MSO_SHAPE.OVAL, E(x-node_d/2),E(y-node_d/2),E(node_d),E(node_d)); self._solid(node,col)
            shapes.append(node)
            if icons:
                self._icon(slide, x, y, icon_size, icons[i % len(icons)], tint=self.white)
        return shapes

    def _polygon(self, slide, pts):
        """freeform polygon from px points."""
        from pptx.util import Emu
        xs=[p[0] for p in pts]; ys=[p[1] for p in pts]
        fb=slide.shapes.build_freeform(E(pts[0][0]), E(pts[0][1]), scale=1.0)
        fb.add_line_segments([(E(x),E(y)) for x,y in pts[1:]], close=True)
        sh=fb.convert_to_shape()
        return sh


# ============================================================
# 文本 → 几何 确定性预路由（严谨 + 符合人性的隐喻映射）
# ============================================================
# 设计原则：只在**语义信号清晰**时命中(score≥2 且领先≥1)，否则返回 None 交模型判断(守 Rule 5)。
# 每档的 metaphor = 为何这个形最贴合人脑直觉(形与义同构)。
ARCHETYPES = [
  dict(key="funnel", fn="funnel",
       kw=["漏斗","转化率","转化阶段","转化路径","获客","留存","层层筛","逐级递减","收口","流量转化","成单","线索"],
       metaphor="上宽下窄=量层层筛减；人脑见漏斗即懂'越往后越少'", items=(3,5),
       icons_hint=["放大镜/筛","用户","成交/握手"]),
  dict(key="pyramid_inverted", fn="pyramid_inverted",
       kw=["金字塔","层层聚焦","收窄聚焦","占比收敛","聚焦","收敛","由大到小"],
       metaphor="倒三角=逐层收敛聚焦；与'漏斗'区别在强调'占比/聚焦'而非'转化流失'", items=(3,4),
       icons_hint=["靶心","聚焦"]),
  dict(key="donut", fn="donut",
       kw=["循环","闭环","周期","迭代","周而复始","流转闭环","生态体系","闭环管理","核心策略","六大","五大","良性循环"],
       metaphor="环形无起止=周而复始/完整闭环体系；并列要素绕一圈表'缺一不可'", items=(4,8),
       icons_hint=["各环节主题图标(产品/用户/成本/服务...)"]),
  dict(key="hub", fn="hub",
       kw=["为核心","以..为中心","中心辐射","枢纽","一核","统领","核心竞争力","围绕","辐射","驱动其余"],
       metaphor="一中心多支放射='一核统领多支'；中心醒目=主次分明", items=(4,8),
       icons_hint=["中心=核心概念","四周=支撑要素"]),
  dict(key="cylinder_stack", fn="cylinder_stack",
       kw=["分层架构","层级","技术栈","底层","中台","平台层","自底向上","堆叠","支撑层","基础设施","三层架构","四层"],
       metaphor="立体层叠=自下而上层层支撑；下层托上层符合'地基→楼'直觉", items=(2,5),
       icons_hint=["每层=该层职能"]),
  dict(key="sunburst", fn="sunburst",
       kw=["多维度","全景","半圆展开","扇形展开","放射分层","全维","多维并列","布局全景"],
       metaphor="半圆多扇=多维度并列同时展开；扇形发散表'同源多面'", items=(6,8),
       icons_hint=["每维度主题图标"]),
  dict(key="mountain", fn="mountain",
       kw=["历程","里程碑","发展史","二十载","征程","攀登","峥嵘","发展历程","一路走来","跨越式","历史节点"],
       metaphor="攀登山峰=奋进历程,高潮在顶；坡上里程碑=拾阶而上的成就感", items=(4,9),
       icons_hint=["里程碑事件图标"]),
  dict(key="ladder", fn="ladder",
       kw=["时间轴","逐年","逐月","阶段递进","路线图","拾级","逐阶","逐步推进","时序","按年","分阶段","step"],
       metaphor="对角阶梯=拾级而上,分阶段稳步递进；斜向上='持续向好'的乐观叙事", items=(3,6),
       icons_hint=["每阶段主题图标"]),
]
_CN_NUM={"二":2,"两":2,"三":3,"四":4,"五":5,"六":6,"七":7,"八":8,"九":9}
def _guess_items(text):
    m=re.search(r'([二两三四五六七八九])大', text)
    if m: return _CN_NUM[m.group(1)]
    m=re.search(r'(\d+)\s*(大|个|步|阶段|层|项|环节|维度)', text)
    if m: return int(m.group(1))
    return None

def classify_geometry(text, items=None):
    """文本→几何原型 确定性预路由。返回 {key,fn,reason,metaphor,icons_hint,confidence} 或 None(交模型判断)。
    只在信号清晰时命中；模糊一律 None，由 Claude 按 SKILL.md 决策树判断(Rule 5)。"""
    if items is None: items=_guess_items(text)
    scored=[]
    for a in ARCHETYPES:
        hits=[k for k in a["kw"] if k.replace("..","") in text or k in text]
        s=len(hits)
        if items and a["items"][0]<=items<=a["items"][1]: s+=1
        scored.append((s, hits, a))
    scored.sort(key=lambda z:-z[0])
    top, hits, a = scored[0]
    second = scored[1][0] if len(scored)>1 else 0
    if top>=2 and (top-second)>=1:
        return dict(key=a["key"], fn=a["fn"], confidence=top,
                    reason=f"命中 {hits}"+(f" + items={items}" if items else ""),
                    metaphor=a["metaphor"], icons_hint=a["icons_hint"])
    return None   # 信号不足 → 交模型判断


# ---- framework 模板原型标签（模板优先路由用）----
_FW_TAGS=None
def _load_fw_tags():
    """Archetype tags per framework slide. Unreadable file warns: route_geometry
    would otherwise downgrade every request from 'template' to 'geokit' — same
    request, different-looking page, no error."""
    global _FW_TAGS
    if _FW_TAGS is None:
        import json
        try:
            with open(FRAMEWORK_ARCHETYPE) as f:
                _FW_TAGS={int(k):v for k,v in json.load(f)["tags"].items()}
        except Exception as e:
            print(f"WARNING: cannot read {FRAMEWORK_ARCHETYPE} ({e}) — "
                  f"route_geometry falls back to geokit/model for every request, "
                  f"so template-first routing is off.", file=sys.stderr)
            _FW_TAGS={}
    return _FW_TAGS

def route_geometry(text, items=None):
    """**模板优先 / GeoKit 兜底 / 模糊交模型**。返回:
      {mode:'template', archetype, candidates:[slide_idx...], geokit_fn, ...}  ← 有匹配模板,优先 pick+fill
      {mode:'geokit',   archetype, fn, icons_hint, ...}                       ← 无匹配模板,GeoKit 程序生成
      {mode:'model'}                                                          ← 信号不足,交 Claude 决策树判断
    """
    r=classify_geometry(text, items)
    if not r: return {"mode":"model"}
    tags=_load_fw_tags()
    cands=sorted(sid for sid,a in tags.items() if a==r["key"])
    if cands:
        return {"mode":"template","archetype":r["key"],"candidates":cands,
                "geokit_fn":r["fn"],"reason":r["reason"],"metaphor":r["metaphor"],
                "icons_hint":r["icons_hint"]}
    return {"mode":"geokit","archetype":r["key"],"fn":r["fn"],
            "reason":r["reason"],"metaphor":r["metaphor"],"icons_hint":r["icons_hint"]}


# ---------- 自测 demo ----------
if __name__ == "__main__":
    from pptx import Presentation
    # --- classify 测试 ---
    tests=["新产品开发的六大核心策略，缺一不可形成闭环",
           "营销漏斗：100%曝光→30%意向→10%成单，转化率逐级递减",
           "以购买理由为核心，围绕中心辐射五大支撑要素",
           "企业发展历程，奋进二十载，里程碑一路攀登",
           "按年分阶段推进的产品路线图，逐年递进上升",
           "今天天气不错"]
    for t in tests:
        print("CLASSIFY:", classify_geometry(t), "<=", t[:20])
    # --- 带图标渲染验证 ---
    ic = icon_list()
    pick = [ic[i] for i in (5,40,80,120,160,200,240,280)] if len(ic)>=280 else ic[:8]
    prs=Presentation(); prs.slide_width=E(1280); prs.slide_height=E(720)
    kit=GeoKit(); blank=prs.slide_layouts[6]
    s=prs.slides.add_slide(blank); kit.donut(s, 360,360,180,n=6, icons=pick)
    s2=prs.slides.add_slide(blank); kit.sunburst(s2, 640,500,320,n=8, icons=pick)
    s3=prs.slides.add_slide(blank); kit.ladder(s3, x0=160,y0=560,n=5, icons=pick)
    out=os.path.join(tempfile.gettempdir(), "geokit_icons.pptx")
    prs.save(out); print("saved", out)
