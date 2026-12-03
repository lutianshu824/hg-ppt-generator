#!/usr/bin/env python3
"""
ppt_geometry.py — 参数化几何 shape 生成器（hg-ppt-generator 几何组件库）

来源：对模板池 101 页 DNAPPT 母版逐 shape 拆解 + 解析推导 + 渲染验证（原型参数与构造法
见 SKILL.md references/02-GeoKit几何配方.md）。
几何、文字与连线为原生 PPT 对象，图标可嵌入 PNG。颜色默认使用海光红 #B01F24。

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
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from PIL import Image as _PIL

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from paths import ICON_DIR

PX = 9525
def E(px): return Emu(int(round(px * PX)))
def _rgb(h): return RGBColor.from_string(h.lstrip('#'))
def _is_light(h):
    h=h.lstrip('#'); r,g,b=int(h[0:2],16),int(h[2:4],16),int(h[4:6],16)
    return (0.299*r+0.587*g+0.114*b) > 150   # 亮底→图标用红，暗底→白

# ---- iconfont 素材库（DNAPPT 模板抽取 324 图标，已统一标准红，详 assets/icons/）----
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
@lru_cache(maxsize=128)
def _icon_bytes(path, tint):
    """Return the alpha-cropped glyph and its size, ready to embed."""
    with _PIL.open(path) as source:
        image = source.convert("RGBA")
    alpha = image.getchannel("A")
    bounds = alpha.getbbox()
    if not bounds:
        raise ValueError(f"Empty icon: {path}")
    image = image.crop(bounds)
    if tint:
        color = tuple(_rgb(tint))
        tinted = _PIL.new("RGBA", image.size, (*color, 255))
        tinted.putalpha(image.getchannel("A"))
        image = tinted
    stream = BytesIO()
    image.save(stream, format="PNG")
    return stream.getvalue(), image.size


def icon_list():
    """列出可用图标文件名。"""
    return sorted(f for f in os.listdir(ICON_DIR) if f.endswith(".png")) if os.path.isdir(ICON_DIR) else []

# Reuse the line icons from the existing asset library. Keys are stable API names.
SEMANTIC_ICONS = {
    "server": (34, ("服务器", "计算节点", "物理机", "server")),
    "router": (32, ("路由器", "请求分发", "router", "网关")),
    "network": (243, ("集合通信", "通信", "互联", "网络", "rdma")),
    "chip": (225, ("设备与驱动", "加速卡", "芯片", "dcu")),
    "api": (212, ("应用接入", "服务接口", "api")),
    "model": (6, ("推理框架", "确认模型", "模型", "sglang", "vllm")),
    "toolkit": (245, ("准备环境", "开发工具包", "运行环境", "工具包", "dtk")),
    "data": (64, ("加载权重", "数据导入", "权重")),
    "cache": (268, ("kv cache", "缓存")),
    "verify": (118, ("验证精度", "验证", "验收", "核对")),
    "benchmark": (224, ("对比性能", "基准", "压测", "耗时", "时延")),
    "monitor": (224, ("运行监控", "监控", "观测")),
    "document": (67, ("部署指引", "报告", "文档", "手册")),
    "container": (206, ("容器", "镜像", "docker")),
    "security": (74, ("安全", "鉴权", "防护")),
    "cloud": (42, ("云端", "云服务", "cloud")),
    "search": (76, ("检索", "查询", "搜索")),
    "delivery": (13, ("交付", "合作", "签约")),
}


def suggest_icon(label):
    """Pick the longest known label match. Leave ambiguous matches empty."""
    text = label.casefold()
    hits = []
    for key, (_, aliases) in SEMANTIC_ICONS.items():
        for alias in aliases:
            if alias.isascii():
                found = re.search(r"(?<![a-z0-9])" + re.escape(alias) + r"(?![a-z0-9])", text)
            else:
                found = alias in text
            if found:
                hits.append((len(alias), key))
    if not hits:
        return None
    longest = max(length for length, _ in hits)
    keys = {key for length, key in hits if length == longest}
    return keys.pop() if len(keys) == 1 else None


# 海光/DNAPPT 标准色板
RED   = "B01F24"  # 主色 (skill 口径; DNAPPT 版用 A32D2D)
INK   = "262626"
DKGRY = "727272"
MIDGY = "B5B5B5"
LTGRY = "D3D6D9"
WHITE = "FFFFFF"
PALE  = "F7F2F2"

class GeoKit:
    def __init__(self, primary=RED, light=LTGRY, ink=INK, white=WHITE):
        self.primary=primary; self.light=light; self.ink=ink; self.white=white

    # ---------- 内部工具 ----------
    def _solid(self, sh, hexcol):
        sh.fill.solid()
        sh.fill.fore_color.rgb = _rgb(hexcol)
        sh.line.fill.background()
        sh.shadow.inherit = False

    def icon(self, slide, cx, cy, size, icon, tint="FFFFFF", badge=False):
        """Embed a semantic key, a library filename, or an absolute image path."""
        if not icon:
            return None
        if icon in SEMANTIC_ICONS:
            icon = f"icon_{SEMANTIC_ICONS[icon][0]:03d}.png"
        path = Path(ICON_DIR) / icon
        if not path.is_file():
            _MISSING_ICONS.add(path.name)
            return None
        if badge:
            diameter = size * 1.44
            base = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, E(cx - diameter / 2), E(cy - diameter / 2),
                E(diameter), E(diameter),
            )
            self._solid(base, self.white)
            tint = tint or self.primary
        data, (iw, ih) = _icon_bytes(str(path), tint)
        scale = size / max(iw, ih)
        w, h = iw * scale, ih * scale
        return slide.shapes.add_picture(BytesIO(data), E(cx - w / 2), E(cy - h / 2), E(w), E(h))

    # Keep the original name for existing component callers.
    _icon = icon

    def connect(self, slide, start, end, *, color=MIDGY, width=1.25, arrow=False, dashed=False):
        """Native PowerPoint connector. start/end are (x, y) pairs in px."""
        connector = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, E(start[0]), E(start[1]), E(end[0]), E(end[1])
        )
        connector.line.color.rgb = _rgb(color)
        connector.line.width = Pt(width)
        if dashed:
            connector.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        if arrow:
            head = OxmlElement("a:tailEnd")
            head.set("type", "triangle")
            connector.line._get_or_add_ln().append(head)
        return connector

    def _set_blockarc(self, sh, start_deg, end_deg, inner_frac):
        """DrawingML stores normalized angles and thickness relative to the diameter."""
        geom = sh._element.find('.//' + qn('a:prstGeom'))
        guides = geom.find(qn('a:avLst'))
        for child in list(guides):
            guides.remove(child)
        values = {
            "adj1": round(start_deg * 60000) % 21600000,
            "adj2": round(end_deg * 60000) % 21600000,
            "adj3": round((1 - inner_frac) * 50000),
        }
        for name, value in values.items():
            guides.append(guides.makeelement(qn('a:gd'), {"name": name, "fmla": f"val {value}"}))

    # ---------- 1. 甜甜圈环 (验证✅ s54) ----------
    def donut(self, slide, cx, cy, outer_r, n=6, inner_frac=0.52, gap_deg=3,
              colors=None, hub=True, start_top=True, icons=None, icon_size=44):
        """N 等分扇环。colors=填充色列表(循环)。icons=每段图标文件名列表(嵌段中心，自动反白/红)。"""
        self._check_arc(n, inner_frac, gap_deg, 360)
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
        """半圆默认从 9 点钟经过顶部扫到 3 点钟。"""
        self._check_arc(n, inner_frac, gap_deg, span_deg)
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

    @staticmethod
    def _check_arc(n, inner_frac, gap_deg, span):
        if n < 1 or not 0 <= inner_frac < 1 or not 0 < span <= 360 or not 0 <= gap_deg < span / n:
            raise ValueError("Arc needs positive segment width and 0 <= inner_frac < 1.")

    def _concentric(self, slide, cx, cy, r):
        """中心同心三层：白 / 红描边 / 红实心。"""
        def oval(rad, fill, stroke=None):
            o=slide.shapes.add_shape(MSO_SHAPE.OVAL, E(cx-rad),E(cy-rad),E(rad*2),E(rad*2))
            o.shadow.inherit = False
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
            margin=60, slide_w=1280, ring_outer=200, *, side_counts=None, row_span=None):
        """Draw a central node and independent left/right groups. Return cards in input order."""
        counts = side_counts if side_counts is not None else (n_per_side, n_per_side)
        span = ring_outer * 2 if row_span is None else row_span
        columns = []
        for x, count in zip((margin, slide_w - margin - card_w), counts):
            edge = x + card_w if x < cx else x
            positions = [
                cy + (i / (count - 1) - 0.5) * span if count > 1 else cy
                for i in range(count)
            ]
            for y in positions:
                self.connect(slide, (cx, cy), (edge, y))
            columns.append((x, positions))

        radius = ring_outer / 2
        core = slide.shapes.add_shape(MSO_SHAPE.OVAL, E(cx-radius), E(cy-radius),
                                      E(ring_outer), E(ring_outer))
        self._solid(core, self.primary)
        shapes = []
        for x, positions in columns:
            for y in positions:
                card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                              E(x), E(y-card_h/2), E(card_w), E(card_h))
                card.adjustments[0] = 0.10
                self._solid(card, PALE)
                shapes.append(card)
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
        colors = colors or [self.primary]
        points = [(x0 + i * x_step, y0 + i * y_step) for i in range(n)]
        for start, end in zip(points, points[1:]):
            self.connect(slide, start, end)
        shapes = []
        for i, (x, y) in enumerate(points):
            col = colors[i % len(colors)]
            node = slide.shapes.add_shape(MSO_SHAPE.OVAL, E(x-node_d/2), E(y-node_d/2),
                                          E(node_d), E(node_d))
            self._solid(node, col)
            shapes.append(node)
            if icons:
                tint = self.primary if _is_light(col) else self.white
                self.icon(slide, x, y, icon_size, icons[i % len(icons)], tint=tint)
        return shapes

    def flow(self, slide, points, diameter=70):
        """Draw a horizontal sequence with arrows between native nodes."""
        radius = diameter / 2
        for (x1, y1), (x2, y2) in zip(points, points[1:]):
            self.connect(slide, (x1 + radius + 9, y1), (x2 - radius - 9, y2), arrow=True)
        for x, y in points:
            node = slide.shapes.add_shape(MSO_SHAPE.OVAL, E(x-radius), E(y-radius),
                                          E(diameter), E(diameter))
            self._solid(node, PALE)

    def stage_band(self, slide, x, y, width, height, count):
        """Draw adjacent editable chevrons with a flat entry edge."""
        tip, gap = 22, 7
        pitch = (width - tip + gap) / count
        middle = y + height / 2
        shapes = []
        for i in range(count):
            left = x + i * pitch
            right = left + pitch - gap
            points = [(left, y), (right, y), (right + tip, middle),
                      (right, y + height), (left, y + height)]
            if i:
                points.append((left + tip, middle))
            shape = self._polygon(slide, points)
            self._solid(shape, PALE)
            shape.line.color.rgb = _rgb("DDD6D6")
            shape.line.width = Pt(0.7)
            shapes.append(shape)
        return shapes

    def handoff(self, slide, source, target):
        """Join right/left ports through the corridor between adjacent steps."""
        start = (source.left + source.width, source.top + source.height // 2)
        end = (target.left, target.top + target.height // 2)
        start, end = tuple(v / PX for v in start), tuple(v / PX for v in end)
        if start[1] == end[1]:
            first = last = self.connect(slide, start, end, arrow=True, color=DKGRY)
        else:
            middle = (start[0] + end[0]) / 2
            a, b = (middle, start[1]), (middle, end[1])
            first = self.connect(slide, start, a, color=self.primary)
            self.connect(slide, a, b, color=self.primary)
            last = self.connect(slide, b, end, arrow=True, color=self.primary)
        first.begin_connect(source, 3)
        last.end_connect(target, 1)

    def junction(self, slide, left, right, *, accent=False):
        """Join two groups of ports via a vertical rail in the gap."""
        color = self.primary if accent else DKGRY
        x1 = (left[0].left + left[0].width) / PX
        x2 = right[0].left / PX
        middle = (x1 + x2) / 2
        ys = [(node.top + node.height // 2) / PX for node in (*left, *right)]
        if min(ys) != max(ys):
            self.connect(slide, (middle, min(ys)), (middle, max(ys)), color=color)
        for node, y in zip(left, ys):
            self.connect(slide, (x1, y), (middle, y), color=color).begin_connect(node, 3)
        for node, y in zip(right, ys[len(left):]):
            self.connect(slide, (middle, y), (x2, y), color=color, arrow=True).end_connect(node, 1)

    def topology(self, slide, inlet, left, right):
        """Route control and data through separate corridors. Return native segments."""
        segments = []
        def draw(start, end, **style):
            segments.append(self.connect(slide, start, end, **style))
        x, _, _, bottom = inlet
        bridge_y = (bottom + min(left[1], right[1])) / 2
        draw((x, bottom), (x, bridge_y), dashed=True, color=DKGRY)
        draw((left[0], bridge_y), (right[0], bridge_y), dashed=True, color=DKGRY)
        for cx, top, _, _ in (left, right):
            draw((cx, bridge_y), (cx, top), dashed=True, color=DKGRY, arrow=True)
        lx, lt, lw, lb = left
        rx, rt, rw, rb = right
        y = (max(lt, rt) + min(lb, rb)) / 2
        draw((lx + lw/2, y), (rx - rw/2, y), color=self.primary, width=1.8, arrow=True)
        return segments

    def venn_intersection(self, slide, left_x, right_x, cy, radius, *, outline="DDD6D6"):
        """Return the left circle, right circle, and editable overlap shape."""
        distance = right_x - left_x
        if not 0 < distance < 2 * radius:
            raise ValueError("The left and right circles must overlap without coinciding.")
        angle = math.acos(distance / (2 * radius))
        circles = []
        for cx in (left_x, right_x):
            circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, E(cx - radius), E(cy - radius),
                                            E(2 * radius), E(2 * radius))
            self._solid(circle, PALE)
            circle.line.color.rgb = _rgb(outline)
            circle.line.width = Pt(1)
            circles.append(circle)

        def arc(cx, middle):
            for step in range(33):
                radians = middle - angle + 2 * angle * step / 32
                yield cx + radius * math.cos(radians), cy + radius * math.sin(radians)

        points = [*arc(left_x, 0), *list(arc(right_x, math.pi))[1:-1]]
        lens = self._polygon(slide, points)
        self._solid(lens, self.primary)
        return circles[0], circles[1], lens

    def _polygon(self, slide, points):
        """Draw an editable freeform polygon from px points."""
        x, y = points[0]
        builder = slide.shapes.build_freeform(E(x), E(y), scale=1.0)
        builder.add_line_segments([(E(x), E(y)) for x, y in points[1:]], close=True)
        return builder.convert_to_shape()


# An explicit archetype takes precedence over text. Numeric phrases never imply a relation.
ARCHETYPES = {
    "branch_tree": ((2, 5), ("总分树", "组织树", "层级树"), (), ()),
    "dimension_compare": ((2, 6), ("同维度对照", "同维度对比", "逐项对比"), (), ()),
    "set_intersection": ((3, 3), (), (), ()),
    "set_subset": ((2, 2), (), (), ()),
    "set_disjoint": ((2, 2), (), (), ()),
    "swimlane": ((3, 5), ("泳道",), (), ("toolkit", "verify", "delivery")),
    "merge_split": ((4, 8), ("汇聚分流", "汇聚与分流", "汇入后分流"), (), ("api", "router", "server")),
    "path_compare": ((4, 8), ("双路径对照", "混部与 pd 分离", "混部与pd分离", "pd 分离与混部", "pd分离与混部"),
                     (), ("api", "router", "server", "cache")),
    "topology": ((3, 3), ("1p1d", "双机 pd 分离", "双机pd分离"),
                 ("prefill", "decode", "kv cache", "rdma"), ("router", "server", "network")),
    "flow": ((2, 6), ("阶段流程", "部署流程", "顺序流程", "工作流程", "操作流程", "个阶段", "步流程"),
             ("阶段", "步骤", "依次", "执行"), ("toolkit", "verify", "document")),
    "stage_band": ((3, 5), ("连续阶段带",), (), ("toolkit", "verify", "document")),
    "funnel": ((3, 5), ("漏斗", "逐级递减", "层层筛减"),
               ("转化率", "转化阶段", "转化路径", "流量转化", "成单"), ("search", "verify")),
    "pyramid_inverted": ((3, 4), ("倒金字塔", "层层聚焦", "占比收敛"),
                         ("收窄聚焦", "由大到小", "收敛"), ("search",)),
    "donut": ((4, 8), ("循环", "闭环", "周而复始"),
              ("周期", "迭代", "回到起点", "复盘"), ("model", "verify", "benchmark")),
    "hub": ((4, 8), ("中心辐射", "为核心", "一核多支", "辐射"),
            ("围绕", "枢纽", "统领", "为中心"), ("network",)),
    "cylinder_stack": ((2, 5), ("分层架构", "技术栈", "软件栈", "三层架构", "四层架构", "五层架构"),
                       ("层级", "底层", "平台层", "支撑层", "自底向上"), ("api", "model", "chip")),
    "sunburst": ((6, 8), ("半圆展开", "扇形展开", "多维并列"),
                 ("多维度", "全景", "放射分层"), ("model", "network")),
    "mountain": ((4, 9), ("攀登", "山峰", "发展历程", "发展史"),
                 ("历程", "里程碑", "征程"), ("verify", "delivery")),
    "ladder": ((3, 6), ("对角阶梯", "拾级", "逐阶", "阶段递进"),
               ("时间轴", "逐年", "路线图", "分阶段"), ("toolkit", "verify")),
}
RELATIONS = {
    "branch_tree": "一个上位主题统领多个并列分支",
    "dimension_compare": "两个对象逐行比较同一维度",
    "set_intersection": "两组集合有共有部分",
    "set_subset": "一个集合包含另一个集合",
    "set_disjoint": "两组集合没有共有部分",
    "swimlane": "各角色按顺序交接",
    "merge_split": "多个入口经统一节点分发",
    "path_compare": "两条路径逐阶段对照",
    "topology": "入口分发与节点间传输",
    "flow": "按顺序执行",
    "stage_band": "阶段依次推进并关联日期与里程碑",
    "funnel": "逐层筛减",
    "pyramid_inverted": "逐层聚焦",
    "donut": "循环与反馈",
    "hub": "一核多支",
    "cylinder_stack": "层间支撑",
    "sunburst": "多维并列",
    "mountain": "历程与里程碑",
    "ladder": "逐阶递进",
}
_CN_NUM = {"二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def _guess_items(text):
    match = re.search(r"([二两三四五六七八九]|[0-9]+)\s*(?:大|个|步|阶段|层|项|环节|维度)", text)
    if match:
        number = match.group(1)
        return int(number) if number.isascii() else _CN_NUM[number]
    return None


def supports_item_count(archetype, items):
    minimum, maximum = ARCHETYPES[archetype][0]
    return minimum <= items <= maximum and (archetype != "path_compare" or items % 2 == 0)


def classify_geometry(text, items=None, *, archetype=None):
    """Recognize a relation and require the component to support the item count."""
    text = (text or "").casefold()
    items = _guess_items(text) if items is None else items
    if archetype is not None and archetype not in ARCHETYPES:
        raise ValueError(f"Unknown geometry archetype: {archetype}")

    explicit = archetype is not None
    if not explicit and any(word in text for word in ARCHETYPES["path_compare"][1]):
        archetype = "path_compare"

    scored = []
    for key, (_, strong, weak, hints) in ARCHETYPES.items():
        if archetype is not None and key != archetype:
            continue
        if items is not None and not supports_item_count(key, items):
            continue
        primary = [word for word in strong if word in text]
        secondary = [word for word in weak if word in text and not any(word in hit for hit in primary)]
        if archetype is None and not primary and len(secondary) < 2:
            continue
        score = 3 * len(primary) + len(secondary)
        reason = "显式指定图形" if explicit else f"关系词 {primary + secondary}"
        scored.append((score, key, hints, reason))

    scored.sort(reverse=True)
    if not scored or (len(scored) > 1 and scored[0][0] == scored[1][0]):
        return None
    score, key, hints, reason = scored[0]
    return {
        "key": key, "fn": key, "reason": reason, "metaphor": RELATIONS[key],
        "icons_hint": list(hints), "confidence": score,
    }


def route_geometry(text, items=None, *, archetype=None, prefer_geokit=True):
    """Select a GeoKit recipe. Keep the legacy keyword for existing GeoKit callers."""
    if prefer_geokit is False:
        raise ValueError("自动套模板已移除，请指定 GeoKit 配方。")
    result = classify_geometry(text, items, archetype=archetype)
    if result is None:
        return {"mode": "model", "reason": "关系不明确或组件不支持该项数"}
    key = result["key"]
    return {
        "mode": "geokit", "fn": key,
        "archetype": key, "reason": result["reason"], "metaphor": result["metaphor"],
        "icons_hint": result["icons_hint"],
    }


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
