#!/usr/bin/env python3
"""
ppt_geometry.py — parametric geometry for hg-ppt-generator.

Every shape here is a native PowerPoint object: preset geometry, freeform
polygons, real connectors. Nothing is rasterised. Icons come from
`vector_icons`, which emits `custGeom` strokes rather than PNGs.

Colour, stroke weight, radius and spacing come from `design_tokens`. The old
version hard-coded hexes and drew 97% of its lines at ≤1.25pt, which is why the
output read as a wireframe: without a weight hierarchy there is no hierarchy.

⚠ Built-in fix: python-pptx writes blockArc / arc angle adjustments in the wrong
   unit (×100000). OOXML uses ×60000. `_set_blockarc` bypasses `.adjustments`
   and writes the `gd` values directly.

Coordinates are px on a 1280 × 720 canvas; `E()` converts to EMU.
"""
import math
import sys
import os

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import design_tokens as T
from design_tokens import E, NEUTRAL, BRAND, STROKE, SURFACE, strip_style
from vector_icons import ICONS, draw_icon, suggest_icon  # re-exported for callers

PX = T.PX
RED = T.RED
INK = T.INK
WHITE = T.WHITE


def _rgb(h):
    """Accept a hex string or an already-built RGBColor. Call sites mix the two
    (tokens hand out hex, page_builder hands out RGBColor) and a silent
    AttributeError deep inside a draw call is a bad place to find out."""
    if isinstance(h, RGBColor):
        return h
    return RGBColor.from_string(h.lstrip("#").upper())


def _mix(start, end, t):
    """Linear RGB mix of two hex colours."""
    a = [int(start.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(end.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(a[i] + (b[i] - a[i]) * t):02X}" for i in range(3))


def ramp(count, start=BRAND[200], end=BRAND[700]):
    """Monotonic tonal ramp. Use it only where position carries meaning — a
    funnel's stages, a chevron band's order. For a cycle or an unordered set,
    one tone plus gaps is the honest encoding; alternating two colours would
    imply an emphasis the data does not have."""
    if count <= 1:
        return [end]
    return [_mix(start, end, i / (count - 1)) for i in range(count)]


def tones(count, focus=None, base=BRAND[200], accent=BRAND[700]):
    """One tone for every segment, with an optional focus segment in accent."""
    return [accent if i == focus else base for i in range(count)]


class GeoKit:
    def __init__(self, primary=BRAND[700], light=NEUTRAL[200], ink=INK, white=WHITE):
        self.primary = primary
        self.light = light
        self.ink = ink
        self.white = white

    # ---------------------------------------------------------------- helpers
    def _solid(self, shape, hex_color):
        shape.fill.solid()
        shape.fill.fore_color.rgb = _rgb(hex_color)
        shape.line.fill.background()
        strip_style(shape)

    def _flat(self, shape, fill=None, line=None, weight="structure"):
        strip_style(shape)
        if fill is None:
            shape.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = _rgb(fill)
        if line is None:
            shape.line.fill.background()
        else:
            shape.line.color.rgb = _rgb(line)
            shape.line.width = Pt(STROKE[weight])
        return shape

    def icon(self, slide, cx, cy, size, key, color=None, **_):
        """Native vector icon centred on (cx, cy). `size` is the live area.

        Unknown keys return None rather than substituting a nearby glyph — a
        wrong icon is worse than no icon.
        """
        return draw_icon(slide, cx, cy, size, key, color or self.primary)

    _icon = icon

    def connect(self, slide, start, end, *, color=None, weight="structure",
                arrow=False, dashed=False):
        """Native connector between two px points."""
        connector = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, E(start[0]), E(start[1]), E(end[0]), E(end[1])
        )
        strip_style(connector)
        connector.line.color.rgb = _rgb(color or NEUTRAL[400])
        connector.line.width = Pt(STROKE[weight])
        if dashed:
            connector.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        if arrow:
            head = OxmlElement("a:tailEnd")
            head.set("type", "triangle")
            head.set("w", "med")
            head.set("len", "med")
            connector.line._get_or_add_ln().append(head)
        return connector

    def port(self, slide, x, y, color=None, size=5):
        """A small filled disc marking where a connector meets a node."""
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, E(x - size / 2), E(y - size / 2), E(size), E(size)
        )
        self._solid(dot, color or NEUTRAL[400])
        return dot

    def _set_blockarc(self, shape, start_deg, end_deg, inner_frac):
        """DrawingML stores normalised angles and thickness relative to the diameter."""
        geom = shape._element.find(".//" + qn("a:prstGeom"))
        guides = geom.find(qn("a:avLst"))
        for child in list(guides):
            guides.remove(child)
        values = {
            "adj1": round(start_deg * 60000) % 21600000,
            "adj2": round(end_deg * 60000) % 21600000,
            "adj3": round((1 - inner_frac) * 50000),
        }
        for name, value in values.items():
            guides.append(guides.makeelement(qn("a:gd"), {"name": name, "fmla": f"val {value}"}))

    def _polygon(self, slide, points):
        """Editable freeform polygon from px points."""
        x, y = points[0]
        builder = slide.shapes.build_freeform(E(x), E(y), scale=1.0)
        builder.add_line_segments([(E(px), E(py)) for px, py in points[1:]], close=True)
        shape = builder.convert_to_shape()
        strip_style(shape)
        return shape

    # ---------------------------------------------------------------- rings
    def donut(self, slide, cx, cy, outer_r, n=6, inner_frac=0.52, gap_deg=3,
              colors=None, hub=True, start_top=True, icons=None, icon_size=24,
              focus=None):
        """N equal ring segments. Defaults to one tone; pass `focus` (0-based) to
        pull one segment into the accent."""
        self._check_arc(n, inner_frac, gap_deg, 360)
        colors = colors or tones(n, focus)
        side = outer_r * 2
        left, top = cx - outer_r, cy - outer_r
        base = -90 if start_top else 0
        mid_r = outer_r * (1 + inner_frac) / 2
        shapes = []
        for k in range(n):
            a0 = base + k * 360 / n + gap_deg / 2
            a1 = base + (k + 1) * 360 / n - gap_deg / 2
            col = colors[k % len(colors)]
            shape = slide.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, E(left), E(top), E(side), E(side))
            self._set_blockarc(shape, a0, a1, inner_frac)
            self._solid(shape, col)
            shapes.append(shape)
            if icons:
                angle = math.radians(base + (k + 0.5) * 360 / n)
                self.icon(slide, cx + mid_r * math.cos(angle), cy + mid_r * math.sin(angle),
                          icon_size, icons[k % len(icons)],
                          color=T.readable_on(col))
        if hub:
            self._concentric(slide, cx, cy, outer_r * inner_frac * 1.04)
        return shapes

    def _ring_segment(self, slide, cx, cy, outer_r, inner_r, a0, a1, step_deg=3):
        """One ring segment as a freeform.

        `blockArc` is a full-circle preset: a half disc drawn with it carries a
        bounding box twice as tall as its ink, which runs off the canvas, makes
        the shape hard to select in PowerPoint, and defeats the "nothing outside
        the page" check. A freeform's bounds are its ink.
        """
        outer = []
        inner = []
        steps = max(2, int(math.ceil(abs(a1 - a0) / step_deg)))
        for i in range(steps + 1):
            angle = math.radians(a0 + (a1 - a0) * i / steps)
            outer.append((cx + outer_r * math.cos(angle), cy + outer_r * math.sin(angle)))
            inner.append((cx + inner_r * math.cos(angle), cy + inner_r * math.sin(angle)))
        return self._polygon(slide, [*outer, *reversed(inner)])

    def sunburst(self, slide, cx, cy, r, n=8, inner_frac=0.45, gap_deg=2,
                 colors=None, span_deg=180, start_deg=180, icons=None, icon_size=24,
                 focus=None):
        """Half disc, 9 o'clock over the top to 3 o'clock."""
        self._check_arc(n, inner_frac, gap_deg, span_deg)
        colors = colors or tones(n, focus)
        mid_r = r * (1 + inner_frac) / 2
        shapes = []
        step = span_deg / n
        for k in range(n):
            a0 = start_deg + k * step + gap_deg / 2
            a1 = start_deg + (k + 1) * step - gap_deg / 2
            col = colors[k % len(colors)]
            shape = self._ring_segment(slide, cx, cy, r, r * inner_frac, a0, a1)
            self._solid(shape, col)
            shapes.append(shape)
            if icons:
                angle = math.radians(start_deg + (k + 0.5) * step)
                self.icon(slide, cx + mid_r * math.cos(angle), cy + mid_r * math.sin(angle),
                          icon_size, icons[k % len(icons)], color=T.readable_on(col))
        return shapes

    @staticmethod
    def _check_arc(n, inner_frac, gap_deg, span):
        if n < 1 or not 0 <= inner_frac < 1 or not 0 < span <= 360 or not 0 <= gap_deg < span / n:
            raise ValueError("Arc needs positive segment width and 0 <= inner_frac < 1.")

    def _concentric(self, slide, cx, cy, r):
        """Hub: white disc, brand ring, brand core."""
        def oval(rad, fill, stroke=None):
            shape = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, E(cx - rad), E(cy - rad), E(rad * 2), E(rad * 2))
            strip_style(shape)
            if fill:
                shape.fill.solid()
                shape.fill.fore_color.rgb = _rgb(fill)
            else:
                shape.fill.background()
            if stroke:
                shape.line.color.rgb = _rgb(stroke)
                shape.line.width = Pt(STROKE["structure"])
            else:
                shape.line.fill.background()
            return shape
        oval(r, self.white)
        oval(r * 0.84, None, stroke=self.primary)
        oval(r * 0.58, self.primary)

    # ---------------------------------------------------------------- tapers
    def funnel(self, slide, cx, top_y, n=4, top_w=240, bot_w=70, height=300,
               band_gap=6, colors=None, stem=True):
        """N trapezoid bands narrowing downward. Ordered, so the default is a
        monotonic ramp rather than an alternation."""
        colors = colors or ramp(n)
        def half_width(y):
            return (top_w + (bot_w - top_w) * (y - top_y) / height) / 2
        band = height / n
        shapes = []
        for i in range(n):
            yt = top_y + i * band
            yb = yt + band - band_gap
            tw, bw = half_width(yt), half_width(yb)
            shape = self._polygon(slide, [(cx - tw, yt), (cx + tw, yt), (cx + bw, yb), (cx - bw, yb)])
            self._solid(shape, colors[i % len(colors)])
            shapes.append(shape)
        if stem:
            stem_shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, E(cx - bot_w / 2), E(top_y + height), E(bot_w), E(36))
            self._solid(stem_shape, self.primary)
            shapes.append(stem_shape)
        return shapes

    def pyramid_inverted(self, slide, cx, top_y, n=3, top_w=300, height=240, gap=6, colors=None):
        colors = colors or ramp(n)
        band = height / n
        shapes = []
        for i in range(n):
            yt = top_y + i * band
            yb = yt + band - gap
            tw = (top_w * (n - i) / n) / 2
            bw = (top_w * (n - i - 1) / n) / 2 if i < n - 1 else top_w * 0.06
            shape = self._polygon(slide, [(cx - tw, yt), (cx + tw, yt), (cx + bw, yb), (cx - bw, yb)])
            self._solid(shape, colors[i % len(colors)])
            shapes.append(shape)
        return shapes

    # ---------------------------------------------------------------- structures
    def cylinder_stack(self, slide, cx, top_y, n=3, w=300, body_h=90, gap=14, colors=None):
        """Stacked cylinders. Flat layers read better on a page; this stays for
        decks that already use the metaphor."""
        colors = colors or ramp(n)
        cap_h = w * 0.19
        shapes = []
        y = top_y
        for i in range(n):
            col = colors[i % len(colors)]
            body = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, E(cx - w / 2), E(y), E(w), E(body_h))
            self._solid(body, col)
            bottom = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, E(cx - w / 2), E(y + body_h - cap_h / 2), E(w), E(cap_h))
            self._solid(bottom, col)
            top = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, E(cx - w / 2), E(y - cap_h / 2), E(w), E(cap_h))
            self._flat(top, fill=col, line=self.white, weight="detail")
            shapes += [body, bottom, top]
            y += body_h + gap
        return shapes

    def hub(self, slide, cx, cy, card_w=235, card_h=80, margin=60, slide_w=1280,
            ring_outer=200, *, side_counts=(4, 4), row_span=None):
        """Central disc with independent left/right card columns. Returns cards in
        input order."""
        span = ring_outer * 2 if row_span is None else row_span
        columns = []
        for x, count in zip((margin, slide_w - margin - card_w), side_counts):
            edge = x + card_w if x < cx else x
            positions = [cy + (i / (count - 1) - 0.5) * span if count > 1 else cy
                         for i in range(count)]
            for y in positions:
                self.connect(slide, (cx, cy), (edge, y), color=NEUTRAL[400])
            columns.append((x, positions, edge))

        radius = ring_outer / 2
        core = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, E(cx - radius), E(cy - radius), E(ring_outer), E(ring_outer))
        self._solid(core, self.primary)
        shapes = []
        for x, positions, edge in columns:
            for y in positions:
                card = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE, E(x), E(y - card_h / 2), E(card_w), E(card_h))
                card.adjustments[0] = T.radius_adj(card_w, card_h, T.RADIUS["card"])
                self._flat(card, fill=SURFACE["raised"])
                self.port(slide, edge, y, NEUTRAL[400])
                shapes.append(card)
        return shapes

    def mountain(self, slide, left=100, right=1180, base_y=560, height=300,
                 apex_x=None, layers=2, colors=None):
        """A rising ridge: climbs to a late apex, then falls away.

        A symmetric peak reads as "rose then declined", which is the wrong story
        for a milestone timeline that keeps climbing.
        """
        colors = colors or [NEUTRAL[200], NEUTRAL[100]]
        apex_x = apex_x if apex_x is not None else left + (right - left) * 0.80
        shapes = []
        for i in range(layers):
            inset = (right - left) * 0.04 * i
            h = height * (1 - 0.14 * i)
            ax = apex_x - (apex_x - left) * 0.10 * i
            shape = self._polygon(slide, [
                (left + inset, base_y),
                (ax, base_y - h),
                (right - inset, base_y),
            ])
            self._solid(shape, colors[i % len(colors)])
            shapes.append(shape)
        return shapes

    def mountain_slope_y(self, left, apex_x, base_y, height, x):
        """y of the ridge's ascending edge at `x` — where a node must sit.

        Deriving this from the outline is what keeps every node on the slope;
        the previous fixed diagonal let the last node float clear of the shape.
        """
        span = apex_x - left
        if span <= 0 or x > apex_x:
            return base_y
        return base_y - height * (x - left) / span

    def ladder(self, slide, x0=80, y0=560, n=5, x_step=234, y_step=-58, node_d=88,
               colors=None, icons=None, icon_size=24, points=None):
        """Nodes on a rising line. Pass `points` to place them explicitly (a
        mountain's slope, a real time axis) instead of a fixed diagonal."""
        points = points or [(x0 + i * x_step, y0 + i * y_step) for i in range(n)]
        colors = colors or [self.primary]
        for start, end in zip(points, points[1:]):
            self.connect(slide, start, end, color=NEUTRAL[400])
        shapes = []
        for i, (x, y) in enumerate(points):
            col = colors[i % len(colors)]
            node = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, E(x - node_d / 2), E(y - node_d / 2), E(node_d), E(node_d))
            self._solid(node, col)
            shapes.append(node)
            if icons:
                self.icon(slide, x, y, icon_size, icons[i % len(icons)], color=T.readable_on(col))
        return shapes

    def flow(self, slide, points, diameter=70, colors=None):
        """Horizontal sequence: nodes joined by arrows. Nodes default to the
        raised tone, because they sit on the page ground."""
        radius = diameter / 2
        for (x1, y1), (x2, y2) in zip(points, points[1:]):
            self.connect(slide, (x1 + radius + 10, y1), (x2 - radius - 10, y2),
                         color=NEUTRAL[400], arrow=True)
        fills = colors or [SURFACE["raised"]] * len(points)
        nodes = []
        for i, (x, y) in enumerate(points):
            node = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, E(x - radius), E(y - radius), E(diameter), E(diameter))
            self._flat(node, fill=fills[i % len(fills)])
            nodes.append(node)
        return nodes

    def stage_band(self, slide, x, y, width, height, count, colors=None):
        """Adjacent chevrons with a flat entry edge. Ordered, so the default is a
        ramp: the eye reads the progression without a single label."""
        tip, gap = 22, 8
        pitch = (width - tip + gap) / count
        middle = y + height / 2
        colors = colors or ramp(count, BRAND[50], BRAND[200])
        shapes = []
        for i in range(count):
            left = x + i * pitch
            right = left + pitch - gap
            points = [(left, y), (right, y), (right + tip, middle), (right, y + height), (left, y + height)]
            if i:
                points.append((left + tip, middle))
            shape = self._polygon(slide, points)
            self._solid(shape, colors[i % len(colors)])
            shapes.append(shape)
        return shapes

    # ---------------------------------------------------------------- routing
    def handoff(self, slide, source, target):
        """Join right/left ports through the corridor between adjacent steps."""
        start = (source.left + source.width, source.top + source.height // 2)
        end = (target.left, target.top + target.height // 2)
        start, end = tuple(v / PX for v in start), tuple(v / PX for v in end)
        if start[1] == end[1]:
            first = last = self.connect(slide, start, end, arrow=True, color=NEUTRAL[400])
        else:
            middle = (start[0] + end[0]) / 2
            a, b = (middle, start[1]), (middle, end[1])
            first = self.connect(slide, start, a, color=self.primary)
            self.connect(slide, a, b, color=self.primary)
            last = self.connect(slide, b, end, color=self.primary, arrow=True)
        first.begin_connect(source, 3)
        last.end_connect(target, 1)

    def junction(self, slide, left, right, *, accent=False):
        """Join two groups of ports via a vertical rail in the gap."""
        color = self.primary if accent else NEUTRAL[400]
        weight = "emphasis" if accent else "structure"
        x1 = (left[0].left + left[0].width) / PX
        x2 = right[0].left / PX
        middle = (x1 + x2) / 2
        ys = [(node.top + node.height // 2) / PX for node in (*left, *right)]
        if min(ys) != max(ys):
            self.connect(slide, (middle, min(ys)), (middle, max(ys)), color=color, weight=weight)
        for node, y in zip(left, ys):
            self.connect(slide, (x1, y), (middle, y), color=color, weight=weight).begin_connect(node, 3)
        for node, y in zip(right, ys[len(left):]):
            self.connect(slide, (middle, y), (x2, y), color=color, weight=weight,
                         arrow=True).end_connect(node, 1)

    def topology(self, slide, inlet, left, right):
        """Route control and data through separate corridors. Returns segments in
        draw order: control rail, then the data path."""
        segments = []

        def draw(start, end, **style):
            segments.append(self.connect(slide, start, end, **style))

        x, _, _, bottom = inlet
        bridge_y = (bottom + min(left[1], right[1])) / 2
        draw((x, bottom), (x, bridge_y), dashed=True, color=NEUTRAL[400])
        draw((left[0], bridge_y), (right[0], bridge_y), dashed=True, color=NEUTRAL[400])
        for cx, top, _, _ in (left, right):
            draw((cx, bridge_y), (cx, top), dashed=True, color=NEUTRAL[400], arrow=True)
        lx, lt, lw, lb = left
        rx, rt, rw, rb = right
        y = (max(lt, rt) + min(lb, rb)) / 2
        draw((lx + lw / 2, y), (rx - rw / 2, y), color=self.primary, weight="emphasis", arrow=True)
        return segments

    def venn_intersection(self, slide, left_x, right_x, cy, radius, *,
                          outline=None, fill=None, overlap=None):
        """Two overlapping discs plus an editable overlap shape."""
        outline = outline or NEUTRAL[400]
        fill = fill or SURFACE["accent"]
        overlap = overlap or self.primary
        distance = right_x - left_x
        if not 0 < distance < 2 * radius:
            raise ValueError("The left and right circles must overlap without coinciding.")
        angle = math.acos(distance / (2 * radius))
        circles = []
        for cx in (left_x, right_x):
            circle = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, E(cx - radius), E(cy - radius), E(2 * radius), E(2 * radius))
            self._flat(circle, fill=fill, line=outline, weight="detail")
            circles.append(circle)

        def arc(cx, middle):
            for step in range(33):
                radians = middle - angle + 2 * angle * step / 32
                yield cx + radius * math.cos(radians), cy + radius * math.sin(radians)

        points = [*arc(left_x, 0), *list(arc(right_x, math.pi))[1:-1]]
        lens = self._polygon(slide, points)
        self._solid(lens, overlap)
        return circles[0], circles[1], lens


# ---------------------------------------------------------------- routing table
# An explicit archetype takes precedence over text. Numeric phrases never imply
# a relation.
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

import re  # noqa: E402  (kept next to its only use)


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
    """Recognise a relation and require the component to support the item count."""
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
    """Select a GeoKit recipe."""
    if prefer_geokit is False:
        raise ValueError("自动套模板已移除，请指定 GeoKit 配方。")
    result = classify_geometry(text, items, archetype=archetype)
    if result is None:
        return {"mode": "model", "reason": "关系不明确或组件不支持该项数"}
    key = result["key"]
    return {
        "mode": "geokit", "fn": key,
        "archetype": key, "reason": result["reason"], "metaphor": RELATIONS[key],
        "icons_hint": result["icons_hint"],
    }


if __name__ == "__main__":
    tests = ["新产品开发的六大核心策略，缺一不可形成闭环",
             "营销漏斗：100%曝光→30%意向→10%成单，转化率逐级递减",
             "以购买理由为核心，围绕中心辐射五大支撑要素",
             "企业发展历程，奋进二十载，里程碑一路攀登",
             "按年分阶段推进的产品路线图，逐年递进上升",
             "今天天气不错"]
    for t in tests:
        print("CLASSIFY:", classify_geometry(t), "<=", t[:20])
    print("ICONS:", len(ICONS), "keys")
