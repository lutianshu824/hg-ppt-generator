"""Native vector icons — stroke geometry emitted as PowerPoint `custGeom`.

Why this module exists. The previous icon layer embedded 324 raster PNGs drawn
from one iconfont, and the semantic keys pointed at the wrong glyphs: `chip`
resolved to a node graph, `verify` to a balance scale, `server` to a desktop PC,
and `benchmark` and `monitor` to the *same* file. They were also bitmaps, so a
"vector" deck shipped 77 pictures in 19 pages.

Here every icon is authored on a 24×24 grid as path commands and written into a
native `custGeom` with a real `a:ln` stroke. That buys four things at once:
correct semantics, one stroke weight across the whole family, lossless scaling,
and shapes the user can recolour or edit in PowerPoint.

Authoring rules — break them and the family stops looking like a family:
  * 24×24 box, live area 2..22 (2 units of breathing room on every side)
  * 2-unit stroke, round caps, round joins
  * corner radius 2 units on boxes, 1 unit on small parts
  * one idea per icon, 2–6 primitives, no fills

`size` passed to `draw_icon` is the *live area*, not the 24 box, so a 24px icon
means 24px of ink regardless of the padding.
"""
import math

from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

from design_tokens import E, PX, OPTICAL_CIRCLE, rgb, strip_style

GRID = 24
LIVE = 20            # live area 2..22
STROKE_UNITS = 2     # stroke width in grid units
PATH_SCALE = 1000    # grid unit → custGeom path unit
KAPPA = 0.5522847498307936


class Path:
    """Tiny path builder. Coordinates are grid units on a 24×24 canvas."""

    def __init__(self):
        self.subpaths = []

    # -- primitives -------------------------------------------------------
    def M(self, x, y):
        self.subpaths.append([("M", (x, y))])
        return self

    def L(self, x, y):
        self.subpaths[-1].append(("L", (x, y)))
        return self

    def C(self, x1, y1, x2, y2, x, y):
        self.subpaths[-1].append(("C", (x1, y1, x2, y2, x, y)))
        return self

    def Z(self):
        self.subpaths[-1].append(("Z", ()))
        return self

    def poly(self, points, close=False):
        self.M(*points[0])
        for point in points[1:]:
            self.L(*point)
        if close:
            self.Z()
        return self

    def circle(self, cx, cy, r):
        k = r * KAPPA
        self.M(cx + r, cy)
        self.C(cx + r, cy + k, cx + k, cy + r, cx, cy + r)
        self.C(cx - k, cy + r, cx - r, cy + k, cx - r, cy)
        self.C(cx - r, cy - k, cx - k, cy - r, cx, cy - r)
        self.C(cx + k, cy - r, cx + r, cy - k, cx + r, cy)
        return self.Z()

    def dot(self, cx, cy, r=0.9):
        """A filled-looking dot drawn as a tiny circle so it stays stroke-only."""
        return self.circle(cx, cy, r)

    def rrect(self, x, y, w, h, r=2):
        r = min(r, w / 2, h / 2)
        k = r * KAPPA
        self.M(x + r, y)
        self.L(x + w - r, y)
        self.C(x + w - r + k, y, x + w, y + r - k, x + w, y + r)
        self.L(x + w, y + h - r)
        self.C(x + w, y + h - r + k, x + w - r + k, y + h, x + w - r, y + h)
        self.L(x + r, y + h)
        self.C(x + r - k, y + h, x, y + h - r + k, x, y + h - r)
        self.L(x, y + r)
        self.C(x, y + r - k, x + r - k, y, x + r, y)
        return self.Z()

    def arc(self, cx, cy, r, start_deg, end_deg):
        """Arc from start to end (degrees, clockwise on screen). Continues the
        current subpath if one is open, otherwise starts a new one."""
        if not self.subpaths:
            self.M(cx + r * math.cos(math.radians(start_deg)),
                   cy + r * math.sin(math.radians(start_deg)))
        steps = max(1, int(math.ceil(abs(end_deg - start_deg) / 90.0)))
        step = math.radians(end_deg - start_deg) / steps
        k = 4.0 / 3.0 * math.tan(step / 4.0)
        for i in range(steps):
            a0 = math.radians(start_deg) + i * step
            a1 = a0 + step
            x0, y0 = cx + r * math.cos(a0), cy + r * math.sin(a0)
            x3, y3 = cx + r * math.cos(a1), cy + r * math.sin(a1)
            self.C(x0 - k * r * math.sin(a0), y0 + k * r * math.cos(a0),
                   x3 + k * r * math.sin(a1), y3 - k * r * math.cos(a1),
                   x3, y3)
        return self

    def earc(self, cx, cy, rx, ry, start_deg, end_deg):
        """Elliptical arc. `arc` is circular, which is wrong for cylinder rims:
        a circle of the same width drops far below the 24-unit grid."""
        if not self.subpaths:
            self.M(cx + rx * math.cos(math.radians(start_deg)),
                   cy + ry * math.sin(math.radians(start_deg)))
        steps = max(1, int(math.ceil(abs(end_deg - start_deg) / 90.0)))
        step = math.radians(end_deg - start_deg) / steps
        k = 4.0 / 3.0 * math.tan(step / 4.0)
        for i in range(steps):
            a0 = math.radians(start_deg) + i * step
            a1 = a0 + step
            x0, y0 = cx + rx * math.cos(a0), cy + ry * math.sin(a0)
            x3, y3 = cx + rx * math.cos(a1), cy + ry * math.sin(a1)
            self.C(x0 - k * rx * math.sin(a0), y0 + k * ry * math.cos(a0),
                   x3 + k * rx * math.sin(a1), y3 - k * ry * math.cos(a1),
                   x3, y3)
        return self

    def ellipse(self, cx, cy, rx, ry):
        kx, ky = rx * KAPPA, ry * KAPPA
        self.M(cx + rx, cy)
        self.C(cx + rx, cy + ky, cx + kx, cy + ry, cx, cy + ry)
        self.C(cx - kx, cy + ry, cx - rx, cy + ky, cx - rx, cy)
        self.C(cx - rx, cy - ky, cx - kx, cy - ry, cx, cy - ry)
        self.C(cx + kx, cy - ry, cx + rx, cy - ky, cx + rx, cy)
        return self.Z()

    def bounds(self):
        xs, ys = [], []
        for sub in self.subpaths:
            for command, args in sub:
                if command in ("M", "L"):
                    xs.append(args[0]); ys.append(args[1])
                elif command == "C":
                    xs.extend((args[0], args[2], args[4]))
                    ys.extend((args[1], args[3], args[5]))
        return min(xs), min(ys), max(xs), max(ys)


# ---------------------------------------------------------------- the family
def _icon(name, build, *, circular=False):
    path = Path()
    build(path)
    return {"name": name, "path": path, "circular": circular}


ICONS = {}


def _register(name, build, circular=False):
    ICONS[name] = _icon(name, build, circular=circular)


def _server(p):
    p.rrect(3, 4, 18, 7, 2)
    p.rrect(3, 13, 18, 7, 2)
    p.dot(7, 7.5)
    p.dot(7, 16.5)
    p.M(11, 7.5).L(17, 7.5)
    p.M(11, 16.5).L(17, 16.5)


def _router(p):
    p.rrect(3, 13, 18, 7, 2)
    p.M(7, 13).L(7, 8)
    p.M(17, 13).L(17, 8)
    p.dot(7, 6.4)
    p.dot(17, 6.4)
    p.M(10, 16.5).L(14, 16.5)


def _network(p):
    p.circle(12, 12, 3.2)
    p.M(12, 8.8).L(12, 5)
    p.M(9.2, 13.6).L(5.4, 16.4)
    p.M(14.8, 13.6).L(18.6, 16.4)
    p.dot(12, 3.6, 1.1)
    p.dot(4.4, 17.2, 1.1)
    p.dot(19.6, 17.2, 1.1)


def _chip(p):
    p.rrect(7, 7, 10, 10, 1.5)
    for x in (9.6, 14.4):
        p.M(x, 3.5).L(x, 7)
        p.M(x, 17).L(x, 20.5)
    for y in (9.6, 14.4):
        p.M(3.5, y).L(7, y)
        p.M(17, y).L(20.5, y)


def _api(p):
    p.rrect(3, 4, 18, 16, 2)
    p.poly([(9.5, 9), (7, 12), (9.5, 15)])
    p.poly([(14.5, 9), (17, 12), (14.5, 15)])
    p.M(13, 8.5).L(11, 15.5)


def _model(p):
    # Four-point sparkle. `layers` already carries the stacked-planes reading,
    # so the model glyph needs a silhouette of its own.
    p.M(12, 2.5)
    p.C(12.7, 8.1, 15.9, 11.3, 21.5, 12)
    p.C(15.9, 12.7, 12.7, 15.9, 12, 21.5)
    p.C(11.3, 15.9, 8.1, 12.7, 2.5, 12)
    p.C(8.1, 11.3, 11.3, 8.1, 12, 2.5)
    p.Z()


def _toolkit(p):
    p.rrect(3, 8, 18, 12, 2)
    p.M(3, 13).L(21, 13)
    p.M(9, 8).L(9, 6.2)
    p.arc(10.5, 6.2, 1.5, 180, 360)
    p.L(13.5, 6.2).L(13.5, 8)


def _data(p):
    p.ellipse(12, 6.5, 7.5, 3)
    p.M(4.5, 6.5).L(4.5, 17.5)
    p.earc(12, 17.5, 7.5, 3, 180, 0)
    p.L(19.5, 6.5)
    p.M(4.5, 12).earc(12, 12, 7.5, 3, 180, 0)


def _cache(p):
    p.poly([(13.2, 2.5), (4.5, 13.5), (11, 13.5), (10.2, 21.5), (19.5, 10), (12.6, 10)], close=True)


def _verify(p):
    p.circle(12, 12, 9)
    p.poly([(7.6, 12.4), (10.8, 15.6), (16.6, 9)])


def _benchmark(p):
    p.M(3.5, 20.5).L(20.5, 20.5)
    p.M(7, 20.5).L(7, 13.5)
    p.M(12, 20.5).L(12, 6.5)
    p.M(17, 20.5).L(17, 10.5)


def _monitor(p):
    p.rrect(3, 4, 18, 12, 2)
    p.M(8, 20.5).L(16, 20.5)
    p.M(12, 16).L(12, 20.5)
    p.poly([(6, 10.5), (9, 7.5), (12, 10.5), (15, 7.5), (18, 10.5)])


def _document(p):
    p.M(6, 3).L(14, 3).L(19, 8).L(19, 21).L(6, 21).Z()
    p.M(14, 3).L(14, 8).L(19, 8)
    p.M(9.5, 13).L(15.5, 13)
    p.M(9.5, 17).L(15.5, 17)


def _container(p):
    p.poly([(12, 2.5), (21, 7), (21, 17), (12, 21.5), (3, 17), (3, 7)], close=True)
    p.poly([(3, 7), (12, 11.5), (21, 7)])
    p.M(12, 11.5).L(12, 21.5)


def _security(p):
    p.M(12, 2.5).L(20, 5.5).L(20, 11)
    p.C(20, 16.2, 16.6, 20, 12, 21.8)
    p.C(7.4, 20, 4, 16.2, 4, 11)
    p.L(4, 5.5).Z()
    p.poly([(8.6, 11.8), (11, 14.2), (15.4, 9.2)])


def _cloud(p):
    # Three bumps on a flat base. Angles increase throughout: `arc` follows the
    # sign of (end - start), so a decreasing span would run backwards through
    # the wrong side of the circle. The top-right join is closed with a short
    # straight run rather than solving for a tangent — invisible at icon size.
    p.M(6.5, 18.5)
    p.arc(6.5, 14.5, 4, 90, 270)
    p.arc(11.5, 10.5, 5, 180, 340)
    p.L(18.28, 9.57)
    p.arc(17.5, 14, 4.5, 280, 450)
    p.L(6.5, 18.5).Z()


def _search(p):
    p.circle(10.5, 10.5, 6.5)
    p.M(15.4, 15.4).L(20.5, 20.5)


def _delivery(p):
    p.poly([(21, 3), (14.2, 21), (10.4, 14.4), (3, 10.4)], close=True)
    p.M(10.4, 14.4).L(21, 3)


def _terminal(p):
    p.rrect(3, 4, 18, 16, 2)
    p.poly([(7, 9.5), (10, 12.5), (7, 15.5)])
    p.M(12.5, 15.5).L(17, 15.5)


def _clock(p):
    p.circle(12, 12, 9)
    p.M(12, 6.8).L(12, 12).L(15.6, 14.2)


def _flag(p):
    p.M(5.5, 21).L(5.5, 3.5)
    p.M(5.5, 4.5).L(18.5, 4.5).L(16, 8.5).L(18.5, 12.5).L(5.5, 12.5)


def _target(p):
    p.circle(12, 12, 9)
    p.circle(12, 12, 5)
    p.dot(12, 12, 1.0)


def _layers(p):
    p.poly([(12, 3), (21, 8), (12, 13), (3, 8)], close=True)
    p.poly([(3, 13), (12, 18), (21, 13)])


def _link(p):
    # Two capsules joined by a short run. The diagonal-chain construction is
    # unreadable at 24px and collapsed into two blobs when rendered.
    p.rrect(2, 8.5, 8.5, 7, 3.5)
    p.rrect(13.5, 8.5, 8.5, 7, 3.5)
    p.M(10.5, 12).L(13.5, 12)


def _warning(p):
    p.poly([(12, 3.2), (21.2, 19.5), (2.8, 19.5)], close=True)
    p.M(12, 9.5).L(12, 14)
    p.dot(12, 17, 0.9)


def _check(p):
    p.poly([(4, 12.5), (9.2, 17.6), (20, 6.4)])


def _arrow_right(p):
    p.M(3.5, 12).L(20.5, 12)
    p.poly([(14, 5.8), (20.5, 12), (14, 18.2)])


def _user(p):
    p.circle(12, 8, 4.2)
    p.M(4, 20.5).arc(12, 20.5, 8, 180, 360)


def _branch(p):
    p.circle(6.5, 5.5, 2.5)
    p.circle(6.5, 18.5, 2.5)
    p.circle(17.5, 9, 2.5)
    p.M(6.5, 8).L(6.5, 16)
    p.M(17.5, 11.5).C(17.5, 15, 6.5, 12.5, 6.5, 16)


def _memory(p):
    p.rrect(3, 7, 18, 10, 2)
    for x in (7, 12, 17):
        p.M(x, 7).L(x, 3.8)
        p.M(x, 17).L(x, 20.2)


def _gauge(p):
    p.arc(12, 14, 8.5, 180, 360)
    p.M(12, 14).L(16.2, 9.2)
    p.dot(12, 14, 1.1)


def _calendar(p):
    p.rrect(4, 5.5, 16, 15, 2)
    p.M(4, 10.5).L(20, 10.5)
    p.M(8.5, 3.2).L(8.5, 7)
    p.M(15.5, 3.2).L(15.5, 7)


def _grid(p):
    p.rrect(3.5, 3.5, 7, 7, 1.5)
    p.rrect(13.5, 3.5, 7, 7, 1.5)
    p.rrect(3.5, 13.5, 7, 7, 1.5)
    p.rrect(13.5, 13.5, 7, 7, 1.5)


def _flow(p):
    p.rrect(2.5, 8.5, 6, 7, 1.5)
    p.rrect(15.5, 8.5, 6, 7, 1.5)
    p.M(8.5, 12).L(15.5, 12)
    p.poly([(12.6, 9.6), (15.5, 12), (12.6, 14.4)])


for _name, _build, _circular in (
    ("server", _server, False), ("router", _router, False), ("network", _network, False),
    ("chip", _chip, False), ("api", _api, False), ("model", _model, False),
    ("toolkit", _toolkit, False), ("data", _data, False), ("cache", _cache, False),
    ("verify", _verify, True), ("benchmark", _benchmark, False), ("monitor", _monitor, False),
    ("document", _document, False), ("container", _container, False), ("security", _security, False),
    ("cloud", _cloud, False), ("search", _search, True), ("delivery", _delivery, False),
    ("terminal", _terminal, False), ("clock", _clock, True), ("flag", _flag, False),
    ("target", _target, True), ("layers", _layers, False), ("link", _link, False),
    ("warning", _warning, False), ("check", _check, False), ("arrow_right", _arrow_right, False),
    ("user", _user, False), ("branch", _branch, False), ("memory", _memory, False),
    ("gauge", _gauge, False), ("calendar", _calendar, False), ("grid", _grid, False),
    ("flow", _flow, False),
):
    _register(_name, _build, _circular)


# Semantic aliases: what a label means → which glyph carries it. Longest alias
# wins; a tie returns None rather than guessing.
SEMANTIC = {
    "server": ("服务器", "计算节点", "物理机", "实例", "节点", "server"),
    "router": ("路由器", "请求分发", "接入侧", "网关", "router", "gateway"),
    "network": ("集合通信", "通信", "互联", "网络", "rdma", "network"),
    "chip": ("设备与驱动", "加速卡", "芯片", "算力", "dcu", "gpu", "chip"),
    "api": ("应用接入", "服务接口", "接口", "api"),
    "model": ("推理框架", "确认模型", "模型", "sglang", "vllm", "model"),
    "toolkit": ("准备环境", "开发工具包", "运行环境", "工具链", "工具包", "dtk", "toolkit"),
    "data": ("加载权重", "数据导入", "权重", "数据", "data"),
    "cache": ("kv cache", "缓存", "cache"),
    "verify": ("验证精度", "验证", "验收", "核对", "核实", "verify"),
    "benchmark": ("对比性能", "基准", "压测", "耗时", "时延", "吞吐", "benchmark"),
    "monitor": ("运行监控", "监控", "观测", "运维", "monitor"),
    "document": ("部署指引", "报告", "文档", "手册", "白皮书", "document"),
    "container": ("容器", "镜像", "docker", "container"),
    "security": ("安全", "鉴权", "防护", "机密计算", "security"),
    "cloud": ("云端", "云服务", "cloud"),
    "search": ("检索", "查询", "搜索", "定位", "search"),
    "delivery": ("交付", "合作", "签约", "发布", "delivery"),
    "terminal": ("命令", "终端", "脚本", "terminal", "cli"),
    "clock": ("时间", "周期", "排期", "clock"),
    "flag": ("里程碑", "节点", "flag"),
    "target": ("目标", "指标", "target"),
    "layers": ("分层", "架构", "layers"),
    "link": ("链路", "连接", "link"),
    "warning": ("风险", "注意", "告警", "warning"),
    "check": ("通过", "完成", "check"),
    "arrow_right": ("下一步", "arrow"),
    "user": ("客户", "用户", "人员", "user"),
    "branch": ("分支", "版本", "branch"),
    "memory": ("显存", "内存", "memory"),
    "gauge": ("利用率", "负载", "gauge"),
    "calendar": ("日期", "排期", "日历", "calendar"),
    "grid": ("矩阵", "栅格", "grid"),
    "flow": ("流程", "flow"),
}


def suggest_icon(label):
    """Longest alias match, deterministic. Ambiguous or absent → None.

    Determinism matters: the previous version popped from a set, so the same
    label could resolve to different glyphs across runs.
    """
    if not label:
        return None
    import re
    text = label.casefold()
    hits = []
    for key, aliases in SEMANTIC.items():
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
    keys = sorted({key for length, key in hits if length == longest})
    return keys[0] if len(keys) == 1 else None


# ---------------------------------------------------------------- emission
def _custgeom_xml(path):
    def coord(value):
        return int(round(value * PATH_SCALE))

    parts = [
        f'<a:custGeom {nsdecls("a")}><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>',
        '<a:rect l="l" t="t" r="r" b="b"/><a:pathLst>',
    ]
    extent = GRID * PATH_SCALE
    for subpath in path.subpaths:
        parts.append(f'<a:path w="{extent}" h="{extent}">')
        for command, args in subpath:
            if command == "M":
                parts.append(f'<a:moveTo><a:pt x="{coord(args[0])}" y="{coord(args[1])}"/></a:moveTo>')
            elif command == "L":
                parts.append(f'<a:lnTo><a:pt x="{coord(args[0])}" y="{coord(args[1])}"/></a:lnTo>')
            elif command == "C":
                points = "".join(
                    f'<a:pt x="{coord(args[i])}" y="{coord(args[i + 1])}"/>'
                    for i in (0, 2, 4)
                )
                parts.append(f"<a:cubicBezTo>{points}</a:cubicBezTo>")
            elif command == "Z":
                parts.append("<a:close/>")
        parts.append("</a:path>")
    parts.append("</a:pathLst></a:custGeom>")
    return "".join(parts)


def draw_icon(slide, cx, cy, size, key, color, *, stroke_units=STROKE_UNITS):
    """Draw `key` as a native stroke shape centred on (cx, cy).

    `size` is the live area in px, so the visible ink is `size` across no matter
    how much padding the 24-unit box carries. Returns the shape, or None when
    the key is unknown — callers must not silently substitute a different glyph.
    """
    spec = ICONS.get(key)
    if spec is None:
        return None
    if spec["circular"]:
        size *= OPTICAL_CIRCLE
    box = size * GRID / LIVE                      # the full 24-unit box in px
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, E(cx - box / 2), E(cy - box / 2), E(box), E(box)
    )
    shape.name = f"icon:{key}"
    strip_style(shape)

    spPr = shape._element.spPr
    prst = spPr.find(qn("a:prstGeom"))
    index = list(spPr).index(prst)
    spPr.remove(prst)
    spPr.insert(index, parse_xml(_custgeom_xml(spec["path"])))

    shape.fill.background()
    line = shape.line
    line.color.rgb = rgb(color)
    line.width = E(size * stroke_units / LIVE)
    ln = line._get_or_add_ln()
    ln.set("cap", "rnd")
    ln.append(parse_xml(f'<a:round {nsdecls("a")}/>'))
    return shape


def icon_keys():
    return sorted(ICONS)
