#!/usr/bin/env python3
"""qa_vector.py — mechanical checks on a generated deck's visual system.

The rules in references/01 and 05 are written for a person reading a page. This
checks the ones a script can decide, so "it looks off" becomes a line number.

    python3 scripts/qa_vector.py deck.pptx

Exit code 1 when any ERROR is raised. WARN lines do not fail the build — they
mark things that need a human eye (a card two tones from its ground may be
intentional; a 3% red area on a text-only page certainly is).

Pictures are allowed but must declare themselves in the shape name:

    photo:<name>        真实照片        — 设备、产品、现场
    logo:<name>         外部 logo       — 客户、伙伴、供应商
    raster-icon:<key>   库内 PNG 图标   — assets/icons/ 里的素材
    shot:<name>         实测截图        — 测试、监控、报错现场

Anything else raises 位图. Charts are not on this list on purpose: a chart must
be a native pptx chart so its data stays editable.

What it cannot check, and will not pretend to: whether the composition is good,
whether the content is right, whether the type is well set. Those still need
`references/05` and a rendered page.
"""
import sys
import os
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation
from pptx.util import Emu

import design_tokens as T
from vector_icons import ICONS

PX = T.PX
GRID_LEFTS = {T.col_x(i) for i in range(T.COLS)} | {T.CONTENT_L, T.CONTENT_CX}
ALLOWED_STROKES = {round(v, 2) for v in T.STROKE.values()}
ALLOWED_RADII = {round(v, 1) for v in T.RADIUS.values()}


# Pictures are allowed, but each one has to say what it is. The name is the
# declaration: it shows in PowerPoint's selection pane, so a reviewer can audit
# the deck without reading this file. An unnamed picture is an error — that is
# what stops a chart screenshot from passing as a "photo".
PICTURE_PREFIXES = {
    "photo": "真实照片",
    "logo": "外部 logo",
    "raster-icon": "库内 PNG 图标",
    "shot": "实测截图",
}

EMU_PER_INCH = 914400
MIN_PICTURE_SIDE = 60          # px; anything smaller is a stray asset
ICON_ASPECT = (0.7, 1.4)       # raster icons should be near-square
ICON_MAX_PX = 72
MIN_EFFECTIVE_DPI = 96         # below this the picture is being upscaled


class Report:
    def __init__(self):
        self.errors = []
        self.warnings = []
        self.raster = defaultdict(int)

    def error(self, page, check, message):
        self.errors.append((page, check, message))

    def warn(self, page, check, message):
        self.warnings.append((page, check, message))


def _fill_hex(shape):
    try:
        if shape.fill.type == 1:
            return str(shape.fill.fore_color.rgb)
    except Exception:
        pass
    return None


def _line_hex(shape):
    try:
        if shape.line.fill.type == 1 and shape.line.color and shape.line.color.type is not None:
            return str(shape.line.color.rgb)
    except Exception:
        pass
    return None


def _box(shape):
    left, top = shape.left / PX, shape.top / PX
    return left, top, left + shape.width / PX, top + shape.height / PX


def _is_picture(shape):
    return shape.shape_type is not None and "PICTURE" in str(shape.shape_type)


def _picture_kind(shape):
    """Declared category, from the shape name's prefix, or None."""
    name = (shape.name or "").casefold()
    for prefix in PICTURE_PREFIXES:
        if name.startswith(prefix + ":"):
            return prefix
    return None


def _effective_dpi(shape):
    """Native pixels per inch as laid out on the slide."""
    try:
        native = shape.image.size[0]
        inches = shape.width / EMU_PER_INCH
    except Exception:
        return None
    return native / inches if inches > 0 else None


def _pictures_under(shapes, index, box):
    """Pictures whose area covers the text box's centre.

    Contrast on a photo cannot be computed from the file — the text may sit on a
    bright or a dark part of the same image. Callers must skip the check rather
    than pass it.
    """
    cx = (box[0] + box[2]) / 2
    cy = (box[1] + box[3]) / 2
    covering = []
    for shape in shapes:
        if not _is_picture(shape):
            continue
        l, t, r, b = _box(shape)
        if l <= cx <= r and t <= cy <= b:
            covering.append(shape)
    return covering


def _check_picture(report, page, shape, kind):
    left, top, right, bottom = _box(shape)
    width, height = right - left, bottom - top
    short_side = min(width, height)

    if kind == "raster-icon":
        aspect = width / height if height else 0
        if not ICON_ASPECT[0] <= aspect <= ICON_ASPECT[1]:
            report.warn(page, "位图", f"{shape.name} 宽高比 {aspect:.2f} 不像图标，图标应接近正方形")
        if short_side > ICON_MAX_PX:
            report.warn(page, "位图", f"{shape.name} 边长 {short_side:.0f}px 超过图标建议的 {ICON_MAX_PX}px")
    elif kind in ("photo", "shot") and short_side < MIN_PICTURE_SIDE:
        report.warn(page, "位图", f"{shape.name} 边长 {short_side:.0f}px，小于 {MIN_PICTURE_SIDE}px 建议值")

    dpi = _effective_dpi(shape)
    if dpi is not None and dpi < MIN_EFFECTIVE_DPI:
        report.warn(page, "位图",
                    f"{shape.name} 实际 {dpi:.0f}dpi，低于 {MIN_EFFECTIVE_DPI}dpi，投影会发糊")

    area = width * height / (T.CANVAS_W * T.CANVAS_H)
    if area >= 0.95:
        report.warn(page, "位图",
                    f"{shape.name} 占页面 {area:.0%}，满版位图需确认是否为封面设计")


def _page_background(slide):
    try:
        if slide.background.fill.type == 1:
            return str(slide.background.fill.fore_color.rgb)
    except Exception:
        pass
    return T.SURFACE["page"]


def _background_at(shapes, index, box, page):
    """Background behind a text run: the shape's own fill if it has one, else the
    topmost solid shape below it covering the box centre, else the page colour.

    A shape that carries its own text (the red lens of a Venn diagram) is its own
    background; looking only underneath it reported white-on-pink at 1.11:1 for
    text that is actually white-on-red.
    """
    own = _fill_hex(shapes[index])
    if own:
        return own
    cx = (box[0] + box[2]) / 2
    cy = (box[1] + box[3]) / 2
    for shape in reversed(shapes[:index]):
        fill = _fill_hex(shape)
        if not fill:
            continue
        l, t, r, b = _box(shape)
        if l <= cx <= r and t <= cy <= b:
            return fill
    return page


def check_deck(path):
    report = Report()
    prs = Presentation(path)
    for number, slide in enumerate(prs.slides, 1):
        shapes = list(slide.shapes)
        page = _page_background(slide)

        # ---- canvas containment
        for shape in shapes:
            l, t, r, b = _box(shape)
            if l < -1 or t < -1 or r > T.CANVAS_W + 1 or b > T.CANVAS_H + 1:
                report.error(number, "越界", f"{shape.shape_type} 超出画布 ({l:.0f},{t:.0f})-({r:.0f},{b:.0f})")

        # ---- raster
        for shape in shapes:
            if not _is_picture(shape):
                continue
            kind = _picture_kind(shape)
            if kind is None:
                allowed = "、".join(f"{prefix}:（{label}）" for prefix, label in PICTURE_PREFIXES.items())
                report.error(number, "位图",
                             f"{shape.name} 未声明用途。改名为 {allowed} 之一；"
                             "图表必须是原生 chart，不能截图贴图")
                continue
            report.raster[kind] += 1
            _check_picture(report, number, shape, kind)

        # ---- stroke weights and radii
        for shape in shapes:
            if shape.name.startswith("icon:"):
                continue
            try:
                if shape.line.width is not None and _line_hex(shape):
                    width = round(shape.line.width.pt, 2)
                    if width not in ALLOWED_STROKES:
                        report.error(number, "线宽", f"{width}pt 不在三档 {sorted(ALLOWED_STROKES)} 内")
            except Exception:
                pass
            try:
                if shape.adjustments and len(shape.adjustments):
                    adj = shape.adjustments[0]
                    if 0 < adj <= 0.5:
                        radius = round(min(shape.width, shape.height) / PX * adj, 1)
                        if radius not in ALLOWED_RADII:
                            report.error(number, "圆角",
                                         f"{radius}px 不在三档 {sorted(ALLOWED_RADII)} 内")
            except Exception:
                pass

        # ---- type size floor and text contrast
        for index, shape in enumerate(shapes):
            if not shape.has_text_frame or not shape.text_frame.text.strip():
                continue
            box = _box(shape)
            over_image = _pictures_under(shapes, index, box)
            background = None if over_image else _background_at(shapes, index, box, page)
            if over_image:
                # The text may sit on any part of that image; a computed ratio
                # would be a guess dressed as a measurement.
                report.warn(number, "文字对比度",
                            f"文字压在位图 {over_image[0].name} 上，对比度需目视核对："
                            f"{shape.text_frame.text.strip()[:18]}")
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    if not run.text.strip():
                        continue
                    size = run.font.size.pt if run.font.size else 18
                    if size < T.TYPE["micro"] - 0.01:
                        report.error(number, "字号", f"{size}pt 低于下限 {T.TYPE['micro']}pt：{run.text[:18]}")
                    try:
                        colour = str(run.font.color.rgb)
                    except Exception:
                        continue
                    if background is None:
                        continue
                    ratio = T.contrast(colour, background)
                    large = size >= 18 or (size >= 14 and run.font.bold)
                    floor = 3.0 if large else 4.5
                    if ratio < floor:
                        report.error(number, "文字对比度",
                                     f"#{colour} on #{background} = {ratio:.2f}:1，低于 {floor}:1 —— {run.text[:18]}")

        # ---- structural line contrast
        for shape in shapes:
            colour = _line_hex(shape)
            if not colour or shape.name.startswith("icon:"):
                continue
            try:
                weight = shape.line.width.pt if shape.line.width else 0
            except Exception:
                weight = 0
            # The detail tier is leaders, ticks and ground rules: guides, not
            # information. Only structure and emphasis carry meaning.
            if weight <= T.STROKE["detail"] + 0.01:
                continue
            ratio = T.contrast(colour, T.SURFACE["ground"])
            if ratio < 3.0:
                report.warn(number, "线条对比度",
                            f"#{colour} 对底色 {ratio:.2f}:1，低于 3:1")

        # ---- red area
        red = sum((s.width / PX) * (s.height / PX) for s in shapes if _fill_hex(s) == T.RED)
        share = red / (T.CANVAS_W * T.CANVAS_H)
        if share > 0.15:
            report.error(number, "红色面积", f"{share:.1%} 超过 15%")
        elif share < 0.03:
            report.warn(number, "红色面积", f"{share:.1%} 低于 3%，页面可能没有视觉重心")

        # ---- content bottom
        bottoms = [_box(s)[3] for s in shapes
                   if _box(s)[1] >= T.CONTENT_TOP - 8 and "TEXT_BOX" not in str(s.shape_type)]
        if bottoms and max(bottoms) < T.CONTENT_BOTTOM - 120:
            report.warn(number, "底部留白",
                        f"内容止于 y={max(bottoms):.0f}，距内容区底 {T.CONTENT_BOTTOM - max(bottoms):.0f}px")

        # ---- grid
        for shape in shapes:
            kind = str(shape.shape_type)
            # The grid governs panels and cards. Text boxes, connectors, freeforms,
            # circles, icons and pictures are positioned by their content or
            # their subject, not by a column edge.
            if any(word in kind for word in ("TEXT_BOX", "LINE", "FREEFORM", "PICTURE")):
                continue
            if shape.name.startswith("icon:"):
                continue
            try:
                if shape.auto_shape_type is not None and "OVAL" in str(shape.auto_shape_type):
                    continue
            except Exception:
                pass
            left = _box(shape)[0]
            if left > 1 and round(left) not in {round(v) for v in GRID_LEFTS}:
                if not any(abs(left - v) <= 1 for v in GRID_LEFTS):
                    report.warn(number, "网格", f"左边 {left:.0f}px 不在 12 栏网格上")

        # ---- icons
        keys = [s.name.split(":", 1)[1] for s in shapes if s.name.startswith("icon:")]
        for key in keys:
            if key not in ICONS:
                report.error(number, "图标", f"未知图标键 {key}")
        if len(keys) != len(set(keys)) and len(keys) > 1:
            report.warn(number, "图标", f"同一页重复使用 {len(keys) - len(set(keys))} 次相同图标")

    return report


def main(argv):
    if len(argv) < 2:
        print(__doc__)
        return 2
    report = check_deck(argv[1])
    by_check = defaultdict(int)
    for page, check, message in report.errors:
        by_check[check] += 1
        print(f"ERROR  p{page:<3} [{check}] {message}")
    for page, check, message in report.warnings:
        print(f"WARN   p{page:<3} [{check}] {message}")
    print()
    print(f"{len(report.errors)} error(s), {len(report.warnings)} warning(s)")
    if report.raster:
        summary = "，".join(f"{PICTURE_PREFIXES[k]}×{v}" for k, v in sorted(report.raster.items()))
        print(f"已声明位图：{summary}")
    if report.errors:
        print("按检查项：" + "，".join(f"{k}×{v}" for k, v in sorted(by_check.items())))
    return 1 if report.errors else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
