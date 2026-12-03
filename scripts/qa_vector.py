#!/usr/bin/env python3
"""qa_vector.py — mechanical checks on a generated deck's visual system.

The rules in references/01 and 05 are written for a person reading a page. This
checks the ones a script can decide, so "it looks off" becomes a line number.

    python3 scripts/qa_vector.py deck.pptx

Exit code 1 when any ERROR is raised. WARN lines do not fail the build — they
mark things that need a human eye (a card two tones from its ground may be
intentional; a 3% red area on a text-only page certainly is).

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


class Report:
    def __init__(self):
        self.errors = []
        self.warnings = []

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
            if shape.shape_type is not None and "PICTURE" in str(shape.shape_type):
                report.error(number, "位图", f"出现图片 shape：{shape.name}。"
                                            "矢量页只允许真实照片或外部 logo，且需显式豁免。")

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
            background = _background_at(shapes, index, box, page)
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
            # The grid governs panels and cards. Text boxes, connectors, freeforms
            # and circles are positioned by their content or their centre.
            if any(word in kind for word in ("TEXT_BOX", "LINE", "FREEFORM")):
                continue
            if shape.name.startswith("icon:"):
                continue
            try:
                if shape.auto_shape_type is not None and "OVAL" in str(shape.auto_shape_type):
                    continue
            except Exception:
                pass
            if shape.name.startswith("icon:"):
                continue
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
    if report.errors:
        print("按检查项：" + "，".join(f"{k}×{v}" for k, v in sorted(by_check.items())))
    return 1 if report.errors else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
