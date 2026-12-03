#!/usr/bin/env python3
"""Compose GeoKit components on a 1280 × 720 slide."""
import math
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN

import page_builder as PB
from page_builder import CARDBG, E, GRAY, INK, P, RED, WHITE
from ppt_geometry import ARCHETYPES, GeoKit, suggest_icon, supports_item_count

CENTER = PP_ALIGN.CENTER
MID = MSO_ANCHOR.MIDDLE
LINE = RGBColor.from_string("DDD6D6")
SET_ARCHETYPES = {"set_intersection", "set_subset", "set_disjoint"}
DEFAULT_COUNTS = {
    "donut": 6, "sunburst": 8, "funnel": 4, "hub": 4, "ladder": 5,
    "cylinder_stack": 3, "pyramid_inverted": 3, "mountain": 5,
}


def _text(p, x, y, width, height, text, size=15, *, color=INK, bold=True, align=PP_ALIGN.LEFT):
    frame = p.tb(x, y, width, height, MID)
    _write_text(p, frame, text, size, color=color, bold=bold, align=align)
    return frame


def _write_text(p, frame, text, size, *, color=INK, bold=True, align=PP_ALIGN.LEFT):
    frame.auto_size = MSO_AUTO_SIZE.NONE
    for line in text.split("\n"):
        paragraph = p.runs(frame, [(line, size, bold, color)], align=align, space=1.25)
        for run in paragraph.runs:
            run.font.name = "Arial"
            props = run._r.get_or_add_rPr()
            east_asian = OxmlElement("a:ea")
            east_asian.set("typeface", "Microsoft YaHei")
            props.insert(props.index(props.find(qn("a:latin"))) + 1, east_asian)


def _items(spec, count):
    entries = spec.get("items") or [f"要素{i + 1}" for i in range(count)]
    explicit = spec.get("icons") or []
    items = []
    for i, entry in enumerate(entries):
        item = {"label": entry} if isinstance(entry, str) else dict(entry)
        label = item["label"]
        icon = explicit[i] if i < len(explicit) else item.get("icon", suggest_icon(label))
        items.append((label, item.get("detail", ""), icon))
    return items


def _label(p, kit, item, x, y, w, h, *, compact=False):
    label, detail, icon = item
    if icon:
        kit.icon(p.s, x + 16, y + h / 2, 25, icon, tint=kit.primary)
        x += 40
        w -= 40
    if detail and not compact:
        title_w = min(270, w * 0.47)
        _text(p, x, y, title_w, h, label)
        _text(p, x + title_w + 14, y, w - title_w - 14, h, detail, 13, color=GRAY, bold=False)
    elif detail:
        _text(p, x, y + 5, w, h / 2, label, 14)
        _text(p, x, y + h / 2 - 3, w, h / 2, detail, 11, color=GRAY, bold=False)
    else:
        _text(p, x, y, w, h, label, 14 if compact else 15)


def _topology(p, kit, items, link_label):
    inlet = (640, 181, 288, 253)
    left = (296, 362, 336, 510)
    right = (984, 362, 336, 510)
    control, _, to_left, to_right, data = kit.topology(p.s, inlet, left, right)
    cards = []
    for i, (item, box) in enumerate(zip(items, (inlet, left, right))):
        label, detail, icon = item
        cx, top, width, bottom = box
        card = p.rect(cx - width / 2, top, width, bottom - top,
                      fill=CARDBG if i else WHITE, line=LINE, rounded=True)
        card.adjustments[0] = 0.08
        cards.append(card)
        icon_x = cx - width / 2 + 42
        if icon:
            kit.icon(p.s, icon_x, (top + bottom) / 2, 30, icon, tint=kit.primary)
        text_x = cx - width / 2 + (74 if icon else 24)
        text_w = cx + width / 2 - 22 - text_x
        if detail:
            tall = i > 0
            _text(p, text_x, top + (22 if tall else 5), text_w, 50 if tall else 30, label, 21 if tall else 16)
            _text(p, text_x, top + (70 if tall else 35), text_w, 34 if tall else 28,
                  detail, 15 if tall else 11, color=GRAY, bold=False)
        else:
            _text(p, text_x, top, text_w, bottom - top, label, 16)
    control.begin_connect(cards[0], 2)
    to_left.end_connect(cards[1], 0)
    to_right.end_connect(cards[2], 0)
    data.begin_connect(cards[1], 3)
    data.end_connect(cards[2], 1)
    if link_label:
        _text(p, 484, 377, 312, 44, link_label, 17, color=RED, align=CENTER)


def _path_compare(p, kit, items, spec):
    stage_count = len(items) // 2
    pitch = min(150, 240 / (stage_count - 1))
    centers = [366 + i * pitch for i in range(stage_count)]
    card_h = 68 if stage_count < 4 else 56
    p.rect(639.5, 170, 1, 476, fill=LINE)
    for lane, left in enumerate((86, 674), 1):
        center = left + 260
        title = spec[f"lane_{lane}"]
        entry = spec.get(f"entry_{lane}", "")
        container = spec.get(f"container_{lane}", "")
        _text(p, left + 10, 153, 500, 49, title, 22)

        entry_card = None
        if entry:
            entry_card = p.rect(center - 125, 218, 250, 54, fill=WHITE, line=LINE, rounded=True)
            entry_card.adjustments[0] = 0.09
            _label(p, kit, (entry, "", suggest_icon(entry)), center - 105, 218, 210, 54, compact=True)
        if container:
            bottom = centers[-1] + card_h / 2 + 18
            p.rect(left + 6, 291, 508, bottom - 291, fill=CARDBG,
                   line=LINE, rounded=True).adjustments[0] = 0.05
            _text(p, left + 22, 294, 228, 33, container, 12, color=GRAY)

        cards = []
        start = (lane - 1) * stage_count
        for item, y in zip(items[start:start + stage_count], centers):
            card = p.rect(center - 189, y - card_h / 2, 378, card_h,
                          fill=WHITE, line=LINE, rounded=True)
            card.adjustments[0] = 0.10
            _label(p, kit, item, center - 173, y - card_h / 2, 346, card_h, compact=True)
            cards.append(card)

        if entry_card is not None:
            link = kit.connect(p.s, (center, 272), (center, centers[0] - card_h / 2),
                               dashed=True, color="727272", arrow=True)
            link.begin_connect(entry_card, 2)
            link.end_connect(cards[0], 0)
        for i, (source, target) in enumerate(zip(cards, cards[1:]), 1):
            label = spec.get(f"link_{lane}_{i}", "")
            accent = bool(label and not container)
            color = kit.primary if accent else "727272"
            top = centers[i - 1] + card_h / 2
            bottom = centers[i] - card_h / 2
            link = kit.connect(p.s, (center, top), (center, bottom), color=color,
                               width=1.8 if accent else 1.2, arrow=True)
            link.begin_connect(source, 2)
            link.end_connect(target, 0)
            if label:
                height = min(42, bottom - top)
                y = (top + bottom - height) / 2
                _text(p, center + 16, y, 235, height, label, 11 if stage_count == 4 else 13,
                      color=RED if accent else GRAY, bold=accent)


def _swimlane(p, kit, items, lanes, step_lanes):
    row_h = min(132, 400 / len(lanes))
    top = 373 - len(lanes) * row_h / 2
    for i, lane in enumerate(lanes):
        y = top + i * row_h
        p.rect(72, y, 1136, row_h, fill=CARDBG if i % 2 == 0 else WHITE, line=LINE, lw=0.6)
        _text(p, 91, y, 124, row_h, lane, 16)
    p.rect(226, top, 1, row_h * len(lanes), fill=LINE)

    pitch = 950 / len(items)
    width = min(200, pitch - 36)
    cards = []
    for i, ((label, detail, icon), lane) in enumerate(zip(items, step_lanes)):
        x = 239 + pitch * (i + 0.5)
        y = top + row_h * (lane - 0.5)
        card = p.rect(x - width / 2, y - 50, width, 100, fill=WHITE, line=LINE, rounded=True)
        card.adjustments[0] = 0.09
        cards.append(card)
        if icon:
            kit.icon(p.s, x, y - 26, 23, icon, tint=kit.primary)
        title_top = y - 12 if icon else y - 32
        title_h = 34 if detail or icon else 64
        _text(p, x - width / 2 + 8, title_top, width - 16, title_h, label, 13, align=CENTER)
        if detail:
            _text(p, x - width / 2 + 7, y + 20, width - 14, 27, detail,
                  10, color=GRAY, bold=False, align=CENTER)
    for source, target in zip(cards, cards[1:]):
        kit.handoff(p.s, source, target)


def _merge_split(p, kit, items, input_count, spec):
    sides = (items[:input_count], items[input_count:])
    columns = []
    for x, entries, title in zip((80, 924), sides,
                                 (spec.get("input_title", "入口"), spec.get("output_title", "去向"))):
        _text(p, x, 169, 276, 38, title, 16)
        cards = []
        for i, item in enumerate(entries):
            y = 392 + (i - (len(entries) - 1) / 2) * 98
            card = p.rect(x, y - 32, 276, 64, fill=WHITE, line=LINE, rounded=True)
            card.adjustments[0] = 0.09
            _label(p, kit, item, x + 16, y - 32, 244, 64, compact=True)
            cards.append(card)
        columns.append(cards)
    middle = p.rect(510, 336, 260, 112, fill=CARDBG, line=RED, lw=1.2, rounded=True)
    middle.adjustments[0] = 0.08
    center = spec["center"]
    _label(p, kit, (center, spec.get("center_detail", ""), suggest_icon(center)),
           536, 336, 208, 112, compact=True)
    kit.junction(p.s, columns[0], [middle])
    kit.junction(p.s, [middle], columns[1], accent=True)


def _branch_tree(p, kit, items, center):
    root = p.rect(470, 195, 340, 70, fill=RED)
    _text(p, 488, 195, 304, 70, center, 19, color=WHITE, align=CENTER)
    pitch = min(320, 1120 / len(items))
    first = 640 - pitch * (len(items) - 1) / 2
    last = 1280 - first
    kit.connect(p.s, (640, 265), (640, 311)).begin_connect(root, 2)
    kit.connect(p.s, (first, 311), (last, 311))

    for index, (label, detail, icon) in enumerate(items):
        cx = first + index * pitch
        width = pitch - 22
        x = cx - width / 2
        node = p.rect(x, 352, width, 70, fill=CARDBG, line=LINE)
        kit.connect(p.s, (cx, 311), (cx, 352)).end_connect(node, 0)
        _label(p, kit, (label, "", icon), x + 14, 352, width - 28, 70)
        if detail:
            _text(p, x + 12, 437, width - 24, 100, detail, 13, color=GRAY, bold=False, align=CENTER)


def _dimension_compare(p, items, left_title, right_title):
    header_h, row_h = 52, 66
    height = header_h + len(items) * row_h
    table = p.s.shapes.add_table(len(items) + 1, 3, E(100), E(400 - height / 2),
                                 E(1080), E(height)).table
    table.first_row = table.first_col = table.horz_banding = False
    for column, width in zip(table.columns, (244, 418, 418)):
        column.width = E(width)
    rows = [("维度", left_title, right_title)]
    rows.extend((item["label"], item["left"], item["right"]) for item in items)
    for row_index, values in enumerate(rows):
        header = row_index == 0
        table.rows[row_index].height = E(header_h if header else row_h)
        for col_index, value in enumerate(values):
            cell = table.cell(row_index, col_index)
            cell.vertical_anchor = MID
            cell.margin_left = cell.margin_right = E(20)
            cell.margin_top = cell.margin_bottom = E(5)
            cell.fill.solid()
            if header:
                cell.fill.fore_color.rgb = RED
            elif col_index == 0:
                cell.fill.fore_color.rgb = CARDBG
            else:
                cell.fill.fore_color.rgb = PB.BOXBG if row_index % 2 == 0 else WHITE
            frame = cell.text_frame
            frame.word_wrap = True
            _write_text(p, frame, value, 16 if header else 14,
                        color=WHITE if header else INK, bold=header or col_index == 0)


def _flow(p, kit, items):
    count = len(items)
    pitch = min(198, 1040 / count)
    left = 640 - (count - 1) * pitch / 2
    points = [(left + i * pitch, 338) for i in range(count)]
    kit.flow(p.s, points)
    for i, ((label, detail, icon), (x, y)) in enumerate(zip(items, points), 1):
        if icon:
            kit.icon(p.s, x, y, 32, icon, tint=kit.primary)
        else:
            _text(p, x - 32, y - 30, 64, 60, str(i), 19, color=RED, align=CENTER)
        width = pitch - 14
        _text(p, x - width / 2, y + 51, width, 65, label, 15, align=CENTER)
        if detail:
            _text(p, x - width / 2, y + 119, width, 77, detail, 12, color=GRAY, bold=False, align=CENTER)


def _stage_band(p, kit, items, spec):
    stages = kit.stage_band(p.s, 72, 246, 1136, 116, len(items))
    for i, (stage, (label, detail, icon)) in enumerate(zip(stages, items), 1):
        center = (stage.left + stage.width / 2) / 9525
        width = stage.width / 9525 - 45
        date = spec.get(f"date_{i}", "")
        milestone = spec.get(f"milestone_{i}", "")
        if date:
            _text(p, center - width / 2, 188, width, 37, date, 13, color=GRAY, align=CENTER)
        if icon:
            kit.icon(p.s, center, 279, 27, icon, tint=kit.primary)
        _text(p, center - width / 2, 298 if icon else 259, width, 50 if icon else 90,
              label, 18, align=CENTER)
        if detail:
            _text(p, center - width / 2, 380, width, 61, detail, 12, color=GRAY, bold=False, align=CENTER)
        if milestone:
            leader_top = 462 if detail else 365
            kit.connect(p.s, (center, leader_top), (center, 490), color=kit.primary)
            p.rect(center - 4, leader_top - 8, 8, 8, fill=RED, oval=True)
            _text(p, center - width / 2, 498, width, 67, milestone, 13, color=RED, align=CENTER)


def _stack(p, kit, items, colors, focus=None):
    count = len(items)
    x, width = 188, 904
    height, gap = 69, 10
    top = 373 - (count * height + (count - 1) * gap) / 2
    for i, item in enumerate(items):
        y = top + i * (height + gap)
        fill = RGBColor.from_string(colors[i % len(colors)].lstrip("#")) if colors else CARDBG
        active = (i + 1) == focus
        p.rect(x, y, width, height, fill=fill, line=RED if active else None,
               rounded=True).adjustments[0] = 0.07
        _label(p, kit, item, x + 24, y, width - 48, height)


def _arc(p, kit, items, arch, colors, center):
    count = len(items)
    icons = [icon for _, _, icon in items]
    if arch == "donut":
        cx, cy, radius = 640, 373, 168
        kit.donut(p.s, cx, cy, radius, n=count, colors=colors,
                  icons=icons, icon_size=32, hub=bool(center))
        start, sweep, label_r = -90, 360, radius + 73
        if center:
            _text(p, cx - 48, cy - 29, 96, 58, center, 12, color=WHITE, align=CENTER)
    else:
        cx, cy, radius = 640, 487, 222
        kit.sunburst(p.s, cx, cy, radius, n=count, colors=colors, icons=icons, icon_size=29)
        start, sweep, label_r = 180, 180, radius + 69
    for i, (label, detail, _) in enumerate(items):
        angle = math.radians(start + (i + 0.5) * sweep / count)
        x, y = cx + label_r * math.cos(angle), cy + label_r * math.sin(angle)
        _text(p, x - 63, y - 33, 126, 66, label, 12, align=CENTER)
        if detail:
            _text(p, x - 63, y + 30, 126, 36, detail, 10, color=GRAY, bold=False, align=CENTER)


def _taper(p, kit, items, arch, colors):
    count = len(items)
    height, top, cx = 360, 193, 424
    if arch == "funnel":
        kit.funnel(p.s, cx, top, n=count, top_w=354, bot_w=95, height=height,
                   stem=False, colors=colors or [kit.primary, kit.light])
    else:
        kit.pyramid_inverted(p.s, cx, top, n=count, top_w=354, height=height, colors=colors)
    band = height / count
    for i, item in enumerate(items):
        _label(p, kit, item, 652, top + i * band, 430, band - 6, compact=True)


def _hub(p, kit, items, center):
    left = (len(items) + 1) // 2
    cards = kit.hub(p.s, 640, 370, card_w=286, card_h=68, margin=107,
                    ring_outer=142 if center else 16,
                    side_counts=(left, len(items) - left), row_span=320)
    if center:
        _text(p, 582, 330, 116, 80, center, 14, color=WHITE, align=CENTER)
    for item, card in zip(items, cards):
        _label(p, kit, item, card.left / 9525 + 15, card.top / 9525, 256, 68, compact=True)


def _ladder(p, kit, items, colors):
    n = len(items)
    pitch = min(205, 1040 / n)
    start = 640 - (n - 1) * pitch / 2
    step_y = -43
    y = 390 - step_y * (n - 1) / 2
    kit.ladder(p.s, x0=start, y0=y, n=n, x_step=pitch, y_step=step_y, node_d=60,
               icons=[icon for _, _, icon in items], icon_size=29, colors=colors)
    for i, (label, detail, _) in enumerate(items):
        x, node_y = start + i * pitch, y + i * step_y
        width = pitch - 12
        _text(p, x - width / 2, node_y + 39, width, 59, label, 13, align=CENTER)
        if detail:
            _text(p, x - width / 2, node_y + 100, width, 47, detail, 10, color=GRAY, bold=False, align=CENTER)


def _mountain(p, kit, items, colors):
    n = len(items)
    pitch = 1036 / n
    kit.mountain(p.s, cx=640, base_y=492, width=1080, height=230, layers=1, colors=[kit.light])
    kit.ladder(p.s, x0=122 + pitch / 2, y0=462, n=n, x_step=pitch, y_step=-23, node_d=48,
               icons=[icon for _, _, icon in items], icon_size=24, colors=colors)
    for i, (label, detail, _) in enumerate(items):
        x = 122 + (i + 0.5) * pitch
        _text(p, x - pitch / 2 + 5, 506, pitch - 10, 60, label, 12, align=CENTER)
        if detail:
            _text(p, x - pitch / 2 + 5, 569, pitch - 10, 54, detail, 10, color=GRAY, bold=False, align=CENTER)


def _set_intersection(p, kit, items, set_names, *, universe="", outside_details=False):
    if universe:
        container = p.rect(72, 112, 1136, 552, line=LINE, lw=1)
        container.name = "Universe boundary"
        _text(p, 96, 120, 1088, 36, universe, 15, color=GRAY)
    if outside_details:
        left_x, right_x, cy, radius = 542, 738, 410, 176
        headings = (465, 815)
        label_centers = (474, 806)
    else:
        left_x, right_x, cy, radius = 493, 787, 405, 224
        headings = (427, 853)
        label_centers = (408, 872)

    left_circle, right_circle, lens = kit.venn_intersection(p.s, left_x, right_x, cy, radius)
    lens.name = "Set intersection"
    for cx, name in zip(headings, set_names):
        _text(p, cx - 147, 164 if universe else 141, 294, 39, name, 18, align=CENTER)

    left, common, right = items
    for i, (cx, (label, detail, icon)) in enumerate(zip(label_centers, (left, right))):
        if icon:
            kit.icon(p.s, cx, 354, 30, icon, tint=kit.primary)
        label_width = 156 if outside_details else 232
        label_y = cy - 32 if icon or not outside_details else cy - 25
        _text(p, cx - label_width / 2, label_y, label_width, 51, label,
              16 if outside_details else 18, align=CENTER)
        if detail:
            if outside_details:
                x = 104 if i == 0 else 943
                start, end = (337, left_x - radius) if i == 0 else (right_x + radius, 943)
                leader = kit.connect(p.s, (start, cy), (end, cy), color="B5B5B5", width=0.9)
                # Ellipse ports use 2 (left) and 6 (right). The public connector
                # methods move endpoints as if every shape were a rectangle.
                if i == 0:
                    leader._connect_end_to(left_circle, 2)
                else:
                    leader._connect_begin_to(right_circle, 6)
                _text(p, x, 344, 233, 132, detail, 12, color=GRAY, bold=False,
                      align=PP_ALIGN.RIGHT if i == 0 else PP_ALIGN.LEFT)
            else:
                _text(p, cx - 116, 424, 232, 37, detail, 12, color=GRAY, bold=False, align=CENTER)

    label, detail, icon = common
    if icon:
        kit.icon(p.s, 640, cy - 41, 26, icon)
    frame = lens.text_frame
    frame.vertical_anchor = MID
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = frame.margin_right = Pt(5)
    frame.margin_top = Pt(12 if icon else 0)
    frame.margin_bottom = Pt(0)
    p.runs(frame, [(label, 14, True, WHITE)], align=CENTER, space=1.25)
    if detail:
        p.runs(frame, [(detail, 10, False, WHITE)], align=CENTER, space=1.25, first=False)


def _set_subset(p, kit, items):
    outer = p.rect(160, 159, 960, 459, fill=CARDBG, line=LINE, lw=1)
    outer.name = "Superset boundary"
    inner = p.rect(361, 333, 558, 207, fill=WHITE, line=RED, lw=1.6)
    inner.name = "Subset boundary"
    for (label, detail, icon), y in zip(items, (237, 434)):
        if icon:
            kit.icon(p.s, 640, y - 40, 28, icon, tint=kit.primary)
        _text(p, 388, y - 16, 504, 55, label, 21, align=CENTER)
        if detail:
            _text(p, 405, y + 39, 470, 34, detail, 12, color=GRAY, bold=False, align=CENTER)


def _set_disjoint(p, kit, items):
    for cx, (label, detail, icon) in zip((348, 932), items):
        region = p.rect(cx - 238, 219, 476, 318, fill=CARDBG, line=LINE, lw=1)
        region.name = label
        if icon:
            kit.icon(p.s, cx, 314, 38, icon, tint=kit.primary)
        _text(p, cx - 207, 338, 414, 76, label, 24, align=CENTER)
        if detail:
            _text(p, cx - 191, 418, 382, 70, detail, 14, color=GRAY, bold=False, align=CENTER)


def build_geometry_page(spec, prs=None, output_path=None):
    """Build a page from {archetype, title, items, center?, link_label?, colors?}.

    An item is a string or {label, detail?, icon?}. A stack can set focus_item.
    An explicit null icon
    suppresses suggestions. Return (presentation, slide).
    """
    arch = spec["archetype"]
    if arch not in ARCHETYPES:
        raise ValueError(f"Unknown geometry archetype: {arch}")
    count = len(spec.get("items") or []) or DEFAULT_COUNTS.get(arch, 0)
    minimum, maximum = ARCHETYPES[arch][0]
    if not supports_item_count(arch, count):
        supported = "4、6 或 8" if arch == "path_compare" else f"{minimum}–{maximum}"
        raise ValueError(f"{arch} 需要 {supported} 项，实际 {count} 项。")
    if arch == "path_compare" and not all(spec.get(f"lane_{i}", "").strip() for i in (1, 2)):
        raise ValueError("双路径对照需要 lane_1 和 lane_2 两个路径名称。")
    if arch == "swimlane":
        lanes = spec.get("lanes", [])
        step_lanes = spec.get("step_lanes", [])
        if (not 2 <= len(lanes) <= 3 or not all(isinstance(lane, str) and lane.strip() for lane in lanes)
                or len(step_lanes) != count or not all(type(i) is int for i in step_lanes)
                or set(step_lanes) != set(range(1, len(lanes) + 1))):
            raise ValueError("泳道需要 2–3 个角色和逐项对应的 step_lanes，泳道从 1 开始。")
    if arch == "merge_split":
        input_count = spec.get("input_count")
        if (type(input_count) is not int or not 2 <= input_count <= 4
                or not 2 <= count - input_count <= 4 or not spec.get("center", "").strip()):
            raise ValueError("汇聚分流需要两侧各 2–4 项、input_count 和中心节点名称。")
    if arch == "branch_tree" and not (isinstance(spec.get("center"), str) and spec["center"].strip()):
        raise ValueError("总分树需要填写中心主题 center。")
    if arch == "dimension_compare":
        names = (spec.get("left_title"), spec.get("right_title"))
        if not all(isinstance(name, str) and name.strip() for name in names):
            raise ValueError("同维度对照需要填写 left_title 和 right_title。")
        if not all(isinstance(item, dict) and all(isinstance(item.get(key), str) and item[key].strip()
                                                 for key in ("label", "left", "right"))
                   for item in spec["items"]):
            raise ValueError("同维度对照的每行需要 label、left 和 right。")
    items = _items(spec, count)
    if arch == "branch_tree" and not all(isinstance(label, str) and label.strip() for label, _, _ in items):
        raise ValueError("总分树需要为每个分支填写名称。")
    if arch in SET_ARCHETYPES and not all(isinstance(label, str) and label.strip() for label, _, _ in items):
        raise ValueError("集合图需要为每个区域显式填写标签。")
    if arch == "set_intersection":
        set_names = [spec.get(key) for key in ("set_a", "set_b")]
        if not all(isinstance(name, str) and name.strip() for name in set_names):
            raise ValueError("交集图需要 set_a 和 set_b 两个集合名称。")
        if not isinstance(spec.get("universe", ""), str) or type(spec.get("outside_details", False)) is not bool:
            raise ValueError("universe 需要全集名称，outside_details 需要布尔值。")
    if arch == "stage_band" and not all(isinstance(label, str) and label.strip() for label, _, _ in items):
        raise ValueError("连续阶段带需要为每个阶段填写名称。")
    focus = spec.get("focus_item")
    if focus is not None and (arch != "cylinder_stack" or not isinstance(focus, int) or not 1 <= focus <= count):
        raise ValueError("focus_item must be a valid 1-based layer index.")
    if prs is None:
        prs, slide = PB.blank_slide()
    else:
        if (prs.slide_width, prs.slide_height) != (E(1280), E(720)):
            raise ValueError("GeoKit pages require a 1280 × 720 canvas.")
        layout = min(prs.slide_layouts, key=lambda layout: len(layout.placeholders))
        slide = prs.slides.add_slide(layout)
        for shape in list(slide.shapes):
            shape._element.getparent().remove(shape._element)
    slide._element.set("showMasterSp", "0")
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = WHITE
    p, kit = P(slide), GeoKit(light="DED9D9")
    PB.title_signature(p)
    _text(p, 72, 17, 1060, 70, spec.get("title", "几何图"), 29)
    if spec.get("subtitle"):
        _text(p, 72, 122, 1060, 38, spec["subtitle"], 12, color=GRAY, bold=False)
    if spec.get("page_no"):
        _text(p, 1155, 47, 53, 42, str(spec["page_no"]), 11, color=GRAY, align=PP_ALIGN.RIGHT)
    if spec.get("sidebar"):
        _text(p, 72, 681, 230, 25, spec["sidebar"], 11, color=GRAY, bold=False)
    colors = spec.get("colors")
    if arch == "swimlane":
        _swimlane(p, kit, items, lanes, step_lanes)
    elif arch == "branch_tree":
        _branch_tree(p, kit, items, spec["center"])
    elif arch == "dimension_compare":
        _dimension_compare(p, spec["items"], spec["left_title"], spec["right_title"])
    elif arch == "merge_split":
        _merge_split(p, kit, items, input_count, spec)
    elif arch == "set_intersection":
        _set_intersection(p, kit, items, set_names, universe=spec.get("universe", "").strip(),
                          outside_details=spec.get("outside_details", False))
    elif arch == "set_subset":
        _set_subset(p, kit, items)
    elif arch == "set_disjoint":
        _set_disjoint(p, kit, items)
    elif arch == "path_compare":
        _path_compare(p, kit, items, spec)
    elif arch == "topology":
        _topology(p, kit, items, spec.get("link_label", ""))
    elif arch == "flow":
        _flow(p, kit, items)
    elif arch == "stage_band":
        _stage_band(p, kit, items, spec)
    elif arch == "cylinder_stack":
        _stack(p, kit, items, colors, focus)
    elif arch in ("donut", "sunburst"):
        _arc(p, kit, items, arch, colors, spec.get("center"))
    elif arch in ("funnel", "pyramid_inverted"):
        _taper(p, kit, items, arch, colors)
    elif arch == "hub":
        _hub(p, kit, items, spec.get("center"))
    elif arch == "ladder":
        _ladder(p, kit, items, colors)
    elif arch == "mountain":
        _mountain(p, kit, items, colors)
    if output_path:
        prs.save(output_path)
    return prs, slide


if __name__ == "__main__":
    spec = {
        "archetype": "flow", "title": "模型适配流程",
        "items": ["确认模型", "准备环境", "加载权重", "验证精度", "对比性能", "形成部署指引"],
    }
    out = os.path.join(tempfile.gettempdir(), "geopage_demo.pptx")
    build_geometry_page(spec, output_path=out)
    print("saved", out)
