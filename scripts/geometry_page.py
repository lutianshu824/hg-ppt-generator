#!/usr/bin/env python3
"""Compose GeoKit components into a 1280 × 720 page.

Layout comes from `design_tokens`: a 12-column grid, a fixed content band, one
chrome. Every archetype below is expressed in those terms, so a deck's left
edge, content top and ground rule land in the same place on every page.

What changed and why:
  * cards are tonal steps, not outlined boxes — the old `#F7F2F2` fill on white
    measured 1.11:1 and its `#DDD6D6` border 1.43:1, so the container layer was
    invisible on a projector
  * strokes use three weights instead of everything at 1.25pt
  * segments use one tone (or a monotonic ramp where order is the message)
    instead of a red/grey alternation that implied a ranking nobody wrote
  * the content band ends on a ground rule with a footer, so the page has a
    horizon instead of an unfinished bottom edge
"""
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

import design_tokens as T
from design_tokens import (
    BAND_BOTTOM, BAND_TOP, BRAND, CONTENT_BOTTOM, CONTENT_CX, CONTENT_CY, CONTENT_L,
    CONTENT_R, CONTENT_TOP, CONTENT_W, E, NEUTRAL, RADIUS, SPACE, STROKE, SURFACE, TYPE,
    col_x, span_w, vcenter,
)
import page_builder as PB
from page_builder import P, chrome
from ppt_geometry import ARCHETYPES, GeoKit, ramp, suggest_icon, supports_item_count, tones

LEFT, CENTER, RIGHT = PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.RIGHT
MID = MSO_ANCHOR.MIDDLE

INK = T.rgb(T.INK)
BODY = T.rgb(T.BODY)
MUTED = T.rgb(T.MUTED)
FAINT = T.rgb(T.NEUTRAL[400])
WHITE = T.rgb(T.WHITE)
RED = T.rgb(T.RED)
CARD = T.rgb(SURFACE["raised"])
GROUND = T.rgb(SURFACE["ground"])
INSET = T.rgb(SURFACE["inset"])
ACCENT = T.rgb(SURFACE["accent"])

SET_ARCHETYPES = {"set_intersection", "set_subset", "set_disjoint"}
DEFAULT_COUNTS = {
    "donut": 6, "sunburst": 8, "funnel": 4, "hub": 4, "ladder": 5,
    "cylinder_stack": 3, "pyramid_inverted": 3, "mountain": 5,
}


# ------------------------------------------------------------------ primitives
def _write(p, frame, text, size, *, color=INK, bold=False, align=LEFT):
    frame.auto_size = MSO_AUTO_SIZE.NONE
    for line in text.split("\n"):
        paragraph = p.runs(frame, [(line, size, bold, color)], align=align, space=T.LINE_SPACING)
        for run in paragraph.runs:
            run.font.name = T.FONT_LATIN
            props = run._r.get_or_add_rPr()
            east_asian = OxmlElement("a:ea")
            east_asian.set("typeface", T.FONT_CJK)
            props.insert(props.index(props.find(qn("a:latin"))) + 1, east_asian)


def text(p, x, y, w, h, value, size="body", *, color=INK, bold=False, align=LEFT, anchor=MID):
    frame = p.tb(x, y, w, h, anchor)
    _write(p, frame, value, TYPE[size] if isinstance(size, str) else size,
           color=color, bold=bold, align=align)
    return frame


def card(p, x, y, w, h, tone="raised", radius=None):
    """A tonal step up from the ground. No border: the step is the edge."""
    return p.rect(x, y, w, h, fill=T.rgb(SURFACE[tone]), rounded=True,
                  radius=RADIUS["card"] if radius is None else radius)


def ground(p):
    """The full-bleed content band every page shares."""
    return p.rect(0, BAND_TOP, T.CANVAS_W, BAND_BOTTOM - BAND_TOP, fill=GROUND)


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


def _icon(kit, p, cx, cy, size, key, color=None):
    """Draw an icon, or nothing. A missing key must not fall back to a
    different glyph — a wrong icon reads as a claim."""
    if not key:
        return None
    return kit.icon(p.s, cx, cy, size, key, color=color or T.RED)


def _label(p, kit, item, x, y, w, h, *, compact=False, size="label"):
    """Icon + label + optional detail, laid out on the spacing scale.

    With a detail line the icon aligns to the *label* line, not the block's
    centre — otherwise icon and text read as two unrelated objects.
    """
    label, detail, icon = item
    pad = SPACE["md"]
    icon_cy = y + h / 2 if not (detail and compact) else y + h / 4
    if icon:
        _icon(kit, p, x + pad + 11, icon_cy, 22, icon)
        x += pad + 22 + SPACE["sm"]
        w -= pad + 22 + SPACE["sm"]
    if detail and not compact:
        title_w = min(260, w * 0.46)
        text(p, x, y, title_w, h, label, size, bold=True)
        text(p, x + title_w + SPACE["md"], y, w - title_w - SPACE["md"], h,
             detail, "detail", color=MUTED)
    elif detail:
        text(p, x, y + 4, w, h / 2 - 4, label, size, bold=True)
        text(p, x, y + h / 2, w, h / 2 - 4, detail, "caption", color=MUTED)
    else:
        text(p, x, y, w, h, label, size, bold=True)


# ------------------------------------------------------------------ archetypes
def _flow(p, kit, items):
    count = len(items)
    diameter = 88
    pitch = min(196, (CONTENT_W - diameter) / max(1, count - 1))
    left = CONTENT_CX - (count - 1) * pitch / 2
    cy = CONTENT_CY - 37
    points = [(left + i * pitch, cy) for i in range(count)]
    kit.flow(p.s, points, diameter=diameter)
    width = pitch - SPACE["md"]
    for i, (item, (x, y)) in enumerate(zip(items, points), 1):
        label, detail, icon = item
        text(p, x - 30, y - diameter / 2 - 30, 60, 20, f"{i:02d}", "caption",
             color=MUTED, bold=True, align=CENTER)
        _icon(kit, p, x, y, 30, icon)
        text(p, x - width / 2, y + diameter / 2 + SPACE["md"], width, 30, label,
             "label", bold=True, align=CENTER)
        if detail:
            text(p, x - width / 2, y + diameter / 2 + 48, width, 56, detail,
                 "detail", color=MUTED, align=CENTER)


def _stage_band(p, kit, items, spec):
    count = len(items)
    height = 104
    block_top = vcenter(306)
    stages = kit.stage_band(p.s, CONTENT_L, block_top + 38, CONTENT_W, height, count,
                            colors=ramp(count, T.WHITE, BRAND[200]))
    for i, (stage, (label, detail, icon)) in enumerate(zip(stages, items), 1):
        center = (stage.left + stage.width / 2) / T.PX
        width = stage.width / T.PX - 56
        date = spec.get(f"date_{i}", "")
        milestone = spec.get(f"milestone_{i}", "")
        if date:
            text(p, center - width / 2, block_top, width, 28, date, "detail",
                 color=MUTED, align=CENTER)
        if icon:
            _icon(kit, p, center, block_top + 38 + 34, 24, icon)
        text(p, center - width / 2, block_top + 38 + (56 if icon else 30), width, 34,
             label, "lead", bold=True, align=CENTER)
        if detail:
            text(p, center - width / 2, block_top + 38 + height + SPACE["lg"], width, 52,
                 detail, "detail", color=MUTED, align=CENTER)
        if milestone:
            leader_top = block_top + 38 + height + (78 if detail else SPACE["lg"])
            kit.connect(p.s, (center, leader_top), (center, leader_top + 40),
                        color=T.RED, weight="detail")
            kit.port(p.s, center, leader_top, T.RED, size=8)
            text(p, center - width / 2, leader_top + 46, width, 40, milestone, "body",
                 color=RED, bold=True, align=CENTER)


def _topology(p, kit, items, link_label):
    inlet = (CONTENT_CX, 224, 320, 336)
    left = (col_x(0) + span_w(4) / 2, 418, span_w(4), 574)
    right = (col_x(8) + span_w(4) / 2, 418, span_w(4), 574)
    control, _, to_left, to_right, data = kit.topology(p.s, inlet, left, right)
    cards = []
    for i, (item, box) in enumerate(zip(items, (inlet, left, right))):
        label, detail, icon = item
        cx, top, width, bottom = box
        x = cx - width / 2
        node = card(p, x, top, width, bottom - top, tone="raised")
        _icon(kit, p, x + 44, (top + bottom) / 2, 30, icon)
        text_x = x + 78
        text_w = width - 78 - SPACE["lg"]
        if detail:
            text(p, text_x, top + 26, text_w, 40, label, "lead", bold=True)
            text(p, text_x, top + 66, text_w, 30, detail, "body", color=MUTED)
        else:
            text(p, text_x, top, text_w, bottom - top, label, "body", bold=True)
        cards.append(node)
    control.begin_connect(cards[0], 2)
    to_left.end_connect(cards[1], 0)
    to_right.end_connect(cards[2], 0)
    data.begin_connect(cards[1], 3)
    data.end_connect(cards[2], 1)
    kit.port(p.s, left[0] + left[2] / 2, (left[1] + left[3]) / 2, T.RED, size=9)
    if link_label:
        text(p, CONTENT_CX - 190, 452, 380, 32, link_label, "body", color=RED,
             bold=True, align=CENTER)


def _path_compare(p, kit, items, spec):
    stage_count = len(items) // 2
    panel_w = span_w(6)
    panels = (col_x(0), col_x(6))
    pitch = min(152, 232 / max(1, stage_count - 1))
    centers = [404 + i * pitch for i in range(stage_count)]
    card_h = 70 if stage_count < 4 else 58
    p.line(CONTENT_CX, 196, CONTENT_CX, 600, color=T.rgb(NEUTRAL[200]), weight="detail")
    for lane, left in enumerate(panels, 1):
        center = left + panel_w / 2
        title = spec[f"lane_{lane}"]
        entry = spec.get(f"entry_{lane}", "")
        container = spec.get(f"container_{lane}", "")
        text(p, left, 196, panel_w, 40, title, "lead", bold=True)
        p.line(left, 240, left + panel_w, 240, color=T.rgb(NEUTRAL[200]), weight="detail")

        entry_card = None
        if entry:
            entry_card = card(p, center - 120, 258, 240, 52, tone="raised")
            _label(p, kit, (entry, "", suggest_icon(entry)), center - 120, 258, 240, 52,
                   compact=True, size="body")
        if container:
            bottom = centers[-1] + card_h / 2 + SPACE["lg"]
            card(p, left, 328, panel_w, bottom - 328, tone="inset")
            text(p, left + SPACE["lg"], 336, panel_w - 32, 26, container, "caption", color=BODY)

        cards = []
        start = (lane - 1) * stage_count
        for item, y in zip(items[start:start + stage_count], centers):
            node = card(p, center - 190, y - card_h / 2, 380, card_h, tone="raised")
            _label(p, kit, item, center - 190 + SPACE["md"], y - card_h / 2,
                   380 - 2 * SPACE["md"], card_h, compact=True, size="body")
            cards.append(node)

        if entry_card is not None:
            link = kit.connect(p.s, (center, 310), (center, centers[0] - card_h / 2),
                               dashed=True, color=NEUTRAL[400], arrow=True)
            link.begin_connect(entry_card, 2)
            link.end_connect(cards[0], 0)
        for i, (source, target) in enumerate(zip(cards, cards[1:]), 1):
            label = spec.get(f"link_{lane}_{i}", "")
            accent = bool(label)
            top = centers[i - 1] + card_h / 2
            bottom = centers[i] - card_h / 2
            link = kit.connect(p.s, (center, top), (center, bottom),
                               color=T.RED if accent else NEUTRAL[400],
                               weight="emphasis" if accent else "structure", arrow=True)
            link.begin_connect(source, 2)
            link.end_connect(target, 0)
            if label:
                height = min(40, bottom - top)
                text(p, center + SPACE["lg"], (top + bottom - height) / 2, 240, height,
                     label, "caption", color=RED if accent else MUTED, bold=accent)


def _swimlane(p, kit, items, lanes, step_lanes):
    top, height = 196, 400
    label_w = span_w(2)
    row_h = height / len(lanes)
    for i, lane in enumerate(lanes):
        y = top + i * row_h
        if i % 2 == 0:
            p.rect(CONTENT_L, y, CONTENT_W, row_h, fill=CARD)
        p.rect(CONTENT_L, y, label_w, row_h, fill=ACCENT)
        text(p, CONTENT_L + SPACE["lg"], y, label_w - SPACE["xl"], row_h, lane, "label", bold=True)
    p.line(CONTENT_L + label_w, top, CONTENT_L + label_w, top + height,
           color=T.rgb(NEUTRAL[200]), weight="detail")

    track_l = CONTENT_L + label_w + SPACE["lg"]
    track_w = CONTENT_R - track_l
    pitch = track_w / len(items)
    width = min(208, pitch - SPACE["xl"])
    cards = []
    for i, ((label, detail, icon), lane) in enumerate(zip(items, step_lanes)):
        x = track_l + pitch * (i + 0.5)
        y = top + row_h * (lane - 0.5)
        # A card is one step from the lane it sits on: white lane -> ground-tone
        # card, ground lane -> white card.
        node = card(p, x - width / 2, y - 46, width, 92,
                    tone="on_page" if (lane - 1) % 2 == 0 else "raised")
        cards.append(node)
        if icon:
            _icon(kit, p, x, y - 22, 22, icon)
        text(p, x - width / 2 + SPACE["sm"], y - (6 if icon else 26), width - SPACE["lg"], 32,
             label, "body", bold=True, align=CENTER)
        if detail:
            text(p, x - width / 2 + SPACE["sm"], y + 22, width - SPACE["lg"], 24,
                 detail, "caption", color=MUTED, align=CENTER)
    for source, target in zip(cards, cards[1:]):
        kit.handoff(p.s, source, target)


def _merge_split(p, kit, items, input_count, spec):
    sides = (items[:input_count], items[input_count:])
    col_w = span_w(3)
    columns = []
    for x, entries, title in zip((col_x(0), col_x(9)), sides,
                                 (spec.get("input_title", "入口"), spec.get("output_title", "去向"))):
        text(p, x, 196, col_w, 32, title, "label", bold=True)
        p.line(x, 232, x + col_w, 232, color=T.rgb(NEUTRAL[400]), weight="structure")
        cards = []
        for i, item in enumerate(entries):
            y = CONTENT_CY + (i - (len(entries) - 1) / 2) * 96
            node = card(p, x, y - 34, col_w, 68, tone="raised")
            _label(p, kit, item, x + SPACE["md"], y - 34, col_w - 2 * SPACE["md"], 68, compact=True)
            cards.append(node)
        columns.append(cards)
    middle = card(p, CONTENT_CX - col_w / 2, CONTENT_CY - 60, col_w, 120, tone="raised")
    p.line(CONTENT_CX - col_w / 2, CONTENT_CY - 60, CONTENT_CX + col_w / 2, CONTENT_CY - 60,
           color=T.RED, weight="emphasis")
    _label(p, kit, (spec["center"], spec.get("center_detail", ""), suggest_icon(spec["center"])),
           CONTENT_CX - col_w / 2 + SPACE["md"], CONTENT_CY - 60, col_w - 2 * SPACE["md"], 120,
           compact=True, size="label")
    kit.junction(p.s, columns[0], [middle])
    kit.junction(p.s, [middle], columns[1], accent=True)


def _branch_tree(p, kit, items, center):
    root_w, root_h = 340, 72
    root = p.rect(CONTENT_CX - root_w / 2, 282, root_w, root_h, fill=RED, rounded=True)
    text(p, CONTENT_CX - root_w / 2, 282, root_w, root_h, center, "lead",
         color=WHITE, bold=True, align=CENTER)
    rail_y = 386
    pitch = min(320, CONTENT_W / len(items))
    first = CONTENT_CX - pitch * (len(items) - 1) / 2
    last = CONTENT_CX + pitch * (len(items) - 1) / 2
    kit.connect(p.s, (CONTENT_CX, 354), (CONTENT_CX, rail_y)).begin_connect(root, 2)
    kit.connect(p.s, (first, rail_y), (last, rail_y), color=T.rgb(NEUTRAL[400]))
    for index, item in enumerate(items):
        label, detail, icon = item
        cx = first + index * pitch
        width = pitch - SPACE["xl"]
        x = cx - width / 2
        node = card(p, x, 422, width, 112, tone="raised")
        kit.connect(p.s, (cx, rail_y), (cx, 422), color=T.rgb(NEUTRAL[400])).end_connect(node, 0)
        kit.port(p.s, cx, 422, T.rgb(NEUTRAL[400]))
        _icon(kit, p, cx, 458, 24, icon)
        text(p, x + SPACE["md"], 478, width - 2 * SPACE["md"], 28, label, "label",
             bold=True, align=CENTER)
        if detail:
            text(p, x + SPACE["md"], 506, width - 2 * SPACE["md"], 24, detail, "caption",
                 color=MUTED, align=CENTER)


def _dimension_compare(p, items, left_title, right_title):
    header_h, row_h = 56, 64
    height = header_h + len(items) * row_h
    top = vcenter(height)
    table = p.s.shapes.add_table(len(items) + 1, 3, E(CONTENT_L), E(top),
                                 E(CONTENT_W), E(height)).table
    table.first_row = table.first_col = table.horz_banding = False
    for column, width in zip(table.columns, (span_w(3), span_w(4) + 8, span_w(4) + 8)):
        column.width = E(width)
    rows = [("维度", left_title, right_title)]
    rows.extend((item["label"], item["left"], item["right"]) for item in items)
    for row_index, values in enumerate(rows):
        header = row_index == 0
        table.rows[row_index].height = E(header_h if header else row_h)
        for col_index, value in enumerate(values):
            cell = table.cell(row_index, col_index)
            cell.vertical_anchor = MID
            cell.margin_left = cell.margin_right = E(SPACE["lg"])
            cell.margin_top = cell.margin_bottom = E(SPACE["xs"])
            cell.fill.solid()
            if header:
                cell.fill.fore_color.rgb = RED
            elif col_index == 0:
                cell.fill.fore_color.rgb = ACCENT
            else:
                cell.fill.fore_color.rgb = WHITE if row_index % 2 else GROUND
            frame = cell.text_frame
            frame.word_wrap = True
            _write(p, frame, value, TYPE["body"],
                   color=WHITE if header else INK, bold=header or col_index == 0)
    p.line(CONTENT_L, top + height, CONTENT_R, top + height,
           color=T.rgb(NEUTRAL[400]), weight="structure")


def _stack(p, kit, items, colors, focus=None):
    count = len(items)
    height, gap = 76, SPACE["md"]
    top = vcenter(count * height + (count - 1) * gap)
    for i, item in enumerate(items):
        y = top + i * (height + gap)
        active = (i + 1) == focus
        card(p, CONTENT_L, y, CONTENT_W, height, tone="accent" if active else "raised")
        if active:
            p.rect(CONTENT_L, y, 6, height, fill=RED)
        _icon(kit, p, CONTENT_L + 46, y + height / 2, 26, item[2])
        text(p, CONTENT_L + 84, y, 280, height, item[0], "label", bold=True)
        text(p, CONTENT_L + 380, y, CONTENT_W - 380 - SPACE["xl"], height, item[1],
             "body", color=MUTED)


def _arc(p, kit, items, arch, colors, center, focus=None):
    count = len(items)
    icons = [icon for _, _, icon in items]
    if arch == "donut":
        cx, cy, radius = CONTENT_CX, CONTENT_CY, 172
        kit.donut(p.s, cx, cy, radius, n=count, colors=colors, icons=icons,
                  icon_size=26, hub=bool(center), focus=focus)
        start, sweep, label_r = -90, 360, radius + 74
        if center:
            text(p, cx - 56, cy - 26, 112, 52, center, "body", color=WHITE, bold=True, align=CENTER)
    else:
        cx, cy, radius = CONTENT_CX, 556, 268
        kit.sunburst(p.s, cx, cy, radius, n=count, colors=colors, icons=icons,
                     icon_size=26, focus=focus)
        start, sweep, label_r = 180, 180, radius + 72
        p.line(cx - radius, cy, cx + radius, cy, color=T.rgb(NEUTRAL[400]), weight="structure")
    for i, (label, detail, _) in enumerate(items):
        angle = math.radians(start + (i + 0.5) * sweep / count)
        x, y = cx + label_r * math.cos(angle), cy + label_r * math.sin(angle)
        # A tick from the segment's outer edge to the label, so the label is
        # attached to its segment rather than floating near it.
        kit.connect(p.s, (cx + (radius + 6) * math.cos(angle), cy + (radius + 6) * math.sin(angle)),
                    (cx + (label_r - 44) * math.cos(angle), cy + (label_r - 44) * math.sin(angle)),
                    color=T.rgb(NEUTRAL[400]), weight="detail")
        text(p, x - 72, y - 26, 144, 28, label, "body", bold=True, align=CENTER)
        if detail:
            text(p, x - 72, y + 2, 144, 26, detail, "caption", color=MUTED, align=CENTER)


def _taper(p, kit, items, arch, colors):
    count = len(items)
    height = 344
    top = vcenter(height)
    cx = col_x(1) + span_w(3) / 2
    if arch == "funnel":
        kit.funnel(p.s, cx, top, n=count, top_w=span_w(4), bot_w=110, height=height,
                   stem=False, colors=colors)
    else:
        kit.pyramid_inverted(p.s, cx, top, n=count, top_w=span_w(4), height=height, colors=colors)
    band_h = height / count
    text_x = col_x(6)
    for i, item in enumerate(items):
        y = top + i * band_h
        mid = y + band_h / 2
        # The band's own right edge at this height, not a fixed x.
        if arch == "funnel":
            edge = cx + (span_w(4) + (110 - span_w(4)) * (mid - top) / height) / 2
        else:
            edge = cx + span_w(4) * (count - (mid - top) / band_h) / count / 2
        kit.connect(p.s, (edge + SPACE["sm"], mid), (text_x - SPACE["md"], mid),
                    color=T.rgb(NEUTRAL[300]), weight="detail")
        kit.port(p.s, text_x - SPACE["md"], y + band_h / 2, T.rgb(NEUTRAL[300]))
        _label(p, kit, item, text_x, y, CONTENT_R - text_x, band_h - SPACE["sm"], compact=True)


def _hub(p, kit, items, center):
    card_w, card_h = span_w(3), 76
    left = (len(items) + 1) // 2
    cards = kit.hub(p.s, CONTENT_CX, CONTENT_CY, card_w=card_w, card_h=card_h,
                    margin=CONTENT_L, slide_w=T.CANVAS_W,
                    ring_outer=148 if center else 16,
                    side_counts=(left, len(items) - left), row_span=320)
    if center:
        text(p, CONTENT_CX - 62, CONTENT_CY - 34, 124, 68, center, "body",
             color=WHITE, bold=True, align=CENTER)
    for item, node in zip(items, cards):
        _label(p, kit, item, node.left / T.PX + SPACE["md"], node.top / T.PX,
               card_w - 2 * SPACE["md"], card_h, compact=True)


def _ladder(p, kit, items, colors):
    """Rising node row over a ticked axis, labels on one baseline below it.

    The previous version put each label directly under its node, so the lowest
    node's label fell off the content band and the axis cut through the nodes.
    """
    n = len(items)
    pitch = min(208, (CONTENT_W - 120) / max(1, n - 1))
    start = CONTENT_CX - (n - 1) * pitch / 2
    axis_y = 540
    step_y = -56
    y0 = axis_y - 70
    points = [(start + i * pitch, y0 + i * step_y) for i in range(n)]
    kit.ladder(p.s, n=n, node_d=64, icons=[icon for _, _, icon in items],
               icon_size=26, colors=colors, points=points)
    p.line(CONTENT_L, axis_y, CONTENT_R, axis_y, color=T.rgb(NEUTRAL[400]), weight="structure")
    for i, (label, detail, _) in enumerate(items):
        x = points[i][0]
        p.line(x, axis_y, x, axis_y + 10, color=T.rgb(NEUTRAL[300]), weight="detail")
        width = pitch - SPACE["md"]
        text(p, x - width / 2, axis_y + 18, width, 30, label, "body", bold=True, align=CENTER)
        if detail:
            text(p, x - width / 2, axis_y + 50, width, 26, detail, "caption",
                 color=MUTED, align=CENTER)


def _mountain(p, kit, items, colors):
    """A rising ridge, not a symmetric peak.

    The symmetric peak put the last node past the summit on the way down, which
    says the story declines. A ridge that climbs to a late apex keeps every node
    on the ascending edge.
    """
    n = len(items)
    base_y, width, height = 560, CONTENT_W, 300
    apex_x = CONTENT_L + width * 0.80
    kit.mountain(p.s, left=CONTENT_L, right=CONTENT_R, base_y=base_y, height=height,
                 apex_x=apex_x, layers=2, colors=[T.rgb(NEUTRAL[200]), T.rgb(NEUTRAL[100])])
    span = apex_x - CONTENT_L
    points = []
    for i in range(n):
        x = CONTENT_L + span * (i + 0.5) / n
        points.append((x, kit.mountain_slope_y(CONTENT_L, apex_x, base_y, height, x)))
    kit.ladder(p.s, n=n, node_d=56, icons=[icon for _, _, icon in items],
               icon_size=24, colors=colors, points=points)
    pitch = span / n
    for i, (label, detail, _) in enumerate(items):
        x = points[i][0]
        text(p, x - pitch / 2 + SPACE["xs"], base_y + SPACE["md"], pitch - SPACE["sm"], 30,
             label, "body", bold=True, align=CENTER)
        if detail:
            text(p, x - pitch / 2 + SPACE["xs"], base_y + 42, pitch - SPACE["sm"], 26,
                 detail, "caption", color=MUTED, align=CENTER)


def _set_intersection(p, kit, items, set_names, *, universe="", outside_details=False):
    if universe:
        container = p.rect(CONTENT_L, 176, CONTENT_W, 428, line=T.rgb(NEUTRAL[400]),
                           lw=STROKE["structure"], rounded=True)
        container.name = "Universe boundary"
        text(p, CONTENT_L + SPACE["xl"], 190, CONTENT_W - 48, 30, universe, "body", color=MUTED)
    if outside_details:
        left_x, right_x, cy, radius = 520, 760, 404, 176
        headings, label_centers = (440, 840), (452, 828)
    else:
        left_x, right_x, cy, radius = 520, 760, 412, 208
        headings, label_centers = (448, 832), (428, 852)

    left_circle, right_circle, lens = kit.venn_intersection(p.s, left_x, right_x, cy, radius)
    lens.name = "Set intersection"
    for cx, name in zip(headings, set_names):
        text(p, cx - 140, 184 if universe else 176, 280, 36, name, "lead", bold=True, align=CENTER)

    left, common, right = items
    for i, (cx, (label, detail, icon)) in enumerate(zip(label_centers, (left, right))):
        _icon(kit, p, cx, 344, 28, icon)
        label_width = 168 if outside_details else 240
        text(p, cx - label_width / 2, 372, label_width, 34, label, "label", bold=True, align=CENTER)
        if detail:
            if outside_details:
                x = CONTENT_L + SPACE["lg"] if i == 0 else col_x(9)
                start, end = (x + 233, left_x - radius) if i == 0 else (right_x + radius, x)
                leader = kit.connect(p.s, (start, cy), (end, cy), color=NEUTRAL[300], weight="detail")
                if i == 0:
                    leader._connect_end_to(left_circle, 2)
                else:
                    leader._connect_begin_to(right_circle, 6)
                text(p, x, 340, 233, 132, detail, "detail", color=MUTED,
                     align=RIGHT if i == 0 else LEFT)
            else:
                text(p, cx - 116, 410, 232, 32, detail, "detail", color=MUTED, align=CENTER)

    label, detail, icon = common
    if icon:
        _icon(kit, p, CONTENT_CX, cy - 34, 24, icon, color=WHITE)
    frame = lens.text_frame
    frame.vertical_anchor = MID
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = frame.margin_right = Pt(5)
    frame.margin_top = Pt(14 if icon else 0)
    frame.margin_bottom = Pt(0)
    p.runs(frame, [(label, TYPE["body"], True, WHITE)], align=CENTER, space=T.LINE_SPACING)
    if detail:
        p.runs(frame, [(detail, TYPE["caption"], False, WHITE)], align=CENTER,
               space=T.LINE_SPACING, first=False)


def _set_subset(p, kit, items):
    outer = card(p, col_x(1), 208, span_w(10), 384, tone="inset")
    outer.name = "Superset boundary"
    inner = card(p, col_x(3), 352, span_w(6), 192, tone="raised")
    p.line(col_x(3), 352, col_x(3) + span_w(6), 352, color=RED, weight="emphasis")
    inner.name = "Subset boundary"
    for (label, detail, icon), y in zip(items, (284, 440)):
        _icon(kit, p, CONTENT_CX, y - 34, 26, icon)
        text(p, col_x(3), y - 10, span_w(6), 40, label, "lead", bold=True, align=CENTER)
        if detail:
            text(p, col_x(3), y + 34, span_w(6), 28, detail, "detail", color=BODY, align=CENTER)


def _set_disjoint(p, kit, items):
    for cx, (label, detail, icon) in zip((col_x(1) + span_w(4) / 2 + 24, col_x(7) + span_w(4) / 2 - 24), items):
        width = span_w(5)
        region = card(p, cx - width / 2, 232, width, 320, tone="raised")
        region.name = label
        p.line(cx - width / 2, 232, cx + width / 2, 232, color=RED, weight="emphasis")
        _icon(kit, p, cx, 322, 36, icon)
        text(p, cx - width / 2 + SPACE["lg"], 356, width - 2 * SPACE["lg"], 44, label,
             "display", bold=True, align=CENTER)
        if detail:
            text(p, cx - width / 2 + SPACE["xl"], 412, width - 2 * SPACE["xl"], 56, detail,
                 "body", color=MUTED, align=CENTER)


# ------------------------------------------------------------------ entry point
def build_geometry_page(spec, prs=None, output_path=None):
    """Build a page from {archetype, title, items, center?, link_label?, colors?}.

    An item is a string or {label, detail?, icon?}. A stack can set focus_item.
    An explicit null icon suppresses suggestions. Return (presentation, slide).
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
    if focus is not None and (arch not in ("cylinder_stack", "donut", "sunburst")
                              or not isinstance(focus, int) or not 1 <= focus <= count):
        raise ValueError("focus_item must be a valid 1-based index.")

    if prs is None:
        prs, slide = PB.blank_slide()
    else:
        if (prs.slide_width, prs.slide_height) != (E(T.CANVAS_W), E(T.CANVAS_H)):
            raise ValueError("GeoKit pages require a 1280 × 720 canvas.")
        layout = min(prs.slide_layouts, key=lambda layout: len(layout.placeholders))
        slide = prs.slides.add_slide(layout)
        for shape in list(slide.shapes):
            shape._element.getparent().remove(shape._element)
        slide._element.set("showMasterSp", "0")
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = T.rgb(T.SURFACE["page"])

    p, kit = P(slide), GeoKit()
    chrome(p, spec.get("title", "几何图"), spec.get("subtitle"),
           page_no=spec.get("page_no"), section=spec.get("section"))
    ground(p)
    colors = spec.get("colors")
    index = None if focus is None else focus - 1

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
        _arc(p, kit, items, arch, colors, spec.get("center"), focus=index)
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
    import tempfile
    spec = {
        "archetype": "flow", "title": "模型适配流程", "subtitle": "六个阶段",
        "page_no": 1, "section": "示例",
        "items": ["确认模型", "准备环境", "加载权重", "验证精度", "对比性能", "形成部署指引"],
    }
    out = os.path.join(tempfile.gettempdir(), "geopage_demo.pptx")
    build_geometry_page(spec, output_path=out)
    print("saved", out)
