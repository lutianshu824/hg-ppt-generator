#!/usr/bin/env python3
"""Build an editable GeoKit deck from an outline.

Each entry has a `request` describing the geometry and `fields` with slide text.
"""
import os, re, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from humanize_helper import humanization_gaps
from ppt_geometry import route_geometry


def _audit_humanization(outline, strict_humanize):
    """Surface Chinese fields that never went through humanizer-zh.

    humanizer-zh is a Claude skill, so auto_build cannot call it; the
    caller must (collect_humanize_targets -> Skill -> apply_humanized).
    This turns a forgotten step from a silent pass into a loud signal —
    a warning by default, a hard error when strict_humanize=True.
    """
    gaps = humanization_gaps(outline)
    if not gaps:
        return
    lines = ["", "=" * 64,
             f"⚠ HUMANIZER-ZH: {len(gaps)} 个中文字段未润色 "
             f"(SKILL.md 规则0：所有中文须先过 humanizer-zh)"]
    for g in gaps:
        lines.append(f"    page {g['page']} · {g['slot']}: {g['text'][:44]}")
    lines += ["  修复: collect_humanize_targets -> Skill('humanizer-zh') -> apply_humanized",
              "  确属无需润色时: mark_humanized(outline) 显式声明",
              "=" * 64, ""]
    report = "\n".join(lines)
    if strict_humanize:
        raise RuntimeError(report)
    print(report)


def _geometry_spec(req, fields, archetype, count):
    """Translate the existing flat outline fields into an editable GeoKit page."""
    labels = sorted(int(key[6:]) for key in fields if re.fullmatch(r"label_[1-9][0-9]*", key))
    if not labels or labels != list(range(1, (count or len(labels)) + 1)):
        raise ValueError("GeoKit needs one label_1 … label_N field for each item.")
    shared = {"title", "subtitle", "subtitle_1", "page_no", "section", "sidebar"}
    if archetype in ("donut", "hub", "branch_tree"):
        shared.add("center")
    if archetype == "dimension_compare":
        shared.update(("left_title", "right_title"))
    if archetype == "topology":
        shared.add("link_label")
    if archetype == "path_compare":
        for lane in (1, 2):
            shared.update(f"{prefix}_{lane}" for prefix in ("lane", "entry", "container"))
            shared.update(f"link_{lane}_{i}" for i in range(1, len(labels) // 2))
    if archetype == "swimlane":
        shared.update(("lane_1", "lane_2", "lane_3"))
    if archetype == "merge_split":
        shared.update(("center", "center_detail", "input_title", "output_title"))
    if archetype == "set_intersection":
        shared.update(("set_a", "set_b", "universe"))
    if archetype == "stage_band":
        shared.update(f"{prefix}_{i}" for i in labels for prefix in ("date", "milestone"))
    if "subtitle" in fields and "subtitle_1" in fields and fields["subtitle"] != fields["subtitle_1"]:
        raise ValueError("GeoKit accepts a single subtitle.")
    item_fields = ("label", "left", "right") if archetype == "dimension_compare" else ("label", "detail")
    supported = shared | {f"{prefix}_{i}" for i in labels for prefix in item_fields}
    unknown = fields.keys() - supported
    if unknown:
        raise ValueError(f"Unmapped GeoKit fields: {', '.join(sorted(unknown))}")
    spec = {key: value for key, value in fields.items() if key in shared}
    spec.setdefault("subtitle", spec.pop("subtitle_1", ""))
    spec["archetype"] = archetype
    if archetype == "swimlane":
        spec["lanes"] = [spec.pop(f"lane_{i}") for i in (1, 2, 3) if f"lane_{i}" in spec]
        spec["step_lanes"] = req.get("step_lanes", [])
    if archetype == "merge_split":
        spec["input_count"] = req.get("input_count")
    if archetype == "set_intersection":
        spec["outside_details"] = req.get("outside_details", False)
    spec["items"] = [{key: fields.get(f"{key}_{i}", "") for key in item_fields} for i in labels]
    spec["icons"] = req.get("icons") or []
    if req.get("colors"):
        spec["colors"] = req["colors"]
    if req.get("focus_item") is not None:
        spec["focus_item"] = req["focus_item"]
    return spec


def auto_build(outline, output_path, strict_humanize=False):
    """Build native GeoKit pages in outline order and return their specs."""
    from geometry_page import build_geometry_page

    if not outline:
        raise ValueError("请至少提供一页 GeoKit 提纲。")
    _audit_humanization(outline, strict_humanize)
    plan = []
    for page, entry in enumerate(outline, 1):
        req = entry["request"]
        fields = entry.get("fields", {})
        if req.get("prefer_sid") is not None or req.get("prefer_geokit") is False:
            raise ValueError(f"第 {page} 页请求套用模板。请改为 GeoKit 配方。")
        if req.get("category") != "geometry":
            raise ValueError(f"第 {page} 页需要 category='geometry'。自动套模板已移除，定制页可用 page_builder。")
        label_count = sum(bool(re.fullmatch(r"label_[1-9][0-9]*", key)) for key in fields)
        count = req.get("items")
        if count is None:
            count = label_count or None
        elif type(count) is not int or count < 1:
            raise ValueError(f"第 {page} 页的 items 需要为正整数。")
        rt = route_geometry(req.get("text", ""), count, archetype=req.get("archetype"))
        if rt["mode"] == "model":
            raise ValueError(f"第 {page} 页无法确定几何版式。请明确关系和项数。")
        plan.append({"geometry": _geometry_spec(req, fields, rt["archetype"], count)})

    prs = None
    for number, entry in enumerate(plan, 1):
        # Pages number themselves unless the outline already said so; a deck
        # without page numbers is a deck nobody can cite in a meeting.
        entry["geometry"].setdefault("page_no", number)
        prs, _ = build_geometry_page(entry["geometry"], prs=prs)
    prs.save(output_path)
    print(f"built: {output_path} ({len(prs.slides)} slides)")
    return plan


def main():
    outline = [
        {
            "request": {"category": "geometry", "archetype": "branch_tree"},
            "fields": {
                "title": "Deployment responsibilities", "center": "Service deployment",
                "label_1": "Infrastructure", "label_2": "Serving", "label_3": "Validation",
            },
        },
        {
            "request": {"category": "geometry", "archetype": "dimension_compare"},
            "fields": {
                "title": "Deployment options", "left_title": "Colocated", "right_title": "Disaggregated",
                "label_1": "Execution", "left_1": "Shared instance", "right_1": "Separate instances",
                "label_2": "Cache transfer", "left_2": "Within instance", "right_2": "Across instances",
            },
        },
    ]
    auto_build(outline, os.path.join(tempfile.gettempdir(), "geokit_demo.pptx"), strict_humanize=True)


if __name__ == "__main__":
    main()
