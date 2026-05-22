#!/usr/bin/env python3
"""Build the business-template slot index and merge it into the pool.

One-time / rebuild script for template-096.pptx:
extract → classify → merge → tag → slot_index, then concatenated with
the standard slot_index into slot_index_merged.json (business slide
indices offset by len(standard) so the two pools never collide).
"""
import json, sys, os

SKILL = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(SKILL, "scripts"))

from pptx import Presentation
from pptx.util import Emu
from collections import Counter, defaultdict
import re

BUSINESS_PPTX = os.path.join(SKILL, "templates", "template-096.pptx")
BUSINESS_INDEX_MD = os.path.join(SKILL, "data", "business_report_index.md")
EXISTING_SLOT_INDEX = os.path.join(SKILL, "data", "slot_index.json")
MERGED_SLOT_INDEX = os.path.join(SKILL, "data", "slot_index_merged.json")
CANVAS_W = 13.33
CANVAS_H = 7.5

# ── Step 1: Extract schema ──────────────────────────────────────────

def shape_info(shape, idx):
    info = {
        "idx": idx,
        "name": shape.name,
        "type": str(shape.shape_type),
        "left_in": round(Emu(shape.left or 0).inches, 2) if shape.left else 0,
        "top_in": round(Emu(shape.top or 0).inches, 2) if shape.top else 0,
        "w_in": round(Emu(shape.width or 0).inches, 2) if shape.width else 0,
        "h_in": round(Emu(shape.height or 0).inches, 2) if shape.height else 0,
    }
    if shape.has_text_frame:
        text = shape.text_frame.text.strip()
        info["has_text"] = True
        info["text_preview"] = text[:60] if text else ""
        info["text_len"] = len(text)
        sizes = []
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size:
                    sizes.append(r.font.size.pt)
        if sizes:
            info["font_pt_min"] = min(sizes)
            info["font_pt_max"] = max(sizes)
    else:
        info["has_text"] = False
    return info

# ── Step 2: Classify slots ──────────────────────────────────────────

def classify(shape):
    t = shape["type"]
    name = shape.get("name", "")
    has_text = shape.get("has_text", False)
    text_len = shape.get("text_len", 0)
    fmin = shape.get("font_pt_min", 0) or 0
    fmax = shape.get("font_pt_max", 0) or 0
    w, h = shape["w_in"], shape["h_in"]
    area = w * h

    if "PICTURE" in t:
        return ("decoration", "bg_image") if area > 60 else ("picture_slot", "image")
    if "LINE" in t or "连接符" in name:
        return ("decoration", "line")
    if not has_text or text_len == 0:
        return ("decoration", "bg_rect") if area > 50 else ("decoration", "shape")
    if fmax >= 32: return ("content_slot", "title")
    if fmax >= 20: return ("content_slot", "subtitle")
    if fmax >= 14: return ("content_slot", "label") if text_len <= 15 else ("content_slot", "body")
    if text_len <= 30: return ("content_slot", "caption")
    return ("content_slot", "body_small")

# ── Step 3: Merge core slots ────────────────────────────────────────

def is_prominent(sh):
    top, left, w = sh["top_in"], sh["left_in"], sh["w_in"]
    cx = left + w / 2
    return top < CANVAS_H / 3 or abs(cx - CANVAS_W / 2) < 1.5

def filter_core(shapes):
    core = []
    for sh in shapes:
        if sh["role"] != "content_slot": continue
        fmax = sh.get("font_pt_max") or 0
        text_len = sh.get("text_len", 0)
        if text_len <= 2 and fmax and fmax < 24: continue
        if fmax >= 14: core.append(sh); continue
        if is_prominent(sh) and text_len >= 5: core.append(sh)
    return core

def group_key(sh):
    fmax = sh.get("font_pt_max") or 0
    return (sh["subtype"], fmax, round(sh["top_in"] * 2) / 2, round(sh["h_in"] * 2) / 2)

def merge_groups(core):
    groups = defaultdict(list)
    for sh in core:
        groups[group_key(sh)].append(sh)
    merged = []
    for key, items in groups.items():
        if len(items) == 1:
            sh = items[0]
            merged.append({
                "subtype": sh["subtype"], "count": 1,
                "font_pt": sh.get("font_pt_max"),
                "max_chars": sh["text_len"],
                "pos": (sh["left_in"], sh["top_in"]),
                "size": (sh["w_in"], sh["h_in"]),
                "preview": sh.get("text_preview", "")[:40],
                "shape_idx": [sh["idx"]],
            })
        else:
            items.sort(key=lambda s: (s["top_in"], s["left_in"]))
            max_chars = max(s["text_len"] for s in items)
            avg_w = sum(s["w_in"] for s in items) / len(items)
            avg_h = sum(s["h_in"] for s in items) / len(items)
            merged.append({
                "subtype": items[0]["subtype"], "count": len(items),
                "font_pt": items[0].get("font_pt_max"),
                "max_chars": max_chars,
                "pos": (items[0]["left_in"], items[0]["top_in"]),
                "size": (round(avg_w, 2), round(avg_h, 2)),
                "preview": items[0].get("text_preview", "")[:30],
                "shape_idx": [s["idx"] for s in items],
            })
    merged.sort(key=lambda m: (m["pos"][1], m["pos"][0]))
    return merged

# ── Step 4: Tag categories ──────────────────────────────────────────

def parse_business_index():
    """Parse business_report_index.md → {slide_idx: {category, name}}."""
    with open(BUSINESS_INDEX_MD) as f:
        text = f.read()
    result = {}
    cat_map = {
        "Cover 封面": "cover", "TOC 目录": "toc",
        "Dashboard 数据看板": "dashboard", "Timeline 时间线/甘特图": "timeline",
        "Flow 流程图": "flow", "Framework 模型架构": "framework",
        "Chart 图表": "chart_heavy", "Comparison 对比": "comparison",
        "Improvement 不足与改进": "improvement", "Plan 计划规划": "plan",
        "Growth 成长与创新": "growth", "Closing 结束页": "closing",
        "Content 通用内容": "content",
    }
    current_cat = None
    for line in text.split("\n"):
        if line.startswith("## "):
            header = line[3:].strip()
            for prefix, tag in cat_map.items():
                if header.startswith(prefix):
                    current_cat = tag; break
            else:
                current_cat = None
            continue
        m = re.match(r"-\s*Slide\s+(\d+)\s*:\s*(.+?)(?:\s+—\s+(.+))?$", line)
        if m and current_cat:
            sid = int(m.group(1))
            name = m.group(2).strip()
            desk = (m.group(3) or "").strip() if m.lastindex and m.lastindex >= 3 else ""
            result[sid] = {"category": current_cat, "name": name, "desc": desk}
    return result

def heuristic_tag_business(slide):
    """Extended heuristic for business template categories."""
    slots = slide["core_slots"]
    n = len(slots)
    titles = [s for s in slots if s["subtype"] == "title"]
    big_titles = [s for s in titles if (s["font_pt"] or 0) >= 60]
    short_kpi = [s for s in titles if (s["font_pt"] or 0) >= 28 and s["max_chars"] <= 5]
    short_kpi_total = sum(s["count"] for s in short_kpi)
    label_groups = [s for s in slots if s["subtype"] == "label" and s["count"] >= 3]

    # Check for table → likely gantt/chart
    has_table = any(s["subtype"] == "body" and "甘特" in s.get("preview", "") for s in slots)
    has_gantt = has_table or any("甘特" in s.get("preview", "") for s in slots)

    # Check for flow
    has_flow = any("流程" in s.get("preview", "") for s in slots) or any(
        "STEP" in s.get("preview", "") for s in slots)

    # Check for fishbone
    has_fishbone = any("鱼骨" in s.get("preview", "") for s in slots)

    # Check for funnel
    has_funnel = any("漏斗" in s.get("preview", "") for s in slots)

    # Check for business model
    has_biz_model = any(kw in s.get("preview", "") for s in slots
                       for kw in ["麦肯锡", "7S", "4P", "4C", "SWOT", "营销"])

    # cover: huge title + few slots
    if big_titles and n <= 5: return "cover"
    # closing: very few slots + title
    if n <= 3 and titles: return "closing"
    # dashboard: 3+ KPI numbers
    if short_kpi_total >= 3: return "dashboard"
    # gantt timeline
    if has_gantt: return "timeline"
    # flow
    if has_flow: return "flow"
    # fishbone
    if has_fishbone: return "framework"
    # funnel
    if has_funnel: return "framework"
    # business model
    if has_biz_model: return "framework"
    # timeline: multiple label groups
    if len(label_groups) >= 2:
        for s in label_groups:
            if re.search(r"\d{4}|月|周|阶段|STEP", s.get("preview", "")):
                return "timeline"
    # multi_column
    subtitle_groups = [s for s in slots if s["subtype"] == "subtitle" and s["count"] >= 3]
    if subtitle_groups and any(s["count"] >= 4 for s in subtitle_groups):
        return "multi_column"
    # toc
    body_groups = [s for s in slots if s["subtype"] == "body" and s["count"] >= 3]
    if body_groups and n <= 8: return "toc"
    # text_list
    if titles and body_groups and any(
        s["subtype"] in ("body", "body_small") and s["max_chars"] >= 50 for s in slots):
        return "text_list"
    # framework default for complex
    if n >= 6: return "framework"
    return "content"

# ── Step 5: Build slot index ────────────────────────────────────────

def reading_order_key(slot):
    return (round(slot["pos"][1] / 0.3), slot["pos"][0])

def cluster_columns(slots, n_target):
    if not slots: return []
    items = [(s, s["pos"][0] + s["size"][0] / 2) for s in slots]
    items.sort(key=lambda x: x[1])
    if len(items) < n_target: return [[s] for s, _ in items]
    col_width = CANVAS_W / n_target
    columns = [[] for _ in range(n_target)]
    for s, cx in items:
        ci = min(n_target - 1, max(0, int(cx / col_width)))
        columns[ci].append(s)
    return [c for c in columns if c]

def name_slots(slide, classified):
    cat = slide["category"]
    sid = slide["slide_idx"]
    slots = sorted(slide["core_slots"], key=reading_order_key)
    named = []; used_ids = set()

    title_candidates = [s for s in slots if s["subtype"] == "title"]
    main_title = max(title_candidates, key=lambda s: ((s["font_pt"] or 0), -s["pos"][1])) if title_candidates else None

    if cat == "cover":
        if main_title:
            named.append(("title", main_title, 0)); used_ids.add(id(main_title))
        rem = [s for s in title_candidates if id(s) not in used_ids]
        for i, s in enumerate(rem, 1):
            named.append((f"subtitle_{i}", s, 0)); used_ids.add(id(s))

    elif cat == "dashboard":
        kpi_values = [s for s in title_candidates
                     if s["max_chars"] <= 8 and (s["font_pt"] or 0) >= 24 and s is not main_title]
        if main_title and main_title not in kpi_values:
            named.append(("title", main_title, 0)); used_ids.add(id(main_title))
        kpi_values.sort(key=reading_order_key)
        for i, kpi in enumerate(kpi_values, 1):
            for j in range(kpi["count"]):
                named.append((f"kpi_value_{i}_{j+1}" if kpi["count"] > 1 else f"kpi_value_{i}", kpi, j))
            used_ids.add(id(kpi))

    elif cat == "toc":
        if main_title:
            named.append(("title", main_title, 0)); used_ids.add(id(main_title))
        bodies = [s for s in slots if s["subtype"] in ("body", "body_small", "subtitle") and id(s) not in used_ids]
        bodies.sort(key=reading_order_key)
        idx = 1
        for s in bodies:
            for j in range(s["count"]):
                named.append((f"toc_item_{idx}", s, j)); idx += 1
            used_ids.add(id(s))

    elif cat in ("timeline", "flow"):
        if main_title:
            named.append(("title", main_title, 0)); used_ids.add(id(main_title))
        labels = [s for s in slots if s["subtype"] == "label" and id(s) not in used_ids]
        labels.sort(key=reading_order_key)
        for gi, s in enumerate(labels, 1):
            for j in range(s["count"]):
                named.append((f"timeline_label_{gi}_{j+1}", s, j))
            used_ids.add(id(s))

    elif cat == "multi_column":
        if main_title:
            named.append(("title", main_title, 0)); used_ids.add(id(main_title))
        rest = [s for s in slots if id(s) not in used_ids
               and s["subtype"] in ("label", "subtitle", "caption", "body", "body_small")]
        if rest:
            max_group = max((s["count"] for s in rest if s["subtype"] in ("label", "subtitle")), default=4)
            n_cols = max(2, min(6, max_group))
            columns = cluster_columns(rest, n_cols)
            for col_idx, col_slots in enumerate(columns, 1):
                col_slots.sort(key=lambda s: s["pos"][1])
                seen = Counter()
                for s in col_slots:
                    seen[s["subtype"]] += 1
                    sub = s["subtype"]
                    if sub in ("label", "subtitle"): key_base = f"card_{col_idx}_title"
                    elif sub == "caption": key_base = f"card_{col_idx}_caption"
                    elif sub in ("body", "body_small"): key_base = f"card_{col_idx}_body"
                    else: key_base = f"card_{col_idx}_{sub}"
                    key = f"{key_base}_{seen[s['subtype']]}" if seen[s["subtype"]] > 1 else key_base
                    for j in range(s["count"]):
                        named.append((f"{key}_{j+1}" if s["count"] > 1 else key, s, j))
                    used_ids.add(id(s))

    elif cat in ("framework", "text_list", "comparison", "team", "chart_text", "chart_heavy",
                 "closing", "improvement", "plan", "growth", "content"):
        if main_title:
            named.append(("title", main_title, 0)); used_ids.add(id(main_title))

    counter = defaultdict(int)
    for s in slots:
        if id(s) in used_ids: continue
        sub = s["subtype"]
        for j in range(s["count"]):
            counter[sub] += 1
            named.append((f"{sub}_{counter[sub]}", s, j))

    mapping = {}
    for key, slot, sub_idx in named:
        if sub_idx >= len(slot["shape_idx"]): continue
        shape_idx = slot["shape_idx"][sub_idx]
        mapping[key] = {
            "shape_idx": shape_idx,
            "subtype": slot["subtype"],
            "font_pt": slot["font_pt"],
            "max_chars": slot["max_chars"],
            "preview": slot.get("preview", ""),
            "group_size": slot["count"],
        }
    return mapping

# ── Main pipeline ───────────────────────────────────────────────────

def main():
    print("=== Pipeline: template-096.pptx ===\n")

    # 1. Extract
    prs = Presentation(BUSINESS_PPTX)
    schemas = []
    for i, slide in enumerate(prs.slides):
        shapes = [shape_info(s, j) for j, s in enumerate(slide.shapes)]
        text_shapes = [s for s in shapes if s.get("has_text")]
        schemas.append({"slide_idx": i, "shape_count": len(shapes),
                       "text_shape_count": len(text_shapes), "shapes": shapes})
    print(f"1. Extract: {len(schemas)} slides")

    # 2. Classify
    for slide in schemas:
        slot_count = 0
        for sh in slide["shapes"]:
            role, sub = classify(sh)
            sh["role"] = role; sh["subtype"] = sub
            if role == "content_slot": slot_count += 1
        slide["content_slot_count"] = slot_count
    print(f"2. Classify: {sum(s['content_slot_count'] for s in schemas)} content slots")

    # 3. Merge core
    core_data = []
    for slide in schemas:
        core = filter_core(slide["shapes"])
        merged = merge_groups(core)
        core_data.append({"slide_idx": slide["slide_idx"],
                        "shape_count": slide["shape_count"],
                        "core_slot_count": len(merged),
                        "core_slots": merged})
    total_cores = sum(s["core_slot_count"] for s in core_data)
    print(f"3. Merge: {total_cores} core slots ({total_cores/len(core_data):.1f}/slide)")

    # 4. Tag
    manual = parse_business_index()
    print(f"4. Tag: manual entries={len(manual)}")
    tagged = []
    for slide in core_data:
        sid = slide["slide_idx"]
        h_tag = heuristic_tag_business(slide)
        m_entry = manual.get(sid)
        if m_entry:
            final = m_entry["category"]; name = m_entry["name"];
        else:
            final = h_tag; name = ""
        tagged.append({"slide_idx": sid, "category": final, "name": name, "desc": "",
                      "heuristic": h_tag, "core_slot_count": slide["core_slot_count"],
                      "core_slots": slide["core_slots"]})

    cat_count = Counter(s["category"] for s in tagged)
    print(f"   categories: {dict(cat_count)}")

    # 5. Build slot index
    classified_map = {s["slide_idx"]: s for s in schemas}
    business_index = []
    for slide in tagged:
        mapping = name_slots(slide, classified_map)
        business_index.append({"slide_idx": slide["slide_idx"],
                             "category": slide["category"],
                             "name": slide["name"],
                             "slot_count": len(mapping),
                             "slots": mapping})
    print(f"5. Slot index: {len(business_index)} slides, {sum(s['slot_count'] for s in business_index)} named slots")

    # 6. Merge with existing
    with open(EXISTING_SLOT_INDEX) as f:
        existing = json.load(f)
    print(f"\n6. Merge: existing={len(existing)} slides + business={len(business_index)} slides")

    # Offset business slide indices to avoid collision (standard=0-190, business=191+)
    offset = len(existing)
    for s in business_index:
        s["slide_idx"] += offset
        s["_source"] = "business"

    for s in existing:
        s["_source"] = "standard"

    merged = existing + business_index
    with open(MERGED_SLOT_INDEX, "w") as f:
        json.dump(merged, f, ensure_ascii=False, indent=2)
    print(f"   merged: {len(merged)} total slides → {MERGED_SLOT_INDEX}")

    print("\n=== DONE ===")
    print(f"Merged index: {MERGED_SLOT_INDEX}")
    print(f"Total templates: {len(merged)} slides "
          f"({len(existing)} standard + {len(business_index)} business)")

if __name__ == "__main__":
    main()
