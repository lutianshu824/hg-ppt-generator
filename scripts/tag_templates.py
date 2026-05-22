#!/usr/bin/env python3
"""A+B merge: manual Obsidian tags + heuristic classifier."""
import json
import re

from paths import MANUAL_INDEX_MD as INDEX_MD, CORE_SLOTS_JSON as SLOTS_JSON, TAGGED_JSON as OUT

# Manual category → standardized tag
CATEGORY_MAP = {
    "Cover（封面）": "cover",
    "TOC（目录）": "toc",
    "KPI Dashboard（数据看板": "dashboard",
    "Framework/Model（模型架构": "framework",
    "Timeline（时间线": "timeline",
    "Text+List（文字列表": "text_list",
    "Multi-Column（多栏布局": "multi_column",
    "Chart-Heavy（图表为主": "chart_heavy",
    "Chart+Text（图表+文字": "chart_text",
    "Profile/Team（团队介绍": "team",
    "Comparison（对比": "comparison",
    "Closing（结束页": "closing",
}


def parse_manual_index():
    """Parse 08-完整索引.md → {slide_id: {category, name}}."""
    with open(INDEX_MD) as f:
        text = f.read()
    result = {}
    current_cat = None
    for line in text.split("\n"):
        # category header like "## Cover（封面）" or "## KPI Dashboard（数据看板，15页）"
        if line.startswith("## "):
            header = line[3:].strip()
            for prefix, tag in CATEGORY_MAP.items():
                if header.startswith(prefix):
                    current_cat = tag
                    break
            else:
                current_cat = None
            continue
        # slide line like "- Slide 0: 封面 — ..."
        m = re.match(r"-\s*Slide\s+(\d+(?:-\d+)?)\s*:\s*(.+?)(?:\s+—\s+(.+))?$", line)
        if m and current_cat:
            slide_spec, name, desc = m.group(1), m.group(2).strip(), (m.group(3) or "").strip()
            # handle range like "95-100"
            if "-" in slide_spec:
                a, b = slide_spec.split("-")
                ids = list(range(int(a), int(b) + 1))
            else:
                ids = [int(slide_spec)]
            for sid in ids:
                result[sid] = {"category": current_cat, "name": name, "desc": desc}
    return result


def heuristic_tag(slide):
    """Infer category from core_slots features."""
    slots = slide["core_slots"]
    n = len(slots)
    titles = [s for s in slots if s["subtype"] == "title"]
    big_titles = [s for s in titles if (s["font_pt"] or 0) >= 60]
    short_kpi = [s for s in titles if (s["font_pt"] or 0) >= 28
                 and s["max_chars"] <= 5 and s["count"] >= 1]
    short_kpi_total = sum(s["count"] for s in short_kpi)
    label_groups = [s for s in slots if s["subtype"] == "label" and s["count"] >= 3]
    subtitle_groups = [s for s in slots if s["subtype"] == "subtitle" and s["count"] >= 3]
    has_long_body = any(s["subtype"] in ("body", "body_small") and s["max_chars"] >= 50
                       for s in slots)

    # cover: huge title + few slots
    if big_titles and n <= 5:
        return "cover"
    # toc: small slot count + multiple body items at similar font
    body_groups = [s for s in slots if s["subtype"] == "body" and s["count"] >= 3]
    if body_groups and n <= 8:
        return "toc"
    # dashboard: 3+ KPI numbers (short title text)
    if short_kpi_total >= 3:
        return "dashboard"
    # timeline: multiple label groups (date-like)
    if len(label_groups) >= 2 or any(s["count"] >= 4 for s in label_groups):
        # check for date-like preview
        for s in label_groups:
            if re.search(r"\d{4}|月|周|阶段", s.get("preview", "")):
                return "timeline"
    # multi_column: 4+ subtitle groups (numbered cards)
    if subtitle_groups and any(s["count"] >= 4 for s in subtitle_groups):
        return "multi_column"
    # text_list: 1 title + 4+ body items
    if titles and len(body_groups) >= 1 and has_long_body:
        return "text_list"
    # closing: very few slots + big title
    if n <= 3 and titles:
        return "closing"
    # framework default for complex slides
    if n >= 6:
        return "framework"
    return "unknown"


def main():
    manual = parse_manual_index()
    with open(SLOTS_JSON) as f:
        slides = json.load(f)

    print(f"manual entries: {len(manual)}")

    out = []
    agree = 0
    disagree = 0
    disagreements = []
    missing_manual = []

    for slide in slides:
        sid = slide["slide_idx"]
        h_tag = heuristic_tag(slide)
        m_entry = manual.get(sid)

        if m_entry:
            final = m_entry["category"]
            name = m_entry["name"]
            desc = m_entry["desc"]
            if final == h_tag:
                agree += 1
            else:
                disagree += 1
                disagreements.append((sid, final, h_tag, name))
        else:
            final = h_tag
            name = ""
            desc = ""
            missing_manual.append(sid)

        out.append({
            "slide_idx": sid,
            "category": final,
            "name": name,
            "desc": desc,
            "heuristic": h_tag,
            "core_slot_count": slide["core_slot_count"],
            "core_slots": slide["core_slots"],
        })

    with open(OUT, "w") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)

    print(f"\nout: {OUT}")
    print(f"manual coverage: {len(slides) - len(missing_manual)}/{len(slides)}")
    print(f"heuristic agree: {agree}, disagree: {disagree}")
    if missing_manual:
        print(f"missing manual: slides {missing_manual}")

    # category distribution
    from collections import Counter
    cat_count = Counter(s["category"] for s in out)
    print("\nfinal category distribution:")
    for c, n in cat_count.most_common():
        print(f"  {c}: {n}")

    # show disagreements
    if disagreements:
        print(f"\n=== disagreements (manual ≠ heuristic) ===")
        for sid, m, h, name in disagreements[:20]:
            print(f"  slide {sid:3}: manual={m:13} heuristic={h:13} | {name}")
        if len(disagreements) > 20:
            print(f"  ... and {len(disagreements)-20} more")


if __name__ == "__main__":
    main()
