#!/usr/bin/env python3
"""Pick best template slide_idx given a request.

Request format:
    {
        "category": "dashboard",          # required
        "kpi_count": 4,                   # optional
        "item_count": 5,                  # optional (toc/timeline/multi_column)
        "title_chars": 20,                # optional
        "must_have_subtypes": ["label"],  # optional
    }
"""
import json
from collections import Counter

from paths import SLOT_INDEX_JSON


def load_slides():
    with open(SLOT_INDEX_JSON) as f:
        return json.load(f)


def slide_features(slide):
    """Extract pick-relevant features from a slide's slot map."""
    slots = slide["slots"]
    f = {
        "slot_count": slide["slot_count"],
        "title_max_chars": 0,
        "kpi_count": 0,
        "toc_item_count": 0,
        "timeline_label_count": 0,  # max group size in any timeline_label_N
        "subtypes": Counter(),
    }
    timeline_groups = Counter()
    for key, info in slots.items():
        sub = info["subtype"]
        f["subtypes"][sub] += 1
        if key == "title":
            f["title_max_chars"] = info["max_chars"]
        if key.startswith("kpi_value"):
            f["kpi_count"] += 1
        if key.startswith("toc_item"):
            f["toc_item_count"] += 1
        if key.startswith("timeline_label_"):
            # key like timeline_label_2_3 → group=2
            parts = key.split("_")
            if len(parts) >= 3:
                gnum = parts[2]
                # if has sub-index, count group size; else 1
                if len(parts) == 4:
                    timeline_groups[gnum] += 1
                else:
                    timeline_groups[gnum] = max(timeline_groups[gnum], 1)
    if timeline_groups:
        f["timeline_label_count"] = max(timeline_groups.values())
    return f


def score(slide, req, feats):
    """Higher = better. Returns (score, reasons)."""
    s = 0
    reasons = []

    # category hard match enforced before scoring; here just trust
    s += 100
    reasons.append("category_match")

    # title length
    if "title_chars" in req:
        need = req["title_chars"]
        have = feats["title_max_chars"]
        if have >= need:
            s += 20
            reasons.append(f"title_fits({have}>={need})")
        else:
            # penalty proportional to overflow
            s -= (need - have) * 2
            reasons.append(f"title_short({have}<{need})")

    # kpi count
    if "kpi_count" in req:
        need = req["kpi_count"]
        have = feats["kpi_count"]
        if have == need:
            s += 50
            reasons.append(f"kpi_exact({have})")
        elif have >= need:
            s += 30 - (have - need) * 5
            reasons.append(f"kpi_over({have}>{need})")
        else:
            s -= (need - have) * 15
            reasons.append(f"kpi_short({have}<{need})")

    # item count (toc/timeline/multi_column)
    if "item_count" in req:
        need = req["item_count"]
        cat = req["category"]
        if cat == "toc":
            have = feats["toc_item_count"]
        elif cat == "timeline":
            have = feats["timeline_label_count"]
        else:
            # generic: max group in any subtype
            have = max(feats["subtypes"].values()) if feats["subtypes"] else 0
        if have == need:
            s += 50
            reasons.append(f"items_exact({have})")
        elif have >= need:
            s += 30 - (have - need) * 3
            reasons.append(f"items_over({have})")
        else:
            s -= (need - have) * 10
            reasons.append(f"items_short({have}<{need})")

    # must-have subtypes
    for sub in req.get("must_have_subtypes", []):
        if feats["subtypes"].get(sub, 0) >= 1:
            s += 10
        else:
            s -= 30
            reasons.append(f"missing_{sub}")

    return s, reasons


def pick(req, slides=None, top_n=3):
    """Return top_n candidates as list of (slide_idx, score, reasons, slide)."""
    if slides is None:
        slides = load_slides()
    cat = req["category"]
    candidates = []
    for slide in slides:
        if slide["category"] != cat:
            continue
        feats = slide_features(slide)
        sc, reasons = score(slide, req, feats)
        candidates.append((slide["slide_idx"], sc, reasons, slide, feats))
    candidates.sort(key=lambda x: -x[1])
    return candidates[:top_n]


def explain(top):
    for sid, sc, reasons, slide, feats in top:
        print(f"  slide {sid:3} score={sc:+4} | {slide['name'][:25]:25} | "
              f"slots={feats['slot_count']} kpi={feats['kpi_count']} "
              f"toc={feats['toc_item_count']} tl={feats['timeline_label_count']} "
              f"title_max={feats['title_max_chars']}")
        print(f"           reasons: {', '.join(reasons)}")


def main():
    """Demo: pick templates for BW150 report."""
    requests = [
        ("封面", {"category": "cover", "title_chars": 14}),
        ("目录4章", {"category": "toc", "item_count": 4, "title_chars": 12}),
        ("4个KPI看板", {"category": "dashboard", "kpi_count": 4, "title_chars": 16}),
        ("5阶段时间线", {"category": "timeline", "item_count": 5, "title_chars": 14}),
        ("4列对比布局", {"category": "multi_column", "item_count": 4, "title_chars": 14}),
        ("文字+图表", {"category": "chart_text", "title_chars": 14}),
        ("结束页", {"category": "closing", "title_chars": 18}),
    ]

    slides = load_slides()
    for name, req in requests:
        print(f"\n=== {name} ===  req={req}")
        top = pick(req, slides, top_n=3)
        if not top:
            print("  (no candidates)")
            continue
        explain(top)


if __name__ == "__main__":
    main()
