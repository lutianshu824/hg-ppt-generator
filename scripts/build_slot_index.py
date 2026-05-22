#!/usr/bin/env python3
"""Build semantic slot index per slide, v2 with category-aware refinement.

Improvements over v1:
- TOC: include body_small slots that v1 filtered out (lower font threshold)
- Timeline: consistent naming `timeline_label_N_M` even for single-item groups
- Multi-column: spatial clustering into cards → `card_N_title`/`card_N_body`/etc
"""
import json
from collections import defaultdict, Counter
from paths import TAGGED_JSON as IN, SLOT_INDEX_JSON as OUT, CLASSIFIED_JSON

CANVAS_W = 13.33


def reading_order_key(slot):
    top_band = round(slot["pos"][1] / 0.3)
    return (top_band, slot["pos"][0])


def load_classified():
    with open(CLASSIFIED_JSON) as f:
        return {s["slide_idx"]: s for s in json.load(f)}


def toc_extra_slots(classified_slide):
    """For TOC slides, recover body_small slots that v1 dropped."""
    extras = []
    for sh in classified_slide["shapes"]:
        if sh["role"] != "content_slot":
            continue
        sub = sh["subtype"]
        text_len = sh.get("text_len", 0)
        # only include body/body_small with reasonable text length
        if sub in ("body", "body_small") and text_len >= 10:
            extras.append({
                "subtype": sub,
                "count": 1,
                "font_pt": sh.get("font_pt_max"),
                "max_chars": text_len,
                "pos": (sh["left_in"], sh["top_in"]),
                "size": (sh["w_in"], sh["h_in"]),
                "preview": sh.get("text_preview", "")[:40],
                "shape_idx": [sh["idx"]],
            })
    return extras


def cluster_columns(slots, n_target):
    """Cluster slots into N columns by x-position. Returns list of slot lists."""
    if not slots:
        return []
    # extract x-centers
    items = [(s, s["pos"][0] + s["size"][0] / 2) for s in slots]
    items.sort(key=lambda x: x[1])
    # split into n_target evenly-spaced columns
    if len(items) < n_target:
        return [[s] for s, _ in items]
    # use width-based bucketing
    col_width = CANVAS_W / n_target
    columns = [[] for _ in range(n_target)]
    for s, cx in items:
        col_idx = min(n_target - 1, max(0, int(cx / col_width)))
        columns[col_idx].append(s)
    return [c for c in columns if c]


def name_slots(slide, classified):
    cat = slide["category"]
    sid = slide["slide_idx"]
    slots = sorted(slide["core_slots"], key=reading_order_key)

    # category-specific augmentation
    if cat == "toc":
        existing_idx = set()
        for s in slots:
            for i in s["shape_idx"]:
                existing_idx.add(i)
        for extra in toc_extra_slots(classified[sid]):
            if extra["shape_idx"][0] not in existing_idx:
                slots.append(extra)
        slots.sort(key=reading_order_key)

    named = []
    used_ids = set()

    title_candidates = [s for s in slots if s["subtype"] == "title"]
    main_title = None
    if title_candidates:
        main_title = max(title_candidates,
                         key=lambda s: ((s["font_pt"] or 0), -s["pos"][1]))

    if cat == "cover":
        if main_title:
            named.append(("title", main_title, 0))
            used_ids.add(id(main_title))
        rem_titles = [s for s in title_candidates if id(s) not in used_ids]
        for i, s in enumerate(rem_titles, 1):
            named.append((f"subtitle_{i}", s, 0))
            used_ids.add(id(s))

    elif cat == "dashboard":
        kpi_values = [s for s in title_candidates
                     if s["max_chars"] <= 5 and (s["font_pt"] or 0) >= 28
                     and s is not main_title]
        if main_title and main_title not in kpi_values:
            named.append(("title", main_title, 0))
            used_ids.add(id(main_title))
        kpi_values.sort(key=reading_order_key)
        for i, kpi in enumerate(kpi_values, 1):
            if kpi["count"] == 1:
                named.append((f"kpi_value_{i}", kpi, 0))
            else:
                for j in range(kpi["count"]):
                    named.append((f"kpi_value_{i}_{j+1}", kpi, j))
            used_ids.add(id(kpi))

    elif cat == "toc":
        if main_title:
            named.append(("title", main_title, 0))
            used_ids.add(id(main_title))
        bodies = [s for s in slots if s["subtype"] in ("body", "body_small", "subtitle")
                 and id(s) not in used_ids]
        bodies.sort(key=reading_order_key)
        idx = 1
        for s in bodies:
            for j in range(s["count"]):
                named.append((f"toc_item_{idx}", s, j))
                idx += 1
            used_ids.add(id(s))

    elif cat == "timeline":
        if main_title:
            named.append(("title", main_title, 0))
            used_ids.add(id(main_title))
        labels = [s for s in slots if s["subtype"] == "label"
                 and id(s) not in used_ids]
        labels.sort(key=reading_order_key)
        for gi, s in enumerate(labels, 1):
            # E1 fix: always use _M suffix for consistency
            for j in range(s["count"]):
                named.append((f"timeline_label_{gi}_{j+1}", s, j))
            used_ids.add(id(s))

    elif cat == "multi_column":
        if main_title:
            named.append(("title", main_title, 0))
            used_ids.add(id(main_title))
        # E2: detect column count from largest group
        rest = [s for s in slots if id(s) not in used_ids
               and s["subtype"] in ("label", "subtitle", "caption", "body", "body_small")]
        if rest:
            # find dominant column count: max group count among label/subtitle
            max_group = max((s["count"] for s in rest if s["subtype"] in ("label", "subtitle")),
                          default=4)
            n_cols = max(2, min(6, max_group))
            # cluster rest into N columns
            columns = cluster_columns(rest, n_cols)
            for col_idx, col_slots in enumerate(columns, 1):
                col_slots.sort(key=lambda s: s["pos"][1])
                seen_subtypes = Counter()
                for s in col_slots:
                    seen_subtypes[s["subtype"]] += 1
                    n = seen_subtypes[s["subtype"]]
                    suffix = "" if n == 1 and seen_subtypes[s["subtype"]] == 1 else f"_{n}"
                    # decide name: first label/subtitle = card_N_title, body = card_N_body
                    sub = s["subtype"]
                    if sub in ("label", "subtitle"):
                        key_base = f"card_{col_idx}_title"
                    elif sub == "caption":
                        key_base = f"card_{col_idx}_caption"
                    elif sub in ("body", "body_small"):
                        key_base = f"card_{col_idx}_body"
                    else:
                        key_base = f"card_{col_idx}_{sub}"
                    if seen_subtypes[s["subtype"]] > 1:
                        key = f"{key_base}_{n}"
                    else:
                        key = key_base
                    if s["count"] == 1:
                        named.append((key, s, 0))
                    else:
                        # group spans columns - just name first item
                        for j in range(s["count"]):
                            named.append((f"{key}_{j+1}", s, j))
                    used_ids.add(id(s))

    elif cat in ("framework", "text_list", "comparison",
                 "team", "chart_text", "chart_heavy", "closing"):
        if main_title:
            named.append(("title", main_title, 0))
            used_ids.add(id(main_title))

    counter = defaultdict(int)
    for s in slots:
        if id(s) in used_ids:
            continue
        sub = s["subtype"]
        for j in range(s["count"]):
            counter[sub] += 1
            key = f"{sub}_{counter[sub]}"
            named.append((key, s, j))

    mapping = {}
    for key, slot, sub_idx in named:
        if sub_idx >= len(slot["shape_idx"]):
            continue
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


def main():
    with open(IN) as f:
        slides = json.load(f)
    classified = load_classified()

    out = []
    for slide in slides:
        mapping = name_slots(slide, classified)
        out.append({
            "slide_idx": slide["slide_idx"],
            "category": slide["category"],
            "name": slide["name"],
            "slot_count": len(mapping),
            "slots": mapping,
        })

    with open(OUT, "w") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)

    print(f"out: {OUT}")
    avg = sum(s["slot_count"] for s in out) / len(out)
    print(f"avg semantic slots per slide: {avg:.1f}")

    print("\n=== sample slots after refinement ===")
    for sid in [0, 1, 7, 24, 5, 34]:
        s = out[sid]
        print(f"\nslide {sid} [{s['category']}] {s['name']}: {s['slot_count']} slots")
        for key, info in list(s["slots"].items())[:12]:
            preview = info["preview"][:25]
            print(f"  {key:30} idx={info['shape_idx']:3} {info['subtype']:10} | {preview!r}")
        if len(s["slots"]) > 12:
            print(f"  ... +{len(s['slots'])-12} more")


if __name__ == "__main__":
    main()
