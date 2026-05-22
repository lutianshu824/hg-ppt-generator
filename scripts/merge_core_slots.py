#!/usr/bin/env python3
"""Merge classified shapes into core slot groups per slide."""
import json
from collections import defaultdict

from paths import CLASSIFIED_JSON as IN, CORE_SLOTS_JSON as OUT

# Slide canvas: 13.33 x 7.5 inches (16:9)
CANVAS_W = 13.33
CANVAS_H = 7.5


def is_prominent(sh):
    """Position-based prominence: top 1/3 vertically OR center horizontally."""
    top = sh["top_in"]
    left = sh["left_in"]
    w = sh["w_in"]
    cx = left + w / 2
    if top < CANVAS_H / 3:
        return True
    if abs(cx - CANVAS_W / 2) < 1.5:
        return True
    return False


def filter_core(shapes):
    """Keep only core (user-fillable) slots."""
    core = []
    for sh in shapes:
        if sh["role"] != "content_slot":
            continue
        fmax = sh.get("font_pt_max") or 0
        text_len = sh.get("text_len", 0)
        # drop pure numbering "1","2","3"
        if text_len <= 2 and fmax and fmax < 24:
            continue
        # large font always core
        if fmax >= 14:
            core.append(sh)
            continue
        # small font but prominent and meaningful length
        if is_prominent(sh) and text_len >= 5:
            core.append(sh)
    return core


def group_key(sh):
    """Group key: subtype + font size + y-band (0.5in) + height-band."""
    fmax = sh.get("font_pt_max") or 0
    y_band = round(sh["top_in"] * 2) / 2  # 0.5in bands
    h_band = round(sh["h_in"] * 2) / 2
    return (sh["subtype"], fmax, y_band, h_band)


def merge_groups(core):
    """Merge same-purpose slots into arrays."""
    groups = defaultdict(list)
    for sh in core:
        groups[group_key(sh)].append(sh)

    merged = []
    for key, items in groups.items():
        if len(items) == 1:
            sh = items[0]
            merged.append({
                "subtype": sh["subtype"],
                "count": 1,
                "font_pt": sh.get("font_pt_max"),
                "max_chars": sh["text_len"],
                "pos": (sh["left_in"], sh["top_in"]),
                "size": (sh["w_in"], sh["h_in"]),
                "preview": sh.get("text_preview", "")[:40],
                "shape_idx": [sh["idx"]],
            })
        else:
            # array slot
            items.sort(key=lambda s: (s["top_in"], s["left_in"]))
            max_chars = max(s["text_len"] for s in items)
            avg_w = sum(s["w_in"] for s in items) / len(items)
            avg_h = sum(s["h_in"] for s in items) / len(items)
            merged.append({
                "subtype": items[0]["subtype"],
                "count": len(items),
                "font_pt": items[0].get("font_pt_max"),
                "max_chars": max_chars,
                "pos": (items[0]["left_in"], items[0]["top_in"]),
                "size": (round(avg_w, 2), round(avg_h, 2)),
                "preview": items[0].get("text_preview", "")[:30],
                "shape_idx": [s["idx"] for s in items],
            })
    # sort merged by top, then left
    merged.sort(key=lambda m: (m["pos"][1], m["pos"][0]))
    return merged


def main():
    with open(IN) as f:
        data = json.load(f)

    out = []
    total_before = 0
    total_after = 0
    for slide in data:
        core = filter_core(slide["shapes"])
        merged = merge_groups(core)
        total_before += slide["content_slot_count"]
        total_after += len(merged)
        out.append({
            "slide_idx": slide["slide_idx"],
            "shape_count": slide["shape_count"],
            "core_slot_count": len(merged),
            "core_slots": merged,
        })

    with open(OUT, "w") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)

    print(f"out: {OUT}")
    print(f"slots before merge: {total_before}, after: {total_after}")
    print(f"avg per slide: {total_before/len(out):.1f} -> {total_after/len(out):.1f}")

    # distribution
    counts = [s["core_slot_count"] for s in out]
    print(f"per-slide core: min={min(counts)}, max={max(counts)}, "
          f"median={sorted(counts)[len(counts)//2]}")
    buckets = {'1-3':0,'4-6':0,'7-10':0,'11-15':0,'16+':0}
    for c in counts:
        if c<=3: buckets['1-3']+=1
        elif c<=6: buckets['4-6']+=1
        elif c<=10: buckets['7-10']+=1
        elif c<=15: buckets['11-15']+=1
        else: buckets['16+']+=1
    print("distribution:")
    for k,v in buckets.items(): print(f"  {k}: {v}")

    # show samples
    print("\n=== sample core slots ===")
    for idx in [0, 1, 3, 7, 24, 50, 89]:
        s = out[idx]
        print(f"\nslide {idx}: {s['core_slot_count']} core slots (was {data[idx]['content_slot_count']})")
        for slot in s["core_slots"]:
            cnt = f"x{slot['count']}" if slot['count'] > 1 else "  "
            print(f"  {slot['subtype']:10}{cnt} {slot['font_pt']}pt "
                  f"max{slot['max_chars']:3}ch pos({slot['pos'][0]:.1f},{slot['pos'][1]:.1f}) "
                  f"| {slot['preview']!r}")


if __name__ == "__main__":
    main()
