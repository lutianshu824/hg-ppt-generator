#!/usr/bin/env python3
"""Heuristic classifier: tag each shape as content_slot / decoration / picture_slot."""
import json
from collections import Counter

from paths import SCHEMA_JSON as IN, CLASSIFIED_JSON as OUT


def classify(shape):
    """Return (role, subtype)."""
    t = shape["type"]
    name = shape.get("name", "")
    has_text = shape.get("has_text", False)
    text_len = shape.get("text_len", 0)
    fmin = shape.get("font_pt_min", 0) or 0
    fmax = shape.get("font_pt_max", 0) or 0
    w = shape["w_in"]
    h = shape["h_in"]
    area = w * h

    # picture
    if "PICTURE" in t:
        if area > 60:  # full-bleed bg
            return ("decoration", "bg_image")
        return ("picture_slot", "image")

    # line / connector
    if "LINE" in t or "连接符" in name:
        return ("decoration", "line")

    # no text shape -> decoration (rect bg, divider, etc)
    if not has_text or text_len == 0:
        if area > 50:
            return ("decoration", "bg_rect")
        return ("decoration", "shape")

    # text shape with content
    if fmax >= 32:
        return ("content_slot", "title")
    if fmax >= 20:
        return ("content_slot", "subtitle")
    if fmax >= 14:
        if text_len <= 15:
            return ("content_slot", "label")
        return ("content_slot", "body")
    # small font (<14pt) - likely decoration text or footer
    if text_len <= 30:
        return ("content_slot", "caption")
    return ("content_slot", "body_small")


def main():
    with open(IN) as f:
        data = json.load(f)

    role_counter = Counter()
    subtype_counter = Counter()

    for slide in data:
        slot_count = 0
        for sh in slide["shapes"]:
            role, sub = classify(sh)
            sh["role"] = role
            sh["subtype"] = sub
            role_counter[role] += 1
            subtype_counter[sub] += 1
            if role == "content_slot":
                slot_count += 1
        slide["content_slot_count"] = slot_count

    with open(OUT, "w") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    print(f"out: {OUT}\n")
    print("role distribution:")
    for r, c in role_counter.most_common():
        print(f"  {r}: {c}")
    print("\nsubtype distribution:")
    for s, c in subtype_counter.most_common():
        print(f"  {s}: {c}")

    # slide-level slot density
    slot_counts = [s["content_slot_count"] for s in data]
    print(f"\ncontent_slot per slide: avg={sum(slot_counts)/len(slot_counts):.1f}, "
          f"min={min(slot_counts)}, max={max(slot_counts)}")

    # show 5 slides with classified breakdown
    print("\n=== sample slides classified ===")
    for idx in [0, 1, 3, 7, 24]:
        s = data[idx]
        print(f"\nslide {idx}: total={s['shape_count']}, slots={s['content_slot_count']}")
        slots = [sh for sh in s["shapes"] if sh["role"] == "content_slot"]
        for sh in slots[:8]:
            preview = sh.get("text_preview", "")[:35]
            print(f"  [{sh['idx']}] {sh['subtype']:10} font={sh.get('font_pt_max','?')}pt "
                  f"len={sh['text_len']:3} | {preview!r}")


if __name__ == "__main__":
    main()
