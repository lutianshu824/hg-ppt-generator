#!/usr/bin/env python3
"""Helper for humanizer-zh integration.

humanizer-zh is a Claude skill, not a Python library. This module identifies
which fields in an outline need humanization, so the calling Claude session
can invoke Skill("humanizer-zh", text) for each before calling auto_build().
"""
import re

# Skip humanization for these patterns
SKIP_PATTERNS = [
    re.compile(r"^[\d.,%\s]+$"),         # pure numbers / percentages
    re.compile(r"^[A-Za-z0-9\s\-_./]+$"),  # English / codes
    re.compile(r"^\d{4}[\.\-~年]\d+"),     # date ranges like "2024.1~2024.2"
    re.compile(r"^[A-Z]{2,}\d+$"),         # product codes like "BW150"
]


def has_chinese(s):
    return bool(re.search(r"[一-鿿]", str(s)))


def needs_humanize(text):
    """Return True if text contains Chinese and isn't pure number/code."""
    if not isinstance(text, str):
        return False
    if not has_chinese(text):
        return False
    for pat in SKIP_PATTERNS:
        if pat.match(text.strip()):
            return False
    # too short single phrases (like "汇报人") usually fine but include them
    return True


def collect_humanize_targets(outline):
    """Walk outline, return list of (page_idx, slot_key, text) needing humanize."""
    targets = []
    for page_idx, entry in enumerate(outline):
        fields = entry.get("fields", {})
        for slot_key, text in fields.items():
            if needs_humanize(text):
                # split multiline; humanize each line independently
                for line_idx, line in enumerate(str(text).split("\n")):
                    if needs_humanize(line):
                        targets.append({
                            "page": page_idx,
                            "slot": slot_key,
                            "line": line_idx,
                            "text": line,
                        })
    return targets


def apply_humanized(outline, humanized):
    """Apply humanized results back into outline.

    humanized: list of dicts matching collect_humanize_targets output,
               each with extra 'humanized_text' key.

    Marks every (page, slot) it writes in `entry["_humanized_slots"]` so
    humanization_gaps() can tell processed fields from skipped ones.
    """
    # group by (page, slot) and reassemble multi-line texts
    from collections import defaultdict
    groups = defaultdict(dict)
    for h in humanized:
        groups[(h["page"], h["slot"])][h["line"]] = h["humanized_text"]

    for (page, slot), lines_dict in groups.items():
        original = outline[page]["fields"][slot]
        original_lines = str(original).split("\n")
        new_lines = []
        for i, line in enumerate(original_lines):
            new_lines.append(lines_dict.get(i, line))
        outline[page]["fields"][slot] = "\n".join(new_lines)
        outline[page].setdefault("_humanized_slots", set()).add(slot)
    return outline


def mark_humanized(outline):
    """Declare the whole outline humanizer-clean, suppressing the audit.

    Use only when the Chinese text was processed by humanizer-zh out of
    band, or genuinely needs no processing — never to silence the warning.
    """
    for entry in outline:
        entry["_humanized"] = True
    return outline


def humanization_gaps(outline):
    """Return Chinese fields that were never run through humanizer-zh.

    A field is a gap when needs_humanize() is true and its (page, slot)
    is not recorded by apply_humanized() / mark_humanized(). Used by
    auto_build to turn a silent skip into a loud warning.
    """
    gaps = []
    for page_idx, entry in enumerate(outline):
        if entry.get("_humanized"):
            continue
        done = entry.get("_humanized_slots", set())
        for slot_key, text in entry.get("fields", {}).items():
            if slot_key in done:
                continue
            if needs_humanize(text):
                gaps.append({"page": page_idx, "slot": slot_key, "text": str(text)})
    return gaps


def main():
    """Demo: list humanization targets for a sample outline."""
    outline = [
        {
            "request": {"category": "cover"},
            "fields": {
                "title": "海光DCU性能分析报告",
                "subtitle_1": "汇报人  陆天舒      2026年5月",
            },
        },
        {
            "request": {"category": "dashboard"},
            "fields": {
                "title": "BW150大模型推理关键指标",
                "kpi_value_1": "76%",
                "kpi_value_2": "65%",
            },
        },
    ]
    targets = collect_humanize_targets(outline)
    print(f"{len(targets)} fields need humanization:")
    for t in targets:
        print(f"  page {t['page']} {t['slot']:15} line {t['line']}: {t['text']!r}")


if __name__ == "__main__":
    main()
