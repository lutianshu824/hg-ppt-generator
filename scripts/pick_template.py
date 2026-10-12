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
import re
import sys
from collections import Counter

from paths import MERGED_SLOT_INDEX, POOL_EXCLUSIONS

# Max points a perfect text match can add. Deliberately below the 50 awarded
# for an exact structural match (kpi_exact / items_exact): a request for 6 items
# should get a 6-item layout even when some 4-item page talks about the same
# topic. Semantics is here to break structural ties, not to overrule structure.
SEMANTIC_WEIGHT = 45
TITLE_PENALTY_CAP = 30
# Floor on the normalising denominator. Without it, a candidate matching a
# single bigram takes the full semantic weight whenever nothing matched more —
# best of a bad lot reads as a perfect match. One bigram is weak evidence and
# is capped at half weight.
SEMANTIC_MIN_FULL = 2


def load_exclusions():
    """slide_idx set for pages whose category label is wrong (see the json).

    A missing file warns loudly instead of returning an empty set. The
    exclusions are the only thing keeping 18 mis-labelled pages out of the pool,
    so degrading quietly here brings back the exact bug they were collected to
    fix — and does it invisibly, because every other signal still looks normal.
    """
    try:
        with open(POOL_EXCLUSIONS) as f:
            return {e["slide_idx"] for e in json.load(f)["exclusions"]}
    except FileNotFoundError:
        print(
            f"WARNING: {POOL_EXCLUSIONS} missing — the retrieval pool now keeps "
            f"18 mis-categorised pages (green icon grids, blank covers, a section "
            f"divider, an icon library), so picks in `closing`/`framework`/`cover` "
            f"can land on an unusable page. Restore the file or rebuild it.",
            file=sys.stderr,
        )
        return set()


def load_slides(include_excluded=False):
    """Load the full 287-slide pool (191 standard + 96 business at offset 191).

    Must stay the merged pool, not SLOT_INDEX_JSON. auto_layout builds plans
    against merged indices, so a 191-slide pool here would silently return zero
    candidates for the business-only categories (plan/flow/growth/improvement)
    instead of failing loudly.

    Mis-categorised pages (icon libraries, blanks, section dividers) are dropped
    unless include_excluded=True. They carry a valid category label but the wrong
    layout entirely, so leaving them in means a correct-looking pick that is
    unusable — worse than returning fewer candidates.
    """
    with open(MERGED_SLOT_INDEX) as f:
        slides = json.load(f)
    if include_excluded:
        return slides
    drop = load_exclusions()
    return [s for s in slides if s["slide_idx"] not in drop]


def _bigrams(text):
    """Character bigrams. CJK has no word boundaries and no tokenizer is
    vendored here, so bigrams are the dependency-free way to compare短语."""
    t = re.sub(r"\s+", "", str(text or ""))
    if len(t) < 2:
        return {t} if t else set()
    return {t[i:i + 2] for i in range(len(t) - 1)}


def slide_text(slide):
    """All human-readable text attached to a slide: its name plus every slot's
    original preview. Already present in the index; nothing new to build."""
    parts = [slide.get("name") or ""]
    for info in slide.get("slots", {}).values():
        parts.append(info.get("preview") or "")
    return " ".join(parts)


def semantic_overlap(req_text, slide):
    """How many of the query's bigrams appear in the slide's text (a count).

    Deliberately NOT divided by the query length. The templates are generic,
    so a real request like "海光DCU技术生态架构三层图" has most of its bigrams
    (海光/DCU/三层…) matching nothing in any slide; dividing by query length
    drags every candidate to ~0.08 and makes a long, specific request rank
    worse than a vague one. What matters is which slide matched *most*, so
    pick() normalises this count across the candidate set instead.
    """
    q = _bigrams(req_text)
    if not q:
        return 0
    return len(q & _bigrams(slide_text(slide)))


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
            # Penalty proportional to the shortfall but capped. Uncapped, a
            # 40-char request costs a title-less page -80 and no other signal
            # can recover it — that is what buried the architecture-diagram
            # pages (164-174), which carry their heading inside the graphic.
            # Capped alone would over-correct the other way, so a page with no
            # title slot at all takes an extra fixed hit: it genuinely cannot
            # hold a long title, it is just not 80 points worse than one that
            # holds a slightly short one.
            s -= min((need - have) * 2, TITLE_PENALTY_CAP)
            if have == 0:
                s -= 10
                reasons.append("no_title_slot")
            else:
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
    """Return top_n candidates as list of (slide_idx, score, reasons, slide).

    Two passes: score() handles structure, then req["text"] (the intended page
    title / topic) is matched against each candidate's own text. The semantic
    term is applied here rather than inside score() because it is normalised
    across the candidate set — the best-matching slide in this category gets
    the full weight, the rest get a proportion. Structure alone left 83
    framework pages in 9 score buckets, 22 tied at the top, so the winner was
    whichever happened to sit first in index order.
    """
    if slides is None:
        slides = load_slides()
    cat = req["category"]
    req_text = req.get("text") or ""
    candidates = []
    for slide in slides:
        if slide["category"] != cat:
            continue
        feats = slide_features(slide)
        sc, reasons = score(slide, req, feats)
        overlap = semantic_overlap(req_text, slide) if req_text else 0
        candidates.append([slide["slide_idx"], sc, reasons, slide, feats, overlap])

    best = max((c[5] for c in candidates), default=0)
    if best > 0:
        denom = max(best, SEMANTIC_MIN_FULL)
        for c in candidates:
            if c[5]:
                bonus = round(SEMANTIC_WEIGHT * c[5] / denom)
                c[1] += bonus
                c[2] = c[2] + [f"semantic(+{bonus},{c[5]}/{denom})"]

    candidates.sort(key=lambda x: -x[1])
    return [tuple(c[:5]) for c in candidates[:top_n]]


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
