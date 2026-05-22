#!/usr/bin/env python3
"""Tests for build_deck — single-template and cross-template (_merge_presentations).

Dependency-free (no pytest). Run with the office-skills venv:

    ~/.claude/office-skills/venv/bin/python3 test_merge.py

Exit code 0 = all pass, 1 = at least one failure.

Why these tests exist (Rule 9 — verify intent):
build_deck merges slides from two curated templates whose slide PART names
are non-contiguous. A merge is only correct if the output package is
self-contained: every slide it shows is reachable, every relationship it
keeps resolves, and slides appear in plan order. These tests fail when any
of those invariants break — which is what a downstream "open in PowerPoint"
would punish.
"""
import os, sys, re, zipfile, posixpath, tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from extract_subset import build_deck

# Business slides live at merged-index offset 191+ (191 standard + 96 business).
BIZ_OFFSET = 191


# ── package-level validators ────────────────────────────────────────

def _zip_names(path):
    with zipfile.ZipFile(path) as z:
        return set(z.namelist())


def sldidlst_len(path):
    """Number of slides actually shown — entries in presentation.xml sldIdLst."""
    with zipfile.ZipFile(path) as z:
        pres = z.read("ppt/presentation.xml").decode("utf-8")
    return len(re.findall(r"<p:sldId\b", pres))


def find_dangling_rels(path):
    """Internal (non-External) relationship targets that point at a missing part."""
    names = _zip_names(path)
    dangling = []
    with zipfile.ZipFile(path) as z:
        rels_files = [n for n in names if n.endswith(".rels")]
        for rf in rels_files:
            # base dir that relative targets resolve against
            # ppt/slides/_rels/slideN.xml.rels -> ppt/slides
            base = posixpath.dirname(posixpath.dirname(rf))
            content = z.read(rf).decode("utf-8")
            for m in re.finditer(r'<Relationship\b[^>]*>', content):
                tag = m.group(0)
                if 'TargetMode="External"' in tag:
                    continue
                tm = re.search(r'Target="([^"]+)"', tag)
                if not tm:
                    continue
                resolved = posixpath.normpath(posixpath.join(base, tm.group(1)))
                if resolved not in names:
                    dangling.append(f"{rf} -> {tm.group(1)}")
    return dangling


def slide_marker_order(path):
    """Return the marker token (MARK_Pn) found on each slide, in display order."""
    from pptx import Presentation
    prs = Presentation(path)
    order = []
    for slide in prs.slides:
        found = None
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for m in re.finditer(r"MARK_P\d+", shape.text_frame.text):
                found = m.group(0)
        order.append(found)
    return order


# ── test cases ──────────────────────────────────────────────────────

def _plan(*slide_ids):
    """Plan that stamps each slide's title with a unique MARK_Pn marker."""
    return [
        {"slide_idx": sid, "fields": {"title": f"MARK_P{i}"}}
        for i, sid in enumerate(slide_ids)
    ]


CROSS_PLAN = _plan(0, 1, BIZ_OFFSET + 4, BIZ_OFFSET + 0)
CROSS_OUT = os.path.join(tempfile.gettempdir(), "test_cross.pptx")


def test_std_only():
    """Standard-only plan: no merge path, deck has the planned count and order."""
    out = os.path.join(tempfile.gettempdir(), "test_std_only.pptx")
    plan = _plan(0, 1, 3)
    n = build_deck(plan, out)
    assert n == 3, f"build_deck returned {n} != 3"
    assert sldidlst_len(out) == 3, f"sldIdLst has {sldidlst_len(out)} slides != 3"
    assert not find_dangling_rels(out), f"dangling rels: {find_dangling_rels(out)}"
    order = slide_marker_order(out)
    assert order == ["MARK_P0", "MARK_P1", "MARK_P2"], f"order {order}"


def test_biz_only():
    """Business-only plan: no merge path, deck has the planned count and order."""
    out = os.path.join(tempfile.gettempdir(), "test_biz_only.pptx")
    plan = _plan(BIZ_OFFSET + 0, BIZ_OFFSET + 4)
    n = build_deck(plan, out)
    assert n == 2, f"build_deck returned {n} != 2"
    assert sldidlst_len(out) == 2, f"sldIdLst has {sldidlst_len(out)} slides != 2"
    assert not find_dangling_rels(out), f"dangling rels: {find_dangling_rels(out)}"
    order = slide_marker_order(out)
    assert order == ["MARK_P0", "MARK_P1"], f"order {order}"


def test_cross_count():
    """Cross-template merge: shown-slide count equals the plan length."""
    n = build_deck(CROSS_PLAN, CROSS_OUT)
    assert n == 4, f"build_deck returned {n} != 4"
    assert sldidlst_len(CROSS_OUT) == 4, f"sldIdLst has {sldidlst_len(CROSS_OUT)} != 4"


def test_cross_order():
    """Cross-template merge preserves plan order across the template boundary."""
    build_deck(CROSS_PLAN, CROSS_OUT)
    order = slide_marker_order(CROSS_OUT)
    assert order == ["MARK_P0", "MARK_P1", "MARK_P2", "MARK_P3"], f"order {order}"


def test_cross_no_dangling_rels():
    """Cross-template merge must not leave relationships pointing at missing parts.

    The merge must carry each business slide together with the parts it
    references (notesSlides, media, charts); a relationship to an uncopied
    part dangles and PowerPoint flags the file for repair.
    """
    build_deck(CROSS_PLAN, CROSS_OUT)
    dangling = find_dangling_rels(CROSS_OUT)
    assert not dangling, f"dangling rels left by merge: {dangling}"


def test_cross_closure_media_and_charts():
    """Business slides carrying images and charts must merge self-contained.

    biz idx 2 has a picture, idx 61 has charts, idx 38 has a chart — each
    drags media / chart / embedding parts whose relationships must resolve
    inside the merged package.
    """
    out = os.path.join(tempfile.gettempdir(), "test_cross_closure.pptx")
    plan = [
        {"slide_idx": 0, "fields": {}},
        {"slide_idx": BIZ_OFFSET + 2, "fields": {}},   # picture
        {"slide_idx": BIZ_OFFSET + 61, "fields": {}},  # charts
        {"slide_idx": BIZ_OFFSET + 38, "fields": {}},  # chart
    ]
    n = build_deck(plan, out)
    assert n == 4, f"build_deck returned {n} != 4"
    assert sldidlst_len(out) == 4, f"sldIdLst has {sldidlst_len(out)} != 4"
    dangling = find_dangling_rels(out)
    assert not dangling, f"dangling rels left by merge: {dangling}"
    from pptx import Presentation
    assert len(Presentation(out).slides) == 4, "python-pptx slide count != 4"


# ── runner ──────────────────────────────────────────────────────────

TESTS = [
    test_std_only,
    test_biz_only,
    test_cross_count,
    test_cross_order,
    test_cross_no_dangling_rels,
    test_cross_closure_media_and_charts,
]


def main():
    failures = 0
    for t in TESTS:
        try:
            t()
            print(f"PASS  {t.__name__}")
        except AssertionError as e:
            failures += 1
            print(f"FAIL  {t.__name__}: {e}")
        except Exception as e:
            failures += 1
            print(f"ERROR {t.__name__}: {type(e).__name__}: {e}")
    print(f"\n{len(TESTS) - failures}/{len(TESTS)} passed")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
