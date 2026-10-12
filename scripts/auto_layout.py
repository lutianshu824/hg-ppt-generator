#!/usr/bin/env python3
"""End-to-end: outline → pick → fill → extract → output pptx.

Outline format: list of dicts, each with `request` (for picker) and `fields` (for filler).
"""
import os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pick_template import pick, load_slides
from extract_subset import build_deck
from humanize_helper import humanization_gaps
from ppt_geometry import route_geometry



def load_all_slides():
    """The candidate pool, from pick_template so both see the same slides.

    This used to read MERGED_SLOT_INDEX directly. That second loader silently
    skipped the mis-categorised-page exclusions, so auto_build kept picking the
    green icon-grid pages for `closing` while the picker's own tests showed them
    filtered out. One pool, one loader.
    """
    return load_slides()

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


def auto_build(outline, output_path, strict_humanize=False):
    """Build pptx from high-level outline.

    outline: list of {request: {...}, fields: {...}}
    strict_humanize: raise instead of warn when Chinese fields were not
        run through humanizer-zh (see _audit_humanization).
    Returns: list of (request, picked_slide_idx, fields)

    Picks from merged 287-slide pool (191 standard + 96 business).
    Cross-template plans: builds each template subset separately,
    then merges via OOXML. Single-template plans use fast path.
    """
    _audit_humanization(outline, strict_humanize)
    slides = load_all_slides()
    plan = []
    log = []
    geokit_defer = []
    for entry in outline:
        req = entry["request"]
        fields = entry.get("fields", {})

        # 几何页：模板优先路由(route_geometry)。模板有匹配原型 → 走模板; 否则交 GeoKit/模型
        if req.get("category") == "geometry":
            rt = route_geometry(req.get("text", ""), req.get("items"))
            if rt["mode"] == "template":
                # 在候选 framework 模板中选(默认首个; 可在 req['prefer_sid'] 指定)
                sid = req.get("prefer_sid") or rt["candidates"][0]
                plan.append({"slide_idx": sid, "fields": fields})
                log.append((f"geo→{rt['archetype']}", sid, f"tpl {rt['candidates']}"))
                continue
            elif rt["mode"] == "geokit":
                geokit_defer.append((rt, fields, req))
                print(f"NOTE: 几何页 '{rt['archetype']}' 无匹配模板 → 用 geometry_page.build_geometry_page() "
                      f"单独生成 (icons_hint={rt['icons_hint']})")
                continue
            else:
                print(f"WARN: 几何信号不清 ({req.get('text','')[:24]}) → 交 Claude 决策树判断")
                continue

        top = pick(req, slides, top_n=1)
        if not top:
            print(f"WARN: no template for {req}")
            continue
        sid = top[0][0]
        plan.append({"slide_idx": sid, "fields": fields})
        log.append((req["category"], sid, top[0][3]["name"]))

    # Detect template mix. Keyed by slide_idx, never by list position: `slides`
    # is the filtered pool (269 after exclusions), so `slides[sid]` reads a
    # different page than merged index `sid` means — which is how this log line
    # came to label a standard closing page as [business].
    by_idx = {s["slide_idx"]: s for s in slides}
    sources = {by_idx.get(e["slide_idx"], {}).get("_source", "standard") for e in plan}

    if len(sources) > 1:
        print(f"NOTE: cross-template plan ({sources}), using merged build")

    n = build_deck(plan, output_path)
    print(f"\nbuilt: {output_path} ({n} slides)")
    print("\nplan:")
    for cat, sid, name in log:
        src = f" [{by_idx[sid].get('_source', '?')}]" if sid in by_idx else ""
        print(f"  [{cat:13}] slide {sid:3}{src:10} - {name}")
    return plan


def main():
    """BW150 海光DCU性能报告 — 7页demo."""
    outline = [
        # 1. 封面
        {
            "request": {"category": "cover", "title_chars": 14},
            "fields": {
                "title": "海光DCU BW系列性能分析",
                "subtitle_1": "汇报人  陆天舒      2026年5月",
            },
        },
        # 2. 目录4章
        {
            "request": {"category": "toc", "item_count": 4, "title_chars": 12},
            "fields": {
                "title": "目录 · CONTENTS",
                "toc_item_1": "BW系列产品矩阵\n四款型号定位与差异",
                "toc_item_2": "大模型推理性能\n吞吐与时延实测",
                "toc_item_3": "瓶颈分析\n显存带宽与算力利用率",
                "toc_item_4": "下一代规划\nBW200预研与目标",
            },
        },
        # 3. KPI看板 - BW150性能数据
        {
            "request": {"category": "dashboard", "kpi_count": 4, "title_chars": 16},
            "fields": {
                "title": "BW150 大模型推理关键指标",
                "kpi_value_1": "76%",
                "kpi_value_2": "65%",
                "kpi_value_3": "92%",
                "kpi_value_4": "88%",
            },
        },
        # 4. 时间线 - 研发路线
        {
            "request": {"category": "timeline", "item_count": 5, "title_chars": 14},
            "fields": {
                "title": "BW系列研发与发布路径",
                "timeline_label_1_1": "BW100",
                "timeline_label_1_2": "BW150",
                "timeline_label_1_3": "BW1000",
                "timeline_label_1_4": "BW1100",
                "timeline_label_1_5": "BW200",
            },
        },
        # 5. 4列对比 - 4款型号
        {
            "request": {"category": "multi_column", "item_count": 4, "title_chars": 14},
            "fields": {
                "title": "BW系列四款型号横向对比",
            },
        },
        # 6. 图表+文字
        {
            "request": {"category": "chart_text", "title_chars": 14},
            "fields": {
                "title": "BW150 月度推理任务量",
            },
        },
        # 7. 结束页
        {
            "request": {"category": "closing", "title_chars": 18},
            "fields": {
                "title": "DCU生态再加速，国产算力新篇章",
            },
        },
    ]

    auto_build(outline, os.path.join(tempfile.gettempdir(), "bw150_e2e.pptx"))


if __name__ == "__main__":
    main()
