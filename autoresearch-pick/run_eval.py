#!/usr/bin/env python3
"""Run pick_template against test cases, score against ground truth, output JSON.

Two things happen here:
  1. run_all()  — dumps top-3 candidates per case for the dashboard to render.
  2. evaluate() — scores those candidates against ground_truth.json.

(2) is what makes changes to pick_template.score() reviewable. Without a
measured baseline, a scoring change is indistinguishable from a regression:
the dashboard shows what was picked, never whether it was right.
"""
import json
import sys
import os

# Add parent scripts dir to path
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "scripts"))
from pick_template import load_slides, pick, slide_features

GROUND_TRUTH = os.path.join(os.path.dirname(__file__), "ground_truth.json")

TEST_CASES = [
    # === 精确匹配（7个） ===
    {
        "id": "A1",
        "name": "封面-标准",
        "scenario": "标准封面页，标题14字",
        "req": {"category": "cover", "title_chars": 14},
    },
    {
        "id": "A2",
        "name": "目录-4章",
        "scenario": "4章节目录，标题12字",
        "req": {"category": "toc", "item_count": 4, "title_chars": 12},
    },
    {
        "id": "A3",
        "name": "Dashboard-4KPI",
        "scenario": "4个KPI看板，标题16字",
        "req": {"category": "dashboard", "kpi_count": 4, "title_chars": 16},
    },
    {
        "id": "A4",
        "name": "Timeline-5阶段",
        "scenario": "5阶段时间线，标题14字",
        "req": {"category": "timeline", "item_count": 5, "title_chars": 14},
    },
    {
        "id": "A5",
        "name": "MultiColumn-4卡片",
        "scenario": "4列卡片布局，标题14字",
        "req": {"category": "multi_column", "item_count": 4, "title_chars": 14},
    },
    {
        "id": "A6",
        "name": "Framework-复杂架构",
        "scenario": "复杂架构图，20字标题+label需求",
        "req": {"category": "framework", "text": "复杂架构图", "title_chars": 20, "must_have_subtypes": ["label"]},
    },
    {
        "id": "A7",
        "name": "结束页-标准",
        "scenario": "标准结束页，18字感谢语",
        "req": {"category": "closing", "text": "结束页感谢语", "title_chars": 18},
    },

    # === 边界压力（5个） ===
    {
        "id": "B1",
        "name": "Dashboard-6KPI超量",
        "scenario": "6个KPI，多数模板只有3-4个KPI槽",
        "req": {"category": "dashboard", "kpi_count": 6, "title_chars": 10},
    },
    {
        "id": "B2",
        "name": "Timeline-8阶段超量",
        "scenario": "8阶段时间线，模板最多6阶段",
        "req": {"category": "timeline", "item_count": 8, "title_chars": 12},
    },
    {
        "id": "B3",
        "name": "MultiColumn-6卡片边界",
        "scenario": "6列卡片，模板最多5-6列",
        "req": {"category": "multi_column", "item_count": 6, "title_chars": 10},
    },
    {
        "id": "B4",
        "name": "长标题40字",
        "scenario": "40字超长标题，极少数模板能容纳",
        "req": {"category": "framework", "title_chars": 40},
    },
    {
        "id": "B5",
        "name": "短标题6字",
        "scenario": "6字短标题，几乎所有模板都能容纳，看其他特征权重是否正常",
        "req": {"category": "dashboard", "kpi_count": 3, "title_chars": 6},
    },

    # === 类别内歧义（4个） ===
    {
        "id": "C1",
        "name": "TextList-vs-MultiColumn",
        "scenario": "3项文字列表，item_count少时容易和multi_column混淆",
        "req": {"category": "text_list", "item_count": 3, "title_chars": 14, "must_have_subtypes": ["label"]},
    },
    {
        "id": "C2",
        "name": "Dashboard-vs-ChartText",
        "scenario": "3KPI带label，可能误选到chart_text",
        "req": {"category": "dashboard", "kpi_count": 3, "title_chars": 14, "must_have_subtypes": ["label"]},
    },
    {
        "id": "C3",
        "name": "Framework-vs-TextList",
        "scenario": "6项架构要点，框架类和文字列表类边界模糊",
        "req": {"category": "framework", "text": "架构要点", "item_count": 6, "title_chars": 16},
    },
    {
        "id": "C4",
        "name": "Timeline-vs-Framework",
        "scenario": "3阶段+label，时间线和框架都可能匹配",
        "req": {"category": "timeline", "item_count": 3, "title_chars": 14, "must_have_subtypes": ["label"]},
    },

    # === 真实场景（4个）===
    {
        "id": "D1",
        "name": "业绩汇报-KPI页",
        "scenario": "海光DCU业绩汇报：4KPI+中等标题",
        "req": {"category": "dashboard", "text": "海光DCU业绩汇报", "kpi_count": 4, "title_chars": 14},
    },
    {
        "id": "D2",
        "name": "产品优势-多栏页",
        "scenario": "产品5大优势展示，对标Slide 15的5卡片",
        "req": {"category": "multi_column", "text": "产品5大优势展示", "item_count": 5, "title_chars": 16},
    },
    {
        "id": "D3",
        "name": "项目计划-时间线",
        "scenario": "4阶段实施路径，对标Slide 25",
        "req": {"category": "timeline", "text": "4阶段实施路径", "item_count": 4, "title_chars": 14},
    },
    {
        "id": "D4",
        "name": "技术架构-Framework",
        "scenario": "海光DCU技术生态架构三层图",
        "req": {"category": "framework", "text": "海光DCU技术生态架构三层图", "title_chars": 18, "must_have_subtypes": ["label", "body"]},
    },
]


def run_all(slides=None):
    if slides is None:
        slides = load_slides()
    results = []
    for tc in TEST_CASES:
        top = pick(tc["req"], slides, top_n=3)
        candidates = []
        for sid, score, reasons, slide, feats in top:
            slot_keys = list(slide["slots"].keys())
            candidates.append({
                "slide_idx": sid,
                "score": score,
                "reasons": reasons,
                "name": slide["name"],
                "category": slide["category"],
                "slot_count": slide["slot_count"],
                "features": {
                    "title_max_chars": feats["title_max_chars"],
                    "kpi_count": feats["kpi_count"],
                    "toc_item_count": feats["toc_item_count"],
                    "timeline_label_count": feats["timeline_label_count"],
                    "subtypes": dict(feats["subtypes"].most_common(8)),
                },
                "slot_keys": slot_keys[:12],
            })
        results.append({
            "id": tc["id"],
            "name": tc["name"],
            "scenario": tc["scenario"],
            "req": tc["req"],
            "candidates": candidates,
            "total_candidates": len([s for s in slides if s["category"] == tc["req"]["category"]]),
        })
    return results


def load_ground_truth():
    with open(GROUND_TRUTH) as f:
        return json.load(f)["cases"]


def evaluate(results, truth=None):
    """Score run_all() output against ground truth.

    Three metrics, because they fail for different reasons:
      top1   — the pick auto_build actually uses. The number that matters.
      top3   — whether the right slide was even in contention. A low top3
               means the scorer cannot see the difference at all; a high
               top3 with low top1 means it sees it but ranks it wrong.
      junk@3 — junk pages (icon libraries, blanks, mis-categorised pages)
               appearing in the top 3. These are never acceptable at any
               rank, so this is tracked separately from a plain miss.
      tie1   — top1 tied on score with top2, i.e. the winner was decided by
               index order rather than by the scorer. A latent miss.
    """
    if truth is None:
        truth = load_ground_truth()
    rows, agg = [], {"top1": 0, "top3": 0, "junk": 0, "tie": 0, "n": 0}
    for r in results:
        gt = truth.get(r["id"])
        if not gt:
            continue
        picks = [c["slide_idx"] for c in r["candidates"]]
        scores = [c["score"] for c in r["candidates"]]
        ok = set(gt["acceptable"])
        bad = set(gt.get("forbidden", []))
        row = {
            "id": r["id"],
            "name": r["name"],
            "expected": gt.get("expected"),
            "picks": picks,
            "top1": bool(picks) and picks[0] in ok,
            "top3": any(p in ok for p in picks),
            "junk": [p for p in picks if p in bad],
            "tie": len(scores) > 1 and scores[0] == scores[1],
        }
        rows.append(row)
        agg["n"] += 1
        agg["top1"] += row["top1"]
        agg["top3"] += row["top3"]
        agg["junk"] += bool(row["junk"])
        agg["tie"] += row["tie"]
    n = agg["n"] or 1
    agg["top1_rate"] = agg["top1"] / n
    agg["top3_rate"] = agg["top3"] / n
    agg["junk_rate"] = agg["junk"] / n
    agg["tie_rate"] = agg["tie"] / n
    return rows, agg


def print_report(rows, agg):
    print(f"\n{'id':<4}{'用例':<24}{'top1':>6}{'top3':>6}{'平局':>6}  {'选中':<18}垃圾页")
    print("-" * 78)
    for r in rows:
        print(f"{r['id']:<4}{r['name']:<24}"
              f"{'✓' if r['top1'] else '✗':>6}{'✓' if r['top3'] else '✗':>6}"
              f"{'⚠' if r['tie'] else '':>6}  {str(r['picks']):<18}"
              f"{r['junk'] if r['junk'] else ''}")
    print("-" * 78)
    print(f"top1 命中 {agg['top1']}/{agg['n']} = {agg['top1_rate']:.0%}   "
          f"top3 命中 {agg['top3']}/{agg['n']} = {agg['top3_rate']:.0%}   "
          f"含垃圾页 {agg['junk']}/{agg['n']} = {agg['junk_rate']:.0%}   "
          f"top1平局 {agg['tie']}/{agg['n']} = {agg['tie_rate']:.0%}")


def main():
    slides = load_slides()
    results = run_all(slides)
    rows, agg = evaluate(results)
    output = {
        "template_summary": {
            "total_slides": len(slides),
            "categories": {},
        },
        "metrics": agg,
        "scored": rows,
        "test_cases": results,
    }
    for s in slides:
        c = s["category"]
        output["template_summary"]["categories"][c] = output["template_summary"]["categories"].get(c, 0) + 1

    out_path = os.path.join(os.path.dirname(__file__), "results.json")
    with open(out_path, "w") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)
    print(f"Wrote {len(results)} test cases to {out_path}")
    print(f"Template pool: {len(slides)} slides across {len(output['template_summary']['categories'])} categories")
    print_report(rows, agg)


if __name__ == "__main__":
    main()
