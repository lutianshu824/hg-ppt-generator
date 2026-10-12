#!/usr/bin/env python3
"""Fill template slide using semantic slot keys (title, kpi_value_1, etc)."""
import json, os, tempfile
from pptx import Presentation
from pptx.util import Pt
from paths import TEMPLATE_PPTX, SLOT_INDEX_JSON


def load_slot_index():
    with open(SLOT_INDEX_JSON) as f:
        return {s["slide_idx"]: s for s in json.load(f)}


def replace_text_preserve_format(shape, new_text):
    if not shape.has_text_frame:
        return False
    tf = shape.text_frame
    first_para = tf.paragraphs[0]
    first_run = first_para.runs[0] if first_para.runs else None

    for _ in range(len(tf.paragraphs) - 1):
        p = tf.paragraphs[-1]._p
        p.getparent().remove(p)

    p = tf.paragraphs[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)

    lines = str(new_text).split("\n")
    for i, line in enumerate(lines):
        target_p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        run = target_p.add_run()
        run.text = line
        if first_run is not None:
            if first_run.font.size:
                run.font.size = first_run.font.size
            if first_run.font.bold is not None:
                run.font.bold = first_run.font.bold
            if first_run.font.name:
                run.font.name = first_run.font.name
            if first_run.font.color and first_run.font.color.type is not None:
                try:
                    run.font.color.rgb = first_run.font.color.rgb
                except (AttributeError, TypeError):
                    pass
    return True


def auto_shrink(shape, original_max_chars, new_text):
    if not shape.has_text_frame or not original_max_chars:
        return
    new_len = len(new_text)
    if new_len <= original_max_chars * 1.1:
        return
    ratio = max(original_max_chars / new_len, 0.6)
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            if r.font.size:
                new_size = max(8, int(r.font.size.pt * ratio))
                r.font.size = Pt(new_size)


def fill_slide(prs, slide_idx, fields, slot_index):
    """Fill fields into slide. fields = {slot_name: text}.

    slot_name is semantic key from slot_index (e.g. 'title', 'kpi_value_1').
    Returns list of (slot_name, status) tuples.
    """
    if slide_idx >= len(prs.slides):
        raise IndexError(f"slide {slide_idx} out of range")

    slide = prs.slides[slide_idx]
    shapes = list(slide.shapes)
    slots = slot_index[slide_idx]["slots"]
    results = []

    for slot_name, new_text in fields.items():
        slot = slots.get(slot_name)
        if not slot:
            results.append((slot_name, "unknown_slot"))
            continue
        shape_idx = slot["shape_idx"]
        if shape_idx >= len(shapes):
            results.append((slot_name, "out_of_range"))
            continue
        shape = shapes[shape_idx]
        if not shape.has_text_frame:
            results.append((slot_name, "no_text_frame"))
            continue
        replace_text_preserve_format(shape, new_text)
        auto_shrink(shape, slot["max_chars"], new_text)
        results.append((slot_name, "ok"))
    return results


def list_slots(slide_idx, slot_index):
    """Return human-readable slot map for a slide."""
    info = slot_index[slide_idx]
    print(f"slide {slide_idx} [{info['category']}] {info['name']}: {info['slot_count']} slots")
    for key, slot in info["slots"].items():
        print(f"  {key:25} {slot['subtype']:10} {slot['font_pt']}pt "
              f"max{slot['max_chars']:3}ch | {slot['preview'][:30]!r}")


def main():
    slot_index = load_slot_index()
    prs = Presentation(TEMPLATE_PPTX)

    # cover
    r = fill_slide(prs, 0, {
        "title": "海光DCU性能分析报告",
        "subtitle_1": "汇报人  陆天舒      2026年5月",
    }, slot_index)
    print(f"slide 0: {r}")

    # dashboard - fill title + 4 KPI values
    r = fill_slide(prs, 7, {
        "title": "BW150大模型推理性能突破",
        "kpi_value_1": "76%",
        "kpi_value_2": "65%",
        "kpi_value_3": "92%",
        "kpi_value_4": "88%",
    }, slot_index)
    print(f"slide 7: {r}")

    # toc
    r = fill_slide(prs, 1, {
        "title": "目录 · CONTENTS",
        "toc_item_1": "BW系列性能概览\nBW150/1000/1100/100横向对比",
        "toc_item_2": "大模型推理基准测试\nLLaMA/Qwen/DeepSeek结果",
        "toc_item_3": "瓶颈分析与优化路径\n显存带宽与算力利用率",
        "toc_item_4": "下一代产品规划\nBW200预研与目标",
    }, slot_index)
    print(f"slide 1: {r}")

    # closing
    r = fill_slide(prs, 95, {
        "title": "DCU生态再加速，国产算力新篇章",
    }, slot_index)
    print(f"slide 95: {r}")

    out = os.path.join(tempfile.gettempdir(), "fill_test_v2.pptx")
    prs.save(out)
    print(f"\nsaved: {out}")


if __name__ == "__main__":
    main()
