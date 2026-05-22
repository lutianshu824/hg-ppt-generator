#!/usr/bin/env python3
"""Extract layout schema from each slide in template-101.pptx."""
import json
import sys
from pptx import Presentation
from pptx.util import Emu

from paths import TEMPLATE_PPTX as PPTX, SCHEMA_JSON as OUT


def shape_info(shape, idx):
    info = {
        "idx": idx,
        "name": shape.name,
        "type": str(shape.shape_type),
        "left_in": round(Emu(shape.left or 0).inches, 2) if shape.left else 0,
        "top_in": round(Emu(shape.top or 0).inches, 2) if shape.top else 0,
        "w_in": round(Emu(shape.width or 0).inches, 2) if shape.width else 0,
        "h_in": round(Emu(shape.height or 0).inches, 2) if shape.height else 0,
    }
    if shape.has_text_frame:
        text = shape.text_frame.text.strip()
        info["has_text"] = True
        info["text_preview"] = text[:60] if text else ""
        info["text_len"] = len(text)
        # font sizes
        sizes = []
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size:
                    sizes.append(r.font.size.pt)
        if sizes:
            info["font_pt_min"] = min(sizes)
            info["font_pt_max"] = max(sizes)
    else:
        info["has_text"] = False
    return info


def main():
    prs = Presentation(PPTX)
    schemas = []
    for i, slide in enumerate(prs.slides):
        shapes = [shape_info(s, j) for j, s in enumerate(slide.shapes)]
        text_shapes = [s for s in shapes if s.get("has_text")]
        schemas.append({
            "slide_idx": i,
            "shape_count": len(shapes),
            "text_shape_count": len(text_shapes),
            "shapes": shapes,
        })
    with open(OUT, "w") as f:
        json.dump(schemas, f, ensure_ascii=False, indent=2)
    print(f"slides: {len(schemas)}")
    print(f"out: {OUT}")
    # quick stats
    print("\nfirst 5 slides preview:")
    for s in schemas[:5]:
        print(f"  slide {s['slide_idx']}: {s['shape_count']} shapes, {s['text_shape_count']} text")
        for sh in s["shapes"][:3]:
            preview = sh.get("text_preview", "")[:30]
            print(f"    - {sh['name']} ({sh['type'].split('.')[-1]}) {preview}")


if __name__ == "__main__":
    main()
