# hg-ppt-generator

**海光 PPT 排版配色美化引擎** — Claude Code skill for HYGON-branded presentation automation.

自动配色 · 模板匹配 · 图形化排版 · 中文文案润色 · 数据诚信标注

## What this does

Given a content outline (or an existing PPTX), this skill:

1. **Applies HYGON standard color palette** — `#B01F24` red family + warm-pink `#F7F2F2` cards + `#FFFFFF` base
2. **Humanizes Chinese copy** — all text routed through humanizer-zh before placement (removes AI-speak: stiff parallelism, template tone, excessive pleasantries)
3. **Matches content to layouts** — 287-page template pool (standard template-101 = 191 pages: DNAPPT 101 + 曙光智算 90; business template-096 = 96 pages) with semantic slot indexing. The retrieval pool is 269 pages: 287 minus 18 mis-tagged slides listed in `data/pool_exclusions.json`
4. **Converts outlines to graphical interfaces** — 10 reusable layout patterns (pyramid, 3-column cards, 5-column industry cards, 6-step stepper, L1→L2→L3 ladder, dual-band causal, bidirectional arrows, 4-column metric cards, ISV name clouds, 3-column aligned tables)
5. **Validates layout correctness** — programmatic bounds overlap detection, right-edge alignment, font/line-height lower bounds
6. **Labels data honestly** — 〔拟定〕for unverified figures, 〔草案〕for policy drafts, 〔网络信息〕for web-sourced claims, 〔待补〕for team-pending items

## Color System

| Role | Hex | Name |
|------|-----|------|
| Primary | `#B01F24` | Bright White red — titles, accents, chart series |
| Deep Black | `#262626` | Body text |
| CoolGray1 | `#727272` | Secondary text, captions |
| CoolGray2 | `#B5B5B5` | Dividers, muted elements |
| Warm Pink | `#F7F2F2` | Card backgrounds (NOT gray — gray cards feel dead) |
| White | `#FFFFFF` | Page background |

**Ratio**: White 60% : Warm Pink 30% : Red 10%

**Red-on-red rule**: Any text over a `#B01F24` background must be `#FFFFFF` white. Enforced programmatically.

## Project Structure

```
hg-ppt-generator/
├── SKILL.md                  # Full skill documentation
├── README.md                 # This file
├── INSTALL.md                # Installation & data rebuild
├── QUICKSTART.md             # 5-minute quick start
├── requirements.txt          # Python dependencies
├── LICENSE                   # MIT
├── assets/                   # HYGON logos
│   └── icons/                # 324 vector icons, read at runtime by ppt_geometry.py
├── templates/                # Template PPTX files (191+96 pages)
├── data/                     # Semantic indexes, slot maps, catalogs
├── scripts/
│   ├── auto_layout.py        # End-to-end: outline → PPTX
│   ├── fill_template.py      # Fill template by semantic slot key
│   ├── pick_template.py      # Template retrieval by category
│   ├── extract_subset.py     # Extract slide subset from deck
│   ├── page_builder.py       # Manual single-page builder (HTML→PPTX mirror)
│   ├── humanize_helper.py    # Humanizer-zh integration hooks
│   ├── recolor/              # PPT color remapping (blue→red, etc.)
│   │   ├── recolor_ppt.py
│   │   ├── color_map.py
│   │   └── normalize_colors.py
│   └── ...                   # Schema extraction, merging, indexing
└── autoresearch-pick/        # Retrieval-quality eval harness (run_eval.py, 20 cases)
```

## Quick Start

Unpack or clone this repo anywhere you like — every script resolves its own paths
from its install location (`scripts/paths.py`), so no fixed directory is assumed.
Point `SKILL` at that directory first:

```bash
SKILL=/path/to/hg-ppt-generator      # 换成你实际放 skill 的目录
```

```python
import sys, os

SKILL = os.environ.get("SKILL", "/path/to/hg-ppt-generator")   # 与上面的 SKILL 一致
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from auto_layout import auto_build

outline = [
    {"request": {"category": "cover", "title_chars": 14},
     "fields": {"title": "年度生态汇报", "subtitle_1": "海光信息"}},
    {"request": {"category": "dashboard", "kpi_count": 4},
     "fields": {"title": "核心指标", "kpi_value_1": "600+", ...}},
]
auto_build(outline, "output.pptx")
```

See `QUICKSTART.md` for full walkthrough.

## Where the rules live

The skill uses progressive disclosure: `SKILL.md` carries the rules, routing and
workflow that apply to every deck, and the depth sits in `references/`, read only
when the task needs it.

| Topic | File |
|---|---|
| Layout, typography, colour, copy — including "don't default to equal-width cards" | `references/01-审美与版式铁律.md` |
| Parametric geometry (donut / funnel / hub / ladder / mountain …) | `references/02-GeoKit几何配方.md` |
| python-pptx and raw-XML pitfalls, recolor internals | `references/03-PPTX工程踩坑.md` |
| Template pool, index spaces, retrieval scoring, rebuilding the index | `references/04-模板池与检索.md` |
| Delivery workflow, review checklist, data integrity, archiving | `references/05-交付与验收.md` |

Two rules are worth knowing before anything else:

1. **Do not default to equal-width cards.** When the content has real weight, give
   each part area in proportion — 60/20/20 beats four identical quarters. Equal
   widths are for homogeneous enumerations (model lists, parameter dictionaries),
   not for whatever happens to come in fours.
2. **For a deck handed to you as reference: the layout is trustworthy, the colours
   are not.** Re-derive colours from the palette. A colour recipe lifted out of a
   source deck is history, not a standard.

The reusable layout patterns, the outline→visual mapping table, the pptx pitfalls
and the data-integrity rules previously summarised here now live in the reference
files above, so there is exactly one copy of each.

## License

MIT — see [LICENSE](LICENSE).

---

*Maintained as a Claude Code skill. Pattern library and mapping decision tree updated with each production project.*
