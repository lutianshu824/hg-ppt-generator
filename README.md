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

## Reusable Layout Patterns (from 24-page production deck)

| # | Pattern | When to use | Key params |
|---|---------|------------|------------|
| 1 | Big-number metric cards | Case pages, performance | 2.97×1.42in, 21pt red bold, 9pt gray desc |
| 2 | 3-column tool cards | Comparison, 3 pillars | 4.1in columns, numbered circle + scenario cards |
| 3 | 5-column industry cards | Sector matrix, product lines | 2.32in columns, badge + pain point + solution + ISV pills |
| 4 | 6-step stepper | Process, journey | 1.92in steps, circle numbers, "›" separators |
| 5 | L1→L2→L3 ladder | Maturity, upgrade path | 2.85in levels, color gradient, "→" separators |
| 6 | Dual-band causal | Before→After, Input→Output | Upper band + lower band, red section labels |
| 7 | Bidirectional arrows | OEM⇄ISV, two-party interaction | Two boxes + dual arrows + foundation bar |
| 8 | 4-column KPI cards | Metrics overview | 2.97in cards, large red numbers |
| 9 | ISV name cloud | Partner listing | Warm-pink pills, auto-wrap, 8.6pt dark gray |
| 10 | 3-column aligned table | Resource lookup | Scene/Path/Timeline, zebra rows |

## Outline → Visual Mapping (decision tree)

```
For any content outline, extract the signature first:
  items  = how many top-level elements?
  relation = parallel? hierarchical? temporal? causal? bidirectional?
  numbers  = any hard data? (KPIs, percentages, counts)
  audience = what's the hook? (number shock / logical clarity / benefit appeal)

Then match:
  hierarchical + numbers + 4 items  →  Pyramid with gradient extension
  parallel + 3 items + amounts       →  3-column tool cards
  parallel + 5 items + ISV names     →  5-column industry cards
  temporal + 6 items + no numbers    →  6-step stepper
  upgrade + 3 items + role-based     →  L1→L2→L3 ladder
  causal + 2 items + KPIs            →  Dual-band (upper/lower)
  bidirectional + OEM context        →  Bidirectional arrows
  parallel + 4 items + percentages   →  4-column metric cards
  list + 8+ items + flat             →  ISV name cloud
  table + ≤6 rows + 3 columns        →  3-column aligned table
```

## Engineering Notes (python-pptx pitfalls)

- **Object identity**: `sh is not TITLE` fails because `.shapes` wraps new objects each access. Use `sh._element is title_el` for element-level identity comparison.
- **Orphan slide parts**: `sldIdLst.remove()` doesn't delete `slideN.xml` — causes corruption on re-save. Always clean orphans via raw zip surgery after deleting slides.
- **Layout validation**: Run programmatic bounds overlap checks after building every page. Don't trust visual rendering alone — "looks okay" often hides overlaps.
- **ISV names**: Zero tolerance for typos. OCR extraction is unreliable. Always copy-paste from authoritative source documents (1219 deck, not rendered text).

## Data Integrity Principles

- **Verify before layout**: Cross-check every number against 3 sources (1219 final deck, 50Q docx, 1118 rebate deck). Zero-match = fabricated — label or delete.
- **Honest labeling is professionalism**: 〔拟定〕〔草案〕〔网络信息〕〔待补〕— these markers let presenters speak confidently without endorsing unverified claims.
- **One verified number beats three vague claims**: "+229%" survives editing. "Significant performance improvement" gets deleted.

## License

MIT — see [LICENSE](LICENSE).

---

*Maintained as a Claude Code skill. Pattern library and mapping decision tree updated with each production project.*
