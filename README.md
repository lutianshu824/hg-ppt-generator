# hg-ppt-generator

**海光 PPT 排版配色美化引擎** — Claude Code skill for HYGON-branded presentation automation.

自动配色 · 参考卡库 · GeoKit 几何构图 · 中文文案润色

## What this does

Given a content outline (or an existing PPTX), this skill:

1. **Applies HYGON standard color palette** — `#B01F24` red family + warm-pink `#F7F2F2` cards + `#FFFFFF` base
2. **Humanizes Chinese copy** — all text routed through humanizer-zh before placement (removes AI-speak: stiff parallelism, template tone, excessive pleasantries)
3. **Uses reference decks as a design gallery** — browse original slides for composition ideas and reuse the corresponding GeoKit recipe.
4. **Builds native PowerPoint pages** — GeoKit composes editable shapes, connectors and tables from a structured outline. Use the page builder for bespoke slides.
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
├── INSTALL.md                # Installation & verification
├── QUICKSTART.md             # 5-minute quick start
├── requirements.txt          # Python dependencies
├── LICENSE                   # MIT
├── assets/                   # HYGON logos
│   └── icons/                # PNG icons, read by ppt_geometry.py
├── templates/                # Reference decks and HYGON masters
├── data/                     # Reference deck indexes
├── scripts/
│   ├── auto_layout.py        # GeoKit outline → PPTX
│   ├── geometry_page.py      # Complete GeoKit pages
│   ├── ppt_geometry.py       # Shapes, connectors and icons
│   ├── page_builder.py       # Manual single-page builder (HTML→PPTX mirror)
│   ├── humanize_helper.py    # Humanizer-zh integration hooks
│   └── recolor/              # PPT color remapping
└── references/               # Design recipes and QA
```

## Quick Start

Unpack or clone this repo anywhere you like — every script resolves its own paths
from its install location (`scripts/paths.py`), so no fixed directory is assumed.
See [QUICKSTART.md](QUICKSTART.md) to generate a GeoKit example.

## Where the rules live

The skill uses progressive disclosure: `SKILL.md` carries the rules, routing and
workflow that apply to every deck, and the depth sits in `references/`, read only
when the task needs it.

| Topic | File |
|---|---|
| Layout, typography, colour, copy — including "don't default to equal-width cards" | `references/01-审美与版式铁律.md` |
| Parametric geometry (donut / funnel / hub / ladder / mountain …) | `references/02-GeoKit几何配方.md` |
| python-pptx and raw-XML pitfalls, recolor internals | `references/03-PPTX工程踩坑.md` |
| Reference decks, source pages and reusable layout recipes | `references/04-模板池与检索.md` |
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

## 设计系统

页面视觉由三个模块决定：`scripts/design_tokens.py`（色阶、线宽、圆角、间距、网格、字号）、`scripts/vector_icons.py`（34 个原生矢量图标）、`scripts/qa_vector.py`（逐页机检）。改动请改这三处，不要改绘图代码里的字面量。
