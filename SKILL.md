---
name: hg-ppt-generator
description: >-
  PPT排版、配色与自动化生成。统一管理配色、字体、排版、几何图和中文文案润色，
  并可按语义自动从 269 页模板池选页填充。
  自动触发场景：创建PPT、修改PPT、美化PPT、生成演示文稿、做一份PPT、PPT汇报、
  slides、presentation、改PPT配色、PPT换色、加一页PPT。
  所有中文文案必须先经 humanizer-zh 处理后再填入。
---

# PPT Beautify — 排版配色 + 自动套模板 + 文案润色

**深水区在 `references/`，按需读。** 本文件只放每次都要用的规则、路由与流程。

| 什么时候读 | 读哪份 |
|---|---|
| 排版 / 审美 / 字号 / 颜色 / 文案判断 | `references/01-审美与版式铁律.md` |
| 要画几何图（环、漏斗、辐射、阶梯…） | `references/02-GeoKit几何配方.md` |
| 写 python-pptx / 裸 XML / recolor | `references/03-PPTX工程踩坑.md` |
| 选模板页、查索引、理解检索打分、重建数据 | `references/04-模板池与检索.md` |
| 交付前验收、数据诚信、归档 | `references/05-交付与验收.md` |

---

## 核心规则（无例外）

### 0. Humanizer-ZH 强制前置

**所有将填入 PPT 的中文文字，必须先经 `humanizer-zh` 处理。** 适用：标题、正文、列表项、图表标签、表格内容、注释。
例外：纯数字、英文专有名词、公司名、产品型号。

```python
from humanize_helper import collect_humanize_targets, apply_humanized
targets = collect_humanize_targets(outline)          # 收集待润色字段
for t in targets:                                    # Claude 逐条调 Skill("humanizer-zh")
    t["humanized_text"] = <humanizer-zh 的结果>
outline = apply_humanized(outline, targets)
```

`auto_build` 会审计漏网的中文字段并响亮告警；`strict_humanize=True` 直接报错；确属无需润色用 `mark_humanized(outline)` 声明。

### 1. 配色

```
主色   #B01F24   标题、强调、边框、图表主系列
近黑   #262626   正文
深灰   #727272   次要文字
中灰   #B5B5B5   分隔线
浅灰   #D3D6D9   卡片/区块底色（recolor 保原稿时可用）
暖粉   #F7F2F2   新建页卡片底首选
白     #FFFFFF   页面底色
```

比例 **白 6 : 暖粉 3 : 红 1**。红只占 10–15% 视觉面积，且只用同色系**色阶**，不全铺。
**唯一红 `#B01F24`**，不得派生其他红（旧色板 `#A32D2D` 已废弃）。

### 2. 字体与字号

```
中文 微软雅黑 (Microsoft YaHei)   英文/数字 Arial
标题 24-36pt   正文 14-18pt   注释 10-12pt
```

- **默认字号下限 10pt**（含脚注、标签、图表 label/legend/axis）。
  仅两种情形可降到 8–9pt：ISV 名云类密集清单、≥5 列案例栅格——**且验收时必须逐条列明降级处**。
- **行距默认 1.25**；1.1 是溢出兜底，不是推荐值。

### 3. 红底铁律

文字所在区域视觉上是 `#B01F24` 深红底 → 文字**必须**白色。包括"文本框透明、下方衬了红块"的情况。

### 4. Final 输出必须原生可编辑

**决定输出 final 版 pptx 时，禁止把整页或任何组件栅格化成图片。**

- 几何 / 框 / 连接线 / 箭头 / 卡片 / 徽章 → 原生 shape（含 GeoKit `prstGeom`），**不是 PNG**
- 图表 → **原生 pptx chart**（`add_chart` + `CategoryChartData`），双击可改数据；禁把 matplotlib / Chart.js 截图当图贴
- 仪表盘 / 环形进度 → 原生 doughnut chart 或 blockArc shape
- 文字 → 文本框 runs；表格 → 原生 pptx table
- **仅**真实照片、外部 logo、确实无法矢量化的位图可作图片嵌入

判定：交付前用 python-pptx 打开，确认每页 shape 数 > 1 且含 GRAPHIC_FRAME / AUTO_SHAPE / TEXT_BOX，而非单个 PICTURE 铺满。预览阶段（HTML / 渲染 PNG）可栅格化。

### 5. 先预览，再出文件

改/建 PPT 先出 HTML 预览，等用户明确说「**输出 ppt**」「保存」「确定」才写最终 pptx——**模糊确认不算**。改单页只输出该单页。

---

## 子技能

### ppt-recolor — 一键换色

把任意配色 PPT（深色底白字、蓝色主调等）转成本配色规范。

```bash
python3 "$SKILL/scripts/recolor/recolor_ppt.py" input.pptx output.pptx
```

Pipeline：unpack → 去 bg → 修 clrMap → 白底 → 文字深色 → 蓝→红族映射 → 白形状 → 浅粉 → 减阴影 → pack。
**关键：保留 alpha 子节点**，否则半透明高光变实心粉块。工程细节见 `scripts/recolor/SKILL.md` 与 `references/03`。

**两条路径别混**：
- **人工做好的 deck** → 只按标准配色改颜色，最大保留"人味儿"，**不重绘、不套模板**
- **非人工稿**（外来配色 / AI 生成）→ recolor 后默认询问是否套海光模板-1；纯白底是中间步骤，不是终态

### html2pptx-page — 手搭单页（HTML 预览 → PPTX 1:1）

自动套模板不适用的密集定制页（KPI 看板、双栏对比、logo 网格、案例页）用此模式。`scripts/page_builder.py`（docstring 含完整 recipe，可直接 import）。

- 坐标铁律：`EMU = px × 9525`（1280px = 12192000），HTML px 直接当 EMU 用
- `blank_slide()` 取模板 layout 11；`P` 类基元（rect/tb/runs/para/pill/pic_cover/pic_contain）；`header()` / `red_strip()` 海光骨架；`vw(s, size)` 防药丸换行
- 图表：HTML 预览用 Chart.js；**final 用原生 pptx 图表**。matplotlib PNG（`chart_donut/chart_bars/chart_lines`）只作预览快照
- QA：`soffice --convert-to pdf` → `pdftoppm -png` → **Read PNG** 核对文字 fit
- 默认只出**单页 pptx**

---

## 自动套模板

269 页检索池（口径与索引见 `references/04-模板池与检索.md`）。

```python
import sys, os
SKILL = os.environ.get("HGPPT_SKILL", "/path/to/hg-ppt-generator")   # 换成实际目录
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from auto_layout import auto_build

outline = [
    {"request": {"category": "cover", "title_chars": 14},
     "fields": {"title": "...", "subtitle_1": "..."}},
    # request.text = 这页要讲什么，通常就是页面标题。强烈建议写。
    {"request": {"category": "framework", "text": "海光DCU技术生态架构三层图",
                 "title_chars": 18},
     "fields": {"title": "..."}},
]
auto_build(outline, "/path/to/out.pptx")
```

**`request.text` 不是可选装饰。** 不写 text 只有结构信号，分不出架构图和漏斗图（framework 75 个候选，最高分 22 页并列，实际按索引序号蒙）。写了之后 top1 准确率 70% → 85%。

**语义权重 45 < 结构精确匹配 50**——语义用来打破结构平局，不允许推翻结构。要 6 项就该给 6 项版式。

```
outline → [humanizer-zh 预处理] → pick_template（结构 + 语义）
       → fill_slide（按语义 key + 自动缩字号）→ extract_subset → output.pptx
```

检索质量评测（改 `score()` 前后必跑）：`python3 autoresearch-pick/run_eval.py`，基线 **top1 85% / top3 95% / 垃圾页 0% / 平局 30%**。

---

## 提纲 → 视觉结构

**第一步：提取内容签名。** 数四样：`items`（顶层元素几个）、`relation`（并列/递进/时序/因果/交互）、`numbers`（有无硬数据）、`audience`（钩子是什么）。

**第二步：签名 → 布局。**

| 签名 | 布局 | 关键参数 |
|---|---|---|
| 层级递进 + 有数字 + items=4 | 金字塔 + 晕染延长 | 4 级色阶 |
| 并列对比 + items=3 + 有金额 | 三列工具卡 | 每列 4.1in |
| 并列 + items=5 + 有 ISV 名 | 五列赛道卡 | 每列 2.32in |
| 时序流程 + items=6 | 六步 stepper | 每步 1.92in |
| 升级阶段 + items=3 | L1→L2→L3 升级梯 | 每级 2.85in |
| 因果/前后 + items=2 + 有 KPI | 上下两带 | 红条章节标签分隔 |
| 并列 + items=4 + 有 % | 四列指标卡 | 2.97in |
| 条目列表 + items>8 | 名云（药丸自动换行） | 暖粉 pill |
| 循环/闭环 + items=4~8 + 中心概念 | 甜甜圈环 → `kit.donut()` | N×(360/N)° |
| 辐射 + 1 中心 + items=4~8 | 中心辐射 → `kit.hub()` | 同心圆 + 双列卡 |
| 漏斗 + 转化递减 + items=3~5 | 垂直漏斗 → `kit.funnel()` | 逐层收窄 |
| 半圆扇区 + items=6~8 | sunburst → `kit.sunburst()` | 180°/N |
| 层级堆叠 + items=3~4 | 堆叠圆柱 → `kit.cylinder_stack()` | 层间贯穿箭头 |
| 收窄筛选 + items=3 | 倒金字塔 → `kit.pyramid_inverted()` | 上宽下窄 |
| 时间轴 + items=5 + 递进上升 | 对角阶梯 → `kit.ladder()` | 节点 −13.9° 线 |
| 历程/里程碑 + 高潮叙事 | 分层山峰 → `kit.mountain()` | 满宽三角 |

> **⚠ 均分是默认陷阱。** 上表里凡"N 列卡片"型布局，**只在条目同质且穷举性质时才用等宽**。内容有主次就按真实权重分配面积（如 60/20/20），否则一眼机器味。详见 `references/01` §1。

**第三步：识别后先跑路由，别直接画。**

```python
from ppt_geometry import route_geometry
rt = route_geometry(page_text, items=N)
# 'template' → 模板有该原型（rt['candidates']），pick+fill 精修（首选）
# 'geokit'   → 模板无此原型，kit.<fn>() 程序生成（兜底）
# 'model'    → 信号不足，回到上表人工判断
```

**铁律：framework 模板页本身就有几何排版（83 页），模板优先，GeoKit 只兜底。禁用 table / 色块硬凑几何图。**

**第四步：按内容密度调变体。** 文字短（<15 字/条）卡片紧凑 0.92in / 10pt；中（15–30 字）1.30in / 9pt；长（>30 字）拆两行或 8.5pt 且行距压到 1.0（此时属"降级"，要记录）。

**第五步：验证。** bounds 交叉检查 + 居中检查 + 字号降级清单，见 `references/05`。

---

## 工作流

1. **内容准备**：定结构 → 写每页中文草稿 → **逐页过 humanizer-zh** → 确认文案
2. **选页**：按内容类型检索模板（数据 → 看板，流程 → 时间线，战略 → 架构图）；同类内容用同类布局；**组合时优先复用模板里人工做好的页面，而不是自己重画卡片**
   - 参考用户给的人工定稿 deck 时：**板式可取，颜色不可取**——颜色一律按标准色板重定（见 `references/01` §12）
3. **配色**：新建走 html2pptx 流程（HTML 里直接用标准色值）；改现有走 recolor 流程
4. **验收**：过 `references/05` 的清单，含真 PowerPoint 打开验收

## 工程纪律

- `scripts/paths.py` 是**唯一路径源**，禁止在别处硬编码模板/数据路径
- 运行时要读的文件都必须被 git 跟踪；读不到时**必须响亮告警**，不静默降级
- 改完自检：`python3 scripts/test_merge.py`（应 `6/6 passed`）+ `python3 autoresearch-pick/run_eval.py`（应匹配基线）
