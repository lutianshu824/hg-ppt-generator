---
name: hg-ppt-generator
description: >-
  PPT排版与配色美化。统一管理所有PPT的配色、字体、排版和中文文案润色。
  自动触发场景：创建PPT、修改PPT、美化PPT、生成演示文稿、做一份PPT、PPT汇报、slides、presentation。
  包含 humanizer-zh 中文文案润色能力——所有PPT中文文字必须先经 humanizer-zh 处理后再填入。
---

# PPT Beautify — 排版配色美化 + 中文文案润色

## 核心规则（必须遵守，无例外）

### 0. Humanizer-ZH 强制前置

**所有将填入PPT的中文文字，必须先经过 humanizer-zh 技能处理。**

执行方式：对每段中文文案调用 `Skill` 工具，skill 参数为 `humanizer-zh`，将待润色的中文文案作为 args 传入。处理完成后再将结果填入PPT。

此规则适用于：
- 标题文字
- 正文段落
- 列表项
- 图表标签
- 表格内容
- 注释和脚注

**例外**: 纯数字、英文专有名词、公司名称、产品型号不经过 humanizer-zh。

### 1. 标准配色方案

```
主色:     #B01F24  rgb(176,31,36)   — Bright White，标题、强调、边框、装饰、图表主系列
近黑:     #262626  rgb(38,38,38)    — Deep Black，正文文字
深灰:     #727272  rgb(114,114,114) — CoolGray1，次要文字、辅助信息
中灰:     #B5B5B5  rgb(181,181,181) — CoolGray2，分隔线、弱化元素
浅灰:     #D3D6D9  rgb(211,214,217) — CoolGray3，卡片/区块底色
白色:     #FFFFFF  rgb(255,255,255) — 页面底色
```

### 2. 字体规则

```
中文: 微软雅黑 (Microsoft YaHei)
英文/数字: Arial
标题字号: 24-36pt
正文: 14-18pt
注释: 10-12pt
行高: 默认 1.2x
```

**强制下限**：
- 任何文字最小字号 ≥ 8pt（fill_template / extract_subset 自动 clamp）
- 任何段落行间距 ≥ 1.1x（XML 级 `<a:lnSpc><a:spcPct val>=110000/></a:lnSpc>` 强制注入/抬升）

### 2.1 灰色克制规则

可视化设计中**少用灰色填充**。原则：
- 大面积底色 → 白色 (#FFFFFF) 或透明 (noFill)
- 分隔线/弱化文字 → 保留灰色
- build_deck 默认 `whiten_greys=True`，自动把 D3D6D9 / EFEFEF 等浅灰色 SOLID 填充改为白色

### 2.2 Logo 移除规则

build_deck 默认 `strip_logo=True`，自动移除右上角的 DNAPPT/THINKERGEEK logo（位置签名：x_ratio 0.78–0.88, y_ratio < 0.10, w 1.8–2.6in, h 0.30–0.60in）。模板生成的所有 PPT 不应保留此 logo。

### 3. 红底铁律

文字所在区域如果视觉上以 `#B01F24` 深红色为背景，文字必须使用 `#FFFFFF`（白色）。包括两种情况：

- **直接红底**: 文本框自身 `background: #B01F24`
- **衬底红块**: 文本框填充透明，但其下方衬有 `#B01F24` 色块（矩形、形状等）

判断标准：最终视觉呈现上，文字背后是深红色 → 文字白色。对比度不足会导致无法阅读。

### 4. 配色比例

白:暖粉:红 ≈ 6:3:1。主色 `#B01F24` 用于 10-15% 视觉面积（标题标签、数字指标、分隔条）。
大面积纯白 `#FFFFFF` 留白。卡片/区块底色使用暖粉 `#F7F2F2`（不是灰色 `#D3D6D9`——灰色卡片显闷，暖粉让页面透气）。
灰度文字占 30% 用于次要信息。

### 5. Final PPT 输出必须可编辑（无例外）

**决定输出 final 版 pptx 时，所有元素必须为原生可编辑对象，禁止把整页或任何组件栅格化成图片。**

- 几何图形 / 框 / 连接线 / 箭头 / 卡片 / 徽章 → 原生 shape（rounded rect、connector、freeform、GeoKit `prstGeom`），**不是 PNG**。
- 图表 → **原生 pptx 图表**（python-pptx `add_chart` + `CategoryChartData` + `XL_CHART_TYPE`，或 PptxGenJS 原生 chart），双击可编辑数据；**禁止把 matplotlib / Chart.js 截图当图片贴**。
- 仪表盘 / 环形进度 → 原生 doughnut chart 或 blockArc shape（见 `_set_blockarc`）。
- 文字 → 文本框 runs，不是图片。
- 表格 → 原生 pptx table。
- **仅**真实照片、外部 logo、确实无法矢量化的位图可作为图片嵌入。
- 全页满版 PNG（每页一张图）= 非可编辑 = **不接受为 final**。预览阶段（HTML / 渲染 PNG）可栅格化，final 必须逐元素原生。

判定：交付前用 python-pptx 打开，确认每页 shape 数 > 1 且含 GRAPHIC_FRAME(chart/table) / AUTO_SHAPE / TEXT_BOX，而非单个 PICTURE 铺满。

## 子技能

### ppt-recolor — 一键换色

将任意配色 PPT（含深色底+白字、蓝色主调等）转换为本配色规则。

**触发**: "把这个PPT改成标准配色"/"蓝色模板换成红色"/"深色底改白底"/"删除背景图改纯白"

**位置**: `scripts/recolor/`
- `recolor_ppt.py` — Pipeline (unpack→去bg→修clrMap→白底→文字深色→蓝→红族映射→白形状→浅粉→减阴影→pack)
- `SKILL.md` — 完整文档+工程要点（**关键：保留 alpha 子节点**，否则半透明高光变实心粉块）

**用法**:
```bash
python ~/.claude/skills/hg-ppt-generator/scripts/recolor/recolor_ppt.py input.pptx output.pptx
```

**工作流**: 生成预览→HTML 给用户确认→等"输出ppt"指令→才覆盖（遵循 `feedback_ppt_output_workflow.md`）。

### html2pptx-page — 手搭单页（HTML预览→PPTX 1:1）

自动套模板（auto_layout/fill_template）不适用的密集定制页（KPI看板、双栏对比、logo网格、案例页）用此模式：**先出 1280×720 HTML 预览给用户确认，再用 python-pptx 像素级镜像到海光灰底模板**。

**位置**: `scripts/page_builder.py`（可直接 import，docstring 含完整 recipe）
- 坐标铁律：`EMU = px * 9525`（96dpi；1280px=12192000 / 720px=6858000），HTML px 直接当 EMU 坐标，无需换算。
- `blank_slide()` 清模板取 layout 11(`2_自定义版式`)；`P` 类(rect/tb/runs/para/pill/pic_cover/pic_contain)；`header()`/`red_strip()` 海光骨架；`vw(s,size)` size-aware 文字宽度估算（防药丸/badge 换行——本次踩坑点）。
- 图表：HTML 预览用 Chart.js；**final PPTX 用原生 pptx 图表**（python-pptx `add_chart`，可编辑数据）——见规则 5。matplotlib PNG（`chart_donut`/`chart_bars`/`chart_lines`）仅用于 HTML 预览快照或原生确实无法表达时；final 不接受截图贴图。
- `extract_assets()` 从源 deck 抽 logo/图复用（`image.blob`，cover/contain 适配）。
- QA：`soffice --headless --convert-to pdf` → `pdftoppm -png` → Read PNG 裁剪验证文字 fit。
- 数据诚实（-7.1% 不写"持平"）；CJK 文案先过 humanizer-zh；默认只出**单页 pptx** 不并大 deck（除非用户要）。

## 自动套用流程（推荐）

skill自带287页模板的语义索引（通用 template-101 共191页 = 101页DNAPPT[idx 0-100] + 90页曙光智算[idx 101-190]；
商务 template-096 共96页[merged idx 191-286]），可按需自动选模板+填充。

### 数据资产

```
data/                        （运行时只读；★=运行时真正加载的）
  manual_index.md            Obsidian手工分类（标注191页中的185页）
  business_report_index.md   商务模板分类索引（96页）
  business_report_catalog.json 商务模板页面目录
★ slot_index.json            通用模板语义key索引（191条，idx 0-190）
★ business_slot_index.json   商务模板语义key索引（96条，idx 0-95）
★ slot_index_merged.json     合并池（287条 = 191 + 96，商务偏移+191）
★ framework_archetype.json   framework页几何原型标签（83条，供 route_geometry）
  ── 以下为构建中间产物，.gitignore 排除、不随包分发、运行时不读 ──
  templates_schema.json      原始shape数据
  templates_classified.json  分类后(content/decoration/picture)
  templates_core_slots.json  核心槽
  templates_tagged.json      12类别标签
templates/
  template-101.pptx          通用母版 191页（20.1MB，图片重：833张位图）
  template-096.pptx          商务述职母版 96页（2.1MB，近乎纯矢量：1420 freeform）
  海光模板-灰色背景.pptx      海光标准灰底（page_builder / geometry_page 的底板）
  海光模板-蓝色背景.pptx      海光标准蓝底（20.4MB）
scripts/
  paths.py                   路径常量（唯一路径源，禁止在别处硬编码模板路径）
  ── 离线索引构建管线（一次性，重建数据才跑）──
  extract_schema.py          schema抽取
  classify_slots.py          槽位分类
  merge_core_slots.py        核心槽合并
  tag_templates.py           A+B标签
  build_slot_index.py        语义索引
  integrate_business.py      商务模板索引构建+并入合并池
  ── 运行时：自动套用主链路 ──
  pick_template.py           模板检索器（按 category 过滤 + score 排序）
  fill_template.py           填充器（按语义key，保留原格式+超长自动缩字号）
  extract_subset.py          子集导出器 + build_deck（跨模板 OOXML 合并）
  auto_layout.py             端到端入口 auto_build()
  ── 运行时：旁路（不走模板检索）──
  ppt_geometry.py            GeoKit 参数化几何 + route_geometry 三态路由
  geometry_page.py           GeoKit 兜底整页生成
  page_builder.py            手搭单页（HTML预览→1:1镜像）
  recolor/                   一键换色子技能
  ── 质控 ──
  humanize_helper.py         humanizer-zh 润色审计（缺漏则告警/报错）
  test_merge.py              build_deck 合并不变量测试（6例，无需pytest）
```

### 语义标签分类

`pick_template` 按 `request.category` 精确匹配 slide 的 `category` 字段，无内置类表 —— 下列任一类均可检索。

**通用12类**（标准模板 template-101 + 商务模板共用）：
cover, toc, dashboard, framework, timeline, text_list, multi_column, chart_heavy, chart_text, team, comparison, closing

**商务模板专属4类**（仅 template-096，merged 索引 idx 191+）：
- `plan` — 计划/规划页（年度计划、工作部署）
- `flow` — 流程图（步骤、工作流程）
- `growth` — 成长/业绩增长页
- `improvement` — 不足与改进页（问题分析、对标）

`content` — 兜底类：未匹配上述结构模式的通用内容页（商务模板 7 页）。

⚠️ 商务4类与 `content` 在标准模板中无对应 slide；请求这些 category 只会命中商务池。

### 语义槽key约定

- `title` — 主标题（每页唯一）
- `subtitle_N` — 副标题
- `kpi_value_N` — KPI数字（dashboard类）
- `toc_item_N` — 目录条目（toc类）
- `timeline_label_N_M` — 时间线标签（N=组号, M=组内序号）
- `body_N`, `caption_N`, `label_N` — 通用按subtype编号

按语义key填充，无需查shape_idx。

### 调用方式

`~/.claude/skills/hg-ppt-generator` 是默认安装位置。装到别处就改这一行——
**skill 内部不含任何写死的绝对路径**，全部经 `scripts/paths.py` 相对 `__file__` 解析，
换目录、换用户、换机器都不用改代码。

```python
import sys, os
SKILL = os.path.expanduser("~/.claude/skills/hg-ppt-generator")  # ← 按实际安装路径改
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from auto_layout import auto_build

outline = [
    {
        "request": {"category": "cover", "title_chars": 14},
        "fields": {"title": "...", "subtitle_1": "..."},
    },
    {
        # text = 这页要讲什么。强烈建议写，通常就是页面标题。
        "request": {"category": "framework", "text": "海光DCU技术生态架构三层图",
                    "title_chars": 18},
        "fields": {"title": "..."},
    },
    {
        "request": {"category": "dashboard", "text": "年度业绩数据看板",
                    "kpi_count": 4, "title_chars": 16},
        "fields": {"title": "...", "kpi_value_1": "76%", ...},
    },
    ...
]
auto_build(outline, "/path/to/output.pptx")
```

**`request.text` 不是可选装饰，是检索准确率的主要来源。**

不写 text 时检索只有结构信号（类别、标题字数、KPI/条目个数），分不出架构图和漏斗图。
framework 有 75 个候选却只能压进 12% 的分数档位，最高分 22 页并列，实际是按索引序号蒙。
写了 text 之后判别力翻倍（framework 12%→24%，timeline 48%→67%），top1 准确率 70%→85%。

权重设计：语义满分 45 < 结构精确匹配 50。要 6 项就该给 6 项版式，哪怕另一页主题更贴——
**语义用来打破结构平局，不允许推翻结构。**

### Pipeline

```
outline → [humanizer-zh预处理(中文字段)]
       → pick_template (结构打分 + request.text 语义打分)
       → fill_slide (按语义key填+自动缩字号)
       → extract_subset (按plan顺序裁剪)
       → output.pptx
```

### 检索质量与评测

- **候选池 269 页**（287 减去 18 页错分页，见 `data/pool_exclusions.json`）。
  那 18 页有合法 category 标签但版式完全不对——`closing` 里的绿色图标网格（95-100，
  `name` 还写着"结束语"）、`framework` 里的图标库（183-190）、空白封面（101/102）等。
  渲染全部 287 页目视核对得出，用名单而非规则：python-pptx 只数顶层 shape，
  group 内容看不见，结构启发式会误伤真页面。
- **只能有一个池加载器**。`auto_layout.load_all_slides()` 直接调 `pick_template.load_slides()`。
  历史上两边各读一次 merged 索引，结果一边过滤了错分页、一边没有，
  auto_build 一直在选那张图标网格当结束页。
- **评测**：`autoresearch-pick/run_eval.py` 跑 20 个用例并对照 `ground_truth.json` 打分，
  输出 top1 / top3 / 垃圾页率 / top1平局率。ground_truth 由渲染后目视标注，
  刻意不使用 name / preview 文本——那是语义打分的输入，用它标注会变成循环论证。
  **改 `score()` 前后都要跑这个，否则无法区分改进和回归。**
  当前基线：top1 85% · top3 95% · 垃圾页 0% · 平局 30%。

### Humanizer-ZH 集成

auto_layout 不能直接调 humanizer-zh skill（skill不是Python库）。中文文案润色由调用方Claude完成：

```python
from humanize_helper import collect_humanize_targets, apply_humanized

# 1. 收集需润色的中文字段
targets = collect_humanize_targets(outline)
# targets = [{"page":0, "slot":"title", "line":0, "text":"..."}, ...]

# 2. Claude session 对每条调 Skill("humanizer-zh", text)
#    把结果写回 t["humanized_text"]
for t in targets:
    # Claude: result = Skill(skill="humanizer-zh", args=t["text"])
    t["humanized_text"] = result

# 3. 应用润色结果到 outline
outline = apply_humanized(outline, targets)

# 4. 走自动套用
auto_build(outline, output_path)
```

`needs_humanize()` 自动跳过：纯数字/百分比、英文、产品代号(BW150)、日期范围。

**强制审计**：`auto_build` 在构建前调 `humanization_gaps(outline)`，列出未经 `apply_humanized` 标记的中文字段。

- 默认：打印醒目 WARNING（逐条列出漏掉的 page/slot），构建继续。
- `auto_build(outline, path, strict_humanize=True)`：有遗漏直接 `raise RuntimeError`。
- `mark_humanized(outline)`：中文确属无需润色（或已离线处理）时显式声明，跳过审计。

审计无法自动调 humanizer-zh（skill 非 Python 库），但把"静默漏掉"变成"响亮报错"。

### 重建数据（罕用）

模板或索引变更后的重建命令见 `INSTALL.md` 「重建数据」节（标准模板 5 步 + 商务模板 `integrate_business.py`）。

## 工作流程（手工/混合）

### 第一步：内容准备 + Humanizer

1. 确定PPT结构和每页内容要点
2. 写出每页的中文文案草稿
3. **逐页调用 humanizer-zh** 润色所有中文文案
4. 确认润色后的文案无误

### 第二步：选择模板和布局

**优先参考模板库图形可视化表达。** 拿到 PPT 提纲后，先到模板库（template-101 191页 / template-096 96页，合并池共287页）搜索对应内容类型的图形化布局，套用模板的版式骨架，再填入本 deck 内容。

**把提纲转化为图形化界面。** 目标不是"把字排整齐"，而是把文字逻辑翻译成视觉结构：
- 四层分级 → 金字塔
- 三类工具 → 三列对比卡
- 五个赛道 → 五列行业卡
- 六步流程 → stepper 条
- 投入→收获 → 上下两带因果
- OEM⇄ISV → 双向箭头交互图

**检索路径**：
- 参考 Obsidian 知识库 `ppt模板素材库/` 中的分类和 `07-PPT生成使用指南.md`（常用幻灯片索引速查表）
- 根据内容类型选择对应模板类型（数据→数据看板、流程→时间线、战略→模型架构）
- 组合时保持风格统一（同类内容用同类布局）

### 提纲→视觉结构映射规则

拿到一段内容提纲后，不等排版——先**提取内容签名**，再匹配布局模式。

**第一步：提取内容签名。** 数四样东西：
```
items     = 顶层元素有几个？(2/3/4/5/6/7+)
relation  = 元素之间的关系？(并列 / 层级递进 / 时序 / 因果 / 交互)
numbers   = 是否有硬数据？(KPI数字 / 百分比 / 金额 / 家数)
audience  = 这页的"钩子"是什么？(数字震撼 / 逻辑清晰 / 利益打动)
```

**第二步：签名→布局决策树。**

| 签名特征 | 布局模式 | 关键参数 |
|---------|---------|---------|
| 层级递进 + 有数字 + items=4 | **金字塔 + 晕染延长** | 4级色阶，每级右延放权益 |
| 并列对比 + items=3 + 有金额 | **三列工具卡** | 每列 4.1in，编号圆+场景卡+配比badge |
| 并列对比 + items=5 + 有ISV名 | **五列赛道卡** | 每列 2.32in，圆形badge+痛点+方案+ISV药丸 |
| 时序流程 + items=6 + 无数字 | **六步 stepper** | 每步 1.92in，圆编号+标题+描述，"›"分隔 |
| 升级阶段 + items=3 + 有角色 | **L1→L2→L3 升级梯** | 每级 2.85in，色阶header，"→"分隔 |
| 因果/前后 + items=2 + 有KPI | **上下两带** | 上带→下带，红条章节标签分隔 |
| 双向交互 + items=2角色 + OEM场景 | **双向箭头图** | 两框+双箭头+底座条 |
| 并列 + items=4 + 有%数字 | **四列指标卡** | 2.97in宽，大红数字+ISV名+描述 |
| 条目列表 + items>8 + 无层级 | **ISV名云** | 暖粉药丸自动换行 |
| 表格 + items≤6 + 三列 | **三列对齐表** | 场景/路径/时效，斑马行 |
| 循环/闭环 + items=4~8 + 中心概念 | **甜甜圈环** → `kit.donut()` | N×(360/N)°，中心同心三层 |
| 辐射 + 1中心 + items=4~8环绕 | **中心辐射hub** → `kit.hub()` | 同心圆+双列卡+红点连接 |
| 时序漏斗 + 转化率递减 + items=3~5 | **垂直漏斗** → `kit.funnel()` | 逐层收窄，右侧标转化率 |
| 半圆扇区 + items=6~8 + 双层标签 | **半圆sunburst** → `kit.sunburst()` | 180°/N扇，外标题内图标 |
| 层级堆叠 + items=3~4 + 体量感 | **堆叠圆柱** → `kit.cylinder_stack()` | rect+扁椭圆盖，层间贯穿箭头 |
| 收窄筛选 + items=3 + 占比 | **倒金字塔** → `kit.pyramid_inverted()` | 上宽下窄3层 |
| 时间轴 + items=5 + 递进上升 | **对角阶梯** → `kit.ladder()` | 节点−13.9°线，步距234/降58 |
| 历程/里程碑 + 高潮叙事 | **分层山峰** → `kit.mountain()` | 满宽三角，里程碑沿坡锯齿 |

> ↑ 上表是**原型识别**。识别后**先跑 `route_geometry()`**（见下文「文本→几何 自动路由」）：
> 有匹配 framework 模板 → 用模板(精修,首选)；无 → `kit.<fn>()` 矢量兜底。**禁用 table/色块凑几何图**。

**第三步：根据参数调变体。** 同一布局模式，按内容密度调间距和字号：
- 文字短（<15字/条）→ 卡片紧凑 0.92in 高, 10pt
- 文字中（15-30字）→ 1.30in 高, 9pt
- 文字长（>30字）→ 拆两行或降字号至 8.5pt，行距压到 1.0

**第四步：验证视觉正确性。** 布局完成后跑 bounds 交叉检查（§B），确认：
- 信息层级：数字最大 > 标题 > 描述 > 注释
- 视觉流向：左→右 / 上→下 符合叙事逻辑
- 密度：页面无大面积空白、无文字溢出重叠

> 此决策树随每次项目积累新映射关系持续细化。新发现的签名→布局组合回写到上表。

### 第三步：应用配色

- 新建PPT：用 html2pptx 流程，HTML中直接使用标准色值
- 修改现有PPT：用 ooxml 流程，替换 theme1.xml 颜色方案
- 从模板生成：使用已改好的 `template-101.pptx`

### 第四步：排版检查清单

- [ ] 所有中文文案已经 humanizer-zh 处理
- [ ] 标题使用 `#B01F24` 主色
- [ ] 正文使用 `#262626` 近黑色
- [ ] 红底元素文字为白色
- [ ] 字体为微软雅黑/Arial
- [ ] 卡片底色使用 `#F7F2F2`（暖粉）或白色，不用灰色
- [ ] 分隔线使用 `#B5B5B5`
- [ ] 图表主系列用 `#B01F24`，辅助系列用灰度
- [ ] 没有使用原模板的 `#B51D25` 或其他非标准红色

## 几何组件库 (`scripts/ppt_geometry.py`)

参数化矢量几何生成器。源自 DNAPPT 101 页逐 shape 拆解 + 解析推导 + **渲染验证**
（详 Obsidian `ppt模板素材库/09-13`）。可视卡库见 **claude.ai/design 项目 `ppt-geometry-kit`**（肉眼选型）。

**何时用**：决策树命中循环/辐射/漏斗/扇区/堆叠/金字塔/阶梯/山峰 → 调本模块出**矢量 prstGeom**，
**禁止**用 table/色块/文本框拼几何图。

**调用**：
```python
import sys; sys.path.insert(0, "<skill>/scripts")
from ppt_geometry import GeoKit
kit = GeoKit()                      # 默认主色 #B01F24(海光); 传 primary="A32D2D" 用 DNAPPT 红
kit.donut(slide, cx=640, cy=400, outer_r=170, n=6)      # 甜甜圈环 ✅验证
kit.sunburst(slide, cx=640, cy=600, r=300, n=8)         # 半圆扇区 ✅验证
kit.funnel(slide, cx=300, top_y=120, n=4)               # 垂直漏斗 ✅验证
kit.cylinder_stack(slide, cx=640, top_y=120, n=3)       # 堆叠圆柱 ✅
kit.hub(slide, cx=640, cy=360)                          # 中心辐射 ✅
kit.pyramid_inverted(slide, cx=640, top_y=150, n=3)     # 倒金字塔 ✅
kit.mountain(slide); kit.ladder(slide)                  # 山峰/对角阶梯 ✅
```
坐标 px（1280×720 基准，内部 ×9525 转 EMU）。颜色默认走标准色，可传 `colors=[...]` 覆盖。

### 文本→几何 自动路由（**模板优先 / GeoKit 兜底 / 模糊交模型**）
⚠ **铁律：framework 模板页本身就有几何排版（83 页，09-13 拆的就是它们）。优先用模板，GeoKit 只兜底。**
建页前跑 `route_geometry`，三种返回：
```python
from ppt_geometry import route_geometry
rt = route_geometry(page_outline_text)      # 自动数 N大/N个
# rt['mode']:
#   'template' → 有匹配原型的 framework 模板(rt['candidates']=[slide_idx...]) → pick+fill 模板(精修,首选)
#   'geokit'   → 模板无此原型/N不匹配 → kit.<rt['fn']>() 程序生成(兜底)
#   'model'    → 信号不足 → 回退下方决策树由你判断
```
- 路由严谨：只在语义清晰(score≥2且领先)才命中。隐喻**形义同构**：环=闭环循环/漏斗=层层筛减/辐射=一核多支/山峰=攀登历程。
- 8 原型里 donut/funnel/hub/sunburst/cylinder/pyramid/ladder **模板都有**→几乎总走模板；mountain 等无模板→GeoKit。
- `auto_build` 已内置：outline 写 `{"request":{"category":"geometry","text":"...","items":N},"fields":{...}}`，自动路由(模板入 build_deck / geokit 提示用 geometry_page)。
- mode='geokit' 出整页：`from geometry_page import build_geometry_page; build_geometry_page({archetype,title,items,...})`（含 header+形+图标+标签，套海光灰底）。

### 图标嵌入（多用 iconfont 素材 — 强制）
几何节点/扇区/层**必嵌图标**，禁止空心几何。素材库 `assets/icons/`（DNAPPT 抽取 **324 个矢量图标，已统一标准红**）。
```python
from ppt_geometry import icon_list
icons = ["icon_005.png","icon_040.png", ...]   # 按 r["icons_hint"] 语义选
kit.donut(slide, cx,cy,outer_r, n=6, icons=icons)      # 自动反白:红底白图标/灰底红图标
kit.sunburst(...icons=icons); kit.ladder(...icons=icons)
```
- 图标随段色**自动反白/红**对比（`_is_light` 判底色），无需手调
- 补充图标：iconfont.cn 下载 SVG/PNG → 放 `assets/icons/`；绿色等非标准色**先统一刷成 #B01F24**（单色 glyph 重着色，alpha 留边）
- **卡片标题也配图标**：标题左侧放 Ø36-44px 图标圆盘，让内容页不只有几何页有图标。
- **按语义选，不按顺序凑**：配错的图标（金融卡片上放动物）比不放更糟——它会主动误导读者。宁可留空也不要随手取一个。

**⚠ 内置关键修复**：python-pptx 写 blockArc 角度 adjustment 用错单位(×100000)，OOXML 角度是 ×60000。
模块 `_set_blockarc` 已绕过 `.adjustments` 直写 gd 修复。**勿改回 `.adjustments` 设角度**，否则环/扇全乱。
sunburst 用正角 `[180,360]`，勿用 ≤−180 负角（LibreOffice 绕成整圈）。

**不可矢量化**：喇叭/号角(s33/s57)在原模板是**栅格图片**（绿蓝未 recolor 为证），本库不含，需自画或用图。

## 模板资源

skill自带模板（相对路径）：

**通用模板**：
- 标准配色模板: `templates/template-101.pptx`（**191页**，已改色；20.1MB，内含833张位图）
- 手工分类索引: `data/manual_index.md`

**商务述职模板**（2026/05新增）：
- 商务述职模板: `templates/template-096.pptx`（96页，从560页`02商务红配色.pptx`精选）
- 分类索引: `data/business_report_index.md`
- 设计特点：左侧章节号+右侧内容双栏体系，丰富Freeform几何装饰+渐变
- 适用场景：述职汇报、工作总结、年度报告、商务提案
- 额外覆盖：甘特图、鱼骨图、漏斗图、麦肯锡7S/4P/4C商业模型

## 从模板生成时的常用索引速查（通用模板 template-101.pptx）

页码口径 = **合并索引 0-190**（template-101 的 191 页：0-100 DNAPPT + 101-190 曙光智算）。
2026-10-12 已逐行与 `data/pool_exclusions.json` 交叉核对。

| 用途 | 首选Slide | 备选 |
|------|----------|------|
| 封面 | 0 | - |
| 目录 | 1 | - |
| 架构图 | 3, 6, 10, 14 | 19, 28, 38, 54 |
| 漏斗模型 | 17, 30, 47 | 13 |
| 数据看板 | 7, 9, 11, 22 | 27, 29, 33, 35 |
| 时间线 | 24, 25, 41 | 42, 44, 66, 83 |
| 多栏卡片 | 15, 34, 53 | 58, 59, 65 |
| 流程步骤 | 50, 84 | 32, 40 |
| 对比分析 | 43 | - |
| 五力/战略 | 70, 75 | - |
| 团队介绍 | 55, 69 | 51 |
| 图表模板 | 89-94 | - |
| 结束页 | 179, 180, 181 | - |

> ⚠ **2026-10-12 修正**：结束页原写「首选 95 / 备选 96-100」。那 6 页实际是**绿色图标网格**
> （`name` 字段写着"结束语"，具有误导性），已在 `data/pool_exclusions.json` 剔除。
> 真正的结束页是 **179-181（谢谢变体 1-3）**。`data/manual_index.md` 第 128 行的旧记载同步作废。
> 本表其余各行已逐行交叉核对，无冲突。

## 商务述职模板常用索引速查（template-096.pptx）

页码口径 = **template-096 局部页号 0-95**（合并索引 = 191 + 局部页号）。
2026-10-12 与 `data/pool_exclusions.json` 及 `data/business_report_index.md` 交叉核对。

| 用途 | 首选Slide | 备选 |
|------|----------|------|
| 封面 | 1, 2, 3 | 31 |
| 目录 | 0, 91 | 93, 94 |
| 数据看板 | 13, 14 | 61-75 |
| 甘特图 | 47, 48, 50 | 51, 52 |
| 流程图 | 53, 54, 55 | 56-60 |
| 鱼骨图 | 76, 77, 78 | - |
| 漏斗图 | 79 | - |
| 组织架构 | 80 | 81, 82, 83, 84 |
| 商业模型 | 86, 87, 88 | 89 |
| 对比分析 | 45 | - |
| 时间线 | 6, 19, 24 | 34, 85 |
| 计划规划 | 25, 26, 28 | 5, 7-12, 29, 30 |
| 不足改进 | 16, 17 | 18, 43 |
| 成长创新 | 15, 22, 23 | 39, 40, 41, 46 |
| 结束页 | 90（LOGO封底） | -（91/92 实为目录页） |

> ⚠ **2026-10-12 修正**：数据看板原首选含「4」，该页（合并 195）是章节分隔页
> （大字「02 工作成果展示」），非数据看板，已在 `data/pool_exclusions.json` 剔除。
> 结束页原写「首选 90 / 备选 91, 92」，但 91 与 92 实为目录页与通用模板页；商务模板**没有**独立结束页，
> 只有 90（LOGO封底，`business_report_index.md` 归在封面节）。
> 备选列多数取自 `data/business_report_index.md` 的人工归类，与自动 category 标签偶有出入（如 58 标为
> dashboard、22/23/39/40 标为 framework）——人工索引为准，但**未逐页渲染核验**。

## Humanizer 使用模式

对于需要润色的中文文案，调用 Skill 工具：

```
Skill(skill="humanizer-zh", args="<待润色的中文文案>")
```

Humanizer-zh 会去除AI腔（排比过整、空洞表扬、模板感、形容词堆砌、结尾套话、过度客气），输出自然流畅的中文。收到润色结果后直接使用，不要再自行修改措辞。

## 经验沉淀（2026-06 浪潮ISV生态培训项目 · 24页全流程）

### A. 数据诚信体系

**核查先于排版。** 任何带数字的页，先对齐一手源再动排版。三源印证法则：1219定稿 + 50问 + 返点1118。一个数字三源全无 = 杜撰。

**诚实标注不是减分。** 无一手源的数字标注〔拟定〕，草案标注〔草案·需进一步讨论〕，网络二手信息标注〔网络信息〕，团队待补充标注〔待补〕。这套体系让台上不背书的数字有出处可退，本身就是专业度。

**一个实锤数字胜过三行空话。** "性能显著提升"会被删；"+229%"会保留。一手源里的量化数据是排版素材里最值钱的东西——先找数字，再排版。1219定稿 slide8 行业全景是案例素材金矿（每个 ISV 带实测成果）。

### B. 工程可靠性

**排版必须程序校验。** 建完每页跑 shapes bounds 交叉检查：
```python
for i,(t1,l1,r1,b1,n1) in enumerate(items):
    for j,(t2,l2,r2,b2,n2) in enumerate(items):
        if i>=j: continue
        if l1>=r2 or l2>=r1 or t1>=b2 or t2>=b1: continue
        ox=max(0,min(r1,r2)-max(l1,l2));oy=max(0,min(b1,b2)-max(t1,t2))
        if ox*oy>0.01: print(f'OVERLAP: {n1} x {n2} area={ox*oy:.2f}')
```
不看渲染看图——渲染可能骗你（"看起来还行"），bounds 不会。右边缘对齐检查同理：全页 shapes 的 right edge 应为统一值（本deck 12.35in），溢出 >12.85 的必须修。

**python-pptx 陷阱。**
- **对象身份判断**：`sh is not TITLE` 在每次 `.shapes` 取包装对象时失效 → 标题全丢。用 `sh._element is title_el` 做元素级身份判断。
- **删 slide 必清孤儿 part**：`sldIdLst.remove()` 不删 `slideN.xml`，re-save 产生 Duplicate name 损坏或 org.openxmlformats 错误。每次删页后裸 zip 清 orphan slide part + rels + `[Content_Types].xml` override。肌肉记忆流程：读 zip → 比对 sldId used rIds → 删 rel 行 + ct override → 写回 → 重开验证 dups=[]。

**裸 XML 插页 / 改页流程（不用 python-pptx 整本重存，避孤儿坑）。** 改单页或插新页，全程裸 XML + `ooxml/scripts/pack.py`，python-pptx 整本 re-save 对含孤儿 part 的 deck 会损坏。
- **插新页 5 步**：① 写 `ppt/slides/slideN.xml`（N=下一个空号，非顺序号，顺序由 sldIdLst 决定）；② 写 `ppt/slides/_rels/slideN.xml.rels`（指 slideLayout）；③ `[Content_Types].xml` 加 `<Override PartName="/ppt/slides/slideN.xml" ContentType="...presentationml.slide+xml"/>`；④ `presentation.xml.rels` 加 `<Relationship Id="rIdK" .../slide" Target="slides/slideN.xml"/>`（rIdK=max+1）；⑤ `presentation.xml` 的 `<p:sldIdLst>` 在目标位置插 `<p:sldId id="M" r:id="rIdK"/>`（id=现有 max+1，需 ≥256 且唯一）。插在某页之后=找那页的 sldId 行 append。
- **位置由 sldIdLst 顺序定，不由文件名**：插第11页就把 sldId 放第10个之后，文件叫 slide25.xml 无所谓。
- **px→EMU 直算**：16:9 画布 `cx=12192000 cy=6858000` = 1280×720px，**EMU = px × 9525**（两轴同值）。从 HTML demo(1280×720) 搭页时坐标 ×9525 直接落 `<a:off>/<a:ext>`。字号 `sz = round(css_px × 0.75 × 100)`（px→pt→centipoint）。
- 每步后 `validate.py --original` → `pack.py`；插页/改页/删页同一套裸 XML 心法（删页见上条）。参见 [[feedback_pptx_pptx_orphan_part_corruption]] [[feedback_pptx_raw_xml_slide_insert]]。

**ISV 名称零容错。** "清昴"≠"清程"、"KTransformer"≠"KTransformers"。生态圈里 ISV 名字就是身份，错一个字等于叫错客户名字。ISV 名从 1219 定稿原文逐字取，不靠 OCR 提取或记忆。

**⚠️ 行距单位坑（裸 XML 手搭必踩）。** DrawingML `<a:spcPct val>` 单位是**千分之一个百分点**：100% = `100000`，130% = `130000`。写 `val="130"` = **0.13%** → 行距≈0 → 一个 txBody 里所有段/行**叠成一坨**。同理段距 `<a:spcPts val>` 单位是**百分之一点**（3pt = `300`），两者单位不同别混。**LibreOffice 会兜底**把超小行距渲成单倍行高 → soffice 转 PDF 预览看不出问题；**PowerPoint 严格按字面渲染** → 暴露重叠。**铁律：裸 XML 搭页后必须在真 PowerPoint 里开一遍验收，soffice 预览不算数**（它还会掩盖字体度量差/行距 bug）。参见 [[feedback_pptx_drawingml_spcpct_unit]]。

### C. 受众驱动文案

**谁听，就写谁的利益。** 这是和本次用户最大的差距。

- 台下是浪潮售前 → ISV 角色写"客户触达 + 渠道资源"（ISV 能给 OEM 带什么增量），**不写**"适配认证 + MDF/NRE"（那是海光给 ISV 什么，售前不关心）。
- 台下是 ISV 老板 → 写"联合方案 + 标杆案例 + 商机对接"。
- 台下是内部评审 → 写 ROI + 出货拉动 + 份额提升。

**每写一条文案问自己："他听了会心动吗？"** 不会就换角度。模板引擎和 humanizer 解决"写得顺"，但"打动谁"必须人工判断。

**合并页要有叙事链。** 不是"这俩挨着就合了"：
- 投入 → 收获（因果链）
- 分级体系 + 权益延长（功能配对）
- 加入流程 + 联合实验室（流程配对）
- 拿方案 → 验方案 → 造方案（升级链）
- 造方案 + 商机协同（方案→落地闭环）

### C2. 幻灯片活人感（humanizer-zh 之外的 PPT 专属项）

通用中文降 AI 味交给 [humanizer-zh]（排比过整、空洞形容词、结尾套话、结构对称）。下面几条是**幻灯片语境特有**的，humanizer 管不到，填字前逐条过一遍：

- **排比要留破绽。** 四张卡片全写成"带进X，回答Y"就是机器口吻。保留可扫读的结构，把动词换开：写进来 / 补上 / 给出 / 挂接。
- **数字长在句子里，不裸奔。** "单张影像处理耗时从 320ms 降到 65ms，降幅 79.7%" 优于 "处理耗时 −79.7%"。裸指标读者要自己脑补基线，句子里的数字自带上下文。
- **动词用说话的词，不用报告的词。** 挖得还不够深 / 拿来就能用 / 口径不再打架 / 少了内部拉扯。偶尔用带引号的口语提问当锚点：回答「值不值得推」。
- **证据标签照实留在页面上。** 内部统计 / 待补报告 / 需CRM复核 —— 真团队会标不确定性；每一处都打磨得毫无保留，本身就是 AI 痕迹。这条与 Rule 13 同源。
- **不对称才像人写的。** 2 个问题对 3 条举措、各自打标签，比硬凑 3 对 3 可信。每页底部挂同一句标语横幅也要删掉。
- **禁用清单**：赋能/抓手/闭环三件套堆砌、空洞形容词、"X不等于Y——"句式反复用、结尾套话。
- **卡片内部要填满。** 一张卡里只有两行说明、剩下 60% 空着，读者一眼就看出是生成的。说明写成完整可读的句子，别用电报体碎片。
- **元信息进药丸标签，不另起一句。** 映射关系、状态、适用范围塞进卡片上的小号暖粉 pill，不要为它多写一行正文。

### D. 视觉设计铁律

**白底暖卡替代灰底。** 大面积 `#FFFFFF` 留白。卡片底色用 `#F7F2F2` 暖粉（不是 `#D3D6D9` 灰），页面立刻不闷。最终比例：白 6 : 暖粉 3 : 红 1。

**红色只用色阶，不全铺。** 四级金字塔（800020→A11D22→B83438→C9595D）、三工具列（B01F24→C73A3F→800020）——同色系明度差制造层次。单一红色铺满 = 没层次 = 闷。

**三级字号权重链。** 大红数字（18-21pt bold）→ ISV名（10-11pt bold）→ 描述（8.5-9pt gray）。如果全 12pt 等于什么都没强调。

**圆角 > 直角。** ISV 药丸 radius=0.5，标签 radius=0.12，卡片 radius=0.06。整份 PPT 不出现直角矩形。圆角 = 亲和，直角 = 冷硬。

**左红条是最好的章节锚。** `0.08in × 0.24in` 红色竖条 + 右侧标题文字——三行代码、零素材，专业感即出。本 deck 出现 20+ 次，零改动。

**主体内容必须水平居中（无例外）。** 左红条标题/副题是 chrome，贴左边缘不动；但正文主体（卡片栅格、图表、表格、赛道条、KPI 行、hub/时间轴）**必须在画布内水平居中**——左右留白相等。常见翻车=正文锚定 `left=70` 但最右只到 ~1030，右边白掉 250px，整页视觉左偏。**验收口径：正文包围盒中心 = 画布中心（1280px 画布 → 640）**，即 `dx = (画布宽 − (minLeft + maxRight)) / 2` 应 ≈ 0。**兜底实现：建完全页后跑一遍居中后处理**——收集 `top ≥ 120px` 的所有正文 shape（排除标题/副题 chrome），按包围盒算 `dx` 后统一 `sh.left += dx`（connector/chart/table/picture/autoshape 的 `.left` 均可平移）。已居中的宽特征（node 行/hub/timeline）算出 `dx≈0` 自动不动，不会过冲。本项目索辰 deck P2/P3/P7-P12/P14 全部踩过右偏。参见 [[feedback_ppt_body_horizontal_center]]。

**白字必并进彩底/深底 shape 内部，禁止独立透明文本框叠放。** 数字徽章 ①②③、白字标签——白字直接写进**有红/深底 solidFill 的矩形自己的 txBody** 里（一个 shape = 填充 + 文字，原子）。**别**用"红方块 + 上面盖一个 NOFILL 白字文本框"：PowerPoint 对叠放文本框的定位/层序处理与 LibreOffice 不同，白字会脱离彩底落到白卡 → **白底白字隐形**。本项目 slide2 ①②③ 踩过。参见 [[feedback_pptx_drawingml_spcpct_unit]]。

**空间允许就放大字号，但分场景。** 留白多的页（卡片大片空、稀疏对比/表格页）正文提到 14-16pt；内容已满的页（ISV 名云 / 多列案例栅格，8-10pt）**不动**，提了必溢出。放大后**留余量别顶满**——PowerPoint 字体度量比 LibreOffice 宽，顶满会溢。本项目 P2/P7/P8 提字号，P11-17/19-21 满页不动。

**箭头是图形，不用文字。** "→" 符号替代 "下一步""然后""基于此"。双向箭头表达 OEM⇄ISV 交互。视觉符号比文字快三倍。

**核心原则**：好的美工不是加东西，是控制层级——颜色阶、字号差、留白比、圆角半径——四个参数决定页面专业感。素材少是优势，逼你把这四样用对。

### E. 可复用布局模式

以下六种模式在 24 页中反复出现、零返工，可直接套用：

| # | 模式 | 适用场景 | 关键参数 |
|---|------|---------|---------|
| 1 | **大红数字指标卡** | 案例页、性能展示 | 卡片 2.97×1.42in, 数字21pt红bold, 描述9pt灰 |
| 2 | **三列工具卡** | 对比、分类、三大支柱 | 每列 4.1-4.3in宽, 彩色header+编号圆+内容卡 |
| 3 | **五列赛道卡** | 行业矩阵、产品线 | 每列 2.32in, 白圆badge+彩色header+痛点+方案+ISV药丸 |
| 4 | **六步stepper** | 流程、路径 | 每步 1.92in宽, 圆编号+标题+描述, 步间"›"分隔 |
| 5 | **L1→L2→L3 升级梯** | 分级、阶段、成熟度 | 每级 2.85in宽, 彩色header色阶+ oval编号+"→"分隔 |
| 6 | **ISV名云** | 已适配伙伴列表 | 暖粉药丸 pill (radius=0.5, `#F7F2F2`), 8.6pt深灰, 自动换行 |
| 7 | **总览页 + 明细矩阵页 拆分** | 密集"N级×M维"页（投影后排读不到的根因） | 拆两页：①总览页=每级仅 级名+规模+1句门槛+1句核心权益（色阶带，14-15px可读）；②明细矩阵页=N行×M列全展开（层级列彩色色阶+表头红+灰格），字号≥13px。信息零删减，台面可读。本项目 slide10(阶梯总览)+slide11(技术/市场/生态矩阵) |

这些模式共用同一套 python-pptx 基元函数（`rr()` / `tx()` / `sc()`），可以直接导入复用。参见本次项目 `/tmp/cases.pptx` 源码。**模式 7 用裸 XML 插页实现见 B 节** [[feedback_pptx_raw_xml_slide_insert]]。

### F. 工作流检查清单（建页前/建页后）

**建页前：**
- [ ] 一手数据源已确认（1219定稿/50问/返点1118/网络），无源数字标注诚实标识
- [ ] 受众是谁？文案角度已校准（OEM售前？ISV？内部评审？）
- [ ] ISV名称已从定稿原文逐字核对，非OCR/记忆
- [ ] 合并逻辑有叙事链（因果/配对/升级/闭环），非就近合并

**建页后：**
- [ ] `soffice --headless --convert-to pdf` → shapes bounds 交叉检查 → 0 overlap
- [ ] 右边缘对齐 ≤12.35in（全页统一）
- [ ] **正文主体水平居中**（左右留白相等，`dx≈0`）——标题/副题 chrome 除外；建完页跑居中后处理兜底 [[feedback_ppt_body_horizontal_center]]
- [ ] 字体≥8pt，行距≥1.1x（裸 XML 行距 `spcPct val` 记得 ×1000：130%=130000）
- [ ] 红底文字 = #FFFFFF；白字都在彩底 shape 内部，无独立 NOFILL 白字叠放
- [ ] 删页后裸zip清 orphan part → dups=[]；插页走 B 节 5 步装配 [[feedback_pptx_raw_xml_slide_insert]]
- [ ] **目录页 ↔ 章节分隔页 1:1 对齐**（编号+标题）。分隔页 = 大号"0X"+PART+章节标题整页；改过章节/增删页必核对 [[feedback_ppt_toc_divider_sync]]
- [ ] 留白页字号已尽量放大且未溢出；满内容页未强行放大
- [ ] **真 PowerPoint 开一遍验收** —— soffice 预览会掩盖行距/字体度量/文本框叠放 bug，不算数
