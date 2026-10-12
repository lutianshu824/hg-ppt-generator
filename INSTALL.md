# hg-ppt-generator Skill — 安装与使用指南

PPT自动套用与配色美化skill。模板池共287页：标准模板 `template-101.pptx` 191页（DNAPPT 101页 + 曙光智算 90页）+ 商务模板 `template-096.pptx` 96页；检索池269页，即287页剔除18页错分页（名单见 `data/pool_exclusions.json`）。

## 功能

- **自动选模板**：按category（cover/toc/dashboard/framework/timeline/multi_column/closing等12类）自动选择best slide
- **语义key填充**：用 `title`/`kpi_value_N`/`toc_item_N`/`timeline_label_N_M`/`card_N_*` 填字段，无需查shape索引
- **自动缩字号**：文字超原长1.1倍自动按比例缩（最低0.6倍/8pt保底）
- **子集导出**：按plan顺序裁剪，输出仅需要的页
- **配色规则**：海光品牌主色 #B01F24 + CoolGray 灰阶
- **humanizer-zh集成**：列出需润色中文字段，跳过纯数字/英文/产品代号

## 安装

### 1. 放置skill目录

解压或克隆到任意目录即可。脚本不依赖固定安装位置——`scripts/paths.py` 按脚本自身所在位置解析 data/、templates/、assets/ 等全部路径，根目录叫什么、放在哪里都不影响。

```bash
tar -xzf hg-ppt-generator.tar.gz -C /path/to/skills/
```

或：
```bash
git clone <repo-url> /path/to/hg-ppt-generator
```

后续命令用 `$SKILL` 指代该目录，请先设好：

```bash
SKILL=/path/to/hg-ppt-generator      # 换成你实际放 skill 的目录
```

### 2. 安装Python依赖

需要 Python 3.8+。依赖清单在 `requirements.txt`：

```bash
pip3 install -r "$SKILL/requirements.txt"
```

其中实际安装的是 `python-pptx` (≥0.6.21)，并显式 pin 了 `Pillow>=9.0` 与 `lxml>=4.6`。这两者本会随 python-pptx 自动装上，单独 pin 住是因为上游调整过依赖集，而图标着色依赖 Pillow、OOXML 合并依赖 lxml，不能让一次上游发版把它们带走。

**matplotlib 是可选依赖**，默认不装。只有 `page_builder.py` 的 `chart_donut` / `chart_bars` / `chart_lines` 需要它——这三个函数生成 HTML 预览用的 PNG 图。没装时它们会抛一条明确报错，提示 `pip install matplotlib`，不会静默降级。最终交付的 pptx 用原生图表，不走 matplotlib。

```bash
pip3 install matplotlib   # 仅在需要出预览图时安装
```

### 3. 中文字体

`page_builder` 出预览图需要一个中文字体，否则图上的中文会变成豆腐块。它按以下顺序查找已安装字体族：

`Microsoft YaHei` → `Arial Unicode MS` → `Noto Sans CJK SC` → `Source Han Sans SC` → `PingFang SC` → `SimHei` → `WenQuanYi Zen Hei`

同时会主动注册这些常见字体文件路径（matplotlib 不一定能自动发现用户级字体）：`~/Library/Fonts/msyh.ttf`、`~/Library/Fonts/msyhbd.ttf`、`/Library/Fonts/msyh.ttf`、`/usr/share/fonts/truetype/msttcorefonts/msyh.ttf`、`/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc`。

都找不到时会**报错中止**，不会静默出豆腐块。此时用环境变量指定你机器上已有的字体族：

```bash
export HGPPT_MPL_FONT="Noto Sans CJK SC"
```

### 4. 外部命令（可选，仅渲染自检用）

要把生成的 deck 转成图片肉眼验收，才需要下面两个命令：

| 命令 | 所属包 | 用途 |
|------|--------|------|
| `soffice` | LibreOffice（macOS 上 homebrew 装的命令名是 `soffice`，Linux 上常见命令名是 `libreoffice`） | PPTX → PDF |
| `pdftoppm` | poppler | PDF → PNG |

```bash
soffice --headless --convert-to pdf --outdir /tmp out.pptx
pdftoppm -png -r 200 /tmp/out.pdf /tmp/q
```

**缺了它们只是没法做"转 PDF → 抽图 → 肉眼验收"这一步，不影响出 pptx。**

### 5. 验证安装

三个自检都是纯 Python、秒级、不需要外部命令。先切到 skill 根目录：

```bash
cd "$SKILL"
python3 scripts/auto_layout.py
```

成功输出：`built: <临时目录>/bw150_e2e.pptx (7 slides)`

另外两个更适合当门禁：

```bash
python3 scripts/test_merge.py
# 6/6 passed

python3 autoresearch-pick/run_eval.py
# top1 命中 17/20 = 85%   top3 命中 19/20 = 95%   含垃圾页 0/20 = 0%   top1平局 6/20 = 30%
```

- `test_merge.py` 是跨模板合并不变量 6 例，应输出 `6/6 passed`。
- `run_eval.py` 是检索质量评测 20 例，应输出 `top1 85% / top3 95% / 垃圾页 0% / 平局 30%`。

这两个跑不过，说明索引或模板池有问题，别急着出 deck。

### 6. （可选）安装humanizer-zh skill

中文文案润色用。无humanizer-zh也能跑，但中文会带AI腔。

## 调用方式

### Python脚本

```python
import sys, os

SKILL = os.environ.get("SKILL", "/path/to/hg-ppt-generator")   # 指向你放 skill 的目录
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from auto_layout import auto_build

outline = [
    {
        "request": {"category": "cover", "title_chars": 14},
        "fields": {
            "title": "项目周报",
            "subtitle_1": "汇报人 张三  2026年5月",
        },
    },
    {
        "request": {"category": "dashboard", "kpi_count": 4},
        "fields": {
            "title": "本周关键指标",
            "kpi_value_1": "92%",
            "kpi_value_2": "85%",
            "kpi_value_3": "78%",
            "kpi_value_4": "95%",
        },
    },
    # ...
]
auto_build(outline, "/tmp/output.pptx")
```

### Claude Code 会话调用

直接在Claude Code中说"做一份PPT"或"用hg-ppt-generator生成报告"，Claude会：
1. 用Skill工具调hg-ppt-generator
2. 询问/推断outline结构
3. 调humanizer-zh润色中文（若已安装）
4. 调auto_build生成pptx

## 语义标签分类

`pick_template` 按 `request.category` 精确匹配，无内置类表 —— 下列任一类均可检索。

**通用12类**（标准模板 template-101 + 商务模板共用）：

| Tag | 说明 | 示例slide |
|-----|------|----------|
| cover | 封面 | 0 |
| toc | 目录 | 1 |
| dashboard | KPI看板 | 7,9,11,22,27 |
| framework | 架构/模型 | 3,6,10,13,17,30 |
| timeline | 时间线 | 5,23,24,25,37,41 |
| text_list | 文字列表 | 4,12,16,26,49 |
| multi_column | 多栏卡片 | 15,34,52,53,58,59 |
| chart_heavy | 纯图表 | 89-94 |
| chart_text | 图表+文字 | 18,68,78 |
| team | 团队介绍 | 51,55,69 |
| comparison | 对比 | 43 |
| closing | 结束页 | 179,180,181 |

> 「示例slide」为**合并索引**口径。⚠ `closing` 原先写 95-100，那 6 页实际是绿色图标网格（`name` 字段写着"结束语"，具有误导性），已在 `data/pool_exclusions.json` 中剔除；检索池里 closing 只剩 179-181（谢谢变体 1-3）。

**商务模板专属类**（仅 template-096，merged 索引 idx 191+；标准模板无对应 slide）：

| Tag | 说明 | 页数 |
|-----|------|------|
| plan | 计划/规划 | 4 |
| flow | 流程图 | 9 |
| growth | 成长/业绩 | 4 |
| improvement | 不足与改进 | 4 |
| content | 兜底——未匹配特定结构的通用页 | 7 |

## 语义槽key约定

| Pattern | 用途 |
|---------|------|
| `title` | 主标题（每页唯一） |
| `subtitle_N` | 副标题 |
| `kpi_value_N` | KPI数字 |
| `toc_item_N` | 目录条目 |
| `timeline_label_N_M` | 时间线 N=组号 M=组内序号 |
| `card_N_title` / `card_N_body` / `card_N_caption` | 多栏卡片 |
| `body_N` / `caption_N` / `label_N` | 通用按subtype编号 |

查具体页有哪些槽：

```python
from fill_template import load_slot_index, list_slots
idx = load_slot_index()
list_slots(7, idx)  # 打印slide 7所有可填字段
```

## 配色规则（自动应用）

```
主色:     #B01F24  Bright White  标题/装饰
近黑:     #262626  Deep Black    正文
深灰:     #727272  CoolGray1     次要文字
中灰:     #B5B5B5  CoolGray2     分隔线
浅灰:     #D3D6D9  CoolGray3     卡片底
白色:     #FFFFFF                页面底色
```

红:灰:白 ≈ 1:3:6。文字在红底必须用白色。

## 目录结构

```
hg-ppt-generator/
├── SKILL.md                 skill元数据+核心规则
├── INSTALL.md               本文档
├── requirements.txt         Python依赖
├── scripts/                 20个Python脚本（17个顶层 + recolor/子目录3个）
├── data/                    模板语义索引与槽位数据（含 merged 索引，覆盖287页模板池）
├── assets/
│   └── icons/               324个矢量图标，运行时由 ppt_geometry.py 读取
├── autoresearch-pick/       检索质量评测（run_eval.py + ground_truth.json，20例）
└── templates/
    ├── template-101.pptx         191页标准母版（DNAPPT 101 + 曙光智算 90）
    ├── template-096.pptx         96页商务母版
    ├── 海光模板-灰色背景.pptx      灰底母版（page_builder / geometry_page 的底板，paths.GREY_TEMPLATE）
    └── 海光模板-蓝色背景.pptx      蓝底母版（paths.BLUE_TEMPLATE）
```

## 重建数据（罕用）

标准模板 —— `templates/template-101.pptx` 或 `data/manual_index.md` 改动时：

```bash
cd "$SKILL/scripts"
python3 extract_schema.py
python3 classify_slots.py
python3 merge_core_slots.py
python3 tag_templates.py
python3 build_slot_index.py
```

商务模板 —— `templates/template-096.pptx` 或 `data/business_report_index.md` 改动时（重建 `business_slot_index.json` 并合入 `slot_index_merged.json`）：

```bash
cd "$SKILL/scripts"
python3 integrate_business.py
```

## 限制

- multi_column的卡片聚类按x位置粗略分桶，复杂版式可能错配
- TOC识别依赖 manual_index.md 手工标注，新增模板需手动加tag
- 图表数据未自动更新——chart_text/chart_heavy页只填title，图表数据需手工改

## License

MIT — 自由使用、修改、分发，全文见 `LICENSE`。

## 模板出处

标准模板 `template-101.pptx` 由 DNAPPT 101页通用母版（已改为标准红色配色）与曙光智算 90页合并而成，共191页；商务模板 `template-096.pptx` 96页精选自 560页 `02商务红配色.pptx`。两者合并索引共287页，检索池269页。

> 术语区分：本文说的"商务模板"专指 `template-096.pptx`（述职/汇报类）。DNAPPT 那 101 页属**标准模板**的一部分，不叫商务模板。
