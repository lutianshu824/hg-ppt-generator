# hg-ppt-generator Skill — 安装与使用指南

PPT自动套用与配色美化skill，含101页DNAPPT中文模板的语义索引。

## 功能

- **自动选模板**：按category（cover/toc/dashboard/framework/timeline/multi_column/closing等12类）自动选择best slide
- **语义key填充**：用 `title`/`kpi_value_N`/`toc_item_N`/`timeline_label_N_M`/`card_N_*` 填字段，无需查shape索引
- **自动缩字号**：文字超原长1.1倍自动按比例缩（最低0.6倍/8pt保底）
- **子集导出**：按plan顺序裁剪，输出仅需要的页
- **配色规则**：海光品牌主色 #B01F24 + CoolGray 灰阶
- **humanizer-zh集成**：列出需润色中文字段，跳过纯数字/英文/产品代号

## 安装

### 1. 复制skill目录

```bash
cp -r hg-ppt-generator ~/.claude/skills/
```

或解压发布包：
```bash
tar -xzf hg-ppt-generator.tar.gz -C ~/.claude/skills/
```

### 2. 安装Python依赖

需要 `python-pptx` (≥0.6.21)：

```bash
pip install python-pptx
```

或用 office-skills 自带venv（推荐，已含其他PPT工具）：
```bash
~/.claude/office-skills/venv/bin/pip install python-pptx
```

### 3. 验证安装

```bash
cd ~/.claude/skills/hg-ppt-generator/scripts
python auto_layout.py
```

成功输出：`built: /tmp/bw150_e2e.pptx (7 slides)`

### 4. （可选）安装humanizer-zh skill

中文文案润色用。无humanizer-zh也能跑，但中文会带AI腔。

## 调用方式

### Python脚本

```python
import sys, os
sys.path.insert(0, os.path.expanduser("~/.claude/skills/hg-ppt-generator/scripts"))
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
| closing | 结束页 | 95-100 |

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
├── scripts/                 11个脚本
├── data/                    101页索引数据
└── templates/
    └── template-101.pptx  101页母版pptx
    └── template-096.pptx  96页商务母版pptx
```

## 重建数据（罕用）

标准模板 —— `templates/template-101.pptx` 或 `data/manual_index.md` 改动时：

```bash
cd ~/.claude/skills/hg-ppt-generator/scripts
~/.claude/office-skills/venv/bin/python extract_schema.py
~/.claude/office-skills/venv/bin/python classify_slots.py
~/.claude/office-skills/venv/bin/python merge_core_slots.py
~/.claude/office-skills/venv/bin/python tag_templates.py
~/.claude/office-skills/venv/bin/python build_slot_index.py
```

商务模板 —— `templates/template-096.pptx` 或 `data/business_report_index.md` 改动时（重建 `business_slot_index.json` 并合入 `slot_index_merged.json`）：

```bash
cd ~/.claude/skills/hg-ppt-generator/scripts
~/.claude/office-skills/venv/bin/python integrate_business.py
```

## 限制

- multi_column的卡片聚类按x位置粗略分桶，复杂版式可能错配
- TOC识别依赖 manual_index.md 手工标注，新增模板需手动加tag
- 图表数据未自动更新——chart_text/chart_heavy页只填title，图表数据需手工改

## License

MIT — 自由使用、修改、分发。

## 模板出处

DNAPPT 101页商务模板，已改为标准红色配色。
