# hg-ppt-generator Skill — 安装与使用指南

PPT 配色、排版和原生可编辑生成。旧模板是构图参考卡库。

## 功能

- **设计系统**：`scripts/design_tokens.py` 统一色、线宽、圆角、间距、网格、字号；绘图代码里不出现字面量。
- **GeoKit** 按信息关系生成可编辑的技术图、流程图和对照页。
- **原生矢量图标**：`scripts/vector_icons.py` 的 34 个语义键，输出 `custGeom` 描边，不是 PNG。
- **定制页**用原生对象搭建，先核对 HTML 预览。
- **换色**使用海光色板处理已有 PPT。
- **humanizer-zh 集成**：列出需润色的中文字段，跳过纯数字/英文/产品代号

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

在 skill 根目录运行 GeoKit 自检：

```bash
cd "$SKILL"
python3 scripts/auto_layout.py
```

成功时生成 `geokit_demo.pptx`，包含总分树和同维度对照两页。

交付前再跑一遍视觉系统机检：

```bash
python3 scripts/qa_vector.py /path/to/deck.pptx
```

ERROR 必须清零（位图、非三档线宽/圆角、文字对比度、越界、未知图标、字号下限）。WARN 是底部留白、红色面积、网格对齐，需要人眼判断。

### 6. （可选）安装humanizer-zh skill

中文文案润色用。无humanizer-zh也能跑，但中文会带AI腔。

## 调用方式

Python 用法见 [QUICKSTART.md](QUICKSTART.md)。`auto_build()` 接收 `category="geometry"` 的提纲，每页按 GeoKit 配方生成。

### Claude Code 会话调用

在会话里提出 PPT 任务后，先选构图、润色中文和预览，再按主技能的交付流程生成 PPTX。

## 规则与索引在哪（避免两处口径不一致）

安装后按需要查看以下说明。

| 要查什么 | 去哪 |
|---|---|
| 排版/审美/字号/颜色/文案 | `references/01-审美与版式铁律.md` |
| 几何图（环/漏斗/辐射/阶梯…） | `references/02-GeoKit几何配方.md` |
| python-pptx / 裸 XML / recolor 踩坑 | `references/03-PPTX工程踩坑.md` |
| 参考模板、原页页码与对应配方 | `references/04-模板池与检索.md` |
| 交付流程、验收清单、数据诚信 | `references/05-交付与验收.md` |
| 核心规则（humanizer 前置、配色、红底、原生可编辑） | `SKILL.md` |

## 目录结构

```
hg-ppt-generator/
├── SKILL.md                 skill元数据+核心规则
├── INSTALL.md               本文档
├── requirements.txt         Python依赖
├── scripts/                 design_tokens / vector_icons / GeoKit / 原生页构建 / qa_vector / 换色
├── data/                    参考册索引
├── assets/
│   └── icons/               PNG 语义图标
└── templates/
    ├── template-101.pptx         标准参考册
    ├── template-096.pptx         商务参考册
    ├── 海光模板-灰色背景.pptx      灰底母版（page_builder / geometry_page 的底板，paths.GREY_TEMPLATE）
    └── 海光模板-蓝色背景.pptx      蓝底母版（paths.BLUE_TEMPLATE）
```

## License

MIT — 自由使用、修改、分发，全文见 `LICENSE`。

## 模板出处

两册出处、参考页与对应配方见[模板参考卡库](references/04-模板池与检索.md)。
