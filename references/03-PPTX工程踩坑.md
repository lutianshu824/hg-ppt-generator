# 03 · PPTX 工程踩坑

写 python-pptx 或裸 XML 操作 pptx 时，这些坑每一个都真踩过。改动前先扫一遍。

## 一、验证方法（比任何一条坑都重要）

### 渲染可能骗你，bounds 不会

建完每页跑 shapes 包围盒交叉检查，**0 overlap**：

```python
for i, (t1, l1, r1, b1, n1) in enumerate(items):
    for j, (t2, l2, r2, b2, n2) in enumerate(items):
        if i >= j: continue
        if l1 >= r2 or l2 >= r1 or t1 >= b2 or t2 >= b1: continue
        ox = max(0, min(r1, r2) - max(l1, l2))
        oy = max(0, min(b1, b2) - max(t1, t2))
        if ox * oy > 0.01:
            print(f'OVERLAP: {n1} x {n2} area={ox*oy:.2f}')
```

**右边缘对齐**同理：全页 shape 的 right edge 应是统一值，溢出阈值的必须修。

### soffice 预览不算数，真 PowerPoint 才算

LibreOffice 会兜底把超小行距渲成单倍行高，也会掩盖字体度量差和文本框叠放 bug。
**铁律：裸 XML 搭页后必须在真 PowerPoint 里开一遍验收。** 交付前说明"未在 PowerPoint 验收"而不是默认它没问题。

### 审图必须真看图片

不能凭 XML 里的 `rId` 是否重复、或文件名推断。**实际 Read 图片文件。**
验收生成物要看**内容本身**——元数据、退出码、文件大小都不算验证。

## 二、python-pptx 陷阱

1. **对象身份判断**：`sh is not TITLE` 每次 `.shapes` 取值都返回新包装对象，判断会失效（症状：标题全丢）。用元素级身份：`sh._element is title_el`。
2. **命名空间拼接**：`findall('.//' + P + 'cNvPr')` 拼出来是 `{ns}pcNvPr` 而不是 `{ns}cNvPr`。要用 `findall('.//p:cNvPr', NS)`。
3. **导入器操作的是模块全局**：`dep() / allocate() / register()` 作用于模块级 `files`，不是调用方的局部字典——不接管就会产生上百个悬空引用。
4. **剪枝后必须显式重排 `sldIdLst`**：`add_slide` 新建的页排在末尾，直接沿用相对顺序会把尾页排到中间。
5. **删除 slide 必须清孤儿 part**：见 §三。
6. **复制分隔页用 `prs.slide_layouts[11]` 不是 `[12]`**（12 是封面版式）。

## 三、裸 XML 插页 / 删页（不用整本 re-save）

对含孤儿 part 的 deck，python-pptx 整本 re-save 会损坏（Duplicate name 或 org.openxmlformats 错误）。改单页或插新页走裸 XML + pack。

**插新页 5 步**：

1. 写 `ppt/slides/slideN.xml`（N = 下一个空号，**不是**顺序号）
2. 写 `ppt/slides/_rels/slideN.xml.rels`（指向 slideLayout）
3. `[Content_Types].xml` 加 `<Override PartName="/ppt/slides/slideN.xml" ContentType="...presentationml.slide+xml"/>`
4. `presentation.xml.rels` 加 `<Relationship Id="rIdK" ... Target="slides/slideN.xml"/>`（rIdK = max+1）
5. `presentation.xml` 的 `<p:sldIdLst>` 在目标位置插 `<p:sldId id="M" r:id="rIdK"/>`（id = 现有 max+1，需 ≥256 且唯一）

**位置由 `sldIdLst` 顺序决定，不由文件名决定。** 插第 11 页就把 sldId 放第 10 个之后，文件叫 slide25.xml 无所谓。

**删页**：`sldIdLst.remove()` 不删 `slideN.xml`。读 zip → 比对 sldId 用到的 rId → 删 rels 行 + Content_Types override → 写回 → 重开验证。肌肉记忆：`Counter(ZipFile.namelist())` 查重复条目，`dups=[]` 才算过。

**px → EMU 直算**：16:9 画布 `cx=12192000 cy=6858000` = 1280×720px，**EMU = px × 9525**（两轴同值）。
字号 `sz = round(css_px × 0.75 × 100)`（px → pt → 百分之一磅）。

### ⚠ 行距单位（裸 XML 手搭必踩）

DrawingML `<a:spcPct val>` 的单位是**千分之一个百分点**：100% = `100000`，130% = `130000`。
写成 `val="130"` 等于 **0.13%** → 行距≈0 → 一个 txBody 内所有段行**叠成一坨**。

段距 `<a:spcPts val>` 单位是**百分之一点**（3pt = `300`）。两者单位不同，别混。

## 四、按文字定位与保格式

- 按文字找 shape：用**整串 `==` 匹配**，不要用子串 `in`；改完渲染核对。
- 按标题找 slide：用**完整标题串**，或只扫 title placeholder。
- 保格式改文字：改 `paragraph.runs[0].text` 并删多余 run，**不要**用 `cell.text=` / `tf.text=`（会丢格式）。

## 五、模板与 chrome

- **套模板时优先继承主题**，不要硬编码 RGB 与逐段 `font.size`（红底白字、KPI 数字除外）。
- **新建页的标题必须写进模板原生 TITLE 占位符**，不要用空白版式手画 textbox。
- **封面 / 封底 / 目录必须用模板自带 placeholder**，不要自建 textbox 替代。
- **禁自建 chrome**：套灰模板时新页标题 = `deepcopy` 模板的"标题 1" `sp` 只换文本；不要再画红条、侧边栏、页码。
- **卡片 = 背景 shape + 透明文本框（兄弟节点，不是父子）**。
- **药丸 / Pill 文本必须 `word_wrap=False`**，或手动定宽 rect——LibreOffice 的字体回退比估算宽，会挤成两行。
- **满版底图按 ≥95% 页面积删除**。
- **页面发灰往往不来自 `<p:bg>`**（它可能已是 FFFFFF），而是该页所用 **slideLayout 里一个满版矩形**。在 slide 自身 spTree 底层插白矩形**压不住**它（LibreOffice 把版式图形画在内容之上）。有效做法是直接改那个版式矩形的填充，**改前必须确认该版式只被目标页引用**（按 sldIdLst 取活页——包内常有 `subset()` 留下的孤儿 slide part 会误报）。

## 六、图表与动画

- **原生 chart 必须 `value_axis.minimum_scale = 0`**，否则 LibreOffice 自动截轴会假放大差距。
- **marquee（跑马灯）动画**：`ptsTypes="AA"`、path 无 `E` 终止符、`repeatCount="indefinite"`、序列复制 2 份成 group。**动画只能在真 PowerPoint 放映模式验证。**

## 七、recolor 专属

- **保留 alpha 子节点**，否则半透明高光会变成实心粉块。
- **白形 → 灰卡会丢 `<a:ln>` 开标签**，产生孤立 `</a:ln>`，需要手工修复后再裸 zip 打包。
- **给照片加 duotone 会全红**，需要剥掉 `<a:duotone>`。
- **`purge_bg` 必须在 recolor 之前**；深色底 + 白字的模板要先修 `clrMap`（`bg1=dk1 tx1=lt1`）。
- **渐变背景取有效底色**用所有 stop 中 WCAG 亮度最高者，不是 `pos=0` 那个。
- 判断"该不该搬 logo/图"时 `sh.shape_type == 13` 是 PICTURE。

## 八、HTML 预览 → PPTX 的坐标纪律

- 坐标铁律：`EMU = px × 9525`，HTML px 直接当 EMU 用，无需换算。
- `page_builder.blank_slide()` 取 layout 11（`2_自定义版式`）；`vw(s, size)` 做 size-aware 文字宽度估算（防药丸/badge 换行）。
- 中文字体链见 INSTALL.md「字体」一节：找不到 CJK 字体时 `page_builder` **报错中止**，不会静默出豆腐块。

## 九、PDF 相关

编辑 PDF 前先 `pdfinfo` 看 `Page rot`——页面旋转会让后续所有坐标操作错位。
