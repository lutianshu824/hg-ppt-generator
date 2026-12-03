# 02 · GeoKit 几何配方

`scripts/ppt_geometry.py` 提供原生几何与连接线，`scripts/vector_icons.py` 提供原生矢量图标，`scripts/geometry_page.py` 负责整页组合。所有色值、线宽、圆角、间距、网格取自 `scripts/design_tokens.py`。

## 固定页眉

内容页左贴边签名红条采用海光灰底母版「2_自定义版式」的矩形坐标。1280 × 720 画布上约为 `x=0, y=17.28, w=15.05, h=65.90` px，填充为海光红 `#B01F24`。精确 EMU 坐标维护在 `page_builder.TITLE_SIGNATURE_EMU`。保留母版图形时直接继承，隐藏母版图形的 GeoKit 白底页通过 `title_signature()` 生成同位置的原生矩形。标题长度和内容布局不参与红条定位。

## 先定关系与项数

先看对象怎么关联，再数每组节点和层数，最后筛二维版式。汇聚分流分别数入口和去向，横向分层按层计数，层内模块作为该层内容。比较多种构图时保留相同的关系、项数和数据。[Duarte Diagrammer](https://diagrammer.duarte.com/diagram/) · [汇聚分流](https://diagrammer.duarte.com/diagrams/category/fmd/) · [横向分层](https://diagrammer.duarte.com/diagrams/category/sho/)

`route_geometry(text, items, archetype=None)` 优先采用显式的 `archetype`。自动识别按关系词判断，`五大` 等数量词只用于推算项数。返回 `geokit` 时调用 `build_geometry_page()`。信号不明确、同分或超出组件项数范围时返回 `model`。

`auto_build()` 按提纲顺序生成 GeoKit 页。每项的 `request.category` 为 `geometry`，可在 `request.archetype` 指定配方。用 `fields.label_1 … label_N` 提供标签，可配 `detail_1 … detail_N`。若填写 `request.items`，它须与标签数一致。使用同维度对照时按下文填左右列。

```python
spec = {
    "archetype": "topology",
    "title": "BW1100 双机 1P1D 部署",
    "items": [
        {"label": "接入侧 Router", "icon": "router"},
        {"label": "Prefill（P）", "detail": "BW1100 × 8 卡", "icon": "server"},
        {"label": "Decode（D）", "detail": "BW1100 × 8 卡", "icon": "server"},
    ],
    "link_label": "RDMA · KV Cache",
}
prs, slide = build_geometry_page(spec)
```

## 从模板卡库提炼的配方

标准和商务模板的示例页及其可复用做法见[模板参考卡库](04-模板池与检索.md)。阶段带、分层和漏斗复用本文件的对应配方。

- **总分树 `branch_tree`** 用于一个主题统领 2–5 个并列分支。根节点居中，共用一条横向分线，分支对齐在同一高度。给 `fields.center` 填上位主题，`label_N` 填分支名称，`detail_N` 可填一条说明。直接调用时传 `center` 和 `items`。有语义图标时放在分支标题旁。根节点和分支名称各控制在两行内。
- **同维度对照 `dimension_compare`** 用于两个对象按 2–6 个维度逐行对比。最左列固定维度，两侧用原生 PowerPoint 表格对齐，适合列出可核对的配置或验证结果。填 `fields.left_title`、`fields.right_title` 和逐行的 `label_N`、`left_N`、`right_N`。直接调用时填 `spec.left_title`、`spec.right_title`，每个 `item` 使用 `label`、`left`、`right`。同一行用相同口径和单位，单元格保留两行以内。两条处理路径需要画边界与走线时用 `path_compare`。

## 组件 API

坐标单位 **px（1280×720 画布基准）**，内部 ×9525 转 EMU。颜色默认走标准色板，可传 `colors=[...]` 覆盖。

| 原型 | 调用 | 隐喻 | items |
|---|---|---|---|
| 双节点拓扑 | `kit.topology(slide, inlet, left, right)` | 一个入口、两个节点及一条节点间传输 | 3 |
| 横向阶段 | `kit.flow(slide, points, diameter=70)` | 线性步骤 | 2–6 |
| 连续阶段带 | `kit.stage_band(slide, x, y, width, height, count)` | 同轴顺序、日期与里程碑 | 3–5 |
| 甜甜圈环 | `kit.donut(slide, cx, cy, outer_r, n=6, inner_frac=0.52, gap_deg=3, icons=None, icon_size=44)` | 闭环、循环、生态体系 | 4–8 |
| 半圆扇区 | `kit.sunburst(slide, cx, cy, r, n=8, inner_frac=0.45, gap_deg=2, span_deg=180, start_deg=180, icons=None, icon_size=40)` | 多维并列、全景展开 | 6–8 |
| 垂直漏斗 | `kit.funnel(slide, cx, top_y, n=4, top_w=240, bot_w=70, height=300, band_gap=6, stem=True)` | 逐层筛选、转化递减 | 3–5 |
| 堆叠圆柱 | `kit.cylinder_stack(slide, cx, top_y, n=3, w=300, body_h=90, gap=14)` | 原圆柱造型。整页技术栈默认采用浅底横层 | 2–5 |
| 中心辐射 | `kit.hub(slide, cx, cy, n_per_side=4, card_w=235, card_h=80, margin=60, slide_w=1280, ring_outer=200)` | 一核多支、统领辐射 | 4–8 |
| 倒金字塔 | `kit.pyramid_inverted(slide, cx, top_y, n=3, top_w=300, height=240, gap=6)` | 层层聚焦、占比收敛 | 3–4 |
| 分层山脊 | `kit.mountain(slide, left, right, base_y, height, apex_x)` | 攀登历程、发展史 | 4–9 |
| 对角阶梯 | `kit.ladder(slide, x0=80, y0=560, n=5, x_step=234, y_step=-58, node_d=88, icons=None, icon_size=46)` | 阶段递进、拾级而上 | 3–6 |

`ladder` 的组件默认参数来自原版式。整页构建按节点数计算步距，6 个节点含标签都在画布内。辐射图用左右独立项数支持奇数项，`center` 可写中心概念。

**山峰是山脊，不是对称峰。** 对称峰会把最后一个节点放到下坡上，读起来是"起来了又下去"。`mountain()` 的顶点在 80% 处，`mountain_slope_y()` 按轮廓反算每个节点的 y，节点因此全部落在上升沿上。旧版按固定斜率摆节点，最后一个会飞出山体。

**半圆用自由形状，不用 blockArc。** `blockArc` 是整圆预设，半圆用它会带一个两倍高的包围盒：越出画布、在 PowerPoint 里难选中、让"页外对象 0"的检查失效。`_ring_segment()` 按 3° 步长生成自由形状，包围盒就是墨迹本身。

## 连续阶段带

按顺序列出 3–5 个阶段，有日期、验收点或里程碑需要逐项对应时用 `stage_band`。`label_N` 写阶段名，`detail_N` 写任务或产物，`date_N` 写该阶段日期，`milestone_N` 写需要单独指出的事件。四类文字沿同一阶段列对齐。`auto_build()` 从 `fields` 读取这些字段，直接调用时将名称和说明放进 `items`，日期和里程碑放在 `spec` 的对应字段。只列操作步骤时用 `flow`。

阶段带重画为海光浅底箭形，日期在带上方，说明和带引线的里程碑在下方。等宽仅表示阶段次序。需要按实际历时比较时，用带时间刻度的时间线。参考红蓝《可视化表格》第 50 页的对齐和引线，以及 [PresentationGO 阶段流程](https://www.presentationgo.com/presentation/chevron-process-diagram-for-powerpoint/)。

## 泳道与汇聚分流

- **泳道**用 `archetype="swimlane"`。传 2–3 个 `lanes`、3–5 个按执行顺序排列的 `items`，以及等长的 `step_lanes`。泳道编号从 1 开始，每个泳道至少有一步。同角色内用灰色直线，跨角色交接用海光红折线。箭头进入接手方的动作节点，节点名称能读出交接对象或接手动作。走 `auto_build()` 时，把角色名放在 `fields.lane_1 … lane_3`，泳道编号列表放在 `request.step_lanes`。[draw.io 泳道示例](https://www.drawio.com/docs/diagram-types/#swimlane-diagrams-and-cross-functional-flowcharts)
- **汇聚分流**用 `archetype="merge_split"`。传 `items`（先入口后去向）、`input_count`（入口数），两侧各 2–4 项。`center` 为中央节点，`center_detail`、`input_title`、`output_title` 可选。走 `auto_build()` 时，`input_count` 放进 `request`，其余文字放进 `fields`。入口线用灰色，分发线用海光红，箭头落在去向节点边缘。

## 双路径对照

`build_geometry_page()` 传 `archetype="path_compare"`，两栏各放 2–4 个可对齐的阶段。`items` 先左栏后右栏，`lane_1` 和 `lane_2` 为路径名。`entry_1/2` 可写入口，`container_1/2` 可标明路径内的阶段共享一个边界，`link_1_1` 表示左栏第 1 到第 2 个阶段之间的连线标签，右栏及后续连线同理。走 `auto_build()` 时，路径名、入口、边界和连线标签都放进 `fields`，各阶段仍用 `label_N`、`detail_N`。

同阶段对齐，先核对各阶段是否真的可比。混部与 PD 分离对照可用一个实例边界框住混部的两个阶段，把分离后的跨节点 KV Cache 传输标在 P 到 D 的箭头旁。示意单请求处理路径时，另外写清副本数或算力口径，避免从节点数推断整套系统规模。

## 集合关系

提纲用 `request.archetype` 显式指定下表中的关系，`fields.label_N` 按区域顺序填写，`detail_N` 可补一行短说明。可选 `request.icons` 按同一顺序标识区域内的对象。直接调用 `build_geometry_page()` 时，把各区域放进 `items`。

| 关系 | `archetype` | 标签顺序 |
|---|---|---|
| 交集 | `set_intersection` | A 独有、共有、B 独有。另在 `fields` 填 `set_a` 和 `set_b` 作为两圆标题 |
| 包含 | `set_subset` | 全集、子集。外框标题和子集标题各自独立 |
| 互不相交 | `set_disjoint` | 左集合、右集合。两个区域沿同一基线排布 |

- 两个子集确实相交且同属一个全集时，在 `set_intersection` 中加 `fields.universe`。全集边界完整包住两圆，交集保留海光红。直接调用时传 `spec.universe`。[eulerr 集合图集](https://jolars.github.io/eulerr/articles/gallery.html#two-sets-intersecting-inside-a-third)
- 双圆内放区域短名，共有区留给共有结论。两侧说明较长时设 `request.outside_details=true`，把 `detail_1`、`detail_3` 移到圆外并用短引线连回各自圆边。`detail_2` 保留一行短句。直接调用时传 `spec.outside_details=True`。[PresentationGO 双圆交集](https://www.presentationgo.com/presentation/2-circle-venn-diagram-powerpoint-google-slides/)
- 相交的圆、红色交集和嵌套轮廓均为原生形状。面积只表达关系。需要比较多组交集数量时，用 UpSet 式点阵标出参与集合，用对齐的原生柱状图比较各组合的去重计数。先定成员去重键和范围，再区分恰好属于该组合与至少属于该组合，按同一口径计数。[UpSet 示例](https://upset.app/)

集合通信继续使用 `network` 语义图标。

## 语义图标

34 个图标，全部在 `scripts/vector_icons.py` 里以 24×24 网格的路径命令定义，输出为原生 `custGeom` + `a:ln` 描边。**不是 PNG**——旧版嵌入 324 张位图，19 页里有 77 个 PICTURE；而且语义键指错了图：`chip` 是节点连线图、`verify` 是天平、`server` 是台式机，`benchmark` 和 `monitor` 指向同一个文件。

写法规则，破了就不成套：24×24 画布、2..22 有效区、2 单位线宽、圆头圆角、盒子圆角 2 单位、一图一个意思、2–6 个图元、不填色。

| 用途 | 语义键 |
|---|---|
| 硬件与拓扑 | `server`、`router`、`network`、`chip`、`memory`、`cloud` |
| 软件与数据 | `api`、`model`、`toolkit`、`data`、`cache`、`container`、`terminal`、`layers`、`grid` |
| 验证与交付 | `verify`、`benchmark`、`monitor`、`document`、`security`、`search`、`delivery`、`check` |
| 流程与时间 | `flow`、`branch`、`link`、`clock`、`calendar`、`flag`、`target`、`arrow_right` |
| 人与状态 | `user`、`warning`、`gauge` |

`items[].icon` 只接受语义键；**未知键返回 None，不替换成别的图**——错的图标比没有图标更糟，它会被读成一个论断。省略时按标签走 `suggest_icon()`（最长别名匹配，同长歧义返回 None，排序后取首个因此结果确定）。显式写 `icon=None` 关闭建议。

`size` 传的是**有效区**宽度，不是 24 画布，所以 24px 的图标就是 24px 墨迹，与留白无关。圆形图标额外乘 1.06 光学补偿，否则和方形图标并排时显得小。

## 版式与渲染检查

- **部署拓扑。** 先确定节点的实例或系统归属、方向及承载的数据，再画边界和连线。实例框包住属于它的节点，跨边界线落在真实通信端点。PD 分离中 Router 调度走上方灰虚线，P 到 D 的 KV Cache 传输走中间红实线，分别用位置、线型和标签区分。标签贴近对应线段，验收看箭头落点、穿框和交叉。可用 `kit.connect()` 补画原生连接线。[draw.io 技术图示例](https://www.drawio.com/docs/diagram-types/)
- **分层架构。** 每层使用同一水平带，层名、模块与说明共用对齐线。顺序按架构依赖或讲解方向确定。同组图标保持统一线条和视觉尺寸，明确焦点层时可用 `focus_item`（从 1 开始）加红色细描边。仍可直接调用圆柱组件复用既有版式。
- **阶段流程。** 节点间留出箭头通道，图标与标签按中心对齐。等距节点表达顺序。长标签优先调整宽度和行数，渲染后检查实际中文文字边界、字体与间距。

走线和图标布局参考 [editable-arch-ppt](https://github.com/lelezi257/skills/blob/main/editable-arch-ppt/SKILL.md) 与 [svg-infographic](https://github.com/kyungseo/skillstead/blob/main/skills/svg-infographic/SKILL.md)。版式参考 Diagram Design 的 [40 Deployment](https://cathrynlavery.github.io/diagram-design/example-deployment.html)、[17 Layers](https://cathrynlavery.github.io/diagram-design/example-layers.html)、[49 Steps](https://cathrynlavery.github.io/diagram-design/example-steps.html)。

## 已知坑（改动前必读）

1. **blockArc 调整量**：角度归一化后用 ×60000 写 `adj1/adj2`。圆形环的 `adj3` 表示厚度占外径的比例，按 `(1 - inner_frac) × 50000` 换算。
2. **sunburst** 从 180° 扫到 360° 形成上半扇区。整页用能容纳原生圆形包围盒的尺寸和位置，避免出现越界对象。
3. **`donut(colors=)` 传 hex 字符串**，不是 `RGBColor` 对象。另：`donut` 的 cx 要对齐底部卡块的中心，否则上下不齐。
4. **cylinder 的层标签 anchor 用 MIDDLE**，用 BOTTOM 会被下方的椭圆盖子压住。
5. **原生 chart 必须设 `value_axis.minimum_scale = 0`**——LibreOffice 会自动截轴，把微小差距画成巨大差距（视觉上撒谎）。
6. 克隆模板的"标题 1"文本框时**必须显式 `set_size`**，否则按 lstStyle 走会溢出。

## 不可矢量化

喇叭/号角（原模板 s33/s57）在原稿里就是**栅格图片**（证据：绿蓝色未随 recolor 改变，说明是位图），本库不含，需要时自画或用图。

## 判断形状真伪

**custGeom 的 path verb 直方图不可判定形状**——verb 数看着像蜂窝，渲染出来其实是半圆 8 段 sunburst。verb 只能用于**量化**，判形必须**渲染成图亲眼看**。

另一个线索：**非品牌色（绿/蓝）残留 = 位图嫌疑**，因为 recolor 只改矢量。
