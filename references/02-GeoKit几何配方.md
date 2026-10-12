# 02 · GeoKit 几何配方

`scripts/ppt_geometry.py` — 参数化矢量几何生成器。全部输出**原生 `prstGeom` shape**，不是 table、不是色块、不是图片（对应 SKILL.md 规则 5）。

## 先跑路由，别直接画

**铁律：framework 模板页本身就有几何排版（83 页），模板优先，GeoKit 只兜底。**
先 `route_geometry()`，再决定用模板还是程序生成：

```python
from ppt_geometry import route_geometry
rt = route_geometry(page_text, items=N)      # items 可省，会自动从文本数
# rt['mode']:
#   'template' → 模板有匹配原型，rt['candidates']=[slide_idx...] → pick + fill（首选，精修）
#   'geokit'   → 模板无此原型或 N 不匹配 → 用 rt['fn'] 程序生成（兜底）
#   'model'    → 信号不足，回到 SKILL.md 决策树人工判断
```

`auto_build` 已内置这条：outline 里写
`{"request": {"category": "geometry", "text": "...", "items": N}, "fields": {...}}`
就会自动路由（模板命中→进 build_deck；geokit→提示用 `geometry_page.build_geometry_page()`）。

## 确定性预路由的判据

`classify_geometry(text, items)` 对每个原型统计关键词命中数，**命中 ≥2 且领先第二名 ≥1 才判定**，否则返回 `None`（信号不足一律交模型，不猜）。

关键词含 `..` 通配写法（如 `以..为中心`），匹配时去掉 `..` 做子串判断。

## 八形 API

坐标单位 **px（1280×720 画布基准）**，内部 ×9525 转 EMU。颜色默认走标准色板，可传 `colors=[...]` 覆盖。

| 原型 | 调用 | 隐喻 | items |
|---|---|---|---|
| 甜甜圈环 | `kit.donut(slide, cx, cy, outer_r, n=6, inner_frac=0.52, gap_deg=3, icons=None, icon_size=44)` | 闭环、循环、生态体系 | 4–8 |
| 半圆扇区 | `kit.sunburst(slide, cx, cy, r, n=8, inner_frac=0.45, gap_deg=2, span_deg=180, start_deg=180, icons=None, icon_size=40)` | 多维并列、全景展开 | 6–8 |
| 垂直漏斗 | `kit.funnel(slide, cx, top_y, n=4, top_w=240, bot_w=70, height=300, band_gap=6, stem=True)` | 逐层筛选、转化递减 | 3–5 |
| 堆叠圆柱 | `kit.cylinder_stack(slide, cx, top_y, n=3, w=300, body_h=90, gap=14)` | 分层架构、技术栈 | 2–5 |
| 中心辐射 | `kit.hub(slide, cx, cy, n_per_side=4, card_w=235, card_h=80, margin=60, slide_w=1280, ring_outer=200)` | 一核多支、统领辐射 | 4–8 |
| 倒金字塔 | `kit.pyramid_inverted(slide, cx, top_y, n=3, top_w=300, height=240, gap=6)` | 层层聚焦、占比收敛 | 3–4 |
| 分层山峰 | `kit.mountain(slide, cx=640, base_y=680, width=1280, height=440, layers=2)` | 攀登历程、发展史 | 4–9 |
| 对角阶梯 | `kit.ladder(slide, x0=80, y0=560, n=5, x_step=234, y_step=-58, node_d=88, icons=None, icon_size=46)` | 阶段递进、拾级而上 | 3–6 |

`ladder` 默认节点线是 −13.9° 的斜线，步距 234、每步抬升 58——这是从原模板量出来的，改了就不像。

## 图标（强制：几何节点/扇区/层必嵌图标，禁止空心几何）

素材库 `assets/icons/`，**324 个矢量图标**，已统一刷成 `#B01F24`。

```python
from ppt_geometry import icon_list
icons = ["icon_005.png", "icon_040.png", ...]      # 按 r['icons_hint'] 的语义挑
kit.donut(slide, cx, cy, outer_r, n=6, icons=icons)
kit.sunburst(...icons=icons); kit.ladder(...icons=icons)
```

- 图标随段色**自动反白/红**（`_is_light` 判底色），不用手调
- **按语义选，不按顺序凑**：配错的图标（金融卡片上放动物）比不放更糟，它会主动误导读者。宁可留空也不要随手取一个。
- 补充图标：iconfont.cn 下载 SVG/PNG → 放 `assets/icons/`，非标准色先刷成 `#B01F24`（单色 glyph 重着色，保留 alpha 留边）
- 卡片标题也配图标：标题左侧放 Ø36–44px 图标圆盘
- 缺失的图标名会在**进程退出时汇总告警一次**（不是逐个刷屏）

> 实测提醒：内置图标库是从某个模板抽取的，语义偏杂（含动植物、食物）。做金融/工业/政务主题时大概率挑不出合适的——这时候宁可改用「编号 + 几何」的组织方式，也不要硬塞。

## 已知坑（改动前必读）

1. **blockArc 角度单位**：python-pptx 写角度 adjustment 用 ×100000，而 OOXML 是 **×60000**。模块的 `_set_blockarc()` 绕过 `.adjustments` 直写 `gd` 修复了这点。**不要改回 `.adjustments`**，否则环和扇区全乱。
2. **sunburst 用正角 `[180,360]`**，不要用 ≤−180 的负角——LibreOffice 会绕成整圈。
3. **`donut(colors=)` 传 hex 字符串**，不是 `RGBColor` 对象。另：`donut` 的 cx 要对齐底部卡块的中心，否则上下不齐。
4. **cylinder 的层标签 anchor 用 MIDDLE**，用 BOTTOM 会被下方的椭圆盖子压住。
5. **原生 chart 必须设 `value_axis.minimum_scale = 0`**——LibreOffice 会自动截轴，把微小差距画成巨大差距（视觉上撒谎）。
6. 克隆模板的"标题 1"文本框时**必须显式 `set_size`**，否则按 lstStyle 走会溢出。

## 不可矢量化

喇叭/号角（原模板 s33/s57）在原稿里就是**栅格图片**（证据：绿蓝色未随 recolor 改变，说明是位图），本库不含，需要时自画或用图。

## 判断形状真伪

**custGeom 的 path verb 直方图不可判定形状。** 曾经把"半圆 8 段 sunburst"误判成蜂窝六边形，就是只看 verb 数造成的。verb 只能用于**量化**，判形必须**渲染成图亲眼看**。

另一个线索：**非品牌色（绿/蓝）残留 = 位图嫌疑**，因为 recolor 只改矢量。
