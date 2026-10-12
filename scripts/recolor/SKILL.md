---
name: ppt-recolor
description: PPT 换色子技能 — 将任意配色 PPT 模板转换为 hg-ppt-generator 标准五级色板（Bright White红+Deep Black黑+CoolGray1-3灰+白）。支持移除背景图/logo、修复 master clrMap、文字白→黑、彩色→红族映射、白色形状→灰底（保留 alpha）、降低阴影强度。
parent: hg-ppt-generator
---

# PPT Recolor Subskill

hg-ppt-generator 子技能。把不符合标准配色的 PPT 一键改成 hg-ppt-generator 配色规则。

## 触发场景

- "把这个PPT改成标准配色"
- "蓝色模板换成红色主题"
- "深色底改白底"
- "删除背景图改纯白"

## 配色规则（五级色板：1红+1黑+3灰+白）

海光品牌视觉规范。**禁止表外颜色**。

| 名称 | Hex | RGB | 用途 |
|------|-----|-----|------|
| Bright White | `#B01F24` | (176,31,36) | 主色 — 标题/强调/边框/装饰 |
| Deep Black | `#262626` | (38,38,38) | 正文 — 所有正文文字 |
| CoolGray1 | `#727272` | (114,114,114) | 次要文字/辅助信息 |
| CoolGray2 | `#B5B5B5` | (181,181,181) | 分隔线/弱化元素 |
| CoolGray3 | `#D3D6D9` | (211,214,217) | 卡片/区块底色 |
| White | `#FFFFFF` | (255,255,255) | 页面底色 |

## Pipeline

1. **unpack** PPTX → XML
2. **修复 master clrMap**（`bg1="dk1" tx1="lt1"` → `bg1="lt1" tx1="dk1"`）

### ⚠ 反差判定（必读）

`readability_audit` 和 `auto_text_contrast` 都用 **`_effective_bg`** 判形状背景色：
- `solidFill` → 本色
- `solidFill` schemeClr → 通过 `theme1.xml` 解析（accent1=主红 等）
- `gradFill` → 取**所有 stop 中 WCAG 亮度最高**的颜色（不是 pos=0 起点，也不是平均值）

**为什么**: 渐变 `B01F24 → EAEBEE`，pos=0 是 B01F24，平均是中明度。但视觉上卡片大部分是浅粉色，文字基本落在浅色那端。若按"起点取色"判背景，把卡片当作 #B01F24 强制白字 → 浅粉底上白字不可读。

取**最亮 stop** 后：浅粉卡片正确识别为浅色 → 文字保留/强制 #262626 深字。

3. **预清理模板背景（purge_bg）— 关键前置步骤**：
   - 移除全屏背景图片：slide + **layout + master** 中覆盖≥95%幻灯尺寸的 `p:pic`
   - 移除 `<p:bg>` 中的 `<a:blipFill>`（图片背景填充）
   - 强制每页 + 每布局 + 每母版 `<p:bg>` = 纯白 `solidFill #FFFFFF`
   - 必须在染色前执行，否则原模板深色底图会和新配色叠加
4. **移除指定 logo**（按位置/尺寸匹配，可选）
5. **文字白色 → #262626**（仅 `<a:rPr>/<a:defRPr>/<a:endParaRPr>` 内 solidFill）
6. **彩色→8色板映射**（严格遵守 hg-ppt-generator 唯一红规范）：
   - **保留不动**: 白/近白、黑/近黑、灰、红族 (R>G+30 且 R>B+30 且 G<100 B<100)
   - **映射对象**: 任何彩色（蓝/绿/紫/黄/青/橙/品红/teal/...)
   - very_dark (lum<60) → Deep Black `#262626`
   - desaturated (sat<40) → CoolGray2 `#B5B5B5`
   - dark (lum<120) → CoolGray1 `#727272`
   - light (lum>195) → CoolGray3 `#D3D6D9`
   - bright (sat>150) → Bright White `#B01F24`
   - mid (其他) → Bright White `#B01F24`
7. **形状白色→CoolGray3 `#D3D6D9`**（保护文字 rPr，**关键：保留 alpha/lumMod 子节点**）
8. **降低大阴影 alpha**（防止白底上深色 outerShdw 形成大片灰影）
9. **validate XML** → **pack PPTX**

## 关键工程要点

### ⚠ alpha 保留（必读）

PPTX 中半透明白色高光常用：
```xml
<a:sysClr val="window" lastClr="FFFFFF">
  <a:alpha val="28000"/>
</a:sysClr>
```

转换时**必须**保留 `<a:alpha>` 子节点：
```xml
<a:srgbClr val="D3D6D9">
  <a:alpha val="28000"/>
</a:srgbClr>
```

若丢失 alpha → 半透明高光变成实心粉块覆盖底下内容（典型 bug：右卡内容消失）。

### 文字保护

替换形状色前必须 stash `<a:rPr>/<a:defRPr>/<a:endParaRPr>` 内容，处理完恢复。否则文字颜色被误改成形状色。

### clrMap swap 处理

某些模板 master 用 `<p:clrMap bg1="dk1" tx1="lt1" ...>` 把"背景"映射到深色、"文字"映射到浅色。这是深底白字设计的关键。改白底需:
- 先 fix clrMap 回标准
- 同时把 `<a:schemeClr val="bg1"/>` 当作"深色文字"处理（替换为 dk1 = 黑）
- 若 schemeClr val="lt1" 在形状中用 → 是浅色填充，替换为 CoolGray3 #D3D6D9

## 用法

### CLI

先用 `$SKILL` 指代本仓库所在目录（脚本按自身位置解析路径，克隆到哪都行）：

```bash
SKILL=/path/to/hg-ppt-generator      # 换成你实际放 skill 的目录
```

```bash
python3 "$SKILL/scripts/recolor/recolor_ppt.py" input.pptx output.pptx
```

带 config:
```bash
python3 "$SKILL/scripts/recolor/recolor_ppt.py" input.pptx output.pptx --config recolor_config.json
```

### Python API

```python
from scripts.recolor.recolor_ppt import recolor

recolor('input.pptx', 'output.pptx', config={
    'purge_bg': True,            # 预清理：移除所有bg图片+blipFill，强制slides/layouts/masters纯白
    'logo': {'off_x': 9126446, 'off_y': 348318,
             'ext_cx': 2641910, 'ext_cy': 411601},  # 可选 logo 删除
    'chromatic_to_red': True,    # 任意彩色→红族（通用，色相无关）
    'whites_to_card': True,      # 白色形状→CoolGray3 #D3D6D9（严格规范）
    'whites_target': 'D3D6D9',   # 可覆盖为其他灰（传其他值违反规范）
    'reduce_shadows': True,
    'max_shadow_alpha': 8000,
})
```

## 推荐工作流（结合人工确认）

1. 调 `recolor()` 生成预览 pptx
2. 出缩略图做肉眼验收：`soffice --headless --convert-to pdf` → `pdftoppm -png`（或任意 PPTX→PNG 工具）
3. 渲染 HTML 预览给用户确认（**禁止直接覆盖原文件，等"输出ppt"指令**）
4. 用户确认后才输出最终 pptx

参考 memory `feedback_ppt_output_workflow.md`。

## 已知限制

- 真实照片（如数据中心、风景）中的彩色无法替换，需换图
- 复杂 SmartArt 图形可能保留原色（XML 嵌套深）
- 主题色 accent1-6 替换后，PPT 软件打开可能"恢复"主题——需检查 theme*.xml
- 大色块占比可能太重，按需提供 `whites_target='FFFFFF'` 换纯白方案（脱离CoolGray3规范）
- 红族判定阈值 `R>G+30 且 R>B+30 且 R>80` 偏严格——橙红色 (e.g. E97132) 可能被当作"非红"映射；如需保留橙色品牌色，加入 `keep_colors` 白名单（待实现）

## 测试样例

用仓库内自带的商务母版做自检，换机也能复现：

```bash
python3 "$SKILL/scripts/recolor/recolor_ppt.py" \
    "$SKILL/templates/template-096.pptx" /tmp/redmock.pptx
```

`templates/template-096.pptx` (2MB, 96页, 商务述职母版)
- 原: 海光红主色 + 白色形状底 + 少量彩色装饰
- 转换后: 背景强制纯白 + 主色#B01F24 + 白色形状改浅灰底 #D3D6D9 + 字体统一微软雅黑
- 输出: `/tmp/redmock.pptx`（约 2.1MB，耗时约 3.5 秒）

脚本最后会打印 readability audit 的低对比度警告（本次实测 132 条）。警告不是失败，是留给你人工复核的线索。
