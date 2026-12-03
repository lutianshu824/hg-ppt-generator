# hg-ppt-generator 一键安装

## 安装

解压或克隆到任意目录即可，脚本不依赖固定安装位置。后续命令用 `$SKILL` 指代该目录：

```bash
tar -xzf hg-ppt-generator.tar.gz -C /path/to/skills/

SKILL=/path/to/hg-ppt-generator      # 换成你实际放 skill 的目录
```

## 依赖

需要 Python 3.8+：

```bash
pip3 install -r "$SKILL/requirements.txt"
```

装的是 `python-pptx`，另 pin 了 `Pillow` 与 `lxml`。matplotlib 是可选依赖，只有 `page_builder.py` 的图表预览函数需要它。

## 验证

```bash
cd "$SKILL"
python3 scripts/auto_layout.py
# built: <临时目录>/geokit_demo.pptx (2 slides)
```

打开示例，检查总分树的分支与同维度对照的表格能逐项编辑。

## 使用

Claude Code 中说"做一份PPT"即可自动触发。

Python API：

```python
import sys, os

SKILL = os.environ.get("SKILL", "/path/to/hg-ppt-generator")   # 指向你放 skill 的目录
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from auto_layout import auto_build

outline = [
    {"request": {"category": "geometry", "archetype": "branch_tree"},
     "fields": {"title": "Deployment plan", "center": "Service deployment",
                "label_1": "Infrastructure", "label_2": "Validation"}},
]
auto_build(outline, "/tmp/output.pptx")
```

在 [GeoKit 配方](references/02-GeoKit几何配方.md)查参数，在[参考卡库](references/04-模板池与检索.md)查原页构图。
