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
# built: <临时目录>/bw150_e2e.pptx (7 slides)

python3 scripts/test_merge.py
# 6/6 passed

python3 autoresearch-pick/run_eval.py
# top1 命中 17/20 = 85%   top3 命中 19/20 = 95%   含垃圾页 0/20 = 0%   top1平局 6/20 = 30%
```

后两项是索引与模板池的门禁，跑不过先修索引，别急着出 deck。

## 使用

Claude Code 中说"做一份PPT"即可自动触发。

Python API：

```python
import sys, os

SKILL = os.environ.get("SKILL", "/path/to/hg-ppt-generator")   # 指向你放 skill 的目录
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from auto_layout import auto_build

outline = [
    {"request": {"category": "cover", "title_chars": 14}, "fields": {"title": "项目周报"}},
    {"request": {"category": "closing"}, "fields": {}},
]
auto_build(outline, "/tmp/output.pptx")
```

详见 INSTALL.md。
