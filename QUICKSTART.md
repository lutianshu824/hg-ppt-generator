# hg-ppt-generator 一键安装

## 安装

```bash
tar -xzf hg-ppt-generator.tar.gz -C ~/.claude/skills/
```

## 依赖

```bash
pip install python-pptx
```

或用 office-skills 自带 venv：

```bash
~/.claude/office-skills/venv/bin/pip install python-pptx
```

## 验证

```bash
python ~/.claude/skills/hg-ppt-generator/scripts/auto_layout.py
# built: /tmp/bw150_e2e.pptx (7 slides)
```

## 使用

Claude Code 中说"做一份PPT"即可自动触发。

Python API：

```python
import sys
sys.path.insert(0, os.path.expanduser("~/.claude/skills/hg-ppt-generator/scripts"))
from auto_layout import auto_build

outline = [
    {"request": {"category": "cover", "title_chars": 14}, "fields": {"title": "项目周报"}},
    {"request": {"category": "closing"}, "fields": {}},
]
auto_build(outline, "/tmp/output.pptx")
```

详见 INSTALL.md。
