#!/usr/bin/env python3
"""Build dashboard.html with embedded results.json for local file:// access."""
import json
import os

DIR = os.path.dirname(__file__)

with open(os.path.join(DIR, "results.json")) as f:
    results = json.load(f)

with open(os.path.join(DIR, "dashboard.html")) as f:
    html = f.read()

# Replace the fetch-based loadResults with inline data
old_init = """function init() {
  const saved = localStorage.getItem('autoresearch_experiments');
  if (saved) {
    experiments = JSON.parse(saved);
    currentExpId = parseInt(localStorage.getItem('autoresearch_current_exp') || '0');
    updateExpSelect();
    document.getElementById('expSelect').value = experiments[experiments.length - 1].id;
    // show last experiment's judgments
    const lastExp = experiments[experiments.length - 1];
    judgments = lastExp.judgments || {};
  }
  loadResults();
}"""

new_init = f"""const EMBEDDED_RESULTS = {json.dumps(results, ensure_ascii=False)};

function loadResults() {{
  allResults = EMBEDDED_RESULTS;
  document.getElementById('statTotal').textContent = allResults.test_cases.length;
  document.getElementById('expStatus').textContent = '基线已加载 · 20个测试用例 · 177页模板';
  renderAll();
}}

function init() {{
  const saved = localStorage.getItem('autoresearch_experiments');
  if (saved) {{
    experiments = JSON.parse(saved);
    currentExpId = parseInt(localStorage.getItem('autoresearch_current_exp') || '0');
    updateExpSelect();
    document.getElementById('expSelect').value = experiments[experiments.length - 1].id;
    const lastExp = experiments[experiments.length - 1];
    judgments = lastExp.judgments || {{}};
  }}
  loadResults();
}}"""

html = html.replace(old_init, new_init)

out_path = os.path.join(DIR, "dashboard.html")
with open(out_path, "w") as f:
    f.write(html)

print(f"Dashboard built: {out_path}")
print(f"Embedded {len(results['test_cases'])} test cases, {results['template_summary']['total_slides']} slides")
