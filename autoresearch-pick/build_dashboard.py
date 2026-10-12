#!/usr/bin/env python3
"""Build dashboard.html with embedded results.json for local file:// access."""
import json
import os

DIR = os.path.dirname(__file__)

# results.json is a run artifact (gitignored), not a checked-in file. Say so
# plainly instead of surfacing a bare FileNotFoundError from a fresh clone.
RESULTS_PATH = os.path.join(DIR, "results.json")
if not os.path.exists(RESULTS_PATH):
    raise SystemExit(
        f"{RESULTS_PATH} not found.\n"
        f"It is generated, not checked in — run the eval first:\n"
        f"    python3 autoresearch-pick/run_eval.py"
    )

with open(RESULTS_PATH) as f:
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
  document.getElementById('expStatus').textContent =
    `基线已加载 · ${{allResults.test_cases.length}}个测试用例 · ${{allResults.template_summary.total_slides}}页检索池`;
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

# The replace above only works on the first run: it looks for the fetch-based
# init, which the first build removes. Every later run was therefore a silent
# no-op that left the previous embedded block — with its old slide counts — in
# place, which is how "177页模板" survived several rounds of number fixes.
# The marked region makes the rebuild idempotent.
START = "/* @hgppt:embedded:start */"
END = "/* @hgppt:embedded:end */"
if START in html and END in html:
    head, rest = html.split(START, 1)
    _, tail = rest.split(END, 1)
    html = f"{head}{START}\n{new_init}\n{END}{tail}"
elif START in html or END in html:
    raise SystemExit("dashboard.html has only one of the embedded markers — fix it "
                     "by hand rather than writing a half-replaced dashboard.")
else:
    # Markers gone entirely: the replace above is the only path, so make sure it
    # actually did something instead of writing the file back unchanged.
    if new_init not in html:
        raise SystemExit("Could not find either the fetch-based init or the "
                         "@hgppt:embedded markers in dashboard.html — refusing to "
                         "write a dashboard that would embed stale results.")

out_path = os.path.join(DIR, "dashboard.html")
with open(out_path, "w") as f:
    f.write(html)

print(f"Dashboard built: {out_path}")
print(f"Embedded {len(results['test_cases'])} test cases, {results['template_summary']['total_slides']} slides")
