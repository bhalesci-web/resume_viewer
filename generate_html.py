"""
Read output.xlsx and write a self-contained index.html viewer.
Open index.html directly in any browser — no server needed.

Usage:
    python generate_html.py
"""

import json
import sys
from pathlib import Path

import pandas as pd

OUTPUT_XLSX = Path(__file__).parent / "output.xlsx"
OUTPUT_HTML = Path(__file__).parent / "index.html"


def load_data() -> list[dict]:
    df = pd.read_excel(OUTPUT_XLSX, sheet_name="Applicants", dtype=str).fillna("")
    return df.to_dict(orient="records")


HTML_TEMPLATE = """\
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Resume Viewer</title>
<style>
  *, *::before, *::after {{ box-sizing: border-box; }}
  body {{ font-family: system-ui, sans-serif; margin: 0; background: #f5f6fa; color: #222; }}
  h1 {{ margin: 0; font-size: 1.4rem; }}
  header {{ background: #1a1a2e; color: #fff; padding: 14px 24px; display: flex; align-items: center; gap: 12px; }}
  .badge {{ background: #e94560; color: #fff; border-radius: 99px; padding: 2px 10px; font-size: .8rem; }}

  /* Tabs */
  .tabs {{ display: flex; border-bottom: 2px solid #dde; background: #fff; padding: 0 24px; }}
  .tab-btn {{ padding: 12px 20px; border: none; background: none; font-size: .95rem; cursor: pointer;
              color: #666; border-bottom: 3px solid transparent; margin-bottom: -2px; font-weight: 500; }}
  .tab-btn.active {{ color: #1a1a2e; border-bottom-color: #e94560; }}
  .tab-panel {{ display: none; padding: 20px 24px; }}
  .tab-panel.active {{ display: block; }}

  /* Filters */
  .filters {{ display: flex; gap: 10px; margin-bottom: 16px; flex-wrap: wrap; }}
  .filters input {{ padding: 7px 12px; border: 1px solid #ccd; border-radius: 6px; font-size: .9rem; flex: 1; min-width: 160px; }}
  .filters input:focus {{ outline: none; border-color: #e94560; }}

  /* Table */
  .table-wrap {{ overflow-x: auto; background: #fff; border-radius: 8px; box-shadow: 0 1px 4px #0001; }}
  table {{ width: 100%; border-collapse: collapse; font-size: .88rem; }}
  th {{ background: #1a1a2e; color: #fff; padding: 10px 12px; text-align: left; cursor: pointer;
        user-select: none; white-space: nowrap; }}
  th:hover {{ background: #2a2a4e; }}
  th .sort-icon {{ opacity: .4; margin-left: 4px; font-size: .75rem; }}
  th.asc .sort-icon::after {{ content: "▲"; opacity: 1; }}
  th.desc .sort-icon::after {{ content: "▼"; opacity: 1; }}
  td {{ padding: 9px 12px; border-bottom: 1px solid #eef; max-width: 260px;
        overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
  tr:hover td {{ background: #f0f4ff; cursor: pointer; }}
  tr.selected td {{ background: #e8f0fe; }}
  .count-line {{ font-size: .85rem; color: #666; margin-bottom: 8px; }}

  /* Detail panel */
  .detail-panel {{ margin-top: 20px; background: #fff; border-radius: 8px;
                   box-shadow: 0 1px 4px #0001; padding: 20px; display: none; }}
  .detail-panel.open {{ display: block; }}
  .detail-panel h3 {{ margin: 0 0 14px; color: #1a1a2e; }}
  .detail-grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap: 14px; }}
  .detail-field {{ background: #f5f6fa; border-radius: 6px; padding: 10px 12px; }}
  .detail-field .label {{ font-size: .75rem; text-transform: uppercase; color: #999; letter-spacing: .04em; margin-bottom: 3px; }}
  .detail-field .value {{ font-size: .9rem; word-break: break-word; white-space: pre-wrap; }}
  .detail-field .value a {{ color: #1a6ef5; }}

  /* Compare */
  .compare-select-wrap {{ background: #fff; border-radius: 8px; padding: 16px;
                          box-shadow: 0 1px 4px #0001; margin-bottom: 18px; }}
  .compare-select-wrap label {{ font-weight: 600; display: block; margin-bottom: 8px; }}
  .candidate-checkboxes {{ display: flex; flex-wrap: wrap; gap: 8px; }}
  .candidate-checkboxes label {{ display: flex; align-items: center; gap: 6px; padding: 6px 12px;
    border: 1px solid #dde; border-radius: 6px; cursor: pointer; font-size: .88rem; }}
  .candidate-checkboxes input {{ accent-color: #e94560; }}
  .compare-hint {{ font-size: .85rem; color: #888; margin-top: 8px; }}
  .compare-grid {{ display: grid; gap: 14px; }}
  .compare-col {{ background: #fff; border-radius: 8px; padding: 16px;
                  box-shadow: 0 1px 4px #0001; }}
  .compare-col h3 {{ margin: 0 0 12px; color: #1a1a2e; font-size: 1rem; border-bottom: 2px solid #e94560; padding-bottom: 6px; }}
  .cmp-field {{ margin-bottom: 10px; }}
  .cmp-field .label {{ font-size: .72rem; text-transform: uppercase; color: #999; letter-spacing: .04em; }}
  .cmp-field .value {{ font-size: .88rem; word-break: break-word; white-space: pre-wrap; }}
  .highlight {{ background: #d4edda; border-radius: 3px; padding: 1px 3px; }}
  .skill-filter-wrap {{ margin-bottom: 14px; display: flex; gap: 10px; align-items: center; }}
  .skill-filter-wrap input {{ padding: 7px 12px; border: 1px solid #ccd; border-radius: 6px; font-size: .9rem; width: 240px; }}
  .empty-state {{ color: #aaa; font-style: italic; padding: 20px 0; }}
</style>
</head>
<body>

<header>
  <h1>Resume Viewer</h1>
  <span class="badge" id="total-badge">0 applicants</span>
</header>

<div class="tabs">
  <button class="tab-btn active" onclick="showTab('overview')">Overview</button>
  <button class="tab-btn" onclick="showTab('compare')">Side-by-Side Compare</button>
</div>

<!-- ===== OVERVIEW TAB ===== -->
<div id="tab-overview" class="tab-panel active">
  <div class="filters">
    <input id="search-name" type="text" placeholder="Search name or file…" oninput="applyFilters()">
    <input id="search-skill" type="text" placeholder="Filter by skill…" oninput="applyFilters()">
  </div>
  <div class="count-line" id="count-line"></div>
  <div class="table-wrap">
    <table id="overview-table">
      <thead>
        <tr>
          <th onclick="sortBy('name')">Name<span class="sort-icon"></span></th>
          <th onclick="sortBy('email')">Email<span class="sort-icon"></span></th>
          <th onclick="sortBy('phone')">Phone<span class="sort-icon"></span></th>
          <th onclick="sortBy('experience_roles')">Roles<span class="sort-icon"></span></th>
          <th onclick="sortBy('skills')">Skills<span class="sort-icon"></span></th>
          <th onclick="sortBy('education')">Education<span class="sort-icon"></span></th>
        </tr>
      </thead>
      <tbody id="overview-tbody"></tbody>
    </table>
  </div>

  <div class="detail-panel" id="detail-panel">
    <h3 id="detail-name"></h3>
    <div class="detail-grid" id="detail-grid"></div>
  </div>
</div>

<!-- ===== COMPARE TAB ===== -->
<div id="tab-compare" class="tab-panel">
  <div class="compare-select-wrap">
    <label>Select applicants to compare (up to 4):</label>
    <div class="candidate-checkboxes" id="candidate-checkboxes"></div>
    <div class="compare-hint">Click a row in Overview to pre-select, or check boxes here.</div>
  </div>
  <div class="skill-filter-wrap">
    <input id="highlight-skill" type="text" placeholder="Highlight skill keyword…" oninput="renderCompare()">
  </div>
  <div class="compare-grid" id="compare-grid"></div>
</div>

<script>
const APPLICANTS = {data};

const OVERVIEW_FIELDS = ['name','email','phone','experience_roles','skills','education'];
const DETAIL_FIELDS = ['filename','name','email','phone','linkedin','github','summary',
                       'skills','experience','experience_roles','education','certifications','projects'];
const COMPARE_FIELDS = ['name','email','phone','linkedin','github','summary',
                        'skills','experience','experience_roles','education','certifications','projects'];

let filtered = [...APPLICANTS];
let sortCol = '';
let sortDir = 1;
let selectedRow = -1;
let compareSet = new Set();

function showTab(name) {{
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.getElementById('tab-' + name).classList.add('active');
  event.target.classList.add('active');
}}

function applyFilters() {{
  const name = document.getElementById('search-name').value.toLowerCase();
  const skill = document.getElementById('search-skill').value.toLowerCase();
  filtered = APPLICANTS.filter(a => {{
    const matchName = !name ||
      (a.name||'').toLowerCase().includes(name) ||
      (a.filename||'').toLowerCase().includes(name);
    const matchSkill = !skill || (a.skills||'').toLowerCase().includes(skill);
    return matchName && matchSkill;
  }});
  selectedRow = -1;
  renderTable();
}}

function sortBy(col) {{
  const ths = document.querySelectorAll('#overview-table th');
  ths.forEach(th => th.classList.remove('asc','desc'));
  if (sortCol === col) sortDir *= -1; else {{ sortCol = col; sortDir = 1; }}
  filtered.sort((a, b) => {{
    const av = a[col] || ''; const bv = b[col] || '';
    if (!isNaN(av) && !isNaN(bv)) return (Number(av) - Number(bv)) * sortDir;
    return av.localeCompare(bv) * sortDir;
  }});
  const idx = OVERVIEW_FIELDS.indexOf(col);
  if (idx >= 0) {{
    ths[idx].classList.add(sortDir === 1 ? 'asc' : 'desc');
  }}
  renderTable();
}}

function renderTable() {{
  const tbody = document.getElementById('overview-tbody');
  document.getElementById('count-line').textContent =
    filtered.length + ' of ' + APPLICANTS.length + ' applicants';
  tbody.innerHTML = filtered.map((a, i) => {{
    const cells = OVERVIEW_FIELDS.map(f => `<td title="${{esc(a[f])}}">${{esc(a[f])}}</td>`).join('');
    const sel = (i === selectedRow) ? ' class="selected"' : '';
    return `<tr${{sel}} onclick="selectRow(${{i}})">${{cells}}</tr>`;
  }}).join('');
}}

function selectRow(i) {{
  selectedRow = (selectedRow === i) ? -1 : i;
  renderTable();
  if (selectedRow >= 0) {{
    const a = filtered[i];
    showDetail(a);
    if (compareSet.size < 4) {{
      compareSet.add(a.filename);
      renderCheckboxes();
      renderCompare();
    }}
  }} else {{
    document.getElementById('detail-panel').classList.remove('open');
  }}
}}

function showDetail(a) {{
  document.getElementById('detail-name').textContent = a.name || a.filename;
  const grid = document.getElementById('detail-grid');
  grid.innerHTML = DETAIL_FIELDS.map(f => {{
    let val = a[f] || '—';
    if (f === 'linkedin' || f === 'github') {{
      val = val !== '—' ? `<a href="${{val}}" target="_blank">${{val}}</a>` : '—';
    }} else {{
      val = esc(val);
    }}
    return `<div class="detail-field"><div class="label">${{f}}</div><div class="value">${{val}}</div></div>`;
  }}).join('');
  document.getElementById('detail-panel').classList.add('open');
  document.getElementById('detail-panel').scrollIntoView({{behavior:'smooth', block:'nearest'}});
}}

function renderCheckboxes() {{
  const wrap = document.getElementById('candidate-checkboxes');
  wrap.innerHTML = APPLICANTS.map(a => {{
    const label = a.name || a.filename;
    const chk = compareSet.has(a.filename) ? ' checked' : '';
    const disabled = (!compareSet.has(a.filename) && compareSet.size >= 4) ? ' disabled' : '';
    return `<label><input type="checkbox"${{chk}}${{disabled}}
      onchange="toggleCompare('${{a.filename}}', this.checked)"> ${{esc(label)}}</label>`;
  }}).join('');
}}

function toggleCompare(filename, on) {{
  if (on) {{ if (compareSet.size < 4) compareSet.add(filename); }}
  else compareSet.delete(filename);
  renderCheckboxes();
  renderCompare();
}}

function renderCompare() {{
  const grid = document.getElementById('compare-grid');
  const highlight = (document.getElementById('highlight-skill').value || '').toLowerCase();
  const selected = APPLICANTS.filter(a => compareSet.has(a.filename));

  if (selected.length < 2) {{
    grid.innerHTML = '<div class="empty-state">Select at least 2 applicants above to compare them.</div>';
    grid.style.gridTemplateColumns = '';
    return;
  }}

  grid.style.gridTemplateColumns = `repeat(${{selected.length}}, 1fr)`;
  grid.innerHTML = selected.map(a => {{
    const fields = COMPARE_FIELDS.map(f => {{
      let val = esc(a[f] || '—');
      if (highlight && f === 'skills' && (a[f]||'').toLowerCase().includes(highlight)) {{
        const re = new RegExp('(' + highlight.replace(/[.*+?^${{}}()|[\\]\\\\]/g,'\\\\$&') + ')', 'gi');
        val = val.replace(re, '<span class="highlight">$1</span>');
      }}
      return `<div class="cmp-field"><div class="label">${{f}}</div><div class="value">${{val}}</div></div>`;
    }}).join('');
    return `<div class="compare-col"><h3>${{esc(a.name || a.filename)}}</h3>${{fields}}</div>`;
  }}).join('');
}}

function esc(str) {{
  return String(str || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}}

// Init
document.getElementById('total-badge').textContent = APPLICANTS.length + ' applicants';
renderTable();
renderCheckboxes();
renderCompare();
</script>
</body>
</html>
"""


def main():
    if not OUTPUT_XLSX.exists():
        print(f"output.xlsx not found. Run python parse_resumes.py first.")
        sys.exit(1)

    records = load_data()
    data_json = json.dumps(records, ensure_ascii=False, indent=2)
    html = HTML_TEMPLATE.format(data=data_json)

    OUTPUT_HTML.write_text(html, encoding="utf-8")
    print(f"Written: {OUTPUT_HTML}  ({len(records)} applicants)")
    print(f"Open it with:  xdg-open {OUTPUT_HTML}")


if __name__ == "__main__":
    main()
