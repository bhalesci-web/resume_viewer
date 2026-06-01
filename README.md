
# Resume Viewer

A two-step pipeline that parses PDF resumes, extracts structured fields, and generates a self-contained HTML file for reviewing and comparing applicants in any browser — no server required.

Please note that example resumes in resumes/ are dummy documents for testing.

## Setup

Requires Python 3.10+ and [uv](https://github.com/astral-sh/uv).

```bash
uv venv .venv
uv pip install -r requirements.txt
```

## Usage

### 1. Add resumes

Drop PDF files into the `resumes/` directory.

### 2. Parse resumes → spreadsheet

```bash
.venv/bin/python parse_resumes.py
```

Reads every PDF in `resumes/`, extracts fields, and writes `output.xlsx`. Each row is one applicant.

**Extracted fields:** name, email, phone, LinkedIn, GitHub, summary, skills, work experience, number of roles, education, certifications, projects.

### 3. Generate the HTML viewer

```bash
.venv/bin/python generate_html.py
```

Reads `output.xlsx` and writes `index.html` with all applicant data embedded directly in the file.

### 4. Open in browser

```bash
xdg-open index.html   # Linux
open index.html        # macOS
```

Or double-click `index.html` in your file manager. No internet connection required.

## File Structure

```
resume_viewer/
├── resumes/            ← drop PDF resumes here
├── parse_resumes.py    ← step 1: PDF → output.xlsx
├── generate_html.py    ← step 2: output.xlsx → index.html
├── output.xlsx         ← generated spreadsheet (gitignore if sensitive)
├── index.html          ← generated viewer (gitignore if sensitive)
└── requirements.txt
```

## HTML Viewer Features

**Overview tab**
- Sortable table of all applicants (click any column header)
- Filter by name/filename or by skill keyword
- Click a row to expand the full applicant record below the table

**Side-by-Side Compare tab**
- Select 2–4 applicants using the checkboxes (clicking a row in Overview pre-selects them)
- All fields displayed in parallel columns
- Skill highlight: type a keyword to highlight matching skills in green

## Limitations

- **Multi-column PDF layouts** may have text extracted in the wrong reading order, causing garbled experience/skills fields. Single-column layouts parse reliably.
- **Experience parsing** works best when job date ranges appear on the same line as the title and company. Non-standard formats may misparse role counts.
- If extraction accuracy is insufficient, the `extract_*` functions in `parse_resumes.py` can be replaced with Claude API calls for LLM-based field extraction.

## Updating

When new resumes are added, re-run both scripts:

```bash
.venv/bin/python parse_resumes.py && .venv/bin/python generate_html.py
```

Then refresh the browser tab.
