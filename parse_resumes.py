"""
Parse PDFs from ./resumes/, extract fields via regex/heuristics,
and write results to output.xlsx.
"""

import re
import sys
from pathlib import Path

import pandas as pd
import pdfplumber

RESUMES_DIR = Path(__file__).parent / "resumes"
OUTPUT_PATH = Path(__file__).parent / "output.xlsx"

# ---------------------------------------------------------------------------
# Text extraction
# ---------------------------------------------------------------------------

def extract_text(pdf_path: Path) -> str:
    text_parts = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                text_parts.append(text)
    return "\n".join(text_parts)


# ---------------------------------------------------------------------------
# Field extractors
# ---------------------------------------------------------------------------

EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+\.[a-zA-Z]{2,}", re.IGNORECASE)
PHONE_RE = re.compile(
    r"(\+?1[\s.-]?)?(\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4})"
)
LINKEDIN_RE = re.compile(r"linkedin\.com/in/[\w-]+", re.IGNORECASE)
GITHUB_RE = re.compile(r"github\.com/[\w-]+", re.IGNORECASE)
URL_RE = re.compile(r"https?://\S+", re.IGNORECASE)

# Section header keywords mapped to canonical names
SECTION_KEYWORDS = {
    "experience": ["experience", "work experience", "employment", "work history", "professional experience"],
    "education": ["education", "academic background", "academic history", "qualifications"],
    "skills": ["skills", "technical skills", "core competencies", "competencies", "technologies", "tools"],
    "summary": ["summary", "objective", "profile", "about me", "professional summary"],
    "certifications": ["certifications", "certificates", "licenses", "accreditations"],
    "projects": ["projects", "personal projects", "notable projects"],
}


def find_email(text: str) -> str:
    m = EMAIL_RE.search(text)
    return m.group(0) if m else ""


def find_phone(text: str) -> str:
    m = PHONE_RE.search(text)
    return m.group(0).strip() if m else ""


def find_linkedin(text: str) -> str:
    m = LINKEDIN_RE.search(text)
    if m:
        return "https://" + m.group(0)
    # also check cleaned URLs
    for url in URL_RE.findall(text):
        if "linkedin.com/in/" in url.lower():
            return url
    return ""


def find_github(text: str) -> str:
    m = GITHUB_RE.search(text)
    if m:
        return "https://" + m.group(0)
    for url in URL_RE.findall(text):
        if "github.com/" in url.lower() and "/in/" not in url.lower():
            return url
    return ""


def find_name(text: str) -> str:
    """
    Heuristic: name is typically the first non-empty, non-contact line —
    short (2-4 words), no digits, no @.
    """
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        if "@" in line or re.search(r"\d{3}", line):
            continue
        words = line.split()
        if 2 <= len(words) <= 5 and all(re.match(r"[A-Za-z.'-]+$", w) for w in words):
            return line
    return ""


def _build_section_map(text: str) -> dict[str, str]:
    """
    Split text into sections keyed by canonical section name.
    Returns a dict: canonical_name -> section body text.
    """
    lines = text.splitlines()
    # Build a flat list of (line_index, canonical_name) for detected headers
    header_positions: list[tuple[int, str]] = []
    for i, line in enumerate(lines):
        normalized = line.strip().lower().rstrip(":")
        for canonical, keywords in SECTION_KEYWORDS.items():
            if normalized in keywords:
                header_positions.append((i, canonical))
                break

    if not header_positions:
        return {}

    sections: dict[str, str] = {}
    for idx, (pos, name) in enumerate(header_positions):
        start = pos + 1
        end = header_positions[idx + 1][0] if idx + 1 < len(header_positions) else len(lines)
        body = "\n".join(lines[start:end]).strip()
        # If same section appears multiple times, append
        if name in sections:
            sections[name] = sections[name] + "\n" + body
        else:
            sections[name] = body

    return sections


def extract_skills(section_text: str) -> str:
    if not section_text:
        return ""
    # Split on common delimiters: commas, bullets, pipes, newlines
    raw = re.split(r"[,|\n•·▪▸\-–]+", section_text)
    skills = [s.strip() for s in raw if s.strip() and len(s.strip()) < 60]
    return ", ".join(skills)


def extract_summary(section_text: str) -> str:
    if not section_text:
        return ""
    # Collapse whitespace and return first ~300 chars
    collapsed = " ".join(section_text.split())
    return collapsed[:400]


def extract_experience_entries(section_text: str) -> list[dict]:
    """
    Returns a list of job dicts with keys: title, company, dates, description.
    Uses heuristics: date ranges signal the boundary of a new role.
    """
    if not section_text:
        return []

    DATE_RANGE_RE = re.compile(
        r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec|January|February|"
        r"March|April|June|July|August|September|October|November|December)?"
        r"\s*\d{4}\s*[-–—to]+\s*(Present|Current|\d{4})",
        re.IGNORECASE,
    )

    lines = section_text.splitlines()
    entries = []
    current: dict = {}
    body_lines: list[str] = []

    def flush():
        if current:
            current["description"] = " ".join(body_lines).strip()
            entries.append(dict(current))
        current.clear()
        body_lines.clear()

    for line in lines:
        line_stripped = line.strip()
        if not line_stripped:
            continue
        date_match = DATE_RANGE_RE.search(line_stripped)
        if date_match:
            # This line likely contains a date range → new entry boundary
            # Try to parse company/title from surrounding context
            flush()
            current["dates"] = date_match.group(0).strip()
            # Everything before the date on the same line may be title/company
            before = line_stripped[: date_match.start()].strip().rstrip("|–—-,").strip()
            parts = re.split(r"[|@,–—-]+", before)
            parts = [p.strip() for p in parts if p.strip()]
            current["title"] = parts[0] if len(parts) > 0 else ""
            current["company"] = parts[1] if len(parts) > 1 else ""
        elif current and not current.get("company") and line_stripped:
            # Line after dates line is often the company (if not already parsed)
            if not current["company"]:
                current["company"] = line_stripped
            else:
                body_lines.append(line_stripped)
        elif current:
            body_lines.append(line_stripped)

    flush()
    return entries


def format_experience(entries: list[dict]) -> str:
    if not entries:
        return ""
    parts = []
    for e in entries:
        title = e.get("title", "")
        company = e.get("company", "")
        dates = e.get("dates", "")
        header = " | ".join(filter(None, [title, company, dates]))
        parts.append(header)
    return "; ".join(parts)


def extract_education_entries(section_text: str) -> str:
    if not section_text:
        return ""
    DEGREE_RE = re.compile(
        r"\b(B\.?S\.?|B\.?A\.?|M\.?S\.?|M\.?A\.?|MBA|PhD|Ph\.D|Associate|Bachelor|Master|Doctor)\b",
        re.IGNORECASE,
    )
    lines = [l.strip() for l in section_text.splitlines() if l.strip()]
    relevant = []
    for line in lines:
        if DEGREE_RE.search(line) or re.search(r"\d{4}", line):
            relevant.append(line)
    return "; ".join(relevant) if relevant else "; ".join(lines[:3])


def extract_certifications(section_text: str) -> str:
    if not section_text:
        return ""
    lines = [l.strip() for l in section_text.splitlines() if l.strip()]
    return "; ".join(lines[:10])


# ---------------------------------------------------------------------------
# Main parsing
# ---------------------------------------------------------------------------

def parse_resume(pdf_path: Path) -> dict:
    text = extract_text(pdf_path)
    sections = _build_section_map(text)

    exp_entries = extract_experience_entries(sections.get("experience", ""))
    years_exp = len(exp_entries)  # rough proxy

    return {
        "filename": pdf_path.name,
        "name": find_name(text),
        "email": find_email(text),
        "phone": find_phone(text),
        "linkedin": find_linkedin(text),
        "github": find_github(text),
        "summary": extract_summary(sections.get("summary", "")),
        "skills": extract_skills(sections.get("skills", "")),
        "experience": format_experience(exp_entries),
        "experience_roles": years_exp,
        "education": extract_education_entries(sections.get("education", "")),
        "certifications": extract_certifications(sections.get("certifications", "")),
        "projects": sections.get("projects", "")[:300],
    }


def main():
    pdf_files = sorted(RESUMES_DIR.glob("*.pdf"))
    if not pdf_files:
        print(f"No PDF files found in {RESUMES_DIR}. Drop resumes there and re-run.")
        sys.exit(0)

    print(f"Found {len(pdf_files)} resume(s). Parsing...")
    records = []
    for pdf in pdf_files:
        print(f"  Parsing: {pdf.name}")
        try:
            record = parse_resume(pdf)
            records.append(record)
        except Exception as exc:
            print(f"  ERROR parsing {pdf.name}: {exc}")

    df = pd.DataFrame(records)

    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Applicants")
        ws = writer.sheets["Applicants"]
        # Auto-size columns
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 60)

    print(f"\nSpreadsheet written to: {OUTPUT_PATH}")
    print(f"Parsed {len(records)} applicant(s).")


if __name__ == "__main__":
    main()
