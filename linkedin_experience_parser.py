#!/usr/bin/env python3
import sys
import re
import json
from dataclasses import dataclass
from typing import List, Optional
from pathlib import Path

from bs4 import BeautifulSoup
from openpyxl import Workbook


@dataclass
class ExperienceItem:
    company: str
    title: str
    start_date: str
    end_date: str
    description: str


# ---------- TEXT PARSING (generic, based on your example layout) ----------

def _looks_like_company(s: str) -> bool:
    """Heuristic: line is likely a company name rather than a job title."""
    s = s.strip()
    if not s:
        return False
    if ".com" in s.lower() or ".io" in s.lower() or ".co" in s.lower():
        return True
    # Common job title words → not a company
    job_title_words = (
        "developer",
        "engineer",
        "leader",
        "manager",
        "analyst",
        "specialist",
        "coordinator",
        "director",
        "architect",
        "assistant",
        "consultant",
        "pmo",
        "responsable",
        "freight",
        "forwarder",
    )
    lower = s.lower()
    if any(w in lower for w in job_title_words):
        return False
    # Single word or multi-word that doesn't look like a title (e.g. DemocracyOS, Baufest, Repsol YPF)
    return True


def _parse_dates(line: str):
    # Example: "Nov 2025 - Present · 4 mos" or "Feb 2015 - Jul 2017 · 2 yrs 6 mos"
    parts = [p.strip() for p in line.split("·")]
    date_range = parts[0] if parts else ""
    start_date, end_date = "", ""
    if " - " in date_range:
        dr_parts = [p.strip() for p in date_range.split(" - ", 1)]
        start_date = dr_parts[0]
        end_date = dr_parts[1] if len(dr_parts) > 1 else ""
    return start_date, end_date


def parse_experience_text(text: str) -> List[ExperienceItem]:
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    
    # Skip "Experience" header
    if lines and lines[0].lower() == "experience":
        lines = lines[1:]
    
    items: List[ExperienceItem] = []
    i = 0
    current_company = ""
    
    # Match either \"Mon 1998 - ...\" or pure \"1998 - 2000\" style ranges.
    date_pattern = re.compile(
        r"((Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{4}\s*-\s*.+|"
        r"\b\d{4}\b\s*-\s*.+)",
        re.IGNORECASE,
    )
    # Used for both "2 yrs 6 mos" and "Full-time · 2 yrs 6 mos" styles.
    duration_pattern = re.compile(r"\b\d+\s*(yr|yrs|mo|mos|month|months|year|years)\b", re.IGNORECASE)
    employment_types = {"full-time", "part-time", "contract", "freelance", "internship", "self-employed", "apprenticeship", "permanent"}
    skip_words = {"show all", "show less", "see more"}
    
    def is_date_line(s: str) -> bool:
        return bool(date_pattern.search(s))
    
    def is_duration_line(s: str) -> bool:
        return bool(duration_pattern.search(s))

    def is_company_meta_line(s: str) -> bool:
        """
        A company header in some LinkedIn layouts is:
          Company
          Full-time · 3 yrs 5 mos
        (or just "3 yrs 5 mos").
        """
        lower = s.strip().lower()
        if not lower:
            return False
        if is_duration_line(s):
            return True
        if "·" in lower:
            left = lower.split("·", 1)[0].strip()
            if left in employment_types and is_duration_line(s):
                return True
        return False

    def format_company(company_line: str, meta_line: str) -> str:
        meta = meta_line.strip()
        if "·" in meta:
            left = meta.split("·", 1)[0].strip()
            # Only persist "· Internship" in the company label; others like
            # "Permanent", "Apprenticeship" shouldn't be baked into the name.
            if left.lower() == "internship":
                return f"{company_line.strip()} · {left}"
        return company_line.strip()
    
    while i < len(lines):
        line = lines[i]
        
        if line.lower() in skip_words:
            i += 1
            continue
        
        is_date = is_date_line(line)
        is_employment = line.lower() in employment_types
        
        if is_date or is_employment:
            i += 1
            continue
        
        # Line is neither date nor employment: could be Company, or Title
        if i + 1 >= len(lines):
            i += 1
            continue
        
        next_line = lines[i + 1]
        
        # Pattern: explicit company header before roles:
        #   HIGHTEKERS
        #   Permanent · 2 yrs 2 mos
        #   Hybrid
        #   Business Developer Benelux
        if is_company_meta_line(next_line) and _looks_like_company(line):
            current_company = format_company(line, next_line)
            i += 2
            continue
        
        # Pattern: "Title" followed by "Full-time" (etc.) then date
        if next_line.lower() in employment_types:
            title = line
            i += 2  # consumed title and employment
            start_date, end_date = "", ""
            if i < len(lines) and is_date_line(lines[i]):
                start_date, end_date = _parse_dates(lines[i])
                i += 1
            description_parts = []
            while i < len(lines):
                nl = lines[i]
                if nl.lower() in skip_words:
                    break
                if is_duration_line(nl):
                    break
                if i + 1 < len(lines) and is_company_meta_line(lines[i + 1]) and _looks_like_company(nl):
                    break
                # Stop if next is employment or date (new role at same company)
                if i + 1 < len(lines) and (lines[i + 1].lower() in employment_types or is_date_line(lines[i + 1])):
                    break
                # If next two are "Company" then "Date", this line is title of next role — don't add, break
                if i + 2 < len(lines) and is_date_line(lines[i + 2]) and lines[i + 1].lower() not in employment_types and not is_date_line(lines[i + 1]):
                    if _looks_like_company(lines[i + 1]):
                        break
                description_parts.append(nl)
                i += 1
            description = " ".join(description_parts).strip()
            if title and current_company:
                items.append(ExperienceItem(company=current_company, title=title, start_date=start_date, end_date=end_date, description=description))
            continue
        
        # Pattern: "Title" followed by "Date" (same company, no employment line)
        if is_date_line(next_line):
            title = line
            start_date, end_date = _parse_dates(next_line)
            i += 2
            description_parts = []
            while i < len(lines):
                nl = lines[i]
                if nl.lower() in skip_words:
                    break
                if is_duration_line(nl):
                    break
                if i + 1 < len(lines) and is_company_meta_line(lines[i + 1]) and _looks_like_company(nl):
                    break
                if i + 1 < len(lines) and (lines[i + 1].lower() in employment_types or is_date_line(lines[i + 1])):
                    break
                if i + 2 < len(lines) and is_date_line(lines[i + 2]) and lines[i + 1].lower() not in employment_types and not is_date_line(lines[i + 1]):
                    if _looks_like_company(lines[i + 1]):
                        break
                description_parts.append(nl)
                i += 1
            description = " ".join(description_parts).strip()
            if title and current_company:
                items.append(ExperienceItem(company=current_company, title=title, start_date=start_date, end_date=end_date, description=description))
            continue
        
        # Pattern: \"Title\" followed by \"Company\" followed by \"Date\"
        # Examples from Antoine's profile:
        #   Corporate Social Responsibility Manager
        #   Well'Come
        #   Dec 2020 - Aug 2021 · 9 mos
        #   Purchasing/Sourcing Assistant
        #   Peg  · Internship
        #   May 2021 - Jul 2021 · 3 mos
        if i + 2 < len(lines) and is_date_line(lines[i + 2]):
            possible_company = next_line
            if (
                _looks_like_company(possible_company)
                and not is_date_line(possible_company)
                and possible_company.lower() not in employment_types
                and not is_company_meta_line(possible_company)
            ):
                title = line
                company = possible_company
                start_date, end_date = _parse_dates(lines[i + 2])
                i += 3
                current_company = company
                description_parts = []
                while i < len(lines):
                    nl = lines[i]
                    if nl.lower() in skip_words:
                        break
                    if is_duration_line(nl):
                        break
                    if i + 1 < len(lines) and is_company_meta_line(lines[i + 1]) and _looks_like_company(nl):
                        break
                    if i + 1 < len(lines) and (lines[i + 1].lower() in employment_types or is_date_line(lines[i + 1])):
                        break
                    if i + 2 < len(lines) and is_date_line(lines[i + 2]) and lines[i + 1].lower() not in employment_types and not is_date_line(lines[i + 1]) and _looks_like_company(lines[i + 1]):
                        break
                    description_parts.append(nl)
                    i += 1
                description = " ".join(description_parts).strip()
                if title and company:
                    items.append(ExperienceItem(company=company, title=title, start_date=start_date, end_date=end_date, description=description))
                continue

        # Unrecognized: treat as description of previous or skip
        i += 1
    
    return items


# ---------- HTML HANDLING + EXPERIENCE SECTION EXTRACTION ----------

SECTION_END_MARKERS = {
    "education",
    "skills",
    "licenses & certifications",
    "licenses and certifications",
    "recommendations",
    "accomplishments",
    "interests",
}


def extract_experience_text_from_html(html: str) -> str:
    soup = BeautifulSoup(html, "html.parser")

    # 1) Try to find an element whose visible text is exactly "Experience"
    exp_heading = None
    for tag in soup.find_all(["h2", "h3", "span", "div"]):
        txt = tag.get_text(strip=True)
        if txt == "Experience":
            exp_heading = tag
            break

    if exp_heading:
        # Prefer the nearest section ancestor, otherwise use parent container
        section = exp_heading.find_parent("section")
        if section is None:
            section = exp_heading.parent
        exp_text = section.get_text("\n", strip=True)
        return exp_text

    # 2) Fallback: work from full page text, slice between "Experience" and next big section
    full_text = soup.get_text("\n", strip=True)
    lines = [l.strip() for l in full_text.splitlines() if l.strip()]

    exp_start = None
    for i, line in enumerate(lines):
        if line.strip() == "Experience":
            exp_start = i
            break

    if exp_start is None:
        return ""  # Experience not found

    # Collect until a line that looks like the start of another main section
    collected: List[str] = []
    for line in lines[exp_start:]:
        lower = line.lower()
        if lower in SECTION_END_MARKERS and collected:
            break
        collected.append(line)

    return "\n".join(collected)


# ---------- XLSX WRITER ----------

def write_experience_to_xlsx(items: List[ExperienceItem], out_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Experience"

    # Header
    ws.append(["Company", "Job Title", "Start Period", "End Period", "Description"])

    # Rows
    for it in items:
        ws.append([it.company, it.title, it.start_date, it.end_date, it.description])

    wb.save(str(out_path))


# ---------- CLI ----------

def main():
    if len(sys.argv) < 2 or len(sys.argv) > 3:
        print("Usage: python linkedin_experience_parser.py profile.html [output.xlsx]")
        sys.exit(1)

    html_path = Path(sys.argv[1]).resolve()
    if not html_path.is_file():
        print(f"File not found: {html_path}", file=sys.stderr)
        sys.exit(1)

    # Output in the same folder as the script when path is relative
    script_dir = Path(__file__).resolve().parent
    if len(sys.argv) == 3:
        out_path = Path(sys.argv[2])
        if not out_path.is_absolute():
            out_path = script_dir / out_path
    else:
        out_path = script_dir / "experience.xlsx"

    html = html_path.read_text(encoding="utf-8", errors="ignore")
    exp_text = extract_experience_text_from_html(html)

    if not exp_text.strip():
        print("Could not find an 'Experience' section in the HTML.", file=sys.stderr)
        sys.exit(1)

    items = parse_experience_text(exp_text)

    if not items:
        print("No experience entries parsed (heuristics may need tweaking).", file=sys.stderr)
    else:
        write_experience_to_xlsx(items, out_path)
        print(f"Wrote {len(items)} experience rows to {out_path}")


if __name__ == "__main__":
    main()