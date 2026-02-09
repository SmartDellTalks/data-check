"""
datacheck.py  —  CSV Lead Data Validator
=========================================
Reads an input CSV (tab-separated), validates each row according to its
"sub status" column, and writes an output CSV with Result and Comment columns.

Usage:
    python datacheck.py                            # defaults: input.csv -> output.csv
    python datacheck.py -i leads.csv -o results.csv
"""

import argparse
import csv
import re
import sys
from pathlib import Path

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Title keywords mapped to a numeric level for comparison.
# Higher number = more senior.
TITLE_LEVEL_KEYWORDS = {
    # Individual contributor levels
    "intern": 0,
    "entry": 1,
    "associate": 2,
    "analyst": 3,
    "coordinator": 4,
    "specialist": 5,
    "senior employee": 6,
    "supervisor": 7,
    "administrator": 8,
    "engineer": 9,
    "developer": 9,
    "architect": 10,
    # Management levels
    "manager": 11,
    "controller": 11,
    "senior manager": 12,
    "sr. manager": 12,
    "sr manager": 12,
    # Director levels
    "director": 13,
    "senior director": 14,
    "sr. director": 14,
    "sr director": 14,
    "head": 14,
    "group": 14,
    "general manager": 13,
    "lead": 11,
    # VP levels
    "managing director": 15,
    "executive director": 15,
    "vp": 15,
    "vice president": 15,
    "avp": 15,
    "svp": 16,
    "evp": 17,
    "executive vice president": 17,
    # C-suite / Partner / Owner
    "partner": 18,
    "c-level": 19,
    "ceo": 19,
    "cfo": 19,
    "cto": 19,
    "cio": 19,
    "ciso": 19,
    "coo": 19,
    "cmo": 19,
    "chief": 19,
    "president": 20,
    "owner": 21,
    "founder": 22,
    "co-founder": 22,
    # Advisor — treated roughly as specialist/senior employee level
    "advisor": 6,
}


def _level_index(keyword: str) -> int:
    """Return the numeric level index for a keyword, or -1 if unknown."""
    return TITLE_LEVEL_KEYWORDS.get(keyword.strip().lower(), -1)


def _min_level_index(level_str: str) -> int:
    """
    Parse a minimum level string like 'Director +', 'Manager+', 'Sr. Manager+'
    and return the corresponding numeric index.  The '+' means *at least* that level.
    """
    cleaned = level_str.strip().rstrip("+").strip().lower()
    idx = _level_index(cleaned)
    if idx >= 0:
        return idx
    # Try partial match
    for key, val in TITLE_LEVEL_KEYWORDS.items():
        if cleaned in key or key in cleaned:
            return val
    return -1


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def safe_str(value) -> str:
    """Return a stripped string; treat NaN / None as empty."""
    if value is None:
        return ""
    s = str(value).strip()
    if s.lower() in ("nan", "none"):
        return ""
    return s


def strip_html(text: str) -> str:
    """Remove HTML tags and return plain text."""
    if not text:
        return ""
    soup = BeautifulSoup(text, "html.parser")
    return soup.get_text(separator=" ").strip()


def parse_employees(emp_str: str) -> int | None:
    """
    Parse employee-count strings like '501-1,000', '10,001+', '51-200'
    and return the *lower bound* as an integer, or None if unparseable.
    """
    emp_str = safe_str(emp_str).replace(",", "")
    if not emp_str:
        return None
    m = re.match(r"(\d+)", emp_str)
    if m:
        return int(m.group(1))
    return None


def parse_req_fields(req: str) -> dict:
    """
    Split the requirement string on '|' and return a dict of field->value.
    Keys are normalised to lower-case.  HTML is stripped from Comments.
    """
    result = {}
    if not req:
        return result

    # Locate the Comments field (everything after "| Comments:")
    comments_value = ""
    main_part = req

    comments_match = re.search(r'\|\s*Comments\s*:', req, re.IGNORECASE)
    if comments_match:
        comments_value = req[comments_match.end():].strip()
        main_part = req[:comments_match.start()]

    # Parse pipe-separated fields from the main part
    parts = main_part.split("|")
    for part in parts:
        part = part.strip()
        if not part:
            continue

        # Detect compound job-titles blocks that lack a standard field label
        # e.g. "IT Architect, Manager+ with keywords in title: Cloud, Security, ..."
        if re.search(r"with\s+keywords?\s+in\s+title\s*:", part, re.IGNORECASE):
            # Check if it starts with a known field prefix
            first_colon = part.find(":")
            prefix = part[:first_colon].strip().lower() if first_colon != -1 else ""
            known = {"geo", "job_functions", "job_level", "keywords", "company_size",
                      "industry", "limit_per_company", "job_titles_/_functions",
                      "job titles / functions", "geoq"}
            if prefix.replace(" ", "_") not in known and "job" not in prefix:
                result["job_titles_raw"] = part
                continue

        colon_idx = part.find(":")
        if colon_idx == -1:
            # Standalone fragment — might be a raw job-titles block
            result.setdefault("job_titles_raw", part)
            continue
        key = part[:colon_idx].strip().lower().replace(" ", "_")
        val = part[colon_idx + 1:].strip()
        result[key] = val

    # Store comments
    result["comments"] = strip_html(comments_value)
    result["comments_raw"] = comments_value
    return result


def _split_keywords(text: str) -> list[str]:
    """
    Split a keyword string on commas and semicolons.
    Also expands 'X / Y' alternatives into separate tokens.
    """
    parts = re.split(r"[;,]", text)
    expanded = []
    for p in parts:
        p = p.strip()
        if not p:
            continue
        # Expand slash-alternatives like "Network / Networking"
        if " / " in p:
            for sub in p.split(" / "):
                sub = sub.strip()
                if sub:
                    expanded.append(sub)
        else:
            expanded.append(p)
    return expanded


def _parse_compound_requirement(text: str) -> dict:
    """
    Parse compound requirement strings like:
      'IT Architect, Manager+ with keywords in title: Cloud, Security, Network / Networking'

    Returns a dict: { 'min_level': str, 'keywords': [str, ...] }
    """
    result = {"min_level": None, "keywords": []}

    kw_match = re.search(r"with\s+keywords?\s+in\s+title\s*:\s*(.+)", text, re.IGNORECASE)
    if kw_match:
        result["keywords"] = _split_keywords(kw_match.group(1))
        # Level part is everything before "with keywords"
        level_part = text[:kw_match.start()].strip()
        # Look for level indicators like "Manager+", "Architect, Manager+"
        level_match = re.search(r"([\w.\s]+)\+", level_part)
        if level_match:
            result["min_level"] = level_match.group(1).strip()

    return result


def extract_title_keywords_from_req(req_fields: dict) -> list[str]:
    """
    Pull usable keywords from the requirements.  Combines explicit Keywords
    field and any keywords mentioned in Comments or Job Titles / Functions.
    """
    keywords = []

    # From the explicit Keywords field
    kw_val = req_fields.get("keywords", "")
    if kw_val and kw_val.strip() not in ("-", ""):
        # Handle numbered keyword groups: "1. Keywords: X, Y Job Area: Z  2. Keywords: ..."
        kw_matches = re.findall(r"Keywords?:\s*([^|]+?)(?:\s+Job\s+Area|\s+\d+\.|$)", kw_val, re.IGNORECASE)
        if kw_matches:
            for m in kw_matches:
                keywords.extend(_split_keywords(m))
        else:
            keywords.extend(_split_keywords(kw_val))

    # From Job Titles / Functions field
    for key in ("job_titles_/_functions",):
        val = req_fields.get(key, "")
        if val and val.strip() not in ("-", ""):
            # Check for "with keywords in title:" pattern
            compound = _parse_compound_requirement(val)
            if compound["keywords"]:
                keywords.extend(compound["keywords"])
            else:
                keywords.extend(_split_keywords(val))

    # Also from the raw job_titles_raw fallback
    raw = req_fields.get("job_titles_raw", "")
    if raw:
        compound = _parse_compound_requirement(raw)
        if compound["keywords"]:
            keywords.extend(compound["keywords"])

    # Also grab keywords from comments
    comments = req_fields.get("comments", "")
    kw_comment_matches = re.findall(
        r"Keywords?:\s*([^|]+?)(?:\s*Job\s*(?:Area|Level)|Industry|Comment|$)",
        comments, re.IGNORECASE
    )
    for m in kw_comment_matches:
        keywords.extend(_split_keywords(m))

    return list(set(k.lower().strip() for k in keywords if k.strip() and k.strip() != "-"))


def get_min_level_from_req(req_fields: dict) -> int:
    """
    Determine the minimum job-level index required, from Job_level field,
    Job Titles compound requirement, or Comments.
    """
    # 1) Explicit job_level field
    level_str = req_fields.get("job_level", "")
    if level_str and level_str.strip().lower() not in ("", "-", "see comment"):
        # Handle complex formats like "ANY level: IT Security; ..."
        if "any" in level_str.lower():
            return -1  # "ANY" means no specific level restriction
        return _min_level_index(level_str)

    # 2) From Job Titles / Functions compound requirement
    for key in ("job_titles_/_functions", "job_titles_raw"):
        val = req_fields.get(key, "")
        if val:
            compound = _parse_compound_requirement(val)
            if compound["min_level"]:
                return _min_level_index(compound["min_level"])

    # 3) Fallback: look in comments for "Job Levels:"
    comments = req_fields.get("comments", "")
    level_matches = re.findall(
        r"Job\s*Levels?:\s*([^\n<|]+?)(?:\n|$|;|\d+\))",
        comments, re.IGNORECASE
    )
    min_idx = -1
    for lm in level_matches:
        idx = _min_level_index(lm)
        if idx > min_idx:
            min_idx = idx
    return min_idx


def detect_title_level(title: str) -> int:
    """
    Determine the level of a lead's title by scanning for known level
    keywords.  Returns the *highest* matching level index.
    """
    title_lower = title.lower()
    best = -1
    # Check multi-word keys first (longest match wins)
    for kw in sorted(TITLE_LEVEL_KEYWORDS, key=len, reverse=True):
        if kw in title_lower:
            idx = TITLE_LEVEL_KEYWORDS[kw]
            if idx > best:
                best = idx
    return best


def parse_company_size_req(req_fields: dict) -> int | None:
    """
    Return the minimum company size from the requirement, or None if ANY / ABM.
    Handles '500+', '100+', 'ANY', 'ABM', etc.
    """
    raw = safe_str(req_fields.get("company_size", ""))
    if not raw or raw.lower() in ("any", "abm", "-", "any by abm"):
        return None
    m = re.match(r"(\d[\d,]*)", raw.replace(",", ""))
    if m:
        return int(m.group(1))
    return None


def title_matches_keywords(title: str, keywords: list[str]) -> bool:
    """
    Check whether the lead's title contains at least one of the required
    keywords (case-insensitive).
    """
    if not keywords:
        return True  # no keyword requirement
    title_lower = title.lower()
    for kw in keywords:
        kw = kw.strip().lower()
        if not kw:
            continue
        if kw in title_lower:
            return True
    return False


def get_job_functions_from_req(req_fields: dict) -> list[str]:
    """
    Extract job function / area strings from the requirement fields.
    These are used as flexible keyword checks against the title.
    """
    functions = []

    # Explicit job_functions field
    jf = req_fields.get("job_functions", "")
    if jf and jf.lower() not in ("", "-", "see comment"):
        # Handle "ANY level: IT Security; ..." → extract the function areas
        # Handle "Creative / Design: All Job Functions; Marketing: All Job Functions"
        # Split on semicolons first
        for segment in jf.split(";"):
            segment = segment.strip()
            if not segment:
                continue
            # Extract the functional area name (before the colon, if present)
            colon = segment.find(":")
            if colon != -1:
                area = segment[:colon].strip()
                # Remove level prefixes like "ANY level"
                area = re.sub(r"^(any|all)\s+level\s*", "", area, flags=re.IGNORECASE).strip()
                if area:
                    # Split area on commas and slashes (e.g. "IT Admin, Engineer, Specialist+")
                    for sub in _split_keywords(area):
                        sub = sub.strip().rstrip("+").strip()
                        if sub and sub.lower() not in ("all", "any"):
                            functions.append(sub)
                # Also grab what's after the colon as sub-functions
                after = segment[colon + 1:].strip()
                if after.lower() not in ("all job functions", "any", ""):
                    functions.extend(_split_keywords(after))
            else:
                functions.extend(_split_keywords(segment))

    # Also check comments for "Job Area:" entries
    comments = req_fields.get("comments", "")
    area_matches = re.findall(
        r"Job\s*Area:\s*([^\n<|]+?)(?:\n|$|\d+\))",
        comments, re.IGNORECASE
    )
    for m in area_matches:
        functions.extend(_split_keywords(m))

    return list(set(f.strip().lower() for f in functions if f.strip()))


def check_prooflink_format(prooflink: str) -> bool:
    """
    A valid prooflink is one of:
      - linkedin.com/in/   (personal LinkedIn)
      - zoominfo.com/p/
    """
    pl = prooflink.lower().strip()
    if "linkedin.com/in/" in pl:
        return True
    if "zoominfo.com/p/" in pl:
        return True
    return False


def check_prooflink_website_matches_email(prooflink: str, email: str) -> bool:
    """
    If the prooflink is an official website (not LinkedIn/ZoomInfo), check that
    its domain matches the corporate email domain.
    """
    pl = prooflink.lower().strip()
    if "linkedin.com" in pl or "zoominfo.com" in pl:
        return False  # Not a website prooflink
    # Extract domain from prooflink
    m = re.search(r"https?://(?:www\.)?([^/]+)", pl)
    if not m:
        return False
    pl_domain = m.group(1).lower()
    # Extract domain from email
    if "@" not in email:
        return False
    email_domain = email.split("@")[1].lower()
    # Compare: either exact match or one contains the other
    return (
        pl_domain == email_domain
        or pl_domain.endswith("." + email_domain)
        or email_domain.endswith("." + pl_domain)
    )


# ---------------------------------------------------------------------------
# Validators per sub-status
# ---------------------------------------------------------------------------

def validate_title_pl_summary(row: dict, req_fields: dict) -> tuple[str, str]:
    """
    Sub status: N/A: Title/PL Summary
    Check that the lead's title contains the right keywords and meets the
    minimum job level from requirements.
    """
    issues = []
    title = safe_str(row.get("title", ""))

    # --- 1) Job-level check ---
    min_level = get_min_level_from_req(req_fields)
    if min_level >= 0:
        actual_level = detect_title_level(title)
        if actual_level < min_level:
            # Friendly label for expected level
            expected_labels = [k for k, v in TITLE_LEVEL_KEYWORDS.items() if v == min_level]
            expected_label = expected_labels[0].title() if expected_labels else str(min_level)
            issues.append(
                f"Title level too low (expected {expected_label}+, "
                f"title: '{title}')"
            )

    # --- 2) Keyword / function match ---
    keywords = extract_title_keywords_from_req(req_fields)
    job_functions = get_job_functions_from_req(req_fields)
    all_keywords = list(set(keywords + job_functions))

    if all_keywords:
        if not title_matches_keywords(title, all_keywords):
            issues.append(
                f"Title '{title}' does not match required keywords/functions"
            )

    if issues:
        return "INVALID", "; ".join(issues)
    return "VALID", ""


def validate_other_auto(row: dict, req_fields: dict) -> tuple[str, str]:
    """
    Sub status: N/A: Other (auto)
    Check company and lead data against requirements:
      - company size
      - industry
      - job level
      - keywords OR job functions in title (OR logic — at least one must match)
      - email domain plausibility
    """
    issues = []
    title = safe_str(row.get("title", ""))
    email = safe_str(row.get("email", ""))
    industry = safe_str(row.get("industry", ""))
    employees_str = safe_str(row.get("employees", ""))

    # --- 1) Company size ---
    min_size = parse_company_size_req(req_fields)
    if min_size is not None:
        actual_size = parse_employees(employees_str)
        if actual_size is not None and actual_size < min_size:
            issues.append(f"Company size {employees_str} below required {min_size}+")

    # --- 2) Industry check ---
    req_industry = safe_str(req_fields.get("industry", ""))
    if req_industry and req_industry.lower() not in ("any", "abm", "-", "", "any by abm"):
        # Handle exclusion syntax: "ANY (Excluding ...)"
        excl_match = re.search(r"excluding\s+(.+?)(?:\)|$)", req_industry, re.IGNORECASE)
        if excl_match:
            excluded_raw = excl_match.group(1)
            excluded = [
                x.strip().lower().replace(": all subindustries", "").strip()
                for x in excluded_raw.split(",")
            ]
            if industry.lower() in excluded:
                issues.append(f"Industry '{industry}' is in the excluded list")
        elif req_industry.lower() != "see comment":
            allowed = [x.strip().lower() for x in re.split(r"[,;]", req_industry)]
            if industry.lower() not in allowed and "any" not in allowed:
                issues.append(f"Industry '{industry}' not in required list")

    # --- 3) Job level ---
    min_level = get_min_level_from_req(req_fields)
    if min_level >= 0:
        actual_level = detect_title_level(title)
        if actual_level < min_level:
            expected_labels = [k for k, v in TITLE_LEVEL_KEYWORDS.items() if v == min_level]
            expected_label = expected_labels[0].title() if expected_labels else str(min_level)
            issues.append(f"Title level too low (expected {expected_label}+)")

    # --- 4) Keywords OR Job functions in title (OR logic) ---
    keywords = extract_title_keywords_from_req(req_fields)
    job_functions = get_job_functions_from_req(req_fields)

    kw_match = title_matches_keywords(title, keywords) if keywords else True
    fn_match = title_matches_keywords(title, job_functions) if job_functions else True

    # If both lists exist, at least one must match
    if keywords and job_functions:
        if not kw_match and not fn_match:
            issues.append(
                f"Title '{title}' does not match any required keywords or job functions"
            )
    elif keywords and not kw_match:
        issues.append(f"Title '{title}' does not contain required keywords")
    elif job_functions and not fn_match:
        issues.append(f"Title '{title}' does not match required job functions")

    # --- 5) Email domain plausibility ---
    company = safe_str(row.get("company", ""))
    if email and company:
        email_domain = email.split("@")[-1].lower() if "@" in email else ""
        free_domains = [
            "gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "aol.com",
            "mail.com", "protonmail.com",
        ]
        if email_domain in free_domains:
            issues.append(
                f"Email uses free provider ({email_domain}), expected corporate domain"
            )

    if issues:
        return "INVALID", "; ".join(issues)
    return "VALID", ""


def validate_prooflink(row: dict, req_fields: dict) -> tuple[str, str]:
    """
    Sub status: N/A: Prooflink
    Prooflink should be:
      - linkedin.com/in/  OR
      - zoominfo.com/p/   OR
      - An official website whose domain matches the corporate email domain.
    """
    prooflink = safe_str(row.get("prooflink", ""))
    email = safe_str(row.get("email", ""))

    if not prooflink:
        return "INVALID", "Prooflink is empty"

    is_linkedin = "linkedin.com/in/" in prooflink.lower()
    is_zoominfo = "zoominfo.com/p/" in prooflink.lower()
    is_website_match = check_prooflink_website_matches_email(prooflink, email)

    if is_linkedin or is_zoominfo or is_website_match:
        return "VALID", ""

    # Build a specific error message
    if "linkedin.com" in prooflink.lower() and not is_linkedin:
        msg = "Prooflink is LinkedIn but not a personal profile (missing /in/)"
    elif "zoominfo.com" in prooflink.lower() and not is_zoominfo:
        msg = "Prooflink is ZoomInfo but not a person page (missing /p/)"
    else:
        msg = (
            f"Prooflink '{prooflink}' is not a valid LinkedIn/in/, "
            f"ZoomInfo/p/, or website matching the email domain"
        )

    return "INVALID", msg


def validate_nwc(row: dict, req_fields: dict) -> tuple[str, str]:
    """
    Sub status: N1: NWC
    Depends on the 'status' column:
      - empty or 'valid'                        -> VALID
      - 'a'                                     -> INVALID  (retired lead)
      - '!'                                     -> INVALID  (suspicious lead)
      - 'r', 'no info', 'no company match'      -> RECHECK
    """
    status = safe_str(row.get("status", "")).lower().strip()

    if status == "" or status == "valid":
        return "VALID", ""
    if status == "a":
        return "INVALID", "Retired lead (status = 'a')"
    if status == "!":
        return "INVALID", "Suspicious lead (status = '!')"
    if status in ("r", "no info", "no company match"):
        return "RECHECK", f"Status '{status}' requires manual recheck"

    # Unknown status — flag for review
    return "RECHECK", f"Unknown status value '{status}'"


# ---------------------------------------------------------------------------
# Dispatcher
# ---------------------------------------------------------------------------

VALIDATORS = {
    "n/a: title/pl summary": validate_title_pl_summary,
    "n/a: other (auto)": validate_other_auto,
    "n/a: prooflink": validate_prooflink,
    "n1: nwc": validate_nwc,
}


def process_row(row: dict) -> tuple[str, str]:
    """
    Route a single row to the correct validator based on its 'sub status'.
    Returns (result, comment).
    """
    sub_status = safe_str(row.get("sub status", "")).lower().strip()
    req_raw = safe_str(row.get("req", ""))
    req_fields = parse_req_fields(req_raw)

    validator = VALIDATORS.get(sub_status)
    if validator is None:
        return "RECHECK", f"Unknown sub status: '{safe_str(row.get('sub status', ''))}'"

    return validator(row, req_fields)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def detect_delimiter(filepath: Path) -> str:
    """
    Auto-detect the CSV delimiter by sniffing the first few lines.
    Falls back to comma if detection fails.
    """
    with open(filepath, "r", encoding="utf-8-sig") as f:
        sample = f.read(8192)
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
        return dialect.delimiter
    except csv.Error:
        # Fallback: count tabs vs commas in the header line
        header = sample.split("\n")[0]
        if header.count("\t") > header.count(","):
            return "\t"
        return ","


def main():
    parser = argparse.ArgumentParser(description="CSV Lead Data Validator")
    parser.add_argument(
        "-i", "--input", default="input.csv",
        help="Input CSV file (comma or tab separated — auto-detected)",
    )
    parser.add_argument(
        "-o", "--output", default="output.xlsx",
        help="Output file (.xlsx for Excel with frozen header, or .csv)",
    )
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)

    if not input_path.exists():
        print(f"ERROR: Input file '{input_path}' not found.")
        sys.exit(1)

    # Detect delimiter
    delimiter = detect_delimiter(input_path)
    delim_name = "tab" if delimiter == "\t" else repr(delimiter)
    print(f"Detected delimiter: {delim_name}")

    # Read
    with open(input_path, "r", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f, delimiter=delimiter)
        fieldnames = list(reader.fieldnames or [])
        rows = list(reader)

    if not rows:
        print("WARNING: Input file is empty.")
        sys.exit(0)

    print(f"Columns found: {fieldnames}")

    # Process
    output_fieldnames = fieldnames + ["Result", "Comment"]
    results = []
    counts: dict[str, int] = {"VALID": 0, "INVALID": 0, "RECHECK": 0}

    for i, row in enumerate(rows, start=1):
        result, comment = process_row(row)
        row["Result"] = result
        row["Comment"] = comment
        results.append(row)
        counts[result] = counts.get(result, 0) + 1

    # Write output
    if output_path.suffix.lower() == ".xlsx":
        _write_xlsx(output_path, output_fieldnames, results)
    else:
        _write_csv(output_path, output_fieldnames, results, delimiter)

    total = len(results)
    print(f"Done!  Processed {total} rows.")
    print(f"  VALID   : {counts.get('VALID', 0)}")
    print(f"  INVALID : {counts.get('INVALID', 0)}")
    print(f"  RECHECK : {counts.get('RECHECK', 0)}")
    print(f"Output written to: {output_path}")


def _write_csv(output_path, fieldnames, results, delimiter):
    """Write results to a CSV file."""
    with open(output_path, "w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=fieldnames,
            delimiter=delimiter,
            extrasaction="ignore",
        )
        writer.writeheader()
        writer.writerows(results)


def _write_xlsx(output_path, fieldnames, results):
    """Write results to an Excel file with frozen header and formatting."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Validation Results"

    # -- Header row --
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    for col_idx, name in enumerate(fieldnames, start=1):
        cell = ws.cell(row=1, column=col_idx, value=name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    # -- Data rows --
    valid_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    invalid_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    recheck_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    result_col = fieldnames.index("Result") + 1

    for row_idx, row in enumerate(results, start=2):
        for col_idx, name in enumerate(fieldnames, start=1):
            ws.cell(row=row_idx, column=col_idx, value=row.get(name, ""))

        # Color the Result cell
        result_val = row.get("Result", "")
        result_cell = ws.cell(row=row_idx, column=result_col)
        if result_val == "VALID":
            result_cell.fill = valid_fill
        elif result_val == "INVALID":
            result_cell.fill = invalid_fill
        elif result_val == "RECHECK":
            result_cell.fill = recheck_fill

    # -- Freeze the first row --
    ws.freeze_panes = "A2"

    # -- Auto-filter on all columns --
    ws.auto_filter.ref = ws.dimensions

    # -- Adjust column widths (capped to avoid huge columns for req/comments) --
    MAX_WIDTH = 50
    for col_idx, name in enumerate(fieldnames, start=1):
        max_len = len(name)
        for row_idx in range(2, min(len(results) + 2, 52)):  # sample first 50 rows
            val = str(ws.cell(row=row_idx, column=col_idx).value or "")
            max_len = max(max_len, len(val))
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_len + 2, MAX_WIDTH)

    wb.save(output_path)


if __name__ == "__main__":
    main()
