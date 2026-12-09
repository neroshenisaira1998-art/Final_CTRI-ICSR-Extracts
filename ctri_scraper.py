#!/usr/bin/env python3
"""
CTRI Registry Analysis - extraction script
==========================================
Reads public CTRI record pages and fills the Excel extraction template.

Commands
--------
  auto       ONE COMMAND: finds the 2021-2025 ID range, then samples and extracts
  make-template  Write the extended blank template
  parse      Read saved .html files (offline test; no internet needed)
  probe      Show the CTRI number and registration date for given record IDs
  find-range Estimate the record-ID range for a date window (binary search)
  fetch      Fetch records listed in a text file of IDs or links
  sample     Randomly draw internal record IDs and retain eligible records

Run  python ctri_scraper.py --help  or see README.md.

The scraper PROPOSES values. Fields needing judgement (therapeutic area,
borderline codes, external publication search) are left blank or flagged in
the 'Ambiguity Flag' / 'Coder Notes' columns for a human to confirm.
"""
import argparse
import base64
import csv
import datetime as dt
import random
import re
import shutil
import sys
import time
from pathlib import Path

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook

BASE_URL = "https://ctri.nic.in/Clinicaltrials/pmaindet2.php"
WINDOW_START = dt.date(2021, 1, 1)
WINDOW_END = dt.date(2025, 12, 31)
FIRST_DATA_ROW = 3
LAST_DATA_ROW = 402  # 400 records

# Values the template dropdowns expect
SPONSOR_TYPES = [
    "Research institution and hospital", "Pharmaceutical industry - Indian",
    "Pharmaceutical industry - Global", "Medical device industry",
    "Government funding agency", "Government medical college",
    "Private medical college", "Other",
]
STATUSES = [
    "Not yet recruiting", "Open to recruitment", "Closed to recruitment of participants",
    "Completed", "Terminated", "Suspended", "Withdrawn", "Other / Not stated",
]
PHASES = [
    "Phase 0", "Phase 1", "Phase 1/Phase 2", "Phase 2", "Phase 2/Phase 3", "Phase 3",
    "Phase 3/Phase 4", "Phase 4", "Not applicable", "Other / Not stated",
]
PLACEHOLDERS = {"", "na", "n/a", "nil", "none", "not applicable", "not available",
                "tbd", "to be decided", "-", "--", "null"}
TIME_UNIT = re.compile(r"(second|sec\b|minute|min\b|hour|hr\b|day|week|wk\b|month|year|yr\b)", re.I)


# ----------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------
_MOJI = re.compile("[\u00c2-\u00f4][\u0080-\u00ff\u0152\u0153\u0160\u0161\u0178\u017d\u017e\u0192\u02c6\u02dc\u2013-\u203a\u20ac\u2122]")


_MOJI_RUN = re.compile("[\u00c2-\u00f4][\u0080-\u00bf\u0152\u0153\u0160\u0161\u0178\u017d\u017e\u0192\u02c6\u02dc\u2013-\u203a\u20ac\u2122]{1,3}")


def _to_bytes(chars):
    return b"".join(ch.encode("cp1252") if (ord(ch) > 255 or 0x80 <= ord(ch) <= 0x9f) else bytes([ord(ch)])
                    for ch in chars)


def _unmoji(m):
    seg = m.group(0)
    for k in range(len(seg), 1, -1):  # longest prefix that is valid UTF-8 wins
        try:
            return _to_bytes(seg[:k]).decode("utf-8") + seg[k:]
        except (UnicodeEncodeError, UnicodeDecodeError):
            continue
    return seg


def fix_mojibake(text):
    """CTRI stores some text as UTF-8 that was read as Windows-1252 (e.g. 'â€™' for an apostrophe). Undo that,
    one garbled sequence at a time, so a single bad sequence does not block the rest of the text."""
    if not text:
        return text
    return _MOJI_RUN.sub(_unmoji, text)


def clean(text):
    """Collapse whitespace and non-breaking spaces; repair garbled characters."""
    return re.sub(r"\s+", " ", fix_mojibake((text or "").replace("\xa0", " "))).strip()


def clean_excel_value(value):
    """Remove XML control characters that Excel/openpyxl cannot store in cells."""
    if isinstance(value, str):
        return re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", value)
    return value


def cell_text(tag, sep=" "):
    return clean(tag.get_text(sep, strip=True)) if tag is not None else ""


def parse_date(text):
    """CTRI dates are dd/mm/yyyy. Returns a date or None."""
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", text or "")
    if not m:
        return None
    d, mth, y = (int(x) for x in m.groups())
    try:
        return dt.date(y, mth, d)
    except ValueError:
        return None


def date_type(text):
    t = (text or "").lower()
    if "actual" in t:
        return "Actual"
    if any(w in t for w in ("anticipated", "estimated", "expected", "tentative")):
        return "Anticipated"
    return "Not stated"


def is_placeholder(text):
    return clean(text).lower().strip(".") in PLACEHOLDERS


def norm_hyphen(s):
    return re.sub(r"\s*-\s*", "-", (s or "").lower()).strip()


def match_list(raw, options):
    """Return the dropdown option equal to raw (ignoring case and hyphen spacing), else ''."""
    target = norm_hyphen(clean(raw))
    for opt in options:
        if norm_hyphen(opt) == target:
            return opt
    return ""


# ----------------------------------------------------------------------------
# Mapping functions (raw CTRI wording -> template dropdown values)
# ----------------------------------------------------------------------------
def map_study_type(raw):
    s = raw.lower()
    if "interventional" in s:
        return "Interventional"
    if "observational" in s:
        return "Observational"
    if "post marketing" in s or "pms" in s.split():
        return "Post Marketing Surveillance"
    if "ba/be" in s or "bioavailability" in s or "bioequivalence" in s:
        return "BA/BE"
    return "Other" if s else ""


def map_phase(raw):
    s = raw.lower()
    nums = re.findall(r"phase\s*([0-4])", s)
    if len(nums) == 1:
        return f"Phase {nums[0]}"
    if len(nums) == 2:
        cand = f"Phase {nums[0]}/Phase {nums[1]}"
        return cand if cand in PHASES else "Other / Not stated"
    if clean(s) in ("n/a", "na", "not applicable"):
        return "Not applicable"
    return "Other / Not stated" if s else ""


def map_blinding(raw):
    s = raw.lower()
    if not s:
        return ""
    if "open" in s:
        return "Open label"
    if "triple" in s:
        return "Triple blind"
    if "double" in s:
        return "Double blind"
    if "single" in s:
        return "Single blind"
    if "not applicable" in s or clean(s) in ("na", "n/a"):
        return "Not applicable"
    parts = [k for k in ("participant", "investigator", "assessor") if k in s]
    if len(parts) == 1:
        return {"participant": "Participant blinded", "investigator": "Investigator blinded",
                "assessor": "Outcome assessor blinded"}[parts[0]]
    if parts:
        return "Other combination"
    return ""


def map_intervention(raw):
    s = raw.lower()
    if re.search(r"ayurved|ayush|homoeo|homeo|siddha|unani|yoga|naturopath", s):
        return "AYUSH / Traditional medicine"
    if "drug" in s:
        return "Drug (modern medicine)"
    if re.search(r"biolog|vaccine", s):
        return "Biological / Vaccine"
    if "device" in s:
        return "Device"
    if re.search(r"procedure|surg", s):
        return "Procedure / Surgical"
    if re.search(r"behav|lifestyle|psycho", s):
        return "Behavioural / Lifestyle"
    if re.search(r"diet|supplement|nutri", s):
        return "Dietary / Supplement"
    if "diagnos" in s:
        return "Diagnostic"
    return ""


def sponsor_category(name, stype):
    """Returns (category, uncertain). Uncertain means a human should confirm."""
    n, t = name.lower(), norm_hyphen(stype)
    if re.search(r"indian council of medical research|\bicmr\b|department of (biotechnology|science|health)|"
                 r"\bdbt\b|\bdst\b|ministry of", n):
        return "Government / ICMR", False
    if t.startswith("pharmaceutical industry") or t == "medical device industry":
        return "Industry", False
    if t == "government funding agency":
        return "Government / ICMR", False
    if t in ("government medical college", "private medical college"):
        return "Academic / Institutional", False
    if t == "research institution and hospital":
        if re.search(r"universit|college|institute|research|\biit\b|\baiims\b", n):
            return "Academic / Institutional", True
        if "hospital" in n:
            return "Hospital", True
        return "", True
    return "", True


def map_status(raw):
    opt = match_list(raw, STATUSES)
    if opt:
        return opt, False
    return ("Other / Not stated", bool(clean(raw)) and clean(raw).lower() != "not applicable")


# ----------------------------------------------------------------------------
# Parsing one CTRI page
# ----------------------------------------------------------------------------
def build_row_index(soup):
    """Map first-column label -> second-column cell for the page's 2-column rows."""
    index = []
    for tr in soup.find_all("tr"):
        tds = tr.find_all("td", recursive=False)
        if len(tds) == 2:
            index.append((cell_text(tds[0]), tds[1]))
    return index


def get_cell(index, label):
    low = label.lower()
    for lab, cell in index:
        if lab.lower().startswith(low):
            return cell
    return None


def nested_pairs(cell, skip_header_words=()):
    """Rows of a nested table as (col1, col2) text pairs."""
    pairs = []
    if cell is None:
        return pairs
    for tr in cell.find_all("tr"):
        tds = tr.find_all("td")
        if not tds:
            continue
        a = cell_text(tds[0])
        b = cell_text(tds[1]) if len(tds) > 1 else ""
        if a.lower() in skip_header_words:
            continue
        pairs.append((a, b))
    return pairs


def parse_record(html, source_url=""):
    """Parse one CTRI page. Returns (row_dict, problems). row_dict keys are template headers."""
    soup = BeautifulSoup(html, "html.parser")
    index = build_row_index(soup)
    notes, flag = [], False
    row = {}

    head = get_cell(index, "CTRI Number")
    head_text = cell_text(head)
    m = re.search(r"CTRI/\d{4}/\d{2}/\d+", head_text)
    if not m:
        return None, ["No CTRI number found on page"]
    row["CTRI Number"] = m.group(0)
    row["CTRI Record URL"] = source_url
    row["Extractor ID"] = "SCRAPER"
    row["Extraction Date"] = dt.date.today()
    reg = parse_date(re.search(r"Registered on:\s*([\d/]+)", head_text).group(1)) \
        if re.search(r"Registered on:\s*([\d/]+)", head_text) else None
    row["Registered On"] = reg
    lab = re.search(r"Trial Registered (Prospectively|Retrospectively)", head_text, re.I)
    row["CTRI Prospective Label"] = lab.group(1).capitalize() if lab else "Not shown"
    row["Last Modified On"] = parse_date(cell_text(get_cell(index, "Last Modified On")))

    # --- study characteristics
    row["Study Type"] = map_study_type(cell_text(get_cell(index, "Type of Trial")))
    type_of_study = cell_text(get_cell(index, "Type of Study"))
    row["Intervention Type (coded)"] = map_intervention(type_of_study)
    if type_of_study and not row["Intervention Type (coded)"]:
        notes.append(f"Type of Study '{type_of_study}' not mapped; code Intervention Type manually.")
    row["Phase"] = map_phase(cell_text(get_cell(index, "Phase of Trial")))
    design = cell_text(get_cell(index, "Study Design"))
    row["Study Design (verbatim)"] = design
    dl = design.lower()
    if re.search(r"non[- ]?random|single arm", dl):
        row["Randomised"] = "No"
    elif "randomi" in dl:
        row["Randomised"] = "Yes"
    elif row["Study Type"] == "Observational":
        row["Randomised"] = "Not applicable"
    blind_raw = cell_text(get_cell(index, "Blinding/Masking"))
    row["Blinding / Masking"] = map_blinding(blind_raw)
    if blind_raw and not row["Blinding / Masking"]:
        notes.append(f"Blinding '{blind_raw}' not mapped; code manually.")
        flag = True
    if row["Blinding / Masking"] == "Other combination":
        notes.append(f"Blinding raw text: '{blind_raw}'.")

    cond_cell = get_cell(index, "Health Condition")
    conds = [b for a, b in nested_pairs(cond_cell, ("health type",)) if b]
    row["Health Condition (verbatim)"] = " | ".join(c.rstrip(", ") for c in conds)

    countries = get_cell(index, "Countries of Recruitment")
    ctext = cell_text(countries, "\n") if countries is not None else ""
    toks = [clean(t) for t in re.split(r"[\n,;]", countries.get_text("\n") if countries is not None else "")]
    toks = [t for t in toks if t]
    row["Countries of Recruitment"] = ", ".join(toks)
    india = any(t.lower() == "india" for t in toks)
    row["India Site Confirmed"] = "Yes" if india else "No"
    nonindian = any(t.lower() != "india" for t in toks)
    row["Non-Indian Sites Present"] = "Yes" if nonindian else "No"

    sites_text = cell_text(get_cell(index, "Sites of Study"))
    ms = re.search(r"No of Sites\s*=\s*(\d+)", sites_text)
    if ms:
        row["Number of Sites in India"] = int(ms.group(1))
        if nonindian:
            notes.append("Site count is all listed sites and may include non-Indian sites; verify.")
            flag = True

    # --- sponsor and funding
    sp_cell = get_cell(index, "Primary Sponsor")
    sp = {a.lower(): b for a, b in nested_pairs(sp_cell)}
    sp_name, sp_type_raw = sp.get("name", ""), sp.get("type of sponsor", "")
    row["Primary Sponsor Name"] = sp_name
    sp_type = match_list(sp_type_raw, SPONSOR_TYPES)
    row["Primary Sponsor Type (CTRI)"] = sp_type or sp_type_raw
    if sp_type_raw and not sp_type:
        notes.append(f"Sponsor type '{sp_type_raw}' not in dropdown list.")
    cat, unsure = sponsor_category(sp_name, sp_type_raw)
    row["Sponsor Category (coded)"] = cat
    if unsure:
        notes.append("Sponsor category needs human confirmation.")
        flag = True
    fund_cell = get_cell(index, "Source of Monetary")
    funders = [a for a, _ in nested_pairs(fund_cell) if a and not is_placeholder(a)]
    row["Source of Funding (name)"] = "; ".join(funders)

    # --- ethics and regulatory
    ec_cell = get_cell(index, "Details of Ethics Committee")
    ec_text = cell_text(ec_cell)
    mn = re.search(r"No of Ethics Committees\s*=\s*(\d+)", ec_text)
    ec_rows = [(a, b) for a, b in nested_pairs(ec_cell, ("name of committee",))
               if not a.lower().startswith("no of ethics") and a]
    ec_n = int(mn.group(1)) if mn else len(ec_rows)
    row["Number of ECs"] = ec_n
    row["EC Details Present"] = "Yes" if ec_n > 0 and ec_rows else "No"
    statuses = [b.lower() for _, b in ec_rows if b]
    if statuses:
        n_app = sum("approved" in s and "not" not in s for s in statuses)
        n_oth = len(statuses) - n_app
        if n_app == len(statuses):
            row["EC Approval Status"] = "Approved"
        elif n_app == 0 and all("submitted" in s or "review" in s for s in statuses):
            row["EC Approval Status"] = "Submitted / Under review"
        else:
            row["EC Approval Status"] = "Approved" if n_app else ""
            notes.append(f"EC status mixed: {n_app} approved, {n_oth} other of {len(statuses)}.")
    reg_cell = cell_text(get_cell(index, "Regulatory Clearance"))
    reg_val = re.sub(r"^status\s*", "", reg_cell, flags=re.I).strip().lower()
    if "not applicable" in reg_val:
        row["Regulatory Clearance (CDSCO)"] = "Not applicable"
    elif re.match(r"(yes|obtained|approved)", reg_val):
        row["Regulatory Clearance (CDSCO)"] = "Yes"
    elif re.match(r"(no\b|not obtained)", reg_val):
        row["Regulatory Clearance (CDSCO)"] = "No"
    elif reg_val:
        notes.append(f"Regulatory clearance raw text: '{reg_val}'.")

    # --- outcomes
    po_rows = [(a, b) for a, b in nested_pairs(get_cell(index, "Primary Outcome"), ("outcome",))
               if not is_placeholder(a)]
    row["Primary Outcome Present"] = "Yes" if po_rows else "No"
    row["Number of Primary Outcomes"] = len(po_rows)
    if po_rows:
        first = po_rows[0][0]
        row["Primary Outcome (verbatim)"] = (first[:500] + " [...]") if len(first) > 500 else first
        if len(po_rows) > 1:
            row["Primary Outcome (verbatim)"] += f" (+{len(po_rows) - 1} more)"
        tps = [b for _, b in po_rows]
        row["Primary Outcome Timepoint (verbatim)"] = " | ".join(t for t in tps if t)
        specific = [bool(re.search(r"\d", t) and TIME_UNIT.search(t)) for t in tps]
        row["Primary Outcome Timepoint Present"] = "Yes" if all(specific) else "No"
        if any(t and not s for t, s in zip(tps, specific)):
            notes.append("Timepoint wording is vague; confirm Timepoint Present.")
            flag = True
    else:
        row["Primary Outcome Timepoint Present"] = "No"
    so_rows = [a for a, _ in nested_pairs(get_cell(index, "Secondary Outcome"), ("outcome",))
               if not is_placeholder(a)]
    row["Secondary Outcome Present"] = "Yes" if so_rows else "No"

    # --- sample size
    ss_text = cell_text(get_cell(index, "Target Sample Size"))
    mt = re.search(r'Total Sample Size\s*=\s*"?(\d+)"?', ss_text)
    mi = re.search(r'Sample Size from India\s*=\s*"?(\d+)"?', ss_text)
    if mt:
        row["Target Sample Size (Total)"] = int(mt.group(1))
    if mi:
        row["Target Sample Size (India)"] = int(mi.group(1))

    # --- dates and status
    enr_text = cell_text(get_cell(index, "Date of First Enrollment (India)"))
    row["Date of First Enrolment (India)"] = parse_date(enr_text)
    row["First Enrolment Date Type"] = date_type(enr_text)
    comp_text = cell_text(get_cell(index, "Date of Study Completion (India)"))
    row["Date of Study Completion (India)"] = parse_date(comp_text)
    if parse_date(comp_text):
        row["Completion Date Type"] = date_type(comp_text)
    st_in, unsure_in = map_status(cell_text(get_cell(index, "Recruitment Status of Trial (India)")))
    st_gl, _ = map_status(cell_text(get_cell(index, "Recruitment Status of Trial (Global)")))
    row["Recruitment Status (India)"] = st_in
    row["Recruitment Status (Global)"] = st_gl
    if unsure_in:
        notes.append("Recruitment status (India) wording not in dropdown list.")
        flag = True

    # --- disclosure
    pub_text = cell_text(get_cell(index, "Publication Details"))
    has_pub = not is_placeholder(pub_text)
    row["Publication Details Present on CTRI"] = "Yes" if has_pub else "No"
    row["Publication Link / PMID / DOI"] = pub_text[:300] if has_pub else ""
    row["Results / Publication Disclosed"] = "Yes" if has_pub else "No"
    row["Disclosure Source"] = "CTRI record" if has_pub else "None found"
    if row["Recruitment Status (India)"] == "Completed" and not has_pub:
        notes.append("Completed with no CTRI publication: search PubMed by CTRI number/title before finalising Disclosed.")
        flag = True
    ipd = get_cell(index, "Individual Participant Data")
    if ipd is not None:
        row["IPD Sharing Statement Present"] = "Yes" if "response" in cell_text(ipd).lower() else "No"

    if not india:
        notes.append("No Indian site listed: record not eligible.")
        flag = True

    try:
        row.update(parse_extended(index, row["CTRI Number"], source_url))
    except Exception as e:  # never lose a record because of an extra field
        notes.append(f"Extended-field parsing problem: {e}")
        flag = True

    row["Ambiguity Flag"] = "Yes" if flag else "No"
    row["Coder Notes"] = " ".join(["Auto-filled by scraper."] + notes)
    return row, []



# ----------------------------------------------------------------------------
# Extended fields: PI / contacts / sites / ethics / interventions / outcomes
# ----------------------------------------------------------------------------
EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
PHONE_RE = re.compile(r"\+?\d[\d\s\-()]{5,}\d")


def split_contact(text):
    emails = EMAIL_RE.findall(text or "")
    phones = [p.strip() for p in PHONE_RE.findall(EMAIL_RE.sub(" ", text or ""))]
    return "; ".join(phones), "; ".join(emails)


def trunc(text, n=32000):
    return text if len(text) <= n else text[:n - 12] + " [truncated]"


def parse_extended(index, ctri, source_url=""):
    """Everything on the page that the core parser does not use.
    Returns a dict of extra Extraction columns plus '_sheets' (rows for the extra sheets)."""
    x = {}
    sheets = {k: [] for k in ("Contacts", "Sites", "Ethics", "Interventions", "Outcomes")}

    m = re.search(r"EncHid=([A-Za-z0-9+/=%]+)", source_url or "")
    if m:
        try:
            x["CTRI Internal ID"] = int(base64.b64decode(requests.utils.unquote(m.group(1))).decode())
        except Exception:
            pass

    x["Public Title"] = cell_text(get_cell(index, "Public Title of Study"))
    x["Scientific Title"] = cell_text(get_cell(index, "Scientific Title of Study"))
    x["Trial Acronym"] = cell_text(get_cell(index, "Trial Acronym"))
    x["Post Graduate Thesis"] = cell_text(get_cell(index, "Post Graduate Thesis"))
    sec_ids = [f"{a}: {b}" for a, b in nested_pairs(get_cell(index, "Secondary IDs if Any"),
               ("secondary id",)) if a and not is_placeholder(a)]
    x["Secondary IDs"] = "; ".join(sec_ids)

    # --- people
    roles = (("Principal Investigator", "Details of Principal Investigator", "PI"),
             ("Scientific Query", "Details of Contact Person Scientific", "Scientific Contact"),
             ("Public Query", "Details of Contact Person Public", "Public Contact"))
    for role, label, short in roles:
        cell = get_cell(index, label)
        if cell is None:
            continue
        d = {a.lower().strip(): b for a, b in nested_pairs(cell)}
        sheets["Contacts"].append([ctri, role, d.get("name", ""), d.get("designation", ""),
                                   d.get("affiliation", ""), d.get("address", ""),
                                   d.get("phone", ""), d.get("fax", ""), d.get("email", "")])
        x[f"{short} Name"] = d.get("name", "")
        x[f"{short} Email"] = d.get("email", "")
        if short == "PI":
            x["PI Designation"] = d.get("designation", "")
            x["PI Affiliation"] = d.get("affiliation", "")
            x["PI Phone"] = d.get("phone", "")

    # --- sponsors
    sp = {a.lower(): b for a, b in nested_pairs(get_cell(index, "Primary Sponsor"))}
    x["Primary Sponsor Address"] = sp.get("address", "")
    sec_sp = [a for a, _ in nested_pairs(get_cell(index, "Details of Secondary Sponsor"), ("name",))
              if a and not is_placeholder(a)]
    x["Secondary Sponsor Name"] = "; ".join(sec_sp)
    mon = [a for a, _ in nested_pairs(get_cell(index, "Source of Monetary")) if a and not is_placeholder(a)]
    x["Number of Funding Sources"] = len(mon)

    # --- sites
    sc = get_cell(index, "Sites of Study")
    if sc is not None:
        n = 0
        for tr in sc.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) != 4:
                continue
            vals = [cell_text(t) for t in tds]
            if vals[0].lower().startswith(("name of principal", "no of sites")):
                continue
            n += 1
            lines = [clean(p) for p in tds[2].get_text("\n").split("\n") if clean(p)]
            phone, email = split_contact(tds[3].get_text(" "))
            sheets["Sites"].append([ctri, n, vals[0], vals[1], vals[2],
                                    lines[-1] if lines else "", phone, email])

    # --- ethics committees
    ec_cell = get_cell(index, "Details of Ethics Committee")
    for a, b in nested_pairs(ec_cell, ("name of committee",)):
        if a and not a.lower().startswith("no of ethics"):
            sheets["Ethics"].append([ctri, a, b])

    # --- interventions / comparators
    ic = get_cell(index, "Intervention / Comparator")
    if ic is not None:
        for tr in ic.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) != 3:
                continue
            v = [cell_text(t) for t in tds]
            if v[0].lower() == "type":
                continue
            sheets["Interventions"].append([ctri] + [trunc(s, 4000) for s in v])

    # --- outcomes
    for kind in ("Primary", "Secondary"):
        k = 0
        for a, b in nested_pairs(get_cell(index, f"{kind} Outcome"), ("outcome",)):
            if is_placeholder(a):
                continue
            k += 1
            sheets["Outcomes"].append([ctri, kind, k, trunc(a, 4000), b])
    x["Number of Secondary Outcomes"] = sum(1 for r in sheets["Outcomes"] if r[1] == "Secondary")

    # --- eligibility, design details
    x["Random Sequence Method"] = cell_text(get_cell(index, "Method of Generating Random Sequence"))
    x["Allocation Concealment"] = cell_text(get_cell(index, "Method of Concealment"))
    inc = {a.lower(): b for a, b in nested_pairs(get_cell(index, "Inclusion Criteria"))}
    x["Inclusion Age From"] = inc.get("age from", "")
    x["Inclusion Age To"] = inc.get("age to", "")
    x["Gender"] = inc.get("gender", "")
    x["Inclusion Criteria"] = trunc(inc.get("details", ""))
    exc = {a.lower(): b for a, b in nested_pairs(get_cell(index, "ExclusionCriteria"))}
    x["Exclusion Criteria"] = trunc(exc.get("details", ""))

    # --- dates / numbers
    gd = cell_text(get_cell(index, "Date of First Enrollment (Global)"))
    x["Date of First Enrolment (Global)"] = parse_date(gd)
    cg = cell_text(get_cell(index, "Date of Study Completion (Global)"))
    x["Date of Study Completion (Global)"] = parse_date(cg)
    ss = cell_text(get_cell(index, "Target Sample Size"))
    mf = re.search(r'Final Enrollment numbers achieved \(Total\)\s*=\s*"?(\d+)"?', ss)
    mfi = re.search(r'Final Enrollment numbers achieved \(India\)\s*=\s*"?(\d+)"?', ss)
    if mf:
        x["Final Enrolment Achieved (Total)"] = int(mf.group(1))
    if mfi:
        x["Final Enrolment Achieved (India)"] = int(mfi.group(1))
    dur = cell_text(get_cell(index, "Estimated Duration of Trial"))
    my = re.search(r'Years\s*=\s*"?(\d+)', dur)
    mm = re.search(r'Months\s*=\s*"?(\d+)', dur)
    md = re.search(r'Days\s*=\s*"?(\d+)', dur)
    if my or mm or md:
        x["Estimated Duration (months)"] = round(int(my.group(1)) * 12 if my else 0) + \
            (int(mm.group(1)) if mm else 0) + round((int(md.group(1)) if md else 0) / 30, 1)

    # --- IPD and summary
    ipd = cell_text(get_cell(index, "Individual Participant Data"))
    mi = re.search(r"publicly[^?]*\?\s*Response\s*-\s*(\w+)", ipd, re.I)
    x["IPD Will Be Shared"] = mi.group(1).capitalize() if mi else ""
    # One merged column: IPD answers, then the Brief Summary after a fixed divider (split on MERGE_DIVIDER if needed).
    ipd = re.split(r"\bBrief Summary\b", ipd, maxsplit=1)[0].strip()  # CTRI leaves the IPD block open
    summ = re.sub(r"^Modification\(s\)\s*", "", cell_text(get_cell(index, "Brief Summary")))
    x[MERGED_COL] = trunc(trunc(ipd, 3000) + MERGE_DIVIDER + summ)

    x["_sheets"] = sheets
    return x


# Columns appended after the original 61 (name, width). Formula columns come after these.
MERGED_COL = "IPD Sharing Details & Brief Summary"
MERGE_DIVIDER = " || BRIEF SUMMARY: "
EXT_INPUT_COLS = [
    ("CTRI Internal ID", 12), ("Public Title", 40), ("Scientific Title", 40), ("Trial Acronym", 16),
    ("Post Graduate Thesis", 12), ("Secondary IDs", 24),
    ("PI Name", 24), ("PI Designation", 18), ("PI Affiliation", 34), ("PI Email", 28), ("PI Phone", 16),
    ("Scientific Contact Name", 24), ("Scientific Contact Email", 28),
    ("Public Contact Name", 24), ("Public Contact Email", 28),
    ("Primary Sponsor Address", 36), ("Secondary Sponsor Name", 28), ("Number of Funding Sources", 12),
    ("Random Sequence Method", 28), ("Allocation Concealment", 28),
    ("Inclusion Age From", 14), ("Inclusion Age To", 14), ("Gender", 10),
    ("Inclusion Criteria", 50), ("Exclusion Criteria", 50),
    ("Date of First Enrolment (Global)", 16), ("Date of Study Completion (Global)", 16),
    ("Estimated Duration (months)", 14),
    ("Final Enrolment Achieved (Total)", 14), ("Final Enrolment Achieved (India)", 14),
    ("Number of Secondary Outcomes", 12), ("IPD Will Be Shared", 12), (MERGED_COL, 70),
]
SPECIAL_FORMULAS = {}  # (kept empty: IPD Sharing Details and Brief Summary are plain value columns)
SPECIAL_NOTES = {
    MERGED_COL: "ONE column: IPD data-sharing answers, then ' || BRIEF SUMMARY: ' and the study summary. Garbled characters repaired by the scraper. In Excel use Data > Text to Columns with '||' to split if ever needed.",
}
# (header, width, formula template). {r}=row; {col:Header} -> column letter of that header
EXT_FORMULA_COLS = [
    ("Sites Listed (Sites sheet)", 12, '=IF($B{r}="","",COUNTIF(Sites!$A:$A,$B{r}))'),
    ("ECs Listed (Ethics sheet)", 12, '=IF($B{r}="","",COUNTIF(Ethics!$A:$A,$B{r}))'),
    ("ECs Approved", 12, '=IF($B{r}="","",COUNTIFS(Ethics!$A:$A,$B{r},Ethics!$D:$D,"Yes"))'),
    ("All ECs Approved", 12, '=IF($B{r}="","",IF(AND({ECs Listed (Ethics sheet)}{r}>0,{ECs Approved}{r}={ECs Listed (Ethics sheet)}{r}),"Yes","No"))'),
    ("Primary Outcomes With Specific Timepoint", 14, '=IF($B{r}="","",COUNTIFS(Outcomes!$A:$A,$B{r},Outcomes!$B:$B,"Primary",Outcomes!$H:$H,"Yes"))'),
    ("All Primary Outcomes Specific", 14, '=IF($B{r}="","",IF(AND({Number of Primary Outcomes}{r}>0,{Primary Outcomes With Specific Timepoint}{r}={Number of Primary Outcomes}{r}),"Yes","No"))'),
    ("Interventions Listed", 12, '=IF($B{r}="","",COUNTIF(Interventions!$A:$A,$B{r}))'),
    ("PI Email Type", 18, '=IF(OR($B{r}="",{PI Email}{r}=""),"",IF(SUMPRODUCT(--ISNUMBER(SEARCH({"gmail","yahoo","hotmail","rediff","outlook","ymail"},{PI Email}{r})))>0,"Free webmail","Institutional / other"))'),
    ("Days: Last Modified minus Registration", 14, '=IF(OR($B{r}="",$G{r}="",$H{r}=""),"",$H{r}-$G{r})'),
    ("Enrolment Gap Over 1 Year (India)", 14, '=IF($AZ{r}="","",IF($AZ{r}>365,"Yes","No"))'),
]
EXTRA_SHEETS = {
    "Contacts": ["CTRI Number", "Role", "Name", "Designation", "Affiliation", "Address", "Phone", "Fax", "Email"],
    "Sites": ["CTRI Number", "Site No.", "Principal Investigator", "Site Name", "Site Address", "State", "Phone", "Email"],
    "Ethics": ["CTRI Number", "Committee Name", "Approval Status (as shown)", "Approved? (auto)"],
    "Interventions": ["CTRI Number", "Type", "Name", "Details"],
    "Outcomes": ["CTRI Number", "Kind", "No.", "Outcome", "Timepoint", "Timepoint Has Number (auto)",
                 "Timepoint Has Time Unit (auto)", "Specific Timepoint (auto)"],
}
SHEET_WIDTHS = {
    "Contacts": [22, 20, 24, 18, 36, 50, 16, 16, 28],
    "Sites": [22, 8, 26, 40, 50, 18, 18, 30],
    "Ethics": [22, 50, 28, 14],
    "Interventions": [22, 18, 36, 70],
    "Outcomes": [22, 12, 6, 70, 26, 16, 16, 16],
}
FORMULA_DV = {  # dropdowns lost when openpyxl re-saves the template (Excel stores them as x14); re-added here
    "Lists!$A$2:$A$3": "F X AC AH AK AM AN AS AU AW BH",
    "Lists!$H$2:$H$4": "I", "Lists!$D$2:$D$4": "K M", "Lists!$E$2:$E$6": "N", "Lists!$F$2:$F$11": "O",
    "Lists!$B$2:$B$4": "Q", "Lists!$G$2:$G$11": "R", "Lists!$I$2:$I$19": "T", "Lists!$J$2:$J$11": "U",
    "Lists!$K$2:$K$9": "Z", "Lists!$L$2:$L$6": "AA", "Lists!$M$2:$M$5": "AE", "Lists!$C$2:$C$5": "AG",
    "Lists!$N$2:$N$9": "AQ AR", "Lists!$O$2:$O$4": "AV",
}
LAST_ROW = 402


def ensure_extended(wb):
    """Idempotently upgrade a v1 template: row for record 400, dropdowns, extra columns and sheets."""
    from copy import copy
    from openpyxl.formula.translate import Translator
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as L
    from openpyxl.worksheet.datavalidation import DataValidation

    ws = wb["Extraction"]
    headers = [ws.cell(2, c).value for c in range(1, ws.max_column + 1)]  # read-only scan
    if EXT_INPUT_COLS[0][0] in headers:
        return  # already upgraded (never add the extended block twice)
    base_cols = max(c for c, h in enumerate(headers, 1) if h) if any(headers) else 61
    # 1. row for record 400
    for c in range(1, ws.max_column + 1):
        a, b = ws.cell(401, c), ws.cell(402, c)
        b._style = copy(a._style)
        v = a.value
        if isinstance(v, str) and v.startswith("="):
            b.value = Translator(v, origin=a.coordinate).translate_formula(b.coordinate)
        elif c == 1:
            b.value = 400
    for sh in ("Summary", "Second_Coder"):
        for row in wb[sh].iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("=") and "Extraction!" in cell.value:
                    cell.value = re.sub(r"(\$?[A-Z]{1,3}\$?)401\b", r"\g<1>402", cell.value)
    for dv in ws.data_validations.dataValidation:
        dv.sqref = type(dv.sqref)(str(dv.sqref).replace("401", "402"))
    # 2. dropdowns
    for formula, cols in FORMULA_DV.items():
        dv = DataValidation(type="list", formula1="=" + formula, allow_blank=True, showErrorMessage=True,
                            errorTitle="Pick from list", error="Choose a value from the dropdown (edit the Lists sheet).")
        for col in cols.split():
            dv.add(f"{col}3:{col}{LAST_ROW}")
        ws.add_data_validation(dv)
    # 3. extra columns
    in_style, calc_style, hdr_style = ws.cell(3, 61), ws.cell(3, 59), ws.cell(2, 61)
    teal = PatternFill("solid", fgColor="1F6F78")
    start = base_cols + 1
    cols = [(h, w, None) for h, w in EXT_INPUT_COLS] + list(EXT_FORMULA_COLS)
    pos = {h: start + i for i, (h, _, _) in enumerate(cols)}
    pos.update({ws.cell(2, c).value: c for c in range(1, start)})
    band = ws.cell(1, start)
    band.value = "EXTENDED FIELDS (auto-extracted by scraper; grey = formula)"
    band.font = Font(bold=True, color="FFFFFF")
    for i, (h, w, f) in enumerate(cols):
        c = start + i
        ws.cell(1, c).fill = teal
        hc = ws.cell(2, c)
        hc.value, hc._style = h, copy(hdr_style._style)
        hc.fill = teal
        hc.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[L(c)].width = w
        for r in range(3, LAST_ROW + 1):
            cell = ws.cell(r, c)
            cell._style = copy((calc_style if f else in_style)._style)
            if f:
                cell.value = re.sub(r"\{([^{}]+)\}", lambda m: L(pos[m.group(1)]) if m.group(1) in pos else m.group(0),
                                    f.replace("{r}", "\x00")).replace("\x00", str(r))
            elif h in ("Date of First Enrolment (Global)", "Date of Study Completion (Global)"):
                cell.number_format = ws.cell(r, 7).number_format
    ws.auto_filter.ref = f"A2:{L(ws.max_column)}{LAST_ROW}"
    # 4. extra sheets
    for name, heads in EXTRA_SHEETS.items():
        if name in wb.sheetnames:
            continue
        s = wb.create_sheet(name)
        for i, h in enumerate(heads, 1):
            c = s.cell(1, i, h)
            c.font, c.fill = Font(bold=True, color="FFFFFF"), teal
            c.alignment = Alignment(wrap_text=True, vertical="center")
            s.column_dimensions[L(i)].width = SHEET_WIDTHS[name][i - 1]
        s.freeze_panes = "B2"
        s.auto_filter.ref = f"A1:{L(len(heads))}1"
    # 5. data dictionary rows
    dd = wb["Data_Dictionary"]
    n = dd.max_row
    for i, (h, _, f) in enumerate(cols, 1):
        src_txt = "Calculated" if f else "CTRI record page (auto-extracted)"
        dd.append([n - 1 + i, h, "EXTENDED", "Formula" if f else "Auto", src_txt,
                   "Yes / No / count" if f else "Free text / number / date",
                   SPECIAL_NOTES.get(h) or ("Calculated from the Sites, Ethics, Outcomes and Interventions sheets." if f
                   else "Copied from the page; check against the live record if flagged."), None])
    # 6. extended summary block
    sm = wb["Summary"]
    r0 = sm.max_row + 2
    sm.cell(r0, 1, "EXTENDED METRICS (from the extra sheets)").font = Font(bold=True)
    for j, h in enumerate(("Metric", "n", "N (denominator)", "Proportion"), 1):
        sm.cell(r0 + 1, j, h).font = Font(bold=True)
    metrics = [("All ethics committees show 'Approved'", "All ECs Approved", "Yes"),
               ("All primary outcomes have a specific timepoint", "All Primary Outcomes Specific", "Yes"),
               ("PI email is a free webmail address", "PI Email Type", "Free webmail"),
               ("Enrolment starts more than 1 year after registration", "Enrolment Gap Over 1 Year (India)", "Yes"),
               ("IPD sharing stated as YES", "IPD Will Be Shared", "Yes")]
    for k, (label, hdr, val) in enumerate(metrics):
        r, col = r0 + 2 + k, L(pos[hdr])
        sm.cell(r, 1, label)
        sm.cell(r, 2, f'=COUNTIF(Extraction!${col}$3:${col}${LAST_ROW},"{val}")')
        sm.cell(r, 3, f'=COUNTA(Extraction!$B$3:$B${LAST_ROW})')
        sm.cell(r, 4, f'=IF(C{r}=0,"",B{r}/C{r})').number_format = "0.0%"
    # 6b. change log
    cl = wb.create_sheet("Change_Log", 1)
    for i, (h, w) in enumerate((("Version", 10), ("Change", 90), ("Affects", 34)), 1):
        c = cl.cell(1, i, h)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), teal
        cl.column_dimensions[L(i)].width = w
    for row in [("v2.0", "Extended columns (PI, contacts, titles, eligibility, IPD, summary) and Contacts, Sites, Ethics, Interventions, Outcomes sheets.", "Extraction BJ onward; new sheets"),
                ("v2.1", "Fixed blank column and duplicated extended block; row for record 400 added; dropdowns restored.", "Extraction layout"),
                ("v2.3", "Raw duplicate columns and formulas removed; IPD text cut at 'Brief Summary', garbled characters repaired.", "Extraction"),
                ("v2.4", "IPD Sharing Details and Brief Summary merged into ONE column, 'IPD Sharing Details & Brief Summary' (IPD answers || BRIEF SUMMARY: summary).", "Extraction: column CP")]:
        cl.append(list(row))
        for c in cl[cl.max_row]:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    # 7. README note
    rd = wb["README"]
    rd.append([None, "EXTENDED FIELDS", "Columns BJ onward and the Contacts, Sites, Ethics, Interventions and Outcomes sheets are filled by the scraper (one row per site/committee/outcome, keyed by CTRI Number)."])


def append_sheet_rows(wb, rows):
    """Add the per-record rows to the extra sheets, with formulas where needed."""
    for rec in rows:
        for name, items in rec.get("_sheets", {}).items():
            s = wb[name]
            for item in items:
                s.append([clean_excel_value(v) for v in item])
                r = s.max_row
                if name == "Ethics":
                    s.cell(r, 4, f'=IF(C{r}="","",IF(AND(ISNUMBER(SEARCH("approved",C{r})),NOT(ISNUMBER(SEARCH("not",C{r})))),"Yes","No"))')
                elif name == "Outcomes":
                    s.cell(r, 6, f'=IF(E{r}="","No",IF(SUMPRODUCT(--ISNUMBER(FIND({{"0","1","2","3","4","5","6","7","8","9"}},E{r})))>0,"Yes","No"))')
                    s.cell(r, 7, f'=IF(E{r}="","No",IF(SUMPRODUCT(--ISNUMBER(SEARCH({{"second","minute","hour","hr","day","week","month","year"}},E{r})))>0,"Yes","No"))')
                    s.cell(r, 8, f'=IF(AND(F{r}="Yes",G{r}="Yes"),"Yes","No")')


# ----------------------------------------------------------------------------
# Fetching
# ----------------------------------------------------------------------------
def make_session(contact):
    s = requests.Session()
    ua = "Mozilla/5.0 (compatible; CTRI-registry-research/1.0"
    ua += f"; contact: {contact})" if contact else ")"
    s.headers.update({"User-Agent": ua})
    return s


def record_url(trial_id):
    enc = base64.b64encode(str(trial_id).encode()).decode()
    return f"{BASE_URL}?EncHid={enc}&Enc=&userName="


def fetch_html(trial_id, args, session):
    """Return html text, or None if the ID has no record. Uses/creates the cache."""
    cache = Path(args.cache)
    cache.mkdir(parents=True, exist_ok=True)
    f_ok, f_missing = cache / f"{trial_id}.html", cache / f"{trial_id}.missing"
    if f_ok.exists():
        return f_ok.read_text(encoding="utf-8", errors="replace")
    if f_missing.exists():
        return None
    enc = base64.b64encode(str(trial_id).encode()).decode()
    last_err = None
    for attempt in range(1, 4):
        try:
            r = session.get(BASE_URL, params={"EncHid": enc, "Enc": "", "userName": ""},
                            timeout=30, verify=not args.insecure)
            r.raise_for_status()
            html = r.content.decode("utf-8", errors="replace")
            time.sleep(args.delay + random.random())
            if "CTRI Number" not in html:
                f_missing.write_text("", encoding="utf-8")
                return None
            f_ok.write_text(html, encoding="utf-8")
            return html
        except requests.RequestException as e:
            last_err = e
            time.sleep(3 * attempt)
    hint = ""
    if isinstance(last_err, requests.exceptions.SSLError):
        hint = "  [Certificate problem: re-run with --insecure]"
    elif isinstance(last_err, (requests.exceptions.ProxyError, requests.exceptions.ConnectionError)):
        hint = "  [Network/proxy problem: company firewall? try a personal network or ask IT to allow ctri.nic.in]"
    raise RuntimeError(f"Could not fetch ID {trial_id}: {last_err}{hint}")


def get_record(trial_id, args, session):
    html = fetch_html(trial_id, args, session)
    if html is None:
        return None
    row, _ = parse_record(html, record_url(trial_id))
    return row


# ----------------------------------------------------------------------------
# Output
# ----------------------------------------------------------------------------
def write_workbook(rows, template, out):
    shutil.copy(template, out)
    wb = load_workbook(out)
    ensure_extended(wb)
    ws = wb["Extraction"]
    hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1)}
    missing = sorted({k for r in rows for k in r if k not in hdr and not k.startswith("_")})
    if missing:
        print("Warning: these fields are not in the template and were skipped:", ", ".join(missing))
    for i, rec in enumerate(rows):
        r = FIRST_DATA_ROW + i
        if r > LAST_DATA_ROW:
            raise ValueError("This workbook template holds 400 records. Use write_workbooks() to split larger extracts.")
        for k, v in rec.items():
            if k in hdr and v not in (None, ""):
                ws.cell(r, hdr[k]).value = clean_excel_value(v)
    append_sheet_rows(wb, rows)
    wb.save(out)
    print(f"Wrote {len(rows)} record(s) to {out}")
    print("Open it in Excel; the grey columns recalculate automatically.")


def eligible(row, only_main_types=True):
    """Returns (ok, reason)."""
    if row is None:
        return False, "no_record"
    if row.get("India Site Confirmed") != "Yes":
        return False, "no_indian_site"
    reg = row.get("Registered On")
    if not reg:
        return False, "no_registration_date"
    if not (WINDOW_START <= reg <= WINDOW_END):
        return False, "outside_date_window"
    if only_main_types and row.get("Study Type") not in ("Interventional", "Observational"):
        return False, "study_type_not_interventional_or_observational"
    return True, ""


# ----------------------------------------------------------------------------
# Commands
# ----------------------------------------------------------------------------


def write_workbooks(rows, template, out):
    """Write up to 400 records per copy of the unchanged template."""
    rows = list(rows)
    out = Path(out)
    if len(rows) <= 400:
        write_workbook(rows, template, out)
        return [out]

    outputs = []
    stem, suffix = out.stem, out.suffix or ".xlsx"
    for start in range(0, len(rows), 400):
        part = start // 400 + 1
        part_path = out.with_name(f"{stem}_Part{part}{suffix}")
        write_workbook(rows[start:start + 400], template, part_path)
        outputs.append(part_path)
    return outputs

def read_ids(path):
    ids = []
    for line in Path(path).read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        m = re.search(r"EncHid=([A-Za-z0-9+/=%]+)", line)
        if m:
            raw = requests.utils.unquote(m.group(1))
            try:
                ids.append(int(base64.b64decode(raw).decode()))
                continue
            except Exception:
                print(f"Skipping unreadable link: {line}")
                continue
        if line.isdigit():
            ids.append(int(line))
        else:
            print(f"Skipping unrecognised line: {line}")
    return ids


def cmd_parse(args):
    rows = []
    for p in args.files:
        for f in sorted(Path().glob(p)) if any(c in p for c in "*?") else [Path(p)]:
            html = f.read_text(encoding="utf-8", errors="replace")
            m = re.search(r"EncHid=([A-Za-z0-9+/=%]+)", html[:600])
            url = ""
            if m:
                url = f"{BASE_URL}?EncHid={m.group(1)}&Enc=&userName="
            row, problems = parse_record(html, url)
            if row is None:
                print(f"{f}: {problems}")
                continue
            rows.append(row)
            print(f"\n{f}")
            for k, v in row.items():
                if not k.startswith("_"):
                    print(f"  {k}: {v}")
    if rows:
        write_workbook(rows, args.template, args.out)


def cmd_probe(args):
    session = make_session(args.contact)
    for i in args.ids:
        try:
            row = get_record(i, args, session)
        except RuntimeError as e:
            print(i, "ERROR", e)
            continue
        if row is None:
            print(i, "no record")
        else:
            print(i, row["CTRI Number"], row["Registered On"], row["Study Type"])


def reg_date_near(trial_id, args, session, max_skip=8):
    """Registration date of the first existing record at or after trial_id."""
    for j in range(trial_id, trial_id + max_skip):
        row = get_record(j, args, session)
        if row and row.get("Registered On"):
            return j, row["Registered On"]
    return None, None


def first_id_on_or_after(target, args, session, lo, hi):
    """Binary search assuming IDs rise roughly with registration date."""
    while lo < hi:
        mid = (lo + hi) // 2
        used, d = reg_date_near(mid, args, session)
        if d is None:
            hi = mid
            continue
        print(f"  probe ID {used}: registered {d}")
        if d < target:
            lo = mid + 1
        else:
            hi = mid
    return lo


def cmd_find_range(args):
    session = make_session(args.contact)
    start = dt.date.fromisoformat(args.start)
    end = dt.date.fromisoformat(args.end) + dt.timedelta(days=1)
    print(f"Searching for first ID registered on/after {start} ...")
    lo_id = first_id_on_or_after(start, args, session, 1, args.max_id)
    print(f"Searching for first ID registered on/after {end} ...")
    hi_id = first_id_on_or_after(end, args, session, lo_id, args.max_id)
    print(f"\nEstimated ID range for {args.start} to {args.end}: {lo_id} to {hi_id - 1}")
    print("IDs are only roughly chronological, so widen the range by about 5% each side")
    print("and let the date filter in 'sample' reject records outside the window.")


def cmd_fetch(args):
    session = make_session(args.contact)
    ids = list(dict.fromkeys(read_ids(args.ids)))
    print(f"{len(ids)} unique IDs to fetch.")
    rows, log = [], []
    for n, i in enumerate(ids, 1):
        try:
            row = get_record(i, args, session)
        except RuntimeError as e:
            log.append((i, "error", str(e), "", ""))
            print(f"[{n}/{len(ids)}] ID {i}: {e}")
            continue
        if row is None:
            log.append((i, "rejected", "no_record", "", ""))
            print(f"[{n}/{len(ids)}] ID {i}: no record")
            continue
        ok, why = eligible(row, not args.all_types)
        print(f"[{n}/{len(ids)}] ID {i}: {row['CTRI Number']} registered {row['Registered On']}"
              + ("" if ok else f"  (NOT ELIGIBLE: {why})"))
        if ok:
            rows.append(row)
            log.append((i, "kept", "", row["CTRI Number"], row["Registered On"]))
        else:
            log.append((i, "rejected", why, row["CTRI Number"], row["Registered On"]))
    with open(args.log, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["trial_id", "status", "reason", "ctri_number", "registered_on"])
        w.writerows(log)
    write_workbooks(rows, args.template, args.out)
    print(f"Eligible records: {len(rows)}; audit log: {args.log}")


def save_sample_outputs(kept, log, args):
    with open(args.log, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["trial_id", "status", "reason", "ctri_number", "registered_on"])
        w.writerows(log)
    Path(args.ids_out).write_text("\n".join(str(i) for i, _ in kept) + ("\n" if kept else ""), encoding="utf-8")
    accepted = [r for _, r in kept]
    if accepted:
        write_workbooks(accepted, args.template, args.out)
    return accepted


def cmd_sample(args):
    """
    Draw random internal IDs without replacement, fetch directly, and keep only records
    meeting the date/India/study-type criteria. Registration date is always checked on the
    parsed record; ID order is never treated as proof of registration date.
    Press Ctrl+C at any time: what has been collected so far is saved, and a re-run reuses the cache.
    """
    session = make_session(args.contact)
    rng = random.Random(args.seed)
    if args.lo < 1 or args.hi < args.lo:
        raise SystemExit("Invalid ID range: require 1 <= --lo <= --hi.")
    target, kept, log, tried, errors_in_row = args.n, [], [], 0, 0
    candidate_ids = list(range(args.lo, args.hi + 1))
    rng.shuffle(candidate_ids)
    seen_ctri = set()
    print(f"Randomly sampling IDs {args.lo}-{args.hi}; target={target}; seed={args.seed}; "
          f"maximum attempts={args.max_attempts}. Press Ctrl+C to stop and save.")
    try:
        for trial_id in candidate_ids:
            if len(kept) >= target or tried >= args.max_attempts:
                break
            tried += 1
            try:
                row = get_record(trial_id, args, session)
                errors_in_row = 0
            except RuntimeError as e:
                errors_in_row += 1
                log.append((trial_id, "error", str(e), "", ""))
                print(f"[{tried}] ID {trial_id}: fetch error -> {e}")
                if errors_in_row >= 5:
                    print("\nFive fetch errors in a row: CTRI is not reachable from this computer. Saving what we have.")
                    break
                continue
            if row is None:
                log.append((trial_id, "rejected", "no_record", "", ""))
                continue
            ctri_no = row.get("CTRI Number", "")
            if ctri_no in seen_ctri:
                log.append((trial_id, "rejected", "duplicate_ctri_number", ctri_no, row.get("Registered On", "")))
                continue
            seen_ctri.add(ctri_no)
            ok, why = eligible(row, not args.all_types)
            if ok:
                kept.append((trial_id, row))
                log.append((trial_id, "kept", "", ctri_no, row.get("Registered On", "")))
                print(f"[{len(kept)}/{target}] kept {ctri_no} ({row.get('Registered On')})  tried={tried}")
            else:
                log.append((trial_id, "rejected", why, ctri_no, row.get("Registered On", "")))
                if tried % 25 == 0:
                    print(f"  ... tried {tried}, kept {len(kept)}")
    except KeyboardInterrupt:
        print("\nStopped by user. Saving what was collected so far.")
    accepted = save_sample_outputs(kept, log, args)
    print(f"\nFinished: {len(accepted)} eligible records from {tried} attempted IDs.")
    print(f"Sampling log: {args.log}; accepted internal IDs: {args.ids_out}")
    if len(accepted) < target:
        print("Target not reached. Re-run the same command (cached pages are reused), raise --max-attempts, "
              "or widen --lo/--hi. Do not describe a short run as a complete sample.")


def cmd_auto(args):
    """One command: find the ID range for 2021-2025, then draw and extract the random sample."""
    session = make_session(args.contact)
    range_file = Path(args.range_file)
    if args.lo and args.hi:
        lo, hi = args.lo, args.hi
    elif range_file.exists():
        lo, hi = (int(x) for x in range_file.read_text().split())
        print(f"Reusing saved ID range {lo}-{hi} from {range_file} (delete the file to recompute).")
    else:
        print("STEP 1 of 2: locating the record-ID range for "
              f"{WINDOW_START} to {WINDOW_END} (about 10-15 minutes; pages are cached).")
        try:
            lo_id = first_id_on_or_after(WINDOW_START, args, session, 1, args.max_id)
            hi_id = first_id_on_or_after(WINDOW_END + dt.timedelta(days=1), args, session, lo_id, args.max_id)
        except RuntimeError as e:
            raise SystemExit(f"\nCould not reach CTRI: {e}")
        pad = int(0.05 * (hi_id - lo_id))
        lo, hi = max(1, lo_id - pad), hi_id + pad
        range_file.write_text(f"{lo} {hi}\n")
        print(f"ID range for the window (padded 5% each side): {lo}-{hi}; saved to {range_file}")
    args.lo, args.hi = lo, hi
    print("\nSTEP 2 of 2: random sampling and extraction.")
    cmd_sample(args)


def cmd_make_template(args):
    wb = load_workbook(args.template)
    ensure_extended(wb)
    wb.save(args.out)
    print(f"Extended template written to {args.out}")


def main(argv=None):
    p = argparse.ArgumentParser(description="CTRI registry extraction tool")
    p.add_argument("--template", default="CTRI_Data_Extraction_Template.xlsx")
    p.add_argument("--cache", default="raw_html", help="folder for saved page copies")
    p.add_argument("--delay", type=float, default=2.0, help="seconds to wait between requests")
    p.add_argument("--contact", default="", help="your email, added to the User-Agent (courteous)")
    p.add_argument("--insecure", action="store_true", help="skip SSL verification if CTRI's certificate fails")
    p.add_argument("--all-types", action="store_true", help="do not restrict to interventional/observational")
    sub = p.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("parse", help="parse saved .html files offline")
    s.add_argument("files", nargs="+")
    s.add_argument("--out", default="parsed_output.xlsx")
    s.set_defaults(func=cmd_parse)

    s = sub.add_parser("probe", help="show registration date for record IDs")
    s.add_argument("ids", nargs="+", type=int)
    s.set_defaults(func=cmd_probe)

    s = sub.add_parser("find-range", help="estimate the ID range for a date window")
    s.add_argument("--start", default="2021-01-01")
    s.add_argument("--end", default="2025-12-31")
    s.add_argument("--max-id", type=int, default=100000)
    s.set_defaults(func=cmd_find_range)

    s = sub.add_parser("fetch", help="fetch records listed in a text file")
    s.add_argument("--ids", required=True, help="text file: one ID or CTRI link per line")
    s.add_argument("--out", default="ctri_extract.xlsx")
    s.add_argument("--log", default="fetch_log.csv")
    s.set_defaults(func=cmd_fetch)

    s = sub.add_parser("sample", help="random sample of eligible records")
    s.add_argument("--lo", type=int, required=True, help="lowest internal CTRI ID to consider")
    s.add_argument("--hi", type=int, required=True, help="highest internal CTRI ID to consider")
    s.add_argument("--n", type=int, default=400, help="number of eligible records to collect")
    s.add_argument("--seed", type=int, default=2026, help="random seed for reproducibility")
    s.add_argument("--max-attempts", type=int, default=8000,
                   help="maximum IDs to try; raise if too few eligible records are found")
    s.add_argument("--out", default="ctri_sample_extract.xlsx")
    s.add_argument("--log", default="sampling_log.csv")
    s.add_argument("--ids-out", default="sampled_ids.txt")
    s.set_defaults(func=cmd_sample)

    s = sub.add_parser("auto", help="ONE COMMAND: find the 2021-2025 ID range, then sample and extract")
    s.add_argument("--n", type=int, default=400, help="eligible records to collect (use 20 for the pilot)")
    s.add_argument("--seed", type=int, default=2026)
    s.add_argument("--max-id", type=int, default=100000)
    s.add_argument("--lo", type=int, default=0, help="optional: skip range search and use this lowest ID")
    s.add_argument("--hi", type=int, default=0, help="optional: skip range search and use this highest ID")
    s.add_argument("--max-attempts", type=int, default=8000)
    s.add_argument("--range-file", default="id_range.txt")
    s.add_argument("--out", default="ctri_sample_extract.xlsx")
    s.add_argument("--log", default="sampling_log.csv")
    s.add_argument("--ids-out", default="sampled_ids.txt")
    s.set_defaults(func=cmd_auto)

    s = sub.add_parser("make-template", help="write the extended blank template")
    s.add_argument("--out", default="CTRI_Data_Extraction_Template_v2.xlsx")
    s.set_defaults(func=cmd_make_template)

    args = p.parse_args(argv)
    if args.cmd in ("parse", "fetch", "sample", "auto", "make-template") and not Path(args.template).exists():
        sys.exit(f"Template not found: {args.template}. Put it in this folder or use --template.")
    args.func(args)


if __name__ == "__main__":
    main()
