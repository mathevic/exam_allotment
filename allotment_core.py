"""
CU Exam Allotment System — v14
Victoria Institution College, Centre 134
    pip install streamlit pdfplumber pandas openpyxl reportlab pillow python-docx

Run:
    streamlit run allotment_app.py

Back-candidate detection (v14):
  The first two digits of a roll number encode the registration year
  (e.g. 222114-11-0001 → year 22 → 2022).  The maximum year found
  across ALL candidates in a batch is the "fresh" cohort year.
  Anyone with a lower year is a back candidate.  Ties are resolved
  by paper count: fresh candidates typically sit 4-6 papers; back
  candidates sit 1-2.
"""

import re, io, base64, uuid, math, json, copy
from pathlib import Path
from collections import defaultdict

import streamlit as st
import pdfplumber
import pandas as pd

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    EXCEL_OK = True
except ImportError:
    EXCEL_OK = False

try:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.units import cm
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                    Paragraph, Spacer, HRFlowable)
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_CENTER
    PDF_OK = True
except ImportError:
    PDF_OK = False

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

# ══════════════════════════════════════════════════════════════════════
#  CONSTANTS
# ══════════════════════════════════════════════════════════════════════

DEFAULT_ROOMS = [
    {"no": "2",               "benches": 10, "capacity": 20,  "priority": 1,  "available": True},
    {"no": "3",               "benches": 14, "capacity": 28,  "priority": 2,  "available": True},
    {"no": "5",               "benches": 12, "capacity": 29,  "priority": 3,  "available": True},
    {"no": "6",               "benches": 12, "capacity": 24,  "priority": 4,  "available": True},
    {"no": "7",               "benches": 13, "capacity": 26,  "priority": 5,  "available": True},
    {"no": "10",              "benches": 33, "capacity": 66,  "priority": 6,  "available": True},
    {"no": "11",              "benches": 25, "capacity": 50,  "priority": 7,  "available": True},
    {"no": "15 (Exam Office)","benches": 7,  "capacity": 14,  "priority": 99, "available": False},
    {"no": "16",              "benches": 7,  "capacity": 14,  "priority": 8,  "available": True},
    {"no": "17",              "benches": 20, "capacity": 40,  "priority": 9,  "available": True},
    {"no": "18",              "benches": 18, "capacity": 36,  "priority": 10, "available": True},
    {"no": "19",              "benches": 26, "capacity": 52,  "priority": 11, "available": True},
    {"no": "22",              "benches": 38, "capacity": 76,  "priority": 12, "available": True},
    {"no": "23",              "benches": 18, "capacity": 36,  "priority": 13, "available": True},
    {"no": "24",              "benches": 18, "capacity": 36,  "priority": 14, "available": True},
    {"no": "25",              "benches": 20, "capacity": 40,  "priority": 15, "available": True},
    {"no": "26",              "benches": 20, "capacity": 40,  "priority": 16, "available": True},
    {"no": "27",              "benches": 16, "capacity": 24,  "priority": 17, "available": True},
    {"no": "28",              "benches": 28, "capacity": 38,  "priority": 18, "available": True},
    {"no": "30",              "benches": 14, "capacity": 28,  "priority": 19, "available": True},
    {"no": "31",              "benches": 17, "capacity": 34,  "priority": 20, "available": True},
    {"no": "32",              "benches": 15, "capacity": 30,  "priority": 21, "available": True},
    {"no": "34",              "benches": 21, "capacity": 42,  "priority": 22, "available": True},
    {"no": "35A",             "benches": 10, "capacity": 20,  "priority": 23, "available": True},
    {"no": "36",              "benches": 15, "capacity": 30,  "priority": 24, "available": True},
    {"no": "SEMINAR",         "benches": 8,  "capacity": 16,  "priority": 25, "available": True},
]

COLLEGE_NAMES = {
    "113": "VICTORIA INSTITUTION COLLEGE",
    "114": "ST. PAUL'S CATHEDRAL MISSION COLLEGE",
    "116": "SURENDRANATH COLLEGE FOR WOMEN",
    "125": "BETHUNE COLLEGE",
    "132": "SCOTTISH CHURCH COLLEGE",
    "134": "VICTORIA INSTITUTION COLLEGE",
    "214": "WOMEN'S COLLEGE CALCUTTA",
    "221": "LADY BRABOURNE COLLEGE",
}

JUNK_NAME_WORDS = {
    "MALE", "FEMALE", "REGULAR", "CASUAL", "CANDIDATE", "SIGNATURE",
    "HONOURS", "GENERAL", "ABSENT", "UNIVERSITY", "CALCUTTA", "CENTRE",
    "ROLL", "REG", "NO", "THE",
}

def get_default_rooms():
    return [dict(r, id=str(uuid.uuid4())) for r in DEFAULT_ROOMS]


# ══════════════════════════════════════════════════════════════════════
#  PDF UTILITIES
# ══════════════════════════════════════════════════════════════════════

def roll_year(roll_no: str) -> int:
    """
    Extract the registration year from a full roll number.
    Format: YYCCCC-TT-NNNN  (e.g. 222114-11-0001 → 2022)
    Returns integer year (2000+YY), or 0 if unparseable.
    """
    m = re.match(r"^(\d{2})\d{4}-\d{2}-\d{4}$", roll_no)
    if m:
        return 2000 + int(m.group(1))
    return 0


def resolve_back_candidates(candidates: list) -> None:
    """
    Mark each candidate's isBack flag in-place.

    Logic:
      1. Find the MAXIMUM registration year across all candidates
         (the first 2 digits of the roll number).  That max year = fresh cohort.
      2. A candidate is BACK if:
           a. Their roll-number year < max year   (older registration), OR
           b. Their roll-number year == max year  BUT they have ≤ 2 papers
              (fresh roll but appears to be repeating only some papers —
               rare edge case, e.g. ex-detained students).
      3. If all candidates share the same year (single-cohort PDF), fall back
         to paper-count only: ≤ 2 papers → back candidate.
    """
    if not candidates:
        return

    years = [roll_year(c["rollNo"]) for c in candidates]
    valid_years = [y for y in years if y > 0]
    max_year = max(valid_years) if valid_years else 0

    all_same_year = len(set(valid_years)) <= 1

    for c, yr in zip(candidates, years):
        # Keep derived roll metadata in sync for UI/export layers.
        c["rollYear"] = yr if yr > 0 else 0
        head = str(c.get("rollNo", "")).split("-")[0]
        c["collegeCode"] = head[2:5] if len(head) >= 5 else ""
        paper_count = len(c["exams"])
        if all_same_year or max_year == 0:
            # Can't distinguish by year — use paper count as the only signal
            c["isBack"] = 0 < paper_count <= 2
        else:
            if yr < max_year and yr > 0:
                c["isBack"] = True          # clearly older cohort
            elif yr == max_year and 0 < paper_count <= 2:
                c["isBack"] = True          # fresh roll but suspiciously few papers
            else:
                c["isBack"] = False

def get_layout_lines(page, tolerance=8):
    """Group PDF words into lines by Y-position proximity."""
    words = page.extract_words(x_tolerance=2, y_tolerance=2)
    if not words:
        return []
    buckets = defaultdict(list)
    for w in words:
        buckets[round(float(w["top"]) / tolerance) * tolerance].append(w)
    lines = []
    for y in sorted(buckets):
        row = sorted(buckets[y], key=lambda w: w["x0"])
        lines.append(" ".join(w["text"] for w in row))
    return lines


def normalise_date(raw: str) -> str:
    """DD-MM-YYYY or DD/MM/YYYY → DD/MM/YYYY (also expands 2-digit year)."""
    s = raw.strip().replace("-", "/")
    parts = s.split("/")
    if len(parts) == 3:
        d, m, y = parts
        if len(y) == 2:
            y = "20" + y
        return f"{d.zfill(2)}/{m.zfill(2)}/{y}"
    return s


def get_session_type(time_str: str) -> str:
    s = str(time_str).upper()
    if any(x in s for x in ("10", "11", "MORNING", "A.M")):
        return "MORNING"
    return "AFTERNOON"


def exam_key(exam: dict) -> tuple:
    """
    Stable identity for one exam record. Includes subject + time/session to
    avoid false de-duplication when multiple papers share date/course.
    """
    return (
        str(exam.get("date", "")),
        str(exam.get("course", "")).strip().upper(),
        str(exam.get("subject", "")).strip().upper(),
        get_session_type(str(exam.get("time", ""))),
        str(exam.get("time", "")).strip().upper(),
    )


def detect_pdf_type(pdf_bytes: bytes) -> str:
    """Sniff the first page for known header phrases."""
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text = (pdf.pages[0].extract_text() or "")[:800]
    except Exception:
        return "unknown"
    if "Allotment of Seats" in text:
        return "allotment"
    if "Roll Numbers of Candidates" in text or "Centre Packet No" in text:
        return "topsheet"
    if "DESCRIPTIVE ROLL" in text or "ATTENDANCE SHEET" in text:
        return "attendance"
    return "unknown"


def _img_to_b64(page, img_meta, resolution=130, padding=3) -> str:
    """
    Crop a candidate photo from the page and return as base64 JPEG.
    Uses a slightly larger resolution than before (130 dpi) for readability,
    but keeps quality low (60) to stay compact.
    """
    try:
        x0  = max(0, float(img_meta["x0"])     - padding)
        top = max(0, float(img_meta["top"])     - padding)
        x1  = min(float(page.width),  float(img_meta["x1"])     + padding)
        bot = min(float(page.height), float(img_meta["bottom"])  + padding)
        if (x1 - x0) < 15 or (bot - top) < 15:
            return ""
        cropped = page.crop((x0, top, x1, bot))
        pil     = cropped.to_image(resolution=resolution).original
        buf     = io.BytesIO()
        pil.save(buf, format="JPEG", quality=60)
        return base64.b64encode(buf.getvalue()).decode()
    except Exception:
        return ""


def _extract_photos_from_page(page) -> list:
    """
    Return a list of (y_top, base64_jpeg) tuples for candidate photos.

    y_top is the image's top coordinate (not midpoint), matching the anchor
    comparison used in parse_attendance: y_start <= mid_y < y_end, where
    mid_y = (top + bottom) / 2.

    Strategy (in order of reliability):
      1. page.images (XObject-embedded) — most reliable for CU PDFs.
         Filter: x0 > 100 (skip left-margin decorations) AND width < 90
         (skip full-width header/footer images) AND height > 15.
         This mirrors the logic of the original working version.
      2. page.extract_images() fallback for newer pdfplumber builds where
         page.images may be empty.
      3. Heuristic band-crop for fully rasterised / scanned PDFs.
    """
    page_w = float(page.width)
    page_h = float(page.height)
    results: list = []

    # ── Method 1: page.images (XObject-embedded) ──────────────────────
    # Key insight from the original working version:
    #   • x0 > 100  → skip anything in the left margin (roll numbers, text cols)
    #   • width < 90 → skip wide decorative/header images; passport photos are small
    #   • height > 15 → skip hairline rules
    # We sort by top (ascending) so photos align with candidate order.
    try:
        candidate_imgs = sorted(
            [
                img for img in page.images
                if float(img.get("x0", 0)) > 100
                and float(img.get("width", 999)) < 90
                and float(img.get("height", 0)) > 15
            ],
            key=lambda i: float(i["top"]),
        )
        for img in candidate_imgs:
            b64 = _img_to_b64(page, img)
            if b64:
                mid_y = (float(img["top"]) + float(img["bottom"])) / 2
                results.append((mid_y, b64))
        if results:
            return results
    except Exception:
        pass

    # ── Method 2: extract_images() fallback (newer pdfplumber API) ────
    try:
        raw_imgs = []
        for img in page.extract_images():
            bbox = img.get("bbox") or img.get("object_bbox")
            if bbox is None:
                continue
            x0, top, x1, bot = (float(v) for v in bbox)
            w, h = x1 - x0, bot - top
            if x0 <= 100 or w >= 90 or h <= 15:
                continue
            raw_imgs.append({"x0": x0, "top": top, "x1": x1, "bottom": bot})
        raw_imgs.sort(key=lambda i: i["top"])
        for img in raw_imgs:
            b64 = _img_to_b64(page, img)
            if b64:
                mid_y = (img["top"] + img["bottom"]) / 2
                results.append((mid_y, b64))
        if results:
            return results
    except Exception:
        pass

    # ── Method 3: heuristic band-crop for scanned/rasterised PDFs ─────
    # CU attendance sheets have 5 candidate rows per page.
    # Photos sit in the right column, one per row.
    band_h  = (page_h - 80) / 5   # skip ~80pt header
    crop_x0 = page_w * 0.78
    crop_x1 = page_w - 10
    crop_h  = band_h * 0.55

    for i in range(5):
        y_top = 80 + i * band_h + 5
        y_bot = y_top + crop_h
        if y_bot > page_h:
            break
        b64 = _img_to_b64(
            page,
            {"x0": crop_x0, "top": y_top, "x1": crop_x1, "bottom": y_bot},
            resolution=100,
        )
        if b64:
            mid_y = (y_top + y_bot) / 2
            results.append((mid_y, b64))

    return results


# ══════════════════════════════════════════════════════════════════════
#  PARSER 1 — ALLOTMENT OF SEATS
# ══════════════════════════════════════════════════════════════════════

def parse_allotment(pdf_bytes: bytes) -> list:
    college_pat = re.compile(r"Allotted College\s*:\s*\[(\d+)\]\s*(.+)")
    row_pat     = re.compile(
        r"^(B\.[A-Za-z./]+\s+(?:Male|Female)\s+(?:HONOURS|GENERAL|MAJOR))"
        r"\s+(\d{6}-\d{2})\s+(\d{4})\s+(\d{4})\s+(\d+)$"
    )
    total_pat   = re.compile(r"College Total\s*:\s*(\d+)")

    colleges, current = [], None
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            for line in get_layout_lines(page):
                line = line.strip()
                cm = college_pat.search(line)
                if cm:
                    if current:
                        colleges.append(current)
                    code = cm.group(1)
                    current = {
                        "code": code,
                        "name": COLLEGE_NAMES.get(code, cm.group(2).strip()),
                        "rollGroups": [],
                        "total": 0,
                        "raw_lines": [],
                    }
                    continue
                if not current:
                    continue
                current["raw_lines"].append(line)
                rm = row_pat.match(line)
                if rm:
                    roll_code    = rm.group(2)
                    college_code = roll_code[2:5]
                    course_digit = roll_code[2]
                    type_digits  = roll_code[6:]
                    current["rollGroups"].append({
                        "category":    rm.group(1).strip(),
                        "rollCode":    roll_code,
                        "from":        rm.group(3),
                        "to":          rm.group(4),
                        "count":       int(rm.group(5)),
                        "collegeCode": college_code,
                        "collegeName": COLLEGE_NAMES.get(college_code, f"College {college_code}"),
                        "year":        "20" + roll_code[:2],
                        "yearType":    "4-Year" if type_digits == "11" else "3-Year",
                        "course":      {"1": "B.Com", "2": "B.A.", "3": "B.Sc."}.get(course_digit, course_digit),
                    })
                tm = total_pat.search(line)
                if tm:
                    current["total"] = int(tm.group(1))
    if current:
        colleges.append(current)
    return colleges


# ══════════════════════════════════════════════════════════════════════
#  PARSER 2 — TOP SHEET
# ══════════════════════════════════════════════════════════════════════

def parse_topsheet(pdf_bytes: bytes) -> list:
    subj_pat    = re.compile(r"Subject[/\s]*Group\s*[-:]\s*([A-Z0-9]+)", re.I)
    course_pat  = re.compile(r"Course\s*[-:]\s*([\w-]+)",                re.I)
    paper_pat_1 = re.compile(r"\b(?:SUB|PAPER)\s*[-:/ ]\s*((?:CC|MN|SEC|LCC|AEC|IDC|DSE|DSCC|MDC)\s*[- ]?\s*[A-Z]?\d+(?:-\d+)?)\b", re.I)
    paper_pat_2 = re.compile(r"\b((?:CC|MN|SEC|LCC|AEC|IDC|DSE|DSCC|MDC)\s*[- ]?\s*[A-Z]?\d+(?:-\d+)?)\b", re.I)
    date_pat    = re.compile(r"Date.*?[-:]\s*([\d/\-]+)",                re.I)
    session_pat = re.compile(r"Session.*?[-:]\s*(MORNING|AFTERNOON)",    re.I)
    total_pat   = re.compile(r"Total Number\s*[:\-]?\s*(\d+)",           re.I)
    exam_pat    = re.compile(
        r"((?:Three|Four)\s+Year\s+B\.[A-Za-z.]+\s+Semester[^\n]{0,60}20\d{2})", re.I
    )
    roll_pat    = re.compile(r"\d{6}-\d{2}-\d{4}")

    raw = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            full = "\n".join(get_layout_lines(page))
            subj_m  = subj_pat.search(full)
            rolls   = roll_pat.findall(full)
            if not subj_m or not rolls:
                continue
            course_m  = course_pat.search(full)
            date_m    = date_pat.search(full)
            session_m = session_pat.search(full)
            total_m   = total_pat.search(full)
            exam_m    = exam_pat.search(full)
            paper_m   = paper_pat_1.search(full) or paper_pat_2.search(full)
            paper_code = ""
            if paper_m:
                paper_code = re.sub(r"\s+", "", paper_m.group(1).upper()).replace("-", "")
            raw.append({
                "subject":       subj_m.group(1).split()[0].strip(),
                "course":        course_m.group(1).split()[0].strip() if course_m else "General",
                "paperCode":     paper_code,
                "date":          normalise_date(date_m.group(1)) if date_m else "",
                "session":       session_m.group(1).upper() if session_m else "AFTERNOON",
                "totalDeclared": int(total_m.group(1)) if total_m else len(rolls),
                "examName":      exam_m.group(1).strip() if exam_m else "",
                "rollNumbers":   list(dict.fromkeys(rolls)),
            })

    # Merge pages that belong to the same packet
    merged: dict = {}
    for s in raw:
        key = f"{s['subject']}|{s['course']}|{s['date']}|{s['session']}"
        if key not in merged:
            merged[key] = dict(s)
        else:
            ex = merged[key]
            seen = set(ex["rollNumbers"])
            for r in s["rollNumbers"]:
                if r not in seen:
                    ex["rollNumbers"].append(r)
                    seen.add(r)
            if not ex.get("paperCode") and s.get("paperCode"):
                ex["paperCode"] = s["paperCode"]
            # Keep the larger declared total (last page often has the true total)
            ex["totalDeclared"] = max(ex["totalDeclared"], s["totalDeclared"])
    return list(merged.values())


# ══════════════════════════════════════════════════════════════════════
#  PARSER 3 — ATTENDANCE / DESCRIPTIVE ROLL
# ══════════════════════════════════════════════════════════════════════

def parse_attendance(pdf_bytes, extract_images=True, start_pdf_order=0):
    cand_map = {}
    roll_pat = re.compile(r'\d{6}-\d{2}-\d{4}')
    regn_pat = re.compile(r'\d{3}-\d{4}-\d{4}-\d{2}')
    exam_pat = re.compile(r'([A-Z]{2,6})\s*\(([^)]+)\)\s*([A-Za-z]+)\s*(\d{2}[/\-]\d{2}[/\-]\d{4})\s*(\d+(?::\d{2})?\s*[AP]\.?\s*M\.?)', re.I)
    exam_name_pat = re.compile(r'(B\.[A-Za-z.]+\s+SEMESTER\s*[-–]\s*[IVX\w]+.*?Examination,?\s*\d{4})', re.I)

    pdf_order_counter = start_pdf_order

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            words = page.extract_words(x_tolerance=2, y_tolerance=2)
            if not words:
                continue

            safe_page_height = float(page.height) - 30

            roll_anchors = sorted(
                [w for w in words if roll_pat.match(w['text']) and w['top'] < safe_page_height],
                key=lambda x: x['top']
            )

            top_text = " ".join([w['text'] for w in words if w['top'] < 150])
            en_match = exam_name_pat.search(top_text)
            exam_name = en_match.group(1).strip() if en_match else ""

            page_photos = _extract_photos_from_page(page) if extract_images else []

            page_candidates = []
            for i, anchor in enumerate(roll_anchors):
                roll = anchor['text']
                serial = i + 1
                y_start = anchor['top'] - 10
                y_end = roll_anchors[i+1]['top'] - 10 if i+1 < len(roll_anchors) else safe_page_height

                cand_words = [w for w in words if y_start <= w['top'] < y_end]
                line_map = defaultdict(list)
                for w in cand_words:
                    line_map[round(float(w['top']) / 8) * 8].append(w)

                cand_lines = []
                for y in sorted(line_map.keys()):
                    cand_lines.append(" ".join([w['text'] for w in sorted(line_map[y], key=lambda x: x['x0'])]))
                slice_txt = "\n".join(cand_lines)

                reg_m = regn_pat.search(slice_txt)
                regn = reg_m.group() if reg_m else ""

                parts = roll.split("-")
                roll_head = parts[0] if parts else ""
                roll_code = parts[1] if len(parts) > 1 else ""
                roll_year_val = roll_year(roll)
                college_code = roll_head[2:5] if len(roll_head) >= 5 else ""
                stream = "Honours" if roll_code == "11" else "General"

                exams = []
                for em in exam_pat.findall(slice_txt):
                    exams.append({
                        "subject": em[0].upper(),
                        "course":  em[1].strip(),
                        "paperCode": re.sub(r"\s+", "", em[1].strip().upper()),
                        "day":     em[2].strip(),
                        "date":    em[3].replace("-", "/"),
                        "time":    em[4].strip()
                    })

                clean_slice = exam_pat.sub('', slice_txt).replace(roll, '').replace(regn, '')
                name = ""
                for line in clean_slice.split('\n'):
                    cl = line.strip(" ,.-|")
                    if (cl
                            and re.match(r'^[A-Z][A-Z\s.\-]{2,49}$', cl)
                            and not any(jw == w for jw in JUNK_NAME_WORDS for w in cl.split())):
                        name = cl.strip()
                        break

                photo_b64 = next((p[1] for p in page_photos if y_start <= p[0] < y_end), "")

                pdf_order_counter += 1
                page_candidates.append({
                    "rollNo":     roll,
                    "rollYear":   roll_year_val,
                    "collegeCode": college_code,
                    "name":       name,
                    "regn":       regn,
                    "exams":      exams,
                    "photo":      photo_b64,
                    "stream":     stream,
                    "pages":      [page_num],
                    "serials":    [serial],
                    "exam_names": [exam_name],
                    "pdf_order":  pdf_order_counter,
                    "isBack":     False,
                })

            for cand in page_candidates:
                r = cand["rollNo"]
                if r not in cand_map:
                    cand_map[r] = cand
                else:
                    existing_keys = {exam_key(e) for e in cand_map[r]['exams']}
                    for ex in cand['exams']:
                        k = exam_key(ex)
                        if k not in existing_keys:
                            cand_map[r]['exams'].append(ex)
                            existing_keys.add(k)
                    if cand['pages'][0] not in cand_map[r]['pages']:
                        cand_map[r]['pages'].extend(cand['pages'])
                        cand_map[r]['serials'].extend(cand['serials'])
                    if not cand_map[r]['name'] and cand['name']:
                        cand_map[r]['name'] = cand['name']
                    if not cand_map[r]['photo'] and cand['photo']:
                        cand_map[r]['photo'] = cand['photo']
                    if not cand_map[r].get("rollYear") and cand.get("rollYear"):
                        cand_map[r]["rollYear"] = cand["rollYear"]
                    if not cand_map[r].get("collegeCode") and cand.get("collegeCode"):
                        cand_map[r]["collegeCode"] = cand["collegeCode"]

    candidates = list(cand_map.values())
    resolve_back_candidates(candidates)
    return candidates, pdf_order_counter


# ══════════════════════════════════════════════════════════════════════
#  ALLOTMENT ALGORITHM
# ══════════════════════════════════════════════════════════════════════

def _split_roll(roll_no: str) -> tuple[str, int | None]:
    m = re.match(r"^(\d{6}-\d{2})-(\d{4})$", str(roll_no))
    if not m:
        return "", None
    return m.group(1), int(m.group(2))


def _merge_consecutive(nums: list[int]) -> list[tuple[int, int]]:
    if not nums:
        return []
    vals = sorted(set(nums))
    ranges = []
    start = prev = vals[0]
    for n in vals[1:]:
        if n == prev + 1:
            prev = n
            continue
        ranges.append((start, prev))
        start = prev = n
    ranges.append((start, prev))
    return ranges


def build_roll_ranges_by_subject(chunk: list) -> dict:
    """
    Build subject-wise roll ranges with multiple ranges supported.
    Example:
      BNGL (LCC2-1) -> 222114-12-0001 TO 0030 (30)  223114-12-0002 (01)
    """
    by_subject: dict = defaultdict(lambda: defaultdict(list))
    for c in chunk:
        ex = c.get("current_exam", {})
        subj_key = f"{ex.get('subject', '')} ({ex.get('course', '')})".strip()
        code, num = _split_roll(c.get("rollNo", ""))
        if subj_key and code and num is not None:
            by_subject[subj_key][code].append(num)

    out = {}
    for subj in sorted(by_subject):
        parts = []
        for code in sorted(by_subject[subj]):
            for a, b in _merge_consecutive(by_subject[subj][code]):
                cnt = b - a + 1
                if a == b:
                    parts.append(f"{code}-{a:04d} ({cnt:02d})")
                else:
                    parts.append(f"{code}-{a:04d} TO {b:04d} ({cnt:02d})")
        out[subj] = "  ".join(parts)
    return out

def generate_allotments(sessions, candidates, rooms, max_subjects_per_room=5, mode="standard") -> list:
    """
    Modes:
      - standard: current deterministic greedy allocator.
      - optimized: greedy + local compaction pass to reduce number of rooms used
                   by moving small consecutive roll blocks into earlier rooms
                   with vacancy (while respecting max subjects/room).
    """
    def _room_order_key(room: dict):
        # Minimize rooms used: within same priority, allocate bigger rooms first.
        no = str(room.get("no", ""))
        m = re.match(r"^(\d+)", no)
        numeric_no = int(m.group(1)) if m else 9999
        return (room.get("priority", 99), -room.get("capacity", 0), numeric_no, no)

    def _subject_key(cand: dict) -> str:
        ex = cand.get("current_exam", {})
        return f"{ex.get('subject', '')} ({ex.get('course', '')})"

    def _recompute_room_fields(room_row: dict) -> None:
        chunk = sorted(room_row.get("candidates", []), key=lambda c: c.get("pdf_order", 10**9))
        room_row["candidates"] = chunk
        room_row["assigned"] = len(chunk)
        if not chunk:
            room_row["rollFrom"] = ""
            room_row["rollTo"] = ""
            room_row["subjectSummary"] = ""
            room_row["subjectBreak"] = {}
            room_row["rollRangesBySubject"] = {}
            room_row["rollRangesText"] = ""
            room_row["codeGroups"] = {}
            room_row["pages_to_send"] = []
            room_row["backCount"] = 0
            return

        subj_break: dict = defaultdict(int)
        for c in chunk:
            subj_break[_subject_key(c)] += 1
        roll_ranges_by_subject = build_roll_ranges_by_subject(chunk)
        roll_ranges_text = " | ".join(
            f"{subj}: {rng}" for subj, rng in roll_ranges_by_subject.items()
        )
        pages_to_send = sorted({p for c in chunk for p in c["pages"]})

        code_groups: dict = {}
        for c in chunk:
            parts = str(c["rollNo"]).split("-")
            if len(parts) < 3:
                continue
            code = "-".join(parts[:2])
            try:
                num = int(parts[-1])
            except Exception:
                continue
            if code not in code_groups:
                code_groups[code] = {"min": num, "max": num, "count": 0}
            code_groups[code]["min"] = min(code_groups[code]["min"], num)
            code_groups[code]["max"] = max(code_groups[code]["max"], num)
            code_groups[code]["count"] += 1

        room_row["rollFrom"] = chunk[0]["rollNo"]
        room_row["rollTo"] = chunk[-1]["rollNo"]
        room_row["subjectSummary"] = " | ".join(f"{s} ({n})" for s, n in subj_break.items())
        room_row["subjectBreak"] = dict(subj_break)
        room_row["rollRangesBySubject"] = roll_ranges_by_subject
        room_row["rollRangesText"] = roll_ranges_text
        room_row["codeGroups"] = code_groups
        room_row["pages_to_send"] = pages_to_send
        room_row["backCount"] = sum(1 for c in chunk if c.get("isBack"))

    def _consecutive_blocks(cands: list) -> list:
        tmp = []
        for c in cands:
            code, num = _split_roll(c.get("rollNo", ""))
            if code and num is not None:
                tmp.append((code, num, c))
        tmp.sort(key=lambda t: (t[0], t[1]))
        blocks = []
        cur = []
        prev_code, prev_num = "", None
        for code, num, cand in tmp:
            if not cur:
                cur = [(code, num, cand)]
            elif code == prev_code and prev_num is not None and num == prev_num + 1:
                cur.append((code, num, cand))
            else:
                blocks.append([x[2] for x in cur])
                cur = [(code, num, cand)]
            prev_code, prev_num = code, num
        if cur:
            blocks.append([x[2] for x in cur])
        return blocks

    def _try_move_block(receiver: dict, donor: dict) -> bool:
        vacancy = int(receiver.get("capacity", 0)) - int(receiver.get("assigned", 0))
        if vacancy <= 0 or not donor.get("candidates"):
            return False

        recv_subjs = set(receiver.get("subjectBreak", {}).keys())
        blocks = _consecutive_blocks(donor["candidates"])
        if not blocks:
            return False

        # Try lower-number consecutive blocks first.
        for block in blocks:
            move_block = block[:vacancy]
            move_subjs = {_subject_key(c) for c in move_block}
            if len(recv_subjs | move_subjs) > max_subjects_per_room:
                continue
            move_ids = {id(c) for c in move_block}
            donor["candidates"] = [c for c in donor["candidates"] if id(c) not in move_ids]
            receiver["candidates"].extend(move_block)
            _recompute_room_fields(receiver)
            _recompute_room_fields(donor)
            return True
        return False

    def _optimize_allotments(allotments: list) -> list:
        if len(allotments) <= 1:
            return allotments
        changed = True
        guard = 0
        while changed and guard < 200:
            guard += 1
            changed = False
            donor_idx = len(allotments) - 1
            while donor_idx > 0:
                donor = allotments[donor_idx]
                for recv_idx in range(0, donor_idx):
                    receiver = allotments[recv_idx]
                    while _try_move_block(receiver, donor):
                        changed = True
                        if donor.get("assigned", 0) == 0:
                            break
                    if donor.get("assigned", 0) == 0:
                        break
                if donor.get("assigned", 0) == 0:
                    allotments.pop(donor_idx)
                    changed = True
                donor_idx -= 1
        return allotments

    avail = sorted(
        [r for r in rooms if r.get("available", True)],
        key=_room_order_key,
    )

    results = []
    for target_date, target_shift in sessions:
        session_cands = []
        for c in candidates:
            for ex in c["exams"]:
                if (ex["date"] == target_date
                        and get_session_type(ex["time"]) == target_shift):
                    session_cands.append({**c, "current_exam": ex})
                    break
        session_cands.sort(key=lambda c: c["pdf_order"])

        allotments, idx = [], 0
        for room in avail:
            if idx >= len(session_cands):
                break
            chunk, cur_subjs = [], set()
            for cand in session_cands[idx:]:
                subj_key = _subject_key(cand)
                if subj_key not in cur_subjs and len(cur_subjs) >= max_subjects_per_room:
                    break
                cur_subjs.add(subj_key)
                chunk.append(cand)
                if len(chunk) >= room["capacity"]:
                    break
            if not chunk:
                continue
            row = {
                "room": room["no"],
                "capacity": room["capacity"],
                "candidates": chunk,
            }
            _recompute_room_fields(row)
            allotments.append(row)
            idx += len(chunk)

        if mode == "optimized":
            allotments = _optimize_allotments(allotments)

        results.append({
            "date":       target_date,
            "session":    target_shift,
            "allotments": allotments,
            "unallotted": session_cands[idx:],
            "total":      len(session_cands),
        })

    return sorted(
        results,
        key=lambda r: (
            pd.to_datetime(r["date"], format="%d/%m/%Y", errors="coerce"),
            r["session"],
        ),
    )


def room_subject_key(cand: dict) -> str:
    ex = cand.get("current_exam", {})
    return f"{ex.get('subject', '')} ({ex.get('course', '')})"


def recompute_room_fields(room_row: dict) -> None:
    chunk = sorted(room_row.get("candidates", []), key=lambda c: c.get("pdf_order", 10**9))
    room_row["candidates"] = chunk
    room_row["assigned"] = len(chunk)
    if not chunk:
        room_row["rollFrom"] = ""
        room_row["rollTo"] = ""
        room_row["subjectSummary"] = ""
        room_row["subjectBreak"] = {}
        room_row["rollRangesBySubject"] = {}
        room_row["rollRangesText"] = ""
        room_row["codeGroups"] = {}
        room_row["pages_to_send"] = []
        room_row["backCount"] = 0
        return

    subj_break: dict = defaultdict(int)
    for c in chunk:
        subj_break[room_subject_key(c)] += 1
    roll_ranges_by_subject = build_roll_ranges_by_subject(chunk)
    roll_ranges_text = " | ".join(
        f"{subj}: {rng}" for subj, rng in roll_ranges_by_subject.items()
    )
    pages_to_send = sorted({p for c in chunk for p in c["pages"]})

    code_groups: dict = {}
    for c in chunk:
        parts = str(c["rollNo"]).split("-")
        if len(parts) < 3:
            continue
        code = "-".join(parts[:2])
        try:
            num = int(parts[-1])
        except Exception:
            continue
        if code not in code_groups:
            code_groups[code] = {"min": num, "max": num, "count": 0}
        code_groups[code]["min"] = min(code_groups[code]["min"], num)
        code_groups[code]["max"] = max(code_groups[code]["max"], num)
        code_groups[code]["count"] += 1

    room_row["rollFrom"] = chunk[0]["rollNo"]
    room_row["rollTo"] = chunk[-1]["rollNo"]
    room_row["subjectSummary"] = " | ".join(f"{s} ({n})" for s, n in subj_break.items())
    room_row["subjectBreak"] = dict(subj_break)
    room_row["rollRangesBySubject"] = roll_ranges_by_subject
    room_row["rollRangesText"] = roll_ranges_text
    room_row["codeGroups"] = code_groups
    room_row["pages_to_send"] = pages_to_send
    room_row["backCount"] = sum(1 for c in chunk if c.get("isBack"))


def manual_move_low_roll_block(allots: list, src_room: str, dst_room: str, count: int, max_subjects: int) -> tuple[bool, str]:
    src = next((r for r in allots if str(r.get("room")) == str(src_room)), None)
    dst = next((r for r in allots if str(r.get("room")) == str(dst_room)), None)
    if not src or not dst:
        return False, "Source or destination room not found."
    if src is dst:
        return False, "Choose different source and destination rooms."
    vacancy = int(dst.get("capacity", 0)) - int(dst.get("assigned", 0))
    if vacancy <= 0:
        return False, "Destination room has no vacancy."
    if count <= 0:
        return False, "Move count must be at least 1."
    if not src.get("candidates"):
        return False, "Source room has no candidates."

    # Take lower roll numbers first (manual user-requested behavior).
    parsed = []
    for c in src["candidates"]:
        code, num = _split_roll(c.get("rollNo", ""))
        if code and num is not None:
            parsed.append((code, num, c))
    parsed.sort(key=lambda t: (t[0], t[1]))
    block = [t[2] for t in parsed[:min(count, vacancy)]]
    if not block:
        return False, "No movable low-roll block found."

    dst_subjs = set(dst.get("subjectBreak", {}).keys())
    move_subjs = {room_subject_key(c) for c in block}
    if len(dst_subjs | move_subjs) > max_subjects:
        return False, "Move violates max subjects/room constraint."

    move_ids = {id(c) for c in block}
    src["candidates"] = [c for c in src["candidates"] if id(c) not in move_ids]
    dst["candidates"].extend(block)
    recompute_room_fields(src)
    recompute_room_fields(dst)

    # Remove empty rooms after manual move.
    allots[:] = [r for r in allots if r.get("assigned", 0) > 0]
    return True, f"Moved {len(block)} candidate(s): Room {src_room} → Room {dst_room}"


# ══════════════════════════════════════════════════════════════════════
#  EXPORT BUILDERS
# ══════════════════════════════════════════════════════════════════════

def _sess_time(session: str) -> str:
    return "10 A.M." if session == "MORNING" else "2 P.M."


def _codegroup_roll_text(r: dict) -> str:
    if not r.get("codeGroups"):
        return f"{r.get('rollFrom', '')} TO {r.get('rollTo', '')}".strip()
    parts = []
    for code, g in sorted(r["codeGroups"].items()):
        if g["min"] == g["max"]:
            parts.append(f"{code}-{str(g['min']).zfill(4)} ({g['count']})")
        else:
            parts.append(f"{code}-{str(g['min']).zfill(4)} TO {str(g['max']).zfill(4)} ({g['count']})")
    return "  ".join(parts)


def _subject_total_text(r: dict) -> str:
    if not r.get("subjectBreak"):
        return r.get("subjectSummary", "")
    parts = []
    for subj, n in sorted(r["subjectBreak"].items()):
        code = subj.split()[0]
        parts.append(f"{code}-{n:02d}")
    return ", ".join(parts)


def _extract_paper_code_tokens(text: str) -> list[str]:
    s = re.sub(r"\s+", "", str(text).upper())
    pats = [
        r"(CC\d+)",
        r"(MN\d+)",
        r"(SEC[A-Z]?\d+)",
        r"(LCC\d+(?:-\d+)?)",
        r"(AEC\d+(?:-\d+)?)",
        r"(IDC\d+(?:-\d+)?)",
        r"(DSCC\d+(?:-\d+)?)",
        r"(DSE\d+(?:-\d+)?)",
        r"(MDC\d+(?:-\d+)?)",
    ]
    out = []
    for pat in pats:
        for m in re.findall(pat, s):
            if m not in out:
                out.append(m)
    return out


def _paper_codes_text(allotments: list, topsheets: list | None = None, date: str = "", session: str = "") -> str:
    codes = []

    # Prefer topsheet-derived paper codes for this date/session.
    if topsheets and date and session:
        for p in topsheets:
            if p.get("date") == date and p.get("session") == session:
                for tok in _extract_paper_code_tokens(p.get("paperCode", "")):
                    if tok not in codes:
                        codes.append(tok)
                # fallback from course text when paperCode missing
                if not p.get("paperCode"):
                    for tok in _extract_paper_code_tokens(p.get("course", "")):
                        if tok not in codes:
                            codes.append(tok)

    # Fallback infer from current exams in allotted rows.
    if not codes:
        for r in allotments:
            for c in r.get("candidates", []):
                ex = c.get("current_exam", {})
                for tok in _extract_paper_code_tokens(ex.get("course", "")):
                    if tok not in codes:
                        codes.append(tok)

    if not codes:
        return "—"
    return ", ".join(codes)


def _paper_duration_text(paper_codes_csv: str, paper_master: dict) -> str:
    if not paper_codes_csv or paper_codes_csv == "—":
        return "—"
    out = []
    marks_to_hours = {50: "2h", 75: "3h", 100: "4h"}
    for code in [c.strip().upper() for c in paper_codes_csv.split(",") if c.strip()]:
        marks = paper_master.get(code)
        if marks in marks_to_hours:
            out.append(f"{code}:{marks_to_hours[marks]}")
    return ", ".join(out) if out else "—"


def _final_roll_text(r: dict, multiline: bool) -> str:
    txt = _codegroup_roll_text(r)
    if multiline:
        return txt.replace("  ", "\n")
    return txt.replace("  ", ", ")


def build_txt(allotments: list, meta: dict, profile: str = "officer") -> str:
    t = _sess_time(meta["session"])
    W = 170
    sep = "─" * W
    lines = [
        meta["centre"], meta["address"], "",
        "SEAT ALLOTMENT",
        f"DATE : {meta['date']}      TIME : {t}",
        f"PAPER CODE(S) : {meta.get('paper_codes', '—')}",
        sep,
    ]
    lines = [ln for ln in lines if ln != ""]
    if profile == "final":
        lines += [
            f"{'ROOM':<8}{'ROLL NO':<98}{'SUB':<46}{'TOTAL':>8}",
            sep,
        ]
        for r in allotments:
            final_roll = _final_roll_text(r, multiline=len(allotments) <= 10)
            lines.append(
                f"{str(r['room']):<8}"
                f"{final_roll[:96]:<98}"
                f"{_subject_total_text(r)[:44]:<46}"
                f"{r['assigned']:>8}"
            )
    else:
        for r in allotments:
            lines.append(f"ROOM : {r['room']}")
            lines.append("ROLL RANGES (SUBJECT-WISE):")
            rr = r.get("rollRangesBySubject", {})
            if rr:
                for subj, rng in rr.items():
                    lines.append(f"  {subj:<24} {rng}")
            else:
                lines.append("  —")
            lines.append(f"SUBJECT SUMMARY : {r['subjectSummary']}")
            lines.append(f"ALLOTTED : {r['assigned']}")
            lines.append(sep)
    lines += [
        f"GRAND TOTAL : {sum(r['assigned'] for r in allotments)}",
    ]
    return "\n".join(lines)


def build_csv(allotments: list, profile: str = "officer") -> str:
    if profile == "final":
        header = ["ROOM", "ROLL NO", "SUB", "TOTAL"]
    else:
        header = ["ROOM", "ROLL RANGES (SUBJECT-WISE)", "ASSIGNED",
                  "SUBJECTS", "PAGES TO SEND"]
    rows = [header]
    for r in allotments:
        if profile == "final":
            rows.append([
                r["room"],
                _codegroup_roll_text(r),
                _subject_total_text(r),
                r["assigned"],
            ])
        else:
            rows.append([
                r["room"],
                r.get("rollRangesText", ""),
                r["assigned"],
                r["subjectSummary"],
                ", ".join(map(str, r.get("pages_to_send", []))),
            ])
    rows.append(["TOTAL", "", "", sum(r["assigned"] for r in allotments)] if profile == "final"
                else ["TOTAL", "", sum(r["assigned"] for r in allotments), "", ""])
    return "\n".join(
        ",".join(f'"{str(c).replace(chr(34), chr(39))}"' for c in row)
        for row in rows
    )


def build_xlsx(allotments: list, meta: dict, profile: str = "officer") -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Seat Allotment"

    navy  = PatternFill("solid", fgColor="1B3A6B")
    alt   = PatternFill("solid", fgColor="EEF2FF")
    tot   = PatternFill("solid", fgColor="D0E8FF")
    ctr   = Alignment(horizontal="center", vertical="center")
    wrap  = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    thin  = Side(style="thin", color="CCCCCC")
    bdr   = Border(left=thin, right=thin, top=thin, bottom=thin)

    def hcell(cell, val, size=10):
        cell.value     = val
        cell.font      = Font(name="Arial", bold=True, size=size, color="FFFFFF")
        cell.fill      = navy
        cell.alignment = ctr
        cell.border    = bdr

    sess_t = _sess_time(meta["session"])
    header_items = [
        (meta["centre"],  14, 24),
        (meta["address"], 11, 18),
        ("SEAT ALLOTMENT", 13, 22),
        (f"DATE: {meta['date']}    TIME: {sess_t}", 11, 18),
        (f"PAPER CODE(S): {meta.get('paper_codes', '—')}", 10, 16),
    ]
    row_n = 1
    for txt, sz, ht in header_items:
        if txt is None:
            continue
        ws.merge_cells(f"A{row_n}:D{row_n}" if profile == "final" else f"A{row_n}:G{row_n}")
        c = ws[f"A{row_n}"]
        c.value = txt
        c.font  = Font(name="Arial", bold=True, size=sz,
                       color="FFFFFF" if row_n == 3 else "000000")
        c.alignment = ctr
        if row_n == 3:
            c.fill = navy
        ws.row_dimensions[row_n].height = ht
        row_n += 1

    header_row = row_n

    if profile == "final":
        cols = ["ROOM", "ROLL NO", "SUB", "TOTAL"]
        widths = [10, 70, 36, 10]
    else:
        cols = ["ROOM", "ROLL RANGES (SUBJECT-WISE)", "SUBJECTS",
                "ALLOTTED", "PAGES TO SEND"]
        widths = [10, 62, 42, 10, 30]
    for ci, (h, w) in enumerate(zip(cols, widths), 1):
        hcell(ws.cell(header_row, ci), h)
        ws.column_dimensions[ws.cell(header_row, ci).column_letter].width = w
    ws.row_dimensions[header_row].height = 20

    mono = Font(name="Courier New", size=9)
    for i, r in enumerate(allotments):
        row  = header_row + 1 + i
        if profile == "final":
            vals = [r["room"], _final_roll_text(r, multiline=True), _subject_total_text(r), r["assigned"]]
            fts = [Font(name="Courier New", bold=True, size=10), mono, Font(name="Arial", size=9),
                   Font(name="Arial", bold=True, size=10)]
            als = [ctr, wrap, wrap, ctr]
        else:
            vals = [
                r["room"], r.get("rollRangesText", ""), r["subjectSummary"],
                r["assigned"],
                ", ".join(map(str, r.get("pages_to_send", []))),
            ]
            fts  = [Font(name="Courier New", bold=True, size=10),
                    mono, Font(name="Arial", size=9),
                    Font(name="Arial", bold=True, size=10), mono]
            als  = [ctr, wrap, wrap, ctr, wrap]
        for ci, (v, f, a) in enumerate(zip(vals, fts, als), 1):
            cell = ws.cell(row, ci, v)
            cell.font      = f
            cell.alignment = a
            cell.border    = bdr
            if i % 2 == 1:
                cell.fill = alt
        ws.row_dimensions[row].height = 42

    tr = header_row + 1 + len(allotments)
    ws.merge_cells(f"A{tr}:C{tr}" if profile == "final" else f"A{tr}:C{tr}")
    ws[f"A{tr}"].value     = "GRAND TOTAL"
    ws[f"A{tr}"].font      = Font(name="Arial", bold=True, size=11)
    ws[f"A{tr}"].alignment = ctr
    ws[f"A{tr}"].fill      = tot
    ws[f"A{tr}"].border    = bdr
    total_col = "D" if profile == "final" else "D"
    ws[f"{total_col}{tr}"].value     = sum(r["assigned"] for r in allotments)
    ws[f"{total_col}{tr}"].font      = Font(name="Arial", bold=True, size=11)
    ws[f"{total_col}{tr}"].alignment = ctr
    ws[f"{total_col}{tr}"].fill      = tot
    ws[f"{total_col}{tr}"].border    = bdr
    if profile != "final":
        for col in "E":
            try:
                ws[f"{col}{tr}"].fill   = tot
                ws[f"{col}{tr}"].border = bdr
            except Exception:
                pass

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_pdf_report(allotments: list, meta: dict, profile: str = "officer") -> bytes | None:
    if not PDF_OK:
        return None
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=1.5*cm, rightMargin=1.5*cm,
        topMargin=1.5*cm,  bottomMargin=1.5*cm,
    )
    title_s = ParagraphStyle("T", fontName="Helvetica-Bold", fontSize=16, alignment=TA_CENTER)
    sub_s   = ParagraphStyle("S", fontName="Helvetica",      fontSize=11, alignment=TA_CENTER)
    body_s  = ParagraphStyle("B", fontName="Helvetica",      fontSize=7, leading=9)
    sess_t  = _sess_time(meta["session"])
    story   = [
        Paragraph(meta["centre"],  title_s), Spacer(1, 4),
        Paragraph(meta["address"], sub_s),   Spacer(1, 4),
        Paragraph(
            f"SEAT ALLOTMENT  ·  DATE: {meta['date']}  ·  TIME: {sess_t}",
            sub_s
        ),
        Paragraph(f"PAPER CODE(S): {meta.get('paper_codes', '—')}", sub_s),
        Spacer(1, 8),
        HRFlowable(width="100%", thickness=1.5, color=colors.HexColor("#1B3A6B")),
        Spacer(1, 8),
    ]

    if profile == "final":
        col_w = [1.6*cm, 8.9*cm, 5.1*cm, 1.6*cm]
        data = [["ROOM", "ROLL NO", "SUB", "TOTAL"]]
    else:
        col_w = [1.5*cm, 8.0*cm, 5.3*cm, 1.5*cm, 2.2*cm]
        data  = [["ROOM", "ROLL RANGES (SUBJECT-WISE)", "SUBJECTS",
                   "ALLOTTED", "PAGES"]]
    for r in allotments:
        if profile == "final":
            data.append([
                str(r["room"]),
                Paragraph(_final_roll_text(r, multiline=len(allotments) <= 10), body_s),
                Paragraph(_subject_total_text(r), body_s),
                str(r["assigned"]),
            ])
        else:
            rr = "<br/>".join(
                f"<b>{subj}</b>: {rng}" for subj, rng in r.get("rollRangesBySubject", {}).items()
            ) or "—"
            data.append([
                str(r["room"]), Paragraph(rr, body_s), Paragraph(r["subjectSummary"], body_s),
                str(r["assigned"]),
                Paragraph(", ".join(map(str, r.get("pages_to_send", []))), body_s),
            ])
    if profile == "final":
        data.append([
            "GRAND TOTAL", "", "",
            str(sum(r["assigned"] for r in allotments)),
        ])
    else:
        data.append([
            "GRAND TOTAL", "", "",
            str(sum(r["assigned"] for r in allotments)), "",
        ])

    tbl = Table(data, colWidths=col_w, repeatRows=1)
    tbl.setStyle(TableStyle([
        ("BACKGROUND",    (0, 0),  (-1, 0),  colors.HexColor("#1B3A6B")),
        ("TEXTCOLOR",     (0, 0),  (-1, 0),  colors.white),
        ("FONTNAME",      (0, 0),  (-1, 0),  "Helvetica-Bold"),
        ("FONTSIZE",      (0, 0),  (-1, 0),  8),
        ("ALIGN",         (0, 0),  (-1, -1), "CENTER"),
        ("ALIGN",         (1, 1),  (2, -2),  "LEFT"),
        ("WORDWRAP",      (0, 0),  (-1, -1), "CJK"),
        ("VALIGN",        (0, 0),  (-1, -1), "MIDDLE"),
        ("FONTNAME",      (0, 1),  (-1, -2), "Helvetica"),
        ("FONTSIZE",      (0, 1),  (-1, -2), 7),
        ("ROWBACKGROUNDS",(0, 1),  (-1, -2),
         [colors.HexColor("#EEF2FF"), colors.white]),
        ("GRID",          (0, 0),  (-1, -1), 0.3, colors.HexColor("#CCCCCC")),
        ("BACKGROUND",    (0, -1), (-1, -1), colors.HexColor("#D0E8FF")),
        ("FONTNAME",      (0, -1), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE",      (0, -1), (-1, -1), 8),
        ("SPAN",          (0, -1), (2, -1)),
        ("TOPPADDING",    (0, 0),  (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0),  (-1, -1), 3),
    ]))
    story.append(tbl)
    doc.build(story)
    return buf.getvalue()


def build_docx_report(allotments: list, meta: dict, profile: str = "officer") -> bytes | None:
    if not DOCX_OK:
        return None

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)   # A4 portrait
    section.page_height = Cm(29.7)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)

    p = doc.add_paragraph(meta["centre"])
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].bold = True
    p.runs[0].font.size = Pt(14)

    p = doc.add_paragraph(meta["address"])
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].font.size = Pt(10)

    p = doc.add_paragraph(f"SEAT ALLOTMENT  ·  DATE: {meta['date']}  ·  TIME: {_sess_time(meta['session'])}")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].bold = True
    p.runs[0].font.size = Pt(10)
    p2 = doc.add_paragraph(f"PAPER CODE(S): {meta.get('paper_codes', '—')}")
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.runs[0].font.size = Pt(9)

    ncols = 4 if profile == "final" else 5
    table = doc.add_table(rows=1, cols=ncols)
    table.style = "Table Grid"
    table.autofit = False
    if profile == "final":
        hdrs = ["ROOM", "ROLL NO", "SUB", "TOTAL"]
        widths = [Cm(1.5), Cm(8.2), Cm(5.1), Cm(1.8)]
    else:
        hdrs = ["ROOM", "ROLL RANGES (SUBJECT-WISE)", "SUBJECTS",
                "ALLOTTED", "PAGES"]
        widths = [Cm(1.5), Cm(8.2), Cm(5.0), Cm(1.5), Cm(2.1)]

    h = table.rows[0].cells
    for i, txt in enumerate(hdrs):
        h[i].text = txt
        h[i].width = widths[i]
        for run in h[i].paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(9)

    for r in allotments:
        row = table.add_row().cells
        if profile == "final":
            vals = [
                str(r["room"]),
                _final_roll_text(r, multiline=len(allotments) <= 10),
                _subject_total_text(r),
                str(r["assigned"]),
            ]
        else:
            rr = "\n".join(
                f"{subj}: {rng}" for subj, rng in r.get("rollRangesBySubject", {}).items()
            ) or "—"
            vals = [
                str(r["room"]),
                rr,
                str(r["subjectSummary"]),
                str(r["assigned"]),
                ", ".join(map(str, r.get("pages_to_send", []))),
            ]
        for i, v in enumerate(vals):
            row[i].text = v
            row[i].width = widths[i]
            for run in row[i].paragraphs[0].runs:
                run.font.size = Pt(8.5)

    total_p = doc.add_paragraph(f"GRAND TOTAL: {sum(r['assigned'] for r in allotments)}")
    total_p.runs[0].bold = True
    total_p.runs[0].font.size = Pt(10)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def build_multisheet_excel(df: pd.DataFrame, groupby_col: str) -> bytes:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hf   = Font(bold=True, color="FFFFFF")
    hfil = PatternFill("solid", fgColor="1B3A6B")
    for name, grp in df.groupby(groupby_col):
        ws = wb.create_sheet(title=str(name).replace("/", "-").replace(":", "")[:31])
        ws.append(list(grp.columns))
        for cell in ws[1]:
            cell.font = hf
            cell.fill = hfil
        for _, row in grp.iterrows():
            ws.append(list(row))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_duty_roster_json(
    generated_sessions: list,
    centre: str,
    address: str,
    topsheets: list | None = None,
    paper_master: dict | None = None,
) -> str:
    payload = {
        "centre": centre,
        "address": address,
        "sessions": [],
    }
    for s in generated_sessions:
        sess_obj = {
            "date": s.get("date", ""),
            "shift": s.get("session", ""),
            "total_candidates": s.get("total", 0),
            "rooms_used": len(s.get("allotments", [])),
            "unallotted_count": len(s.get("unallotted", [])),
            "paper_codes": _paper_codes_text(
                s.get("allotments", []),
                topsheets or [],
                s.get("date", ""),
                s.get("session", ""),
            ),
            "exam_name": "",
            "duration_hint": "",
            "rooms": [],
        }
        if topsheets:
            exam_names = []
            for t in topsheets:
                if t.get("date") == s.get("date", "") and t.get("session") == s.get("session", ""):
                    nm = str(t.get("examName", "")).strip()
                    if nm and nm not in exam_names:
                        exam_names.append(nm)
            sess_obj["exam_name"] = " | ".join(exam_names)
        sess_obj["duration_hint"] = _paper_duration_text(
            sess_obj["paper_codes"],
            paper_master or {},
        )
        for room in s.get("allotments", []):
            sess_obj["rooms"].append({
                "room_no": room.get("room"),
                "capacity": room.get("capacity", 0),
                "allotted": room.get("assigned", 0),
                "roll_from": room.get("rollFrom", ""),
                "roll_to": room.get("rollTo", ""),
                "subject_summary": room.get("subjectSummary", ""),
                "roll_ranges_subjectwise": room.get("rollRangesBySubject", {}),
                "pages_to_send": room.get("pages_to_send", []),
            })
        payload["sessions"].append(sess_obj)
    return json.dumps(payload, ensure_ascii=False, indent=2)


APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "allotment_data"
STATE_FILE = DATA_DIR / "state.json"
PHOTOS_DIR = DATA_DIR / "photos"
LEGACY_STATE_FILE = APP_DIR / "allotment_state.json"


def snapshot_state() -> dict:
    return {
        "rooms": st.session_state.get("rooms", []),
        "topsheet_subjects": st.session_state.get("topsheet_subjects", []),
        "allotment_data": st.session_state.get("allotment_data", []),
        "candidates": st.session_state.get("candidates", []),
        "allotments_generated": st.session_state.get("allotments_generated", []),
        "generated": st.session_state.get("generated", False),
        "generated_mode": st.session_state.get("generated_mode", "standard"),
        "processed_files": sorted(list(st.session_state.get("processed_files", set()))),
        "pdf_order_ctr": st.session_state.get("pdf_order_ctr", 0),
        "exam_centre": st.session_state.get("exam_centre", ""),
        "exam_address": st.session_state.get("exam_address", ""),
        "paper_master": st.session_state.get("paper_master", {}),
    }


def save_state_to_disk(path: Path = STATE_FILE) -> tuple[bool, str]:
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        PHOTOS_DIR.mkdir(parents=True, exist_ok=True)

        snap = copy.deepcopy(snapshot_state())

        # Save candidate photos as files and replace inline base64 with file refs.
        cands = snap.get("candidates", [])
        for c in cands:
            b64 = c.get("photo", "")
            roll = re.sub(r"[^\w\-]", "_", str(c.get("rollNo", "candidate")))
            if b64:
                try:
                    photo_bytes = base64.b64decode(b64)
                    photo_name = f"{roll}.jpg"
                    (PHOTOS_DIR / photo_name).write_bytes(photo_bytes)
                    c["photo_file"] = f"photos/{photo_name}"
                    c["photo"] = ""
                except Exception:
                    pass

        # Also trim nested photos inside generated allotments to keep state compact.
        for s in snap.get("allotments_generated", []):
            for room in s.get("allotments", []):
                for cand in room.get("candidates", []):
                    cand["photo"] = ""

        # Structured component files for external inspection/integration.
        (DATA_DIR / "candidates.json").write_text(
            json.dumps(snap.get("candidates", []), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        (DATA_DIR / "topsheet_subjects.json").write_text(
            json.dumps(snap.get("topsheet_subjects", []), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        (DATA_DIR / "allotments_generated.json").write_text(
            json.dumps(snap.get("allotments_generated", []), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        (DATA_DIR / "rooms.json").write_text(
            json.dumps(snap.get("rooms", []), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

        path.write_text(json.dumps(snap, ensure_ascii=False, indent=2), encoding="utf-8")
        return True, f"Saved to {path}"
    except Exception as e:
        return False, f"Save failed: {e}"


def load_state_from_disk(path: Path = STATE_FILE) -> tuple[bool, str]:
    candidates_paths = [path, LEGACY_STATE_FILE]
    data = None
    used_path = None
    errs = []

    for p in candidates_paths:
        if p.exists():
            try:
                data = json.loads(p.read_text(encoding="utf-8"))
                used_path = p
                break
            except Exception as e:
                errs.append(f"{p.name}: {e}")

    # Fallback: reconstruct from structured component files.
    if data is None:
        comp = {
            "rooms": DATA_DIR / "rooms.json",
            "candidates": DATA_DIR / "candidates.json",
            "topsheet_subjects": DATA_DIR / "topsheet_subjects.json",
            "allotments_generated": DATA_DIR / "allotments_generated.json",
        }
        if all(fp.exists() for fp in comp.values()):
            try:
                data = {
                    "rooms": json.loads(comp["rooms"].read_text(encoding="utf-8")),
                    "candidates": json.loads(comp["candidates"].read_text(encoding="utf-8")),
                    "topsheet_subjects": json.loads(comp["topsheet_subjects"].read_text(encoding="utf-8")),
                    "allotments_generated": json.loads(comp["allotments_generated"].read_text(encoding="utf-8")),
                    "allotment_data": [],
                    "generated": True,
                    "generated_mode": "standard",
                    "processed_files": [],
                    "pdf_order_ctr": 0,
                    "exam_centre": st.session_state.get("exam_centre", ""),
                    "exam_address": st.session_state.get("exam_address", ""),
                    "paper_master": st.session_state.get("paper_master", {}),
                }
                used_path = DATA_DIR
            except Exception as e:
                errs.append(f"components: {e}")

    if data is None:
        extra = (" | Errors: " + " ; ".join(errs)) if errs else ""
        return False, f"No readable save data found in {STATE_FILE} / {LEGACY_STATE_FILE}.{extra}"

    try:
        for k in ("rooms", "topsheet_subjects", "allotment_data", "candidates", "allotments_generated"):
            st.session_state[k] = data.get(k, [])
        st.session_state.generated = bool(data.get("generated", False))
        st.session_state.generated_mode = data.get("generated_mode", "standard")
        st.session_state.processed_files = set(data.get("processed_files", []))
        st.session_state.pdf_order_ctr = int(data.get("pdf_order_ctr", 0))
        st.session_state.exam_centre = data.get("exam_centre", st.session_state.get("exam_centre", ""))
        st.session_state.exam_address = data.get("exam_address", st.session_state.get("exam_address", ""))
        st.session_state.paper_master = data.get("paper_master", st.session_state.get("paper_master", {}))

        # Rehydrate candidate photos from saved files.
        roll_photo_map = {}
        for c in st.session_state.get("candidates", []):
            pf = c.get("photo_file", "")
            if pf:
                p = DATA_DIR / pf
                if p.exists():
                    try:
                        b64 = base64.b64encode(p.read_bytes()).decode()
                        c["photo"] = b64
                        roll_photo_map[c.get("rollNo", "")] = b64
                    except Exception:
                        c["photo"] = c.get("photo", "")

        for s in st.session_state.get("allotments_generated", []):
            for room in s.get("allotments", []):
                for cand in room.get("candidates", []):
                    roll = cand.get("rollNo", "")
                    if roll in roll_photo_map:
                        cand["photo"] = roll_photo_map[roll]
        return True, f"Loaded from {used_path}"
    except Exception as e:
        return False, f"Load failed after reading save data: {e}"


# ══════════════════════════════════════════════════════════════════════
#  STREAMLIT PAGE SETUP
# ══════════════════════════════════════════════════════════════════════

st.set_page_config(
    page_title="CU Exam Allotment · Centre 134",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@400;500&family=DM+Sans:wght@400;500;700&display=swap');
html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }
.main .block-container { padding-top: 1rem; padding-bottom: 2rem; }

.cu-hero {
  background: linear-gradient(135deg, #1B3A6B 0%, #2563EB 100%);
  border-radius: 14px; padding: 22px 26px; margin-bottom: 18px; color: white;
}
.cu-hero h2 { margin: 0; font-size: 22px; font-weight: 700; }
.cu-hero p  { margin: 4px 0 0; opacity: .85; font-size: 13px; }

.cu-card {
  background: var(--secondary-background-color);
  border: 1px solid rgba(128,128,128,.18);
  border-radius: 12px; padding: 18px 20px; margin-bottom: 14px;
}
.room-badge {
  display: inline-block; background: #1B3A6B; color: white;
  border-radius: 8px; padding: 4px 14px;
  font-weight: 700; font-size: 17px; font-family: 'DM Mono', monospace;
  margin-right: 10px;
}
.roll-chip {
  display: inline-block;
  background: rgba(128,128,128,.08);
  border: 1px solid rgba(128,128,128,.22);
  border-radius: 5px; padding: 2px 8px; margin: 2px;
  font-size: 11px; font-family: 'DM Mono', monospace;
}
.back-chip {
  background: rgba(245,158,11,.12);
  border-color: rgba(245,158,11,.5);
  color: #b45309;
}
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════
#  SESSION STATE INITIALISATION
# ══════════════════════════════════════════════════════════════════════

def _init(k, v):
    if k not in st.session_state:
        st.session_state[k] = v


for k, v in [
    ("rooms",              get_default_rooms()),
    ("topsheet_subjects",  []),
    ("allotment_data",     []),
    ("candidates",         []),
    ("allotments_generated", []),
    ("generated",          False),
    ("generated_mode",     "standard"),
    ("processed_files",    set()),
    ("state_loaded_once",  False),
    ("gallery_page",       0),
    ("gallery_search",     ""),
    ("pdf_order_ctr",      0),
    ("exam_centre",        "VICTORIA INSTITUTION (COLLEGE)"),
    ("exam_address",       "78B, A.P.C ROAD, KOLKATA 700009"),
    ("paper_master",       {}),
]:
    _init(k, v)

# One-time auto-load persisted state on app start.
if not st.session_state.state_loaded_once:
    ok, _ = load_state_from_disk()
    st.session_state.state_loaded_once = True


# ══════════════════════════════════════════════════════════════════════
#  SIDEBAR
# ══════════════════════════════════════════════════════════════════════

with st.sidebar:
    st.markdown("""
    <div style="text-align:center;padding:14px 0 6px">
      <div style="font-size:40px">🎓</div>
      <div style="font-size:16px;font-weight:700;margin-top:4px">CU Allotment System</div>
      <div style="font-size:11px;opacity:.7;margin-top:2px">Victoria Institution · Centre 134</div>
    </div>
    <hr style="border-color:rgba(128,128,128,.2);margin:8px 0 14px">
    """, unsafe_allow_html=True)

    st.markdown("**🏫 Export Header**")
    st.session_state.exam_centre  = st.text_input("Centre Name",  st.session_state.exam_centre)
    st.session_state.exam_address = st.text_input("Address",       st.session_state.exam_address)

    with st.expander("📚 Paper Master (Optional)"):
        st.caption("Later you can paste JSON like: {\"CC8\":75, \"MN2\":100, \"SECB1\":50}.")
        pm_text = st.text_area(
            "Paper code → marks JSON",
            value=json.dumps(st.session_state.paper_master, ensure_ascii=False, indent=2) if st.session_state.paper_master else "",
            height=120,
            key="paper_master_text",
        )
        if st.button("Update Paper Master", width="stretch"):
            try:
                data = json.loads(pm_text) if pm_text.strip() else {}
                cleaned = {}
                for k, v in data.items():
                    code = re.sub(r"\s+", "", str(k).upper())
                    marks = int(v)
                    if marks in (50, 75, 100):
                        cleaned[code] = marks
                st.session_state.paper_master = cleaned
                save_state_to_disk()
                st.success(f"Loaded {len(cleaned)} paper mapping(s).")
            except Exception as e:
                st.error(f"Invalid JSON: {e}")

    st.markdown("<hr style='border-color:rgba(128,128,128,.2);margin:12px 0'>",
                unsafe_allow_html=True)

    n_cands = len(st.session_state.candidates)
    n_seats  = sum(r["capacity"] for r in st.session_state.rooms if r.get("available", True))
    c1, c2  = st.columns(2)
    c1.metric("Candidates", n_cands)
    c2.metric("Avail Seats", n_seats)

    n_back = sum(1 for c in st.session_state.candidates if c.get("isBack"))
    if n_back:
        # Show max (fresh) year detected
        years = [c.get("rollYear", 0) for c in st.session_state.candidates if c.get("rollYear", 0) > 0]
        max_yr = max(years) if years else 0
        yr_str = f" · Fresh yr: {max_yr}" if max_yr else ""
        st.warning(f"⚠ {n_back} back candidate(s){yr_str}")

    st.markdown("<hr style='border-color:rgba(128,128,128,.2);margin:12px 0'>",
                unsafe_allow_html=True)
    s1, s2 = st.columns(2)
    if s1.button("💾 Save Data", width="stretch"):
        ok, msg = save_state_to_disk()
        (st.success if ok else st.error)(msg)
    if s2.button("📂 Load Data", width="stretch"):
        ok, msg = load_state_from_disk()
        (st.success if ok else st.error)(msg)
        if ok:
            st.rerun()

    if st.button("🗑 Clear All Data", width="stretch"):
        for k in ("topsheet_subjects", "allotment_data", "candidates",
                  "allotments_generated", "processed_files"):
            st.session_state[k] = (set() if k == "processed_files"
                                   else [])
        st.session_state.generated     = False
        st.session_state.pdf_order_ctr = 0
        save_state_to_disk()
        st.rerun()


# ══════════════════════════════════════════════════════════════════════
#  TABS
# ══════════════════════════════════════════════════════════════════════

(tab_upload, tab_verify, tab_rooms, tab_candidates, tab_allotment) = st.tabs([
    "📥 Upload PDFs",
    "📊 Verify",
    "🏫 Rooms",
    "👩‍🎓 Candidates",
    "🗂️ Generate",
])


# ────────────────────────────────────────────────────────────────────
#  TAB 1 — UPLOAD
# ────────────────────────────────────────────────────────────────────
with tab_upload:
    st.markdown("""
    <div class="cu-hero">
      <h2>📥 Upload University PDFs</h2>
      <p>PDF type is auto-detected. Upload any combination — data is merged across files.</p>
    </div>
    """, unsafe_allow_html=True)

    col_opts, _ = st.columns([2, 3])
    with col_opts:
        extract_imgs = st.checkbox("Extract candidate photos", value=True)

    uploaded = st.file_uploader(
        "Drop PDFs here (multiple files allowed)",
        type="pdf", accept_multiple_files=True,
    )

    if uploaded:
        results_log = []
        had_attendance = False
        for f in uploaded:
            uid = f"{f.name}_{f.size}"
            if uid in st.session_state.processed_files:
                results_log.append(("skip", f.name, "already loaded"))
                continue

            raw = f.read()
            doc_type = detect_pdf_type(raw)

            # ── Allotment of Seats ──────────────────────────────────
            if doc_type == "allotment":
                data = parse_allotment(raw)
                st.session_state.allotment_data.extend(data)
                n_entries = sum(len(c["rollGroups"]) for c in data)
                results_log.append(("allotment", f.name,
                    f"{len(data)} college(s), {n_entries} roll-group(s)"))

            # ── Top Sheet ───────────────────────────────────────────
            elif doc_type == "topsheet":
                packets = parse_topsheet(raw)
                existing = {
                    f"{p['subject']}|{p['course']}|{p['date']}|{p['session']}": p
                    for p in st.session_state.topsheet_subjects
                }
                for p in packets:
                    key = f"{p['subject']}|{p['course']}|{p['date']}|{p['session']}"
                    if key in existing:
                        seen = set(existing[key]["rollNumbers"])
                        for r in p["rollNumbers"]:
                            if r not in seen:
                                existing[key]["rollNumbers"].append(r)
                                seen.add(r)
                        existing[key]["totalDeclared"] = max(
                            existing[key]["totalDeclared"], p["totalDeclared"]
                        )
                    else:
                        existing[key] = p
                st.session_state.topsheet_subjects = list(existing.values())
                total_rolls = sum(len(p["rollNumbers"]) for p in packets)
                results_log.append(("topsheet", f.name,
                    f"{len(packets)} packet(s), {total_rolls} roll(s)"))

            # ── Attendance / Descriptive Roll ────────────────────────
            elif doc_type == "attendance":
                with st.spinner(f"Parsing {f.name}…"):
                    cands, st.session_state.pdf_order_ctr = parse_attendance(
                        raw,
                        extract_images=extract_imgs,
                        start_pdf_order=st.session_state.pdf_order_ctr,
                    )
                # Merge into master list (isBack is resolved after all files)
                existing_map = {c["rollNo"]: c for c in st.session_state.candidates}
                new_count = 0
                for c in cands:
                    if c["rollNo"] not in existing_map:
                        st.session_state.candidates.append(c)
                        existing_map[c["rollNo"]] = c
                        new_count += 1
                    else:
                        ex = existing_map[c["rollNo"]]
                        seen = {exam_key(e) for e in ex["exams"]}
                        for e in c["exams"]:
                            k = exam_key(e)
                            if k not in seen:
                                ex["exams"].append(e)
                                seen.add(k)
                        ex["pages"]   = sorted(set(ex["pages"]   + c["pages"]))
                        ex["serials"] = sorted(set(ex.get("serials", []) + c.get("serials", [])))
                        if not ex["name"]  and c["name"]:  ex["name"]  = c["name"]
                        if not ex["photo"] and c["photo"]: ex["photo"] = c["photo"]
                        if not ex.get("rollYear") and c.get("rollYear"):
                            ex["rollYear"] = c["rollYear"]
                        if not ex.get("collegeCode") and c.get("collegeCode"):
                            ex["collegeCode"] = c["collegeCode"]

                had_attendance = True
                results_log.append(("attendance", f.name,
                    f"{new_count} new · {len(cands)} in this file"))
            else:
                results_log.append(("unknown", f.name, "could not detect PDF type"))

            st.session_state.processed_files.add(uid)

        # ── After all files: resolve isBack across full candidate pool ──
        if had_attendance and st.session_state.candidates:
            resolve_back_candidates(st.session_state.candidates)
            # Show year breakdown in a friendly way
            year_counts: dict = defaultdict(int)
            for c in st.session_state.candidates:
                year_counts[c.get("rollYear", 0)] += 1
            max_yr = max((y for y in year_counts if y > 0), default=0)
            if max_yr:
                year_info = " · ".join(
                    f"**{'Fresh' if y == max_yr else 'Back ' + str(y)}**: {n}"
                    for y, n in sorted(year_counts.items(), reverse=True) if y > 0
                )
                st.info(f"📊 Cohort breakdown by roll-number year: {year_info}", icon="🎓")

        icons = {"allotment": "📋", "topsheet": "📄", "attendance": "👩‍🎓",
                 "unknown": "❓", "skip": "⏭️"}
        for dt, fname, detail in results_log:
            icon = icons.get(dt, "❓")
            if dt == "unknown":
                st.error(f"{icon} **{fname}** — {detail}")
            elif dt == "skip":
                st.caption(f"{icon} {fname} — {detail}")
            else:
                st.success(f"{icon} **{fname}** · `{dt}` → {detail}")

        if any(r[0] not in ("skip", "unknown") for r in results_log):
            save_state_to_disk()
            st.rerun()

    # Summary
    st.divider()
    c1, c2, c3 = st.columns(3)
    c1.metric("📋 Allotment entries",
              sum(len(c["rollGroups"]) for c in st.session_state.allotment_data))
    c2.metric("📄 Top Sheet rolls",
              sum(len(p["rollNumbers"]) for p in st.session_state.topsheet_subjects))
    c3.metric("👩‍🎓 Candidates loaded", len(st.session_state.candidates))

    # Reference guide
    with st.expander("📖 Document type reference"):
        st.markdown("""
| Document | What it contains | Format hint |
|---|---|---|
| **Allotment of Seats** | Which colleges + roll-code ranges are assigned to this centre | Header: *"Allotment of Seats"* |
| **Top Sheet** | Roll numbers sitting on a specific date+session+subject | Header: *"Roll Numbers of Candidates"* or *"Centre Packet No"* |
| **Descriptive Roll / Attendance Sheet** | Candidate name, photo, registration, all papers with dates | Header: *"DESCRIPTIVE ROLL"* or *"ATTENDANCE SHEET"* |

**Roll code format:** `YYCCCC-TT-NNNN`  
`YY` = registration year · `C` = course (1=BCom, 2=BA, 3=BSc) · `CCC` = college code  
`TT` = 11 (4-year programme) or 12 (3-year) · `NNNN` = candidate serial
        """)


# ────────────────────────────────────────────────────────────────────
#  TAB 2 — VERIFY
# ────────────────────────────────────────────────────────────────────
with tab_verify:
    st.markdown("## 📊 Verification Dashboard")
    st.caption("Cross-references attendance data against top sheets to catch "
               "missing PDFs or parsing errors before generating allotment.")

    if not st.session_state.candidates:
        st.info("Upload attendance PDFs to populate this dashboard.")
    else:
        att_map: dict = defaultdict(list)
        for c in st.session_state.candidates:
            for ex in c["exams"]:
                att_map[(
                    ex["date"],
                    get_session_type(ex["time"]),
                    ex["subject"],
                    ex["course"],
                )].append(c["rollNo"])

        ts_map: dict = defaultdict(list)
        for p in st.session_state.topsheet_subjects:
            ts_map[(
                p["date"],
                p["session"],
                p["subject"],
                p["course"],
            )].extend(p["rollNumbers"])

        all_keys = sorted(
            set(att_map) | set(ts_map),
            key=lambda k: (
                pd.to_datetime(k[0], format="%d/%m/%Y", errors="coerce"),
                k[1],
                k[2],
                k[3],
            ),
        )
        rows = []
        for d, sess, subj, course in all_keys:
            att_r = att_map.get((d, sess, subj, course), [])
            ts_r  = ts_map.get((d, sess, subj, course), [])
            extra_att = set(att_r) - set(ts_r)
            extra_ts  = set(ts_r)  - set(att_r)
            if not ts_r:
                status = "❌ No topsheet"
            elif len(att_r) == len(ts_r) and not extra_att and not extra_ts:
                status = "✅ Match"
            else:
                status = "⚠️ Mismatch"
            rows.append({
                "Date": d, "Session": sess, "Subject": subj, "Course": course,
                "Attendance": len(att_r), "Topsheet": len(ts_r),
                "Status": status,
                "In Att, Not TS": ", ".join(sorted(extra_att))[:80],
                "In TS, Not Att": ", ".join(sorted(extra_ts))[:80],
            })

        df_v = pd.DataFrame(rows)
        if not df_v.empty:
            n_ok   = (df_v["Status"] == "✅ Match").sum()
            n_warn = (df_v["Status"] == "⚠️ Mismatch").sum()
            n_err  = (df_v["Status"] == "❌ No topsheet").sum()
            m1, m2, m3 = st.columns(3)
            m1.metric("✅ Matches",     n_ok)
            m2.metric("⚠️ Mismatches",  n_warn)
            m3.metric("❌ No Topsheet", n_err)
            st.dataframe(df_v, width="stretch", hide_index=True, height=500)

# ────────────────────────────────────────────────────────────────────
#  TAB 3 — ROOMS
# ────────────────────────────────────────────────────────────────────
with tab_rooms:
    st.markdown("## 🏫 Room Configuration")
    st.caption(
        "Lower **Priority** number fills first. "
        "Uncheck **Available** to exclude a room. "
        "Click **Sort & Save** after editing."
    )

    df_rooms = pd.DataFrame(st.session_state.rooms)
    edited   = st.data_editor(
        df_rooms,
        column_config={
            "id":        None,
            "no":        st.column_config.TextColumn("Room No.", width="small"),
            "priority":  st.column_config.NumberColumn("Priority", min_value=1, max_value=999),
            "benches":   st.column_config.NumberColumn("Benches",  min_value=1),
            "capacity":  st.column_config.NumberColumn("Capacity", min_value=1),
            "available": st.column_config.CheckboxColumn("Available?"),
        },
        width="stretch",
        num_rows="dynamic",
        hide_index=True,
    )

    rc1, rc2 = st.columns([1, 4])
    with rc1:
        if st.button("🔄 Sort & Save", type="primary", width="stretch"):
            saved = edited.to_dict("records")
            for r in saved:
                if not r.get("id"):
                    r["id"] = str(uuid.uuid4())
            st.session_state.rooms = sorted(saved, key=lambda r: r.get("priority", 99))
            st.success("Saved!")
            save_state_to_disk()
            st.rerun()
    with rc2:
        if st.button("↺ Reset to Defaults"):
            st.session_state.rooms = get_default_rooms()
            save_state_to_disk()
            st.rerun()

    active = [r for r in st.session_state.rooms if r.get("available", True)]
    st.info(
        f"**{len(active)} active rooms** · "
        f"**{sum(r['capacity'] for r in active)} total seats**"
    )


# ────────────────────────────────────────────────────────────────────
#  TAB 5 — CANDIDATES
# ────────────────────────────────────────────────────────────────────
with tab_candidates:
    st.markdown("## 👩‍🎓 Master Candidate Database")
    candidates = st.session_state.candidates

    if not candidates:
        st.info("Upload attendance PDFs to populate the database.")
    else:
        # ── Cohort summary banner ───────────────────────────────────
        year_counts: dict = defaultdict(int)
        for c in candidates:
            yr = c.get("rollYear", 0)
            if yr:
                year_counts[yr] += 1
        if year_counts:
            max_yr   = max(year_counts)
            n_fresh  = year_counts.get(max_yr, 0)
            n_back   = sum(v for k, v in year_counts.items() if k < max_yr)
            n_unk    = sum(1 for c in candidates if not c.get("rollYear"))
            # Manual re-run button
            cb1, cb2 = st.columns([4, 1])
            with cb1:
                parts = [f"**{max_yr} (Fresh):** {n_fresh}"]
                parts += [f"**{yr} (Back):** {cnt}"
                          for yr, cnt in sorted(year_counts.items(), reverse=True)
                          if yr < max_yr]
                if n_unk:
                    parts.append(f"**Unknown year:** {n_unk}")
                st.info("🎓 Cohort breakdown: " + " · ".join(parts))
            with cb2:
                if st.button("🔄 Re-detect Back", width="stretch",
                             help="Re-run back-candidate detection across all loaded candidates"):
                    resolve_back_candidates(st.session_state.candidates)
                    st.rerun()

        view = st.radio(
            "View mode",
            ["🗃 Table", "🖼 Gallery", "💾 Export"],
            horizontal=True,
        )

        # Build topsheet lookup once
        ts_set: set = set()
        for p in st.session_state.topsheet_subjects:
            for r in p["rollNumbers"]:
                ts_set.add((p["date"], p["session"], p["subject"], p["course"], r))

        # ── TABLE ──────────────────────────────────────────────────
        if view == "🗃 Table":
            flat = []
            for idx, c in enumerate(candidates):
                paper_lines = []
                paper_codes = []
                for ex in c["exams"]:
                    sess   = get_session_type(ex["time"])
                    in_ts  = (ex["date"], sess, ex["subject"], ex["course"], c["rollNo"]) in ts_set
                    pcode = re.sub(r"\s+", "", str(ex.get("paperCode", ex.get("course", ""))).upper())
                    if pcode and pcode not in paper_codes:
                        paper_codes.append(pcode)
                    paper_lines.append(
                        f"{ex['date']} {sess[:3]} | {ex['subject']} ({ex['course']}) "
                        f"{'✅' if in_ts else '❌'}"
                    )
                roll_yr = c.get("rollYear", 0)
                first_page = min(c.get("pages", [99999])) if c.get("pages") else 99999
                flat.append({
                    "_idx":         idx,
                    "Roll No.":     c["rollNo"],
                    "Roll Year":    roll_yr if roll_yr else None,
                    "Roll Year Num": roll_yr if roll_yr else 0,
                    "Name":         c["name"]  or "—",
                    "Registration": c["regn"]  or "—",
                    "College":      COLLEGE_NAMES.get(c.get("collegeCode", ""), "—"),
                    "Stream":       c["stream"],
                    "Paper Code(s)": ", ".join(paper_codes) if paper_codes else "—",
                    "Back?":        c.get("isBack", False),
                    "Papers Count": len(c["exams"]),
                    "First Page":   first_page if first_page != 99999 else None,
                    "Papers":       "\n".join(paper_lines),
                    "Page(s)":      ", ".join(map(str, c.get("pages", []))),
                })

            df_c = pd.DataFrame(flat)
            sc1, sc2, sc3 = st.columns([2, 3, 2])
            with sc1:
                primary_sort = st.selectbox(
                    "Primary sort",
                    ["Roll No.", "Roll Year", "Name", "Registration", "College",
                     "Stream", "Paper Code(s)", "Back?", "Papers Count", "First Page"],
                    index=0,
                )
            with sc2:
                search = st.text_input("🔍 Search roll, name, registration…")
            with sc3:
                sort_desc = st.checkbox("Descending", value=False)

            fl1, fl2, fl3 = st.columns([2, 2, 3])
            with fl1:
                back_filter = st.selectbox("Back filter", ["All", "Fresh only", "Back only"])
            with fl2:
                stream_opts = sorted(set(df_c["Stream"].dropna().astype(str)))
                stream_filter = st.multiselect("Stream", stream_opts, default=stream_opts)
            with fl3:
                sort_pool = [c for c in
                             ["Roll No.", "Roll Year", "Name", "Registration", "College",
                              "Stream", "Paper Code(s)", "Back?", "Papers Count", "First Page"]
                             if c != primary_sort]
                secondary_sorts = st.multiselect(
                    "Then sort by (multi-column)",
                    sort_pool,
                    default=[],
                )

            if back_filter == "Fresh only":
                df_c = df_c[~df_c["Back?"]]
            elif back_filter == "Back only":
                df_c = df_c[df_c["Back?"]]

            if stream_filter:
                df_c = df_c[df_c["Stream"].astype(str).isin(stream_filter)]
            else:
                df_c = df_c.iloc[0:0]

            if search:
                search_cols = ["Roll No.", "Name", "Registration", "College", "Stream", "Paper Code(s)", "Page(s)"]
                blob = df_c[search_cols].fillna("").astype(str).agg(" ".join, axis=1)
                mask = blob.str.contains(search, case=False, regex=False)
                df_c = df_c[mask]

            sort_cols = [primary_sort] + secondary_sorts
            asc = [not sort_desc] * len(sort_cols)
            df_c = df_c.sort_values(sort_cols, ascending=asc, kind="mergesort", na_position="last")
            edited_c = st.data_editor(
                df_c,
                column_config={
                    "_idx":       None,
                    "Roll Year Num": None,
                    "Roll Year":  st.column_config.NumberColumn("Roll Yr", width="small"),
                    "Back?":      st.column_config.CheckboxColumn("Back?"),
                    "Papers Count": st.column_config.NumberColumn("Papers", width="small"),
                    "First Page": st.column_config.NumberColumn("First Pg", width="small"),
                    "Papers":     st.column_config.TextColumn("Papers (with TS check)", width="large"),
                },
                disabled=["Roll No.", "Roll Year", "Name", "Registration", "College",
                          "Stream", "Paper Code(s)", "Papers Count", "First Page", "Papers", "Page(s)"],
                width="stretch",
                hide_index=True,
                height=600,
            )
            # Persist manual back-flag edits
            for _, row in edited_c.iterrows():
                st.session_state.candidates[int(row["_idx"])]["isBack"] = bool(row["Back?"])

        # ── GALLERY ────────────────────────────────────────────────
        elif view == "🖼 Gallery":
            gc1, gc2, gc3, gc4 = st.columns([4, 2, 1, 1])
            with gc1:
                search_g = st.text_input(
                    "🔍 Filter", value=st.session_state.gallery_search
                )
                if search_g != st.session_state.gallery_search:
                    st.session_state.gallery_search = search_g
                    st.session_state.gallery_page   = 0
                    st.rerun()
            with gc2:
                items_pp = st.selectbox("Per page", [12, 24, 48], index=1)

            filtered = [
                c for c in candidates
                if not search_g
                or search_g.lower() in c["rollNo"].lower()
                or search_g.lower() in (c["name"] or "").lower()
                or search_g.lower() in (c["regn"] or "").lower()
            ]
            total_pages = max(1, math.ceil(len(filtered) / items_pp))
            if st.session_state.gallery_page >= total_pages:
                st.session_state.gallery_page = total_pages - 1

            with gc3:
                st.markdown("<br>", unsafe_allow_html=True)
                if st.button("⬅", disabled=st.session_state.gallery_page == 0,
                             width="stretch"):
                    st.session_state.gallery_page -= 1; st.rerun()
            with gc4:
                st.markdown("<br>", unsafe_allow_html=True)
                if st.button("➡", disabled=st.session_state.gallery_page >= total_pages - 1,
                             width="stretch"):
                    st.session_state.gallery_page += 1; st.rerun()

            st.caption(
                f"Showing {st.session_state.gallery_page * items_pp + 1}–"
                f"{min((st.session_state.gallery_page+1)*items_pp, len(filtered))} "
                f"of {len(filtered)} candidates"
            )
            batch = filtered[
                st.session_state.gallery_page * items_pp :
                (st.session_state.gallery_page + 1) * items_pp
            ]

            for row_start in range(0, len(batch), 4):
                cols = st.columns(4)
                for col, cand in zip(cols, batch[row_start : row_start + 4]):
                    with col:
                        is_back = cand.get("isBack", False)
                        border  = "rgba(245,158,11,.7)" if is_back else "rgba(128,128,128,.2)"
                        bg      = ("rgba(245,158,11,.07)" if is_back
                                   else "var(--secondary-background-color)")

                        img_html = (
                            f"<img src='data:image/jpeg;base64,{cand['photo']}' "
                            f"style='width:56px;height:70px;object-fit:cover;"
                            f"border-radius:4px;display:block'>"
                            if cand.get("photo")
                            else "<div style='width:56px;height:70px;"
                                 "background:rgba(128,128,128,.12);"
                                 "border-radius:4px;display:flex;align-items:center;"
                                 "justify-content:center;font-size:22px'>👤</div>"
                        )
                        back_tag = (
                            "<span style='background:rgba(245,158,11,.2);"
                            "color:#b45309;border-radius:3px;padding:0 5px;"
                            "font-size:10px;margin-left:4px'>BACK</span>"
                            if is_back else ""
                        )
                        roll_yr   = cand.get("rollYear", 0)
                        yr_label  = f"{'Back ' if is_back else ''}{roll_yr}" if roll_yr else cand["stream"]
                        st.markdown(
                            f"<div style='border:1px solid {border};background:{bg};"
                            f"border-radius:10px;padding:10px;margin-bottom:6px'>"
                            f"<div style='display:flex;gap:10px;margin-bottom:8px'>"
                            f"{img_html}"
                            f"<div style='flex:1;min-width:0'>"
                            f"<div style='font-size:12px;font-weight:700;"
                            f"white-space:nowrap;overflow:hidden;text-overflow:ellipsis'>"
                            f"{cand['name'] or '—'}{back_tag}</div>"
                            f"<div style='font-size:10px;opacity:.7;font-family:monospace;"
                            f"margin-top:2px'>{cand['rollNo']}</div>"
                            f"<div style='font-size:10px;opacity:.6;margin-top:1px'>"
                            f"{yr_label} · p.{', '.join(map(str, cand.get('pages', [])))}</div>"
                            f"</div></div>",
                            unsafe_allow_html=True,
                        )
                        with st.expander("📝 Papers"):
                            if cand["exams"]:
                                for ex in cand["exams"]:
                                    sess  = get_session_type(ex["time"])
                                    in_ts = (ex["date"], sess, ex["subject"], ex["course"], cand["rollNo"]) in ts_set
                                    st.caption(
                                        f"**{ex['date']}** ({ex['day'][:3]}) "
                                        f"{'✅' if in_ts else '❌'} | "
                                        f"{ex['subject']} ({ex['course']}) | "
                                        f"{ex['time']}"
                                    )
                            else:
                                st.caption("No papers found — check debug extract.")
                        st.markdown("</div>", unsafe_allow_html=True)

        # ── EXPORT ─────────────────────────────────────────────────
        elif view == "💾 Export":
            st.markdown("### Export to Excel")
            flat_all = []
            for c in candidates:
                for ex in c["exams"]:
                    flat_all.append({
                        "Date":         ex["date"],
                        "Session":      get_session_type(ex["time"]),
                        "Day":          ex["day"],
                        "Subject":      f"{ex['subject']} ({ex['course']})",
                        "Roll No":      c["rollNo"],
                        "Roll Year":    c.get("rollYear", ""),
                        "Name":         c["name"],
                        "Registration": c["regn"],
                        "Stream":       c["stream"],
                        "College":      COLLEGE_NAMES.get(c.get("collegeCode", ""), ""),
                        "Type":         "Back" if c.get("isBack") else "Fresh",
                        "Page(s)":      ", ".join(map(str, c.get("pages", []))),
                    })
            df_exp = pd.DataFrame(flat_all)
            if df_exp.empty:
                st.warning("No data to export yet.")
            elif not EXCEL_OK:
                st.error("Install openpyxl: `pip install openpyxl`")
            else:
                df_exp["Date_Session"] = df_exp["Date"] + " - " + df_exp["Session"]
                e1, e2, e3 = st.columns(3)
                with e1:
                    st.download_button(
                        "⬇ Date-wise Excel",
                        build_multisheet_excel(df_exp, "Date_Session"),
                        "Candidates_DateWise.xlsx",
                        width="stretch",
                    )
                with e2:
                    st.download_button(
                        "⬇ College-wise Excel",
                        build_multisheet_excel(df_exp, "College"),
                        "Candidates_CollegeWise.xlsx",
                        width="stretch",
                    )
                with e3:
                    st.download_button(
                        "⬇ Subject-wise Excel",
                        build_multisheet_excel(df_exp, "Subject"),
                        "Candidates_SubjectWise.xlsx",
                        width="stretch",
                    )


# ────────────────────────────────────────────────────────────────────
#  TAB 6 — GENERATE ALLOTMENT
# ────────────────────────────────────────────────────────────────────
with tab_allotment:
    st.markdown("## 🗂️ Generate Seat Allotment")
    candidates = st.session_state.candidates

    if not candidates:
        st.markdown("""
        <div class="cu-card" style="text-align:center;padding:40px">
          <div style="font-size:48px;margin-bottom:12px">🗂️</div>
          <div style="opacity:.7">Upload Attendance PDFs first.</div>
        </div>""", unsafe_allow_html=True)
        st.stop()

    # Derive unique sessions from attendance data
    unique_sessions = sorted(
        {(ex["date"], get_session_type(ex["time"]))
         for c in candidates for ex in c["exams"]},
        key=lambda s: (
            pd.to_datetime(s[0], format="%d/%m/%Y", errors="coerce"), s[1]
        ),
    )

    st.markdown('<div class="cu-card">', unsafe_allow_html=True)
    cfg1, cfg2 = st.columns([3, 1])
    with cfg1:
        options  = ["ALL SESSIONS"] + [f"{d} — {s}" for d, s in unique_sessions]
        selected = st.multiselect("Sessions to generate", options, default=["ALL SESSIONS"])
        targets  = (unique_sessions if "ALL SESSIONS" in selected
                    else [tuple(o.split(" — ")) for o in selected])
    with cfg2:
        max_subj = st.slider("Max subjects / room", 1, 15, 5)
        alloc_mode_label = st.selectbox(
            "Allocation mode",
            ["Standard", "Optimized (min rooms)"],
            index=0,
            help="Optimized mode tries safe post-allocation compaction to reduce rooms used.",
        )
        alloc_mode = "optimized" if alloc_mode_label.startswith("Optimized") else "standard"
        st.caption("Room order rule: lower priority first; for same priority, larger capacity first to minimize rooms.")
    st.markdown("</div>", unsafe_allow_html=True)

    # ── PRE-GENERATION PREVIEW ──────────────────────────────────────
    if targets and not st.session_state.generated:
        st.markdown("### 🔍 Pre-Generation Preview")
        with st.expander("📈 Impact of subject-limit on room usage", expanded=False):
            test_limits = sorted(set([1, 2, 3, 4, 5, max_subj, 8, 10, 12, 15]))
            impact_rows = []
            for lim in test_limits:
                for sim_mode in ("standard", "optimized"):
                    sim = generate_allotments(targets, candidates, st.session_state.rooms, lim, mode=sim_mode)
                    rooms_used = sum(len(s["allotments"]) for s in sim)
                    total_unallotted = sum(len(s["unallotted"]) for s in sim)
                    total_assigned = sum(sum(a["assigned"] for a in s["allotments"]) for s in sim)
                    impact_rows.append({
                        "Mode": "Optimized" if sim_mode == "optimized" else "Standard",
                        "Max subjects/room": lim,
                        "Rooms used": rooms_used,
                        "Assigned": total_assigned,
                        "Unallotted": total_unallotted,
                    })
            df_imp = pd.DataFrame(impact_rows).sort_values(["Rooms used", "Unallotted", "Max subjects/room", "Mode"])
            best_rooms = df_imp["Rooms used"].min() if not df_imp.empty else 0
            st.caption("Lower limits can increase rooms; choose smallest room usage with acceptable subject-mix.")
            st.dataframe(df_imp, hide_index=True, width="stretch")
            st.info(f"Best simulated room usage: **{best_rooms} room(s)**")

        active_cap = sum(r["capacity"] for r in st.session_state.rooms
                         if r.get("available", True))
        for target_date, target_shift in targets:
            # Collect one entry per candidate for this session (no dupes)
            seen_rolls: set = set()
            sess_cands = []
            for c in candidates:
                for ex in c["exams"]:
                    if (ex["date"] == target_date
                            and get_session_type(ex["time"]) == target_shift
                            and c["rollNo"] not in seen_rolls):
                        sess_cands.append((c, ex))
                        seen_rolls.add(c["rollNo"])
                        break

            total = len(sess_cands)
            day   = sess_cands[0][1]["day"] if sess_cands else "?"
            back_n = sum(1 for c, _ in sess_cands if c.get("isBack"))

            with st.expander(
                f"📅 **{target_date}** | ⏰ **{target_shift}** ({day}) "
                f"— 👩‍🎓 **{total} candidates**",
                expanded=True,
            ):
                subj_groups: dict = defaultdict(list)
                for c, ex in sess_cands:
                    subj_groups[f"{ex['subject']} ({ex['course']})"].append(c["rollNo"])
                for subj, rolls in subj_groups.items():
                    st.markdown(f"**{subj}** — {len(rolls)} candidates")
                    st.caption(
                        "  ".join(sorted(rolls)[:30])
                        + (f"  … +{len(rolls)-30} more" if len(rolls) > 30 else "")
                    )
                if back_n:
                    st.warning(f"↳ {back_n} back candidate(s)")
                if total > active_cap:
                    st.error(f"⚠️ Short by {total - active_cap} seats!")
                else:
                    st.success(f"✅ OK — {active_cap - total} spare seat(s)")

    # ── GENERATE BUTTON ─────────────────────────────────────────────
    gb1, gb2 = st.columns([1, 4])
    with gb1:
        if st.button("⚡ GENERATE", type="primary", width="stretch"):
            with st.spinner("Computing room assignments…"):
                res = generate_allotments(
                    targets, candidates, st.session_state.rooms, max_subj, mode=alloc_mode
                )
            st.session_state.allotments_generated = res
            st.session_state.generated            = True
            st.session_state.generated_mode       = alloc_mode
            save_state_to_disk()
            st.rerun()
    with gb2:
        if st.session_state.generated:
            if st.button("↺ Reset & Re-generate", width="content"):
                st.session_state.generated = False
                save_state_to_disk()
                st.rerun()

    # ── RESULTS ─────────────────────────────────────────────────────
    if not (st.session_state.generated and st.session_state.allotments_generated):
        st.stop()

    roster_json = build_duty_roster_json(
        st.session_state.allotments_generated,
        st.session_state.exam_centre,
        st.session_state.exam_address,
        st.session_state.get("topsheet_subjects", []),
        st.session_state.get("paper_master", {}),
    )
    st.download_button(
        "🧩 Duty Roster JSON",
        roster_json,
        file_name="duty_roster_allotment.json",
        mime="application/json",
        width="content",
        key="duty_roster_json_export",
    )

    for session_res in st.session_state.allotments_generated:
        date    = session_res["date"]
        sess    = session_res["session"]
        allots  = session_res["allotments"]
        unallot = session_res["unallotted"]
        grand   = sum(r["assigned"] for r in allots)
        sess_t  = _sess_time(sess)
        meta    = {
            "date":    date,
            "session": sess,
            "centre":  st.session_state.exam_centre,
            "address": st.session_state.exam_address,
            "paper_codes": _paper_codes_text(
                allots,
                st.session_state.get("topsheet_subjects", []),
                date,
                sess,
            ),
        }
        meta["duration_hint"] = _paper_duration_text(meta["paper_codes"], st.session_state.get("paper_master", {}))

        # Session hero
        st.markdown(
            f"""<div class="cu-hero" style="margin-top:28px">
              <h2>{st.session_state.exam_centre}</h2>
              <p>{st.session_state.exam_address}</p>
              <p style="margin-top:10px;font-size:15px;font-weight:600">
                SEAT ALLOTMENT &nbsp;·&nbsp; DATE: {date}
                &nbsp;·&nbsp; TIME: {sess_t}
              </p>
            </div>""",
            unsafe_allow_html=True,
        )

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Rooms Used",    len(allots))
        m2.metric("Total Allotted", grand)
        m3.metric("Unallotted",    len(unallot),
                  delta=f"{len(unallot)} need extra rooms" if unallot else "All clear ✓",
                  delta_color="inverse" if unallot else "normal")
        m4.metric("Back Candidates", sum(r.get("backCount", 0) for r in allots))
        mode_used = st.session_state.get("generated_mode", "standard")
        st.caption(f"Allocation mode used: **{'Optimized' if mode_used == 'optimized' else 'Standard'}**")
        if meta["duration_hint"] != "—":
            st.caption(f"Duration hint from paper master: {meta['duration_hint']}")

        with st.expander("🛠 Manual Adjustment (move low-roll block)", expanded=False):
            src_opts = [str(r["room"]) for r in allots if r.get("assigned", 0) > 0]
            if len(src_opts) < 1:
                st.caption("No source room available.")
            else:
                ma1, ma2, ma3, ma4 = st.columns([2, 2, 2, 2])
                with ma1:
                    src_room = st.selectbox("From room", src_opts, key=f"ma_src_{date}_{sess}")
                dst_opts = [
                    str(r["room"]) for r in allots
                    if str(r["room"]) != src_room and (r.get("capacity", 0) - r.get("assigned", 0)) > 0
                ]
                with ma2:
                    dst_room = st.selectbox("To room", dst_opts if dst_opts else ["—"], key=f"ma_dst_{date}_{sess}")
                src_row = next((r for r in allots if str(r["room"]) == src_room), None)
                max_move = max(1, min((src_row.get("assigned", 1) if src_row else 1), 25))
                with ma3:
                    move_count = st.number_input(
                        "Move count",
                        min_value=1,
                        max_value=max_move,
                        value=min(3, max_move),
                        step=1,
                        key=f"ma_cnt_{date}_{sess}",
                    )
                with ma4:
                    st.markdown("<br>", unsafe_allow_html=True)
                    apply_move = st.button("Apply move", key=f"ma_btn_{date}_{sess}", width="stretch")

                if apply_move:
                    if dst_room == "—":
                        st.error("No destination room with vacancy.")
                    else:
                        ok, msg = manual_move_low_roll_block(allots, src_room, dst_room, int(move_count), max_subj)
                        if ok:
                            st.success(msg)
                            save_state_to_disk()
                            st.rerun()
                        else:
                            st.error(msg)

        # Downloads
        fname = f"allotment_{date.replace('/','-')}_{sess}"
        profile_label = st.radio(
            "Export profile",
            ["Officer View (Detailed)", "Final Print View (Publication)"],
            horizontal=True,
            key=f"profile_{date}_{sess}",
        )
        export_profile = "final" if profile_label.startswith("Final") else "officer"
        st.markdown("**⬇ Download:**")
        d1, d2, d3, d4, d5 = st.columns(5)
        with d1:
            st.download_button("📄 TXT",   build_txt(allots, meta, profile=export_profile),
                               f"{fname}.txt",  "text/plain",
                               width="stretch", key=f"txt_{date}_{sess}")
        with d2:
            st.download_button("📊 CSV",   build_csv(allots, profile=export_profile),
                               f"{fname}.csv",  "text/csv",
                               width="stretch", key=f"csv_{date}_{sess}")
        with d3:
            if EXCEL_OK:
                st.download_button("📗 Excel", build_xlsx(allots, meta, profile=export_profile),
                                   f"{fname}.xlsx",
                                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   width="stretch", key=f"xl_{date}_{sess}")
        with d4:
            if PDF_OK:
                pdf_bytes = build_pdf_report(allots, meta, profile=export_profile)
                if pdf_bytes:
                    st.download_button("📕 PDF", pdf_bytes,
                                       f"{fname}.pdf", "application/pdf",
                                       width="stretch", key=f"pdf_{date}_{sess}")
        with d5:
            if DOCX_OK:
                docx_bytes = build_docx_report(allots, meta, profile=export_profile)
                if docx_bytes:
                    st.download_button("📝 Word", docx_bytes,
                                       f"{fname}.docx",
                                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                       width="stretch", key=f"docx_{date}_{sess}")
            else:
                st.caption("Install `python-docx` for Word export")

        st.divider()

        # Per-room expanders
        for r in allots:
            fill_pct = r["assigned"] / r["capacity"] * 100
            bar_col  = ("#16a34a" if fill_pct < 90
                        else "#ca8a04" if fill_pct < 100
                        else "#dc2626")
            back_tag = (
                f" &nbsp;<span style='background:rgba(245,158,11,.2);"
                f"color:#b45309;border-radius:4px;padding:1px 7px;font-size:11px'>"
                f"{r['backCount']} back</span>"
                if r.get("backCount") else ""
            )

            with st.expander(
                f"Room {r['room']}  ·  "
                f"{len(r.get('rollRangesBySubject', {}))} subject block(s)  "
                f"({r['assigned']} / {r['capacity']})",
                expanded=False,
            ):
                # Header
                st.markdown(
                    f"<div style='margin-bottom:10px'>"
                    f"<span class='room-badge'>{r['room']}</span>"
                    f"<span style='opacity:.8;font-size:13px'>{r['subjectSummary']}</span>"
                    f"{back_tag}</div>",
                    unsafe_allow_html=True,
                )

                # Pages to send (most operationally useful fact)
                st.info(
                    f"📌 **Attendance pages to send to this room:** "
                    f"{', '.join(map(str, r['pages_to_send']))}",
                    icon="📌",
                )

                # Fill bar
                st.markdown(
                    f"<div style='background:rgba(128,128,128,.2);"
                    f"border-radius:6px;height:7px;margin-bottom:12px'>"
                    f"<div style='background:{bar_col};width:{fill_pct:.1f}%;"
                    f"height:7px;border-radius:6px'></div></div>",
                    unsafe_allow_html=True,
                )

                # Subject-wise roll ranges (multiple ranges supported)
                if r.get("rollRangesBySubject"):
                    st.markdown("**Roll ranges (subject-wise):**")
                    for subj, rng in r["rollRangesBySubject"].items():
                        st.markdown(f"- **{subj}**: `{rng}`")

                # Candidate chips
                chips = []
                for c in r["candidates"]:
                    cls  = "roll-chip back-chip" if c.get("isBack") else "roll-chip"
                    subj = c["current_exam"]["subject"]
                    chips.append(
                        f'<span class="{cls}">{c["rollNo"]} '
                        f'<span style="opacity:.55">({subj})</span></span>'
                    )
                st.markdown("".join(chips), unsafe_allow_html=True)

        # Unallotted warning
        if unallot:
            st.error(
                f"⚠️ {len(unallot)} candidates could not be allotted "
                f"(insufficient room capacity). Add more rooms or increase capacities."
            )
            chips = [
                f'<span class="roll-chip" style="border-color:#dc2626;color:#dc2626">'
                f'{c["rollNo"]} ({c["current_exam"]["subject"]})</span>'
                for c in unallot
            ]
            st.markdown("".join(chips), unsafe_allow_html=True)

