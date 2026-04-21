#!/usr/bin/env python3
"""
HSC Physics Module 8 Question Extractor
========================================
Downloads HSC Physics exam papers and marking guidelines (2019-2025)
and extracts all Module 8 questions/answers, classified by IQ using
ONLY the summary table at the end of each marking guidelines PDF.

The table in different years uses different abbreviations for Module 8:
  "Module 8"  — some years
  "Mod 8"     — most years (e.g. 2022: "Mod 8 Properties of the Nucleus")
  "M8"        — some years
All variants are handled.

NESA Module 8 IQ names (exact syllabus subheadings, as used in the table):
  IQ1 — Origins of the Elements
  IQ2 — Structure of the Atom
  IQ3 — Quantum Mechanical Nature of the Atom
  IQ4 — Properties of the Nucleus
  IQ5 — Deep Inside the Atom

Output:
  hsc_mod8_output/
    questions/
      IQ1_Origins_of_the_Elements/
      IQ2_Structure_of_the_Atom/
      IQ3_Quantum_Mechanical_Nature_of_the_Atom/
      IQ4_Properties_of_the_Nucleus/
      IQ5_Deep_Inside_the_Atom/
    answers/
      IQ1_Origins_of_the_Elements/
      IQ2_Structure_of_the_Atom/
      IQ3_Quantum_Mechanical_Nature_of_the_Atom/
      IQ4_Properties_of_the_Nucleus/
      IQ5_Deep_Inside_the_Atom/
    IQ2_and_IQ3/
      questions/
        IQ2_Structure_of_the_Atom/
        IQ3_Quantum_Mechanical_Nature_of_the_Atom/
      answers/
        IQ2_Structure_of_the_Atom/
        IQ3_Quantum_Mechanical_Nature_of_the_Atom/
    hsc_mod8_questions.zip
    hsc_mod8_answers.zip
    hsc_mod8_IQ2_and_IQ3.zip

Requirements:
    pip install pdfplumber pypdf requests reportlab

Usage:
    python3 hsc_physics_mod8_extractor.py
"""

import io
import re
import time
import shutil
import zipfile
import logging
import requests
import pdfplumber

from pathlib import Path
from pypdf import PdfWriter, PdfReader
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib import colors

# ──────────────────────────────────────────────────────────────────────────────
# CONFIGURATION
# ──────────────────────────────────────────────────────────────────────────────

YEARS = list(range(2019, 2026))

OUTPUT_DIR = Path("hsc_mod8_output")
RAW_DIR    = OUTPUT_DIR / "_raw_downloads"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Referer": (
        "https://www.nsw.gov.au/education-and-training/"
        "nesa/curriculum/hsc-exam-papers/physics"
    ),
}

# ── URL patterns ──────────────────────────────────────────────────────────────
# Each entry is (date_prefix, year) → URL.
# NESA moves files to new dated prefixes each time they republish.
# The 2025 prefix (2025-11) is known from the user; earlier years cluster
# around their exam date (Oct/Nov) and sometimes get re-uploaded later.
# We try every plausible prefix in reverse-chronological order.

_DATE_PREFIXES = [
    "2025-11",
    "2025-09",
    "2025-05",
    "2025-01",
    "2024-10",
    "2024-01",
    "2023-10",
    "2023-01",
    "2022-10",
    "2022-01",
    "2021-10",
    "2021-01",
    "2020-10",
    "2020-01",
    "2019-10",
    "2019-01",
]

def _pdf_urls(year, kind):
    """
    Return a list of candidate URLs for a given year and kind ('paper'/'marking').
    Suffix is either '{year}-hsc-physics.pdf' or '{year}-hsc-physics-mg.pdf'.
    """
    suffix = f"{year}-hsc-physics{'-mg' if kind == 'marking' else ''}.pdf"
    base   = "https://www.nsw.gov.au/sites/default/files/noindex"
    return [f"{base}/{prefix}/{suffix}" for prefix in _DATE_PREFIXES]

# ──────────────────────────────────────────────────────────────────────────────
# MODULE 8 TABLE MATCHING
#
# Patterns that identify a row as belonging to Module 8.
# NESA uses all three variants across different years:
#   "Module 8"   e.g. "Module 8 — From the Universe to the Atom — Origins..."
#   "Mod 8"      e.g. "Mod 8 Properties of the Nucleus"  (most common)
#   "M8"         e.g. "M8 Deep Inside the Atom"
#
# We match case-insensitively on the compiled regex below.
# ──────────────────────────────────────────────────────────────────────────────

MOD8_RE = re.compile(
    r"\b(?:module\s*8|mod\s*8|m\s*8)\b",
    re.IGNORECASE,
)

# ──────────────────────────────────────────────────────────────────────────────
# IQ DEFINITIONS
# table_names: exact NESA subheading strings (lowercased) as they appear in the
# marking guidelines summary table.  Only these strings are used for matching —
# no keyword guessing.
# ──────────────────────────────────────────────────────────────────────────────

IQ_INFO = {
    "IQ1": {
        "folder":            "IQ1_Origins_of_the_Elements",
        "display":           "IQ1 — Origins of the Elements",
        "syllabus_question": "What evidence is there for the origins of the elements?",
        "table_names": [
            "origins of the elements",
        ],
    },
    "IQ2": {
        "folder":            "IQ2_Structure_of_the_Atom",
        "display":           "IQ2 — Structure of the Atom",
        "syllabus_question": "How is it known that atoms are made up of protons, neutrons and electrons?",
        "table_names": [
            "structure of the atom",
        ],
    },
    "IQ3": {
        "folder":            "IQ3_Quantum_Mechanical_Nature_of_the_Atom",
        "display":           "IQ3 — Quantum Mechanical Nature of the Atom",
        "syllabus_question": "How is it known that classical physics cannot explain the properties of the atom?",
        "table_names": [
            "quantum mechanical nature of the atom",
        ],
    },
    "IQ4": {
        "folder":            "IQ4_Properties_of_the_Nucleus",
        "display":           "IQ4 — Properties of the Nucleus",
        "syllabus_question": "How can the energy of the atomic nucleus be harnessed?",
        "table_names": [
            "properties of the nucleus",
        ],
    },
    "IQ5": {
        "folder":            "IQ5_Deep_Inside_the_Atom",
        "display":           "IQ5 — Deep Inside the Atom",
        "syllabus_question": "How is it known that human understanding of matter is still incomplete?",
        "table_names": [
            "deep inside the atom",
        ],
    },
}

def iq_from_table_text(text):
    """
    Return IQ key if text contains one of the exact NESA IQ subheading names.
    Returns None if not found. No fallback, no keywords.
    """
    t = text.lower()
    for iq_key, info in IQ_INFO.items():
        for name in info["table_names"]:
            if name in t:
                return iq_key
    return None

# ──────────────────────────────────────────────────────────────────────────────
# LOGGING
# ──────────────────────────────────────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-7s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# ──────────────────────────────────────────────────────────────────────────────
# DOWNLOAD
# ──────────────────────────────────────────────────────────────────────────────

def download_pdf(year, kind, dest):
    """
    Try every candidate URL until one returns a valid PDF.
    Saves to dest and returns True on success.
    If dest already exists and is a valid PDF, returns True immediately.
    """
    if dest.exists() and dest.stat().st_size > 5000:
        log.info(f"  Already have: {dest.name}")
        return True

    session = requests.Session()
    session.headers.update(HEADERS)

    for url in _pdf_urls(year, kind):
        try:
            resp = session.get(url, timeout=30, allow_redirects=True)
            if resp.status_code == 200 and resp.content[:4] == b"%PDF":
                dest.parent.mkdir(parents=True, exist_ok=True)
                dest.write_bytes(resp.content)
                log.info(f"  Downloaded {dest.name} ({len(resp.content)//1024} KB) from {url}")
                return True
        except Exception as e:
            log.debug(f"  {url}: {e}")
        time.sleep(0.15)

    log.warning(f"  Could not download {year} {kind} — tried {len(_DATE_PREFIXES)} URL prefixes")
    return False

# ──────────────────────────────────────────────────────────────────────────────
# MARKING GUIDELINES TABLE PARSER
# ──────────────────────────────────────────────────────────────────────────────

def parse_marking_guidelines(mg_path, year):
    """
    Read the summary table at the end of the marking guidelines PDF and return
    a dict: q_num (str) -> {"iq_key": "IQ1"|...|"IQ5"}.

    The table has rows like (columns vary by year but always contain):
      - A question number cell: "28", "31", "32 (a)", "Q31" etc.
      - A content cell containing the module+IQ name, e.g.:
          "Mod 8 Properties of the Nucleus"
          "Module 8 — From the Universe to the Atom — Origins of the Elements"
          "M8 Deep Inside the Atom"

    Strategy:
      For each page, extract all tables.  For each table that contains any
      Mod 8 reference, process row by row.  A row qualifies if it contains
      a Mod 8 marker AND an IQ name in the same cell/row, OR if the previous
      row established a Mod 8 + IQ context and this row supplies the question
      number (handles multi-row merged cells in some years).
    """
    results = {}

    try:
        with pdfplumber.open(str(mg_path)) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables() or []
                for table in tables:
                    if not table:
                        continue

                    # Quick check: does this table mention Mod 8 at all?
                    flat = " ".join(
                        str(c) for row in table for c in (row or []) if c
                    )
                    if not MOD8_RE.search(flat):
                        continue

                    # Walk rows; carry a pending IQ forward across merged cells
                    pending_iq  = None

                    for row in table:
                        if not row:
                            continue

                        row_text  = " ".join(str(c) for c in row if c)
                        is_mod8   = bool(MOD8_RE.search(row_text))
                        iq_in_row = iq_from_table_text(row_text)

                        if is_mod8 and iq_in_row:
                            # Complete: module marker + IQ name in same row
                            pending_iq = iq_in_row
                        elif is_mod8 and not iq_in_row:
                            # Module 8 mentioned but IQ name not yet seen;
                            # it may arrive in the next row (merged cell layout)
                            pending_iq = None   # reset until IQ name seen
                        elif not is_mod8 and iq_in_row:
                            # IQ name row without explicit "Mod 8" —
                            # treat as continuation of a previous Mod 8 block
                            if pending_iq is None:
                                pending_iq = iq_in_row
                            # else keep existing pending_iq (shouldn't conflict)

                        if pending_iq is None:
                            # Haven't identified an IQ for this row yet
                            # Reset if this row clearly belongs to another module
                            if row_text and not MOD8_RE.search(row_text):
                                other_mod = re.search(
                                    r"\b(?:module|mod|m)\s*[5-7]\b", row_text, re.IGNORECASE
                                )
                                if other_mod:
                                    pending_iq = None
                            continue

                        # Extract question number
                        q_num = _extract_q_num(row)
                        if q_num and q_num not in results:
                            results[q_num] = {"iq_key": pending_iq}

                        # If this row had a different module, clear pending
                        if not is_mod8 and not iq_in_row:
                            other_mod = re.search(
                                r"\b(?:module|mod|m)\s*[5-7]\b", row_text, re.IGNORECASE
                            )
                            if other_mod:
                                pending_iq = None

    except Exception as e:
        log.error(f"  Error parsing {mg_path.name}: {e}")

    if results:
        log.info(
            f"  Found {len(results)} Mod 8 question(s): "
            + ", ".join(f"Q{n}→{d['iq_key']}" for n, d in sorted(results.items()))
        )
    else:
        log.warning(
            f"  No Module 8 questions found in {year} marking guidelines.\n"
            f"  Open {mg_path} and check the last page summary table manually.\n"
            f"  If the table uses a different abbreviation, add it to MOD8_RE."
        )

    return results


def _extract_q_num(row):
    """Return the first question number found in a table row, or None."""
    for cell in row:
        if not cell:
            continue
        m = re.match(r"^\s*(?:Question\s+|Q\s*)?(\d{1,2})\b", str(cell).strip())
        if m:
            return m.group(1)
    return None

# ──────────────────────────────────────────────────────────────────────────────
# PAGE LOCATORS
# ──────────────────────────────────────────────────────────────────────────────

def locate_pages(pdf_path, question_numbers, label):
    """
    Find start/end page indices (0-based) for each question number in a PDF.
    Used for both exam papers and marking guidelines.
    Returns dict: q_num -> {"start_page": int, "end_page": int}
    """
    page_map = {}
    try:
        with pdfplumber.open(str(pdf_path)) as pdf:
            total      = len(pdf.pages)
            page_texts = [(i, pdf.pages[i].extract_text() or "") for i in range(total)]

        for q_num in question_numbers:
            q_int = int(q_num)

            start_pats = [
                rf"(?:^|\n)\s*Question\s+{q_num}\b",
                rf"(?:^|\n)\s*{q_num}\s*\(",
                rf"(?:^|\n)\s*Q\s*{q_num}\b",
            ]
            end_pats = [
                rf"(?:^|\n)\s*Question\s+{q_int + 1}\b",
                rf"(?:^|\n)\s*{q_int + 1}\s*\(",
                rf"(?:^|\n)\s*Q\s*{q_int + 1}\b",
                r"(?i)\bend of (examination|paper|marking guidelines)\b",
            ]

            start = None
            for idx, text in page_texts:
                if any(re.search(p, text, re.IGNORECASE | re.MULTILINE)
                       for p in start_pats):
                    start = idx
                    break

            if start is None:
                log.warning(f"  Q{q_num}: start not found in {label}")
                continue

            end = start
            for idx in range(start, min(start + 10, total)):
                end = idx
                if idx > start:
                    text = page_texts[idx][1]
                    if any(re.search(p, text, re.IGNORECASE | re.MULTILINE)
                           for p in end_pats):
                        end = idx - 1
                        break

            page_map[q_num] = {"start_page": start, "end_page": end}

    except Exception as e:
        log.error(f"  locate_pages error ({label}): {e}")

    return page_map

# ──────────────────────────────────────────────────────────────────────────────
# PDF MANIPULATION
# ──────────────────────────────────────────────────────────────────────────────

def extract_pages(source, start, end, dest):
    try:
        reader = PdfReader(str(source))
        writer = PdfWriter()
        for i in range(start, min(end + 1, len(reader.pages))):
            writer.add_page(reader.pages[i])
        dest.parent.mkdir(parents=True, exist_ok=True)
        with open(dest, "wb") as f:
            writer.write(f)
    except Exception as e:
        log.error(f"  extract_pages error: {e}")


def make_cover(year, q_num, iq_key, doc_type):
    info = IQ_INFO[iq_key]
    buf  = io.BytesIO()
    doc  = SimpleDocTemplate(
        buf, pagesize=A4,
        topMargin=45*mm, bottomMargin=20*mm,
        leftMargin=25*mm, rightMargin=25*mm,
    )
    styles = getSampleStyleSheet()

    def S(name, base="Normal", **kw):
        return ParagraphStyle(name, parent=styles[base], **kw)

    type_label = (
        "Exam Question" if doc_type == "question"
        else "Marking Guidelines / Sample Answer"
    )
    story = [
        Spacer(1, 8*mm),
        Paragraph("HSC Physics — Module 8",
                  S("h", "Title", fontSize=20, leading=26, spaceAfter=6,
                    textColor=colors.HexColor("#1a1a2e"))),
        Paragraph("From the Universe to the Atom",
                  S("s", fontSize=14, leading=20, spaceAfter=4,
                    textColor=colors.HexColor("#3a3a6a"))),
        HRFlowable(width="100%", thickness=1,
                   color=colors.HexColor("#8888cc"), spaceAfter=10),
        Spacer(1, 4*mm),
        Paragraph(
            f"<b>{year} HSC Examination &nbsp;|&nbsp; Question {q_num}</b>",
            S("y", fontSize=13, leading=19, spaceAfter=4,
              textColor=colors.HexColor("#3a3a6a")),
        ),
        Spacer(1, 2*mm),
        Paragraph(info["display"],
                  S("d", fontSize=12, leading=17, spaceAfter=3,
                    textColor=colors.HexColor("#555577"))),
        Paragraph(f"<i>{info['syllabus_question']}</i>",
                  S("q", fontSize=10, leading=15, spaceAfter=4,
                    textColor=colors.HexColor("#777799"))),
        Spacer(1, 4*mm),
        Paragraph(f"Document type: {type_label}",
                  S("t", fontSize=10, leading=15,
                    textColor=colors.HexColor("#777799"))),
        Spacer(1, 10*mm),
        HRFlowable(width="100%", thickness=0.5,
                   color=colors.HexColor("#ccccdd"), spaceAfter=4),
        Paragraph(
            "Source: NSW Education Standards Authority (NESA) — nsw.gov.au",
            S("f", fontSize=8, leading=12, textColor=colors.grey),
        ),
    ]
    doc.build(story)
    return buf.getvalue()


def prepend_cover(cover_bytes, content_path, dest_path):
    try:
        writer = PdfWriter()
        for p in PdfReader(io.BytesIO(cover_bytes)).pages:
            writer.add_page(p)
        for p in PdfReader(str(content_path)).pages:
            writer.add_page(p)
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        with open(dest_path, "wb") as f:
            writer.write(f)
    except Exception as e:
        log.error(f"  prepend_cover error: {e}")
        shutil.copy2(content_path, dest_path)

# ──────────────────────────────────────────────────────────────────────────────
# DIRECTORY SETUP
# ──────────────────────────────────────────────────────────────────────────────

def setup_dirs():
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    (OUTPUT_DIR / "_tmp").mkdir(parents=True, exist_ok=True)
    for info in IQ_INFO.values():
        (OUTPUT_DIR / "questions" / info["folder"]).mkdir(parents=True, exist_ok=True)
        (OUTPUT_DIR / "answers"   / info["folder"]).mkdir(parents=True, exist_ok=True)
    # Combined IQ2+IQ3 folder: questions/ then answers/, each IQ in its own subfolder
    for iq_key in ("IQ2", "IQ3"):
        folder = IQ_INFO[iq_key]["folder"]
        (OUTPUT_DIR / "IQ2_and_IQ3" / "questions" / folder).mkdir(parents=True, exist_ok=True)
        (OUTPUT_DIR / "IQ2_and_IQ3" / "answers"   / folder).mkdir(parents=True, exist_ok=True)

# ──────────────────────────────────────────────────────────────────────────────
# PROCESS ONE YEAR
# ──────────────────────────────────────────────────────────────────────────────

def process_year(year):
    log.info(f"\n{'='*60}\n  {year}\n{'='*60}")
    summary = {"year": year, "questions": {}}

    paper_path = RAW_DIR / f"{year}_physics_paper.pdf"
    mg_path    = RAW_DIR / f"{year}_physics_mg.pdf"

    if not download_pdf(year, "paper",   paper_path): return summary
    if not download_pdf(year, "marking", mg_path):    return summary

    mg_data = parse_marking_guidelines(mg_path, year)
    if not mg_data:
        return summary

    q_numbers = list(mg_data.keys())
    q_pages   = locate_pages(paper_path, q_numbers, f"{year} paper")
    mg_pages  = locate_pages(mg_path,    q_numbers, f"{year} MG")

    tmp = OUTPUT_DIR / "_tmp"
    for q_num, q_info in mg_data.items():
        iq_key = q_info["iq_key"]
        folder = IQ_INFO[iq_key]["folder"]
        fname  = f"{year}_Q{q_num}.pdf"

        q_raw   = tmp / "q" / fname
        q_final = OUTPUT_DIR / "questions" / folder / fname
        if q_num in q_pages:
            p = q_pages[q_num]
            extract_pages(paper_path, p["start_page"], p["end_page"], q_raw)
            prepend_cover(make_cover(year, q_num, iq_key, "question"), q_raw, q_final)
            log.info(f"  Saved question: {q_final.relative_to(OUTPUT_DIR)}")
        else:
            log.warning(f"  Q{q_num}: pages not found in {year} exam paper")

        a_raw   = tmp / "a" / fname
        a_final = OUTPUT_DIR / "answers" / folder / fname
        if q_num in mg_pages:
            p = mg_pages[q_num]
            extract_pages(mg_path, p["start_page"], p["end_page"], a_raw)
            prepend_cover(make_cover(year, q_num, iq_key, "answer"), a_raw, a_final)
            log.info(f"  Saved answer:   {a_final.relative_to(OUTPUT_DIR)}")
        else:
            log.warning(f"  Q{q_num}: pages not found in {year} MG")

        # Copy into IQ2_and_IQ3 combined folder if this is IQ2 or IQ3
        if iq_key in ("IQ2", "IQ3"):
            combined_q = OUTPUT_DIR / "IQ2_and_IQ3" / "questions" / folder / fname
            combined_a = OUTPUT_DIR / "IQ2_and_IQ3" / "answers"   / folder / fname
            if q_final.exists():
                shutil.copy2(q_final, combined_q)
            if a_final.exists():
                shutil.copy2(a_final, combined_a)

        summary["questions"][q_num] = {
            "iq_key":  iq_key,
            "q_saved": q_final.exists(),
            "a_saved": a_final.exists(),
        }

    return summary

# ──────────────────────────────────────────────────────────────────────────────
# ZIP, CLEANUP, SUMMARY
# ──────────────────────────────────────────────────────────────────────────────

def create_zips():
    # Main per-IQ zips
    for name in ("questions", "answers"):
        zip_path = OUTPUT_DIR / f"hsc_mod8_{name}.zip"
        log.info(f"\nCreating {zip_path.name} ...")
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for f in sorted((OUTPUT_DIR / name).rglob("*.pdf")):
                zf.write(f, f.relative_to(OUTPUT_DIR))
        log.info(f"  Done — {zip_path.stat().st_size // 1024} KB")
    # Combined IQ2+IQ3 zip
    zip_path = OUTPUT_DIR / "hsc_mod8_IQ2_and_IQ3.zip"
    log.info(f"\nCreating {zip_path.name} ...")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in sorted((OUTPUT_DIR / "IQ2_and_IQ3").rglob("*.pdf")):
            zf.write(f, f.relative_to(OUTPUT_DIR))
    log.info(f"  Done — {zip_path.stat().st_size // 1024} KB")


def cleanup_tmp():
    tmp = OUTPUT_DIR / "_tmp"
    if tmp.exists():
        shutil.rmtree(tmp)


def print_summary(summaries):
    print("\n" + "="*70)
    print("EXTRACTION COMPLETE")
    print("="*70)

    by_iq   = {k: [] for k in IQ_INFO}
    total_q = total_a = 0

    for s in summaries:
        for q_num, info in s["questions"].items():
            by_iq[info["iq_key"]].append(
                (s["year"], q_num, info["q_saved"], info["a_saved"])
            )
            total_q += info["q_saved"]
            total_a += info["a_saved"]

    for iq_key, rows in by_iq.items():
        if not rows:
            continue
        print(f"\n  {IQ_INFO[iq_key]['display']}")
        for year, q_num, q_ok, a_ok in sorted(rows):
            print(f"    {year}  Q{q_num:<4}  Q:{'✓' if q_ok else '✗'}  A:{'✓' if a_ok else '✗'}")

    print(f"\n  Questions saved: {total_q}")
    print(f"  Answers saved:   {total_a}")
    print(f"\n  Output: {OUTPUT_DIR.resolve()}")
    print(f"  ZIPs:   hsc_mod8_questions.zip  /  hsc_mod8_answers.zip")
    print(f"          hsc_mod8_IQ2_and_IQ3.zip\n")

# ──────────────────────────────────────────────────────────────────────────────
# MAIN
# ──────────────────────────────────────────────────────────────────────────────

def main():
    print("\n" + "="*70)
    print("  HSC Physics Module 8 Extractor  |  2019-2025")
    print("  Classification: marking guidelines summary table only")
    print("="*70 + "\n")

    setup_dirs()
    summaries = [process_year(year) for year in YEARS]
    create_zips()
    cleanup_tmp()
    print_summary(summaries)


if __name__ == "__main__":
    main()
