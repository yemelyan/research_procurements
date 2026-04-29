#!/usr/bin/env python3
"""
extraction_v4.py — Procurement data extraction (general or nolot/no-MEAT variant).

Extracts tender-level and bid-level variables; writes Excel (tender_level, bid_level, flags).
Supports parallel provider paths (Anthropic/OpenAI) via --provider.

Usage (legacy, gold IUB + embedded general prompt):
  python extraction_v4.py --docs-path ../downloads --inventory ../inventory.xlsx --gold-standard ../gold_standard_v7.xlsx

Usage (nolot / price-only, no lots — recommended for thesis batch):
  python extraction_v4.py --nolot-nomeat --docs-path ../downloads --inventory ../inventory.xlsx
  python extraction_v4.py --nolot-nomeat --docs-path ../downloads --dry-run
  # Default prompt is nomeat_nolot_lean_v1.md → lean document policy (no nolikums; OP + lēmums + līgums).
  # Legacy bundle: --system-prompt ../nolot_nomeat/extraction_prompt_nolot_nomeat_v4.md --no-nolot-lean
  # Second API pass: off for lean by default; legacy nolot still uses two-pass unless --single-pass-docs.
  # Enable second pass on lean: --two-pass-docs
"""
import argparse
import base64
import io
import json
import os
import re
import csv
import shutil
import time
import zipfile
import unicodedata
import requests
from pathlib import Path, PureWindowsPath
from datetime import datetime

import pandas as pd
import openpyxl
from docx import Document as DocxDocument
import anthropic
from openai import OpenAI

from config import (
    ANTHROPIC_API_KEY, FALLBACK_ANTHROPIC_API_KEY, ANTHROPIC_MODEL,
    OPENAI_API_KEY, FALLBACK_OPENAI_API_KEY, OPENAI_MODEL,
    MAX_OUTPUT_TOKENS, MIN_SECONDS_BETWEEN_CALLS,
)
from company_name_utils import name_pairing_score

# Scanned-PDF → images settings
# Most EIS documents are digital exports (not scanned), so 10 pages is safe.
# Keep DPI moderate (100) to avoid 502 for the rare genuinely-large scanned PDFs.
PDF_IMAGE_DPI = int(os.environ.get("PDF_IMAGE_DPI", "100"))
PDF_IMAGE_MAX_PAGES = int(os.environ.get("PDF_IMAGE_MAX_PAGES", "10"))
# Per-category override (env names: PDF_IMAGE_MAX_PAGES_LEMUMS etc.)
PDF_IMAGE_MAX_PAGES_BY_CAT = {
    "lemums":   int(os.environ.get("PDF_IMAGE_MAX_PAGES_LEMUMS",   "10")),
    "protocol": int(os.environ.get("PDF_IMAGE_MAX_PAGES_PROTOCOL", "10")),
    "financial":int(os.environ.get("PDF_IMAGE_MAX_PAGES_FINANCIAL","10")),
    "nolikums": int(os.environ.get("PDF_IMAGE_MAX_PAGES_NOLIKUMS",  "6")),
    "ligums":   int(os.environ.get("PDF_IMAGE_MAX_PAGES_LIGUMS",    "6")),
}

# ═══════════════════════════════════════════════════════════════════════════════
# Paths relative to this file (…/Parser_2/procurement_parser/…)
_SCRIPT_DIR = Path(__file__).resolve().parent
_PARSER2_ROOT = _SCRIPT_DIR.parent
_NOLOT_NOMEAT_DIR = _SCRIPT_DIR / "nolot_nomeat"
if not _NOLOT_NOMEAT_DIR.exists():
    _NOLOT_NOMEAT_DIR = _PARSER2_ROOT / "nolot_nomeat"
_DEFAULT_NOLOT_PROMPT = _NOLOT_NOMEAT_DIR / "extraction_prompt_nomeat_nolot_lean_v2.md"
_DEFAULT_NOLOT_EIS = _NOLOT_NOMEAT_DIR / "eis_slim.csv"
_DEFAULT_GOLD_V12 = _PARSER2_ROOT.parent / "gold_standard_v12.xlsx"

# 22 CPV-79 test tenders (legacy --gold-standard mode)
LEGACY_TARGET_IDS = [
    116473, 116569, 117427, 117682, 117878, 118368, 118511, 118597,
    118971, 119172, 119781, 119841, 120134, 120844, 121226, 121252,
    123137, 123370, 127497, 129343, 130521, 134510,
]

# Thesis batch: no lots, price-only (no MEAT) — used when --nolot-nomeat and no --procurement-ids
NOLOT_NOMEAT_TARGET_IDS = [
    117427, 118368, 118575, 118597, 118921, 118971, 119172, 119763, 119841, 121252,
    122084, 123370, 125837, 129732, 130521, 132042, 132083, 133171, 137372, 138937,
    144180, 148763,
]

# ═══════════════════════════════════════════════════════════════════════════════
# DOCUMENT SELECTION — Priority: Nolikums → Lēmums/Ziņojums → Protocol → Financial → Līgums → TechSpec
# ═══════════════════════════════════════════════════════════════════════════════

# Priority order for final selection (lower index = higher priority)
DOC_PRIORITY_ORDER = ["nolikums", "lemums", "protocol", "financial", "ligums", "techspec"]
# Lean nolot bundle: no nolikums — prefer decision/contract, then all opening protocols
DOC_PRIORITY_ORDER_LEAN = ["lemums", "ligums", "protocol", "financial", "techspec"]

SUPPORTED_EXTENSIONS = {".docx", ".doc", ".pdf"}

# Container/metadata/noise formats — never sent to the API
_SKIP_FORMATS = {"edoc", "edocx", "xml", "zip", "7z", "rar", "gz"}

# Filename substrings that flag a file as skippable regardless of extension
_SKIP_PATTERNS = [
    "mimetype", "manifest.xml", "signatures", ".xml", ".7z", ".zip",
    "meta-inf", ".edoc", ".edocx",
    "pd.any", "_pd.any_",
    "document-cert",
]

# ── doc_row_type → internal category ─────────────────────────────────────────
# Keys are lowercased for matching; most specific first.
_ROW_TYPE_MAP: list[tuple[str, str]] = [
    ("gala ziņojums",                          "lemums"),
    ("gala zinojums",                          "lemums"),
    ("stagefinalsummary",                      "lemums"),   # English EIS label
    ("final report",                           "lemums"),
    ("lēmums",                                 "lemums"),
    ("lemums",                                 "lemums"),
    ("finanšu piedāvājumu kopsavilkums",       "financial"),
    ("finansu piedavajumu kopsavilkums",       "financial"),
    ("financial proposal",                     "financial"),
    ("propfis",                                "financial"),
    ("atvēršanas sanāksmes protokols",         "protocol"),
    ("atversanas sanaksmes protokols",         "protocol"),
    ("opening protocol",                       "protocol"),
    ("opnprt",                                 "protocol"),
    ("līguma dokuments",                       "ligums"),
    ("liguma dokuments",                       "ligums"),
    ("contract",                               "ligums"),
    # "Iepirkuma dokuments" is intentionally absent — resolved by filename
]

# ── filename keyword sets (checked on separator-normalised lowercase name) ───
# Each tuple: (category, list_of_keywords)
_FILENAME_RULES: list[tuple[str, list[str]]] = [
    ("lemums", [
        "lemums", "lēmums", "zinojums", "ziņojums", "zinajums",
        "nosleguma", "noslēguma", "stagefinalsummary", "final summary",
        "komisijas lemums", "pazinojums par lemumu", "pazinojums par lemumu",
    ]),
    ("nolikums", [
        "nolikums", "nolikuma", "regulation", "terms of reference",
    ]),
    ("protocol", [
        "protokols", "opnprt", "atversana", "atvēršan", "opening protocol",
        "meeting openingprotocol", "meeting protocol",
    ]),
    ("financial", [
        "propfis", "finansu piedavajum", "finansu pied",
        "finanšu piedāvājum", "financial offer", "financial proposal",
        "finansu piedavajums", "finansu_piedavajums",
    ]),
    ("ligums", [
        "ligums", "līgums", "vienosanas", "vienošanās", "contract",
        "agreement", "liguma projekts", "liguma_projekts",
    ]),
    ("techspec", [
        "specifikacija", "specifikācija", "tehniska specifikacija",
        "tehniskie noteikumi", "technical specification", "tz ",
        "tehniskais piedavajums", "tehniskais_piedavajums",
    ]),
]

# Numbered Latvian annex pattern:  "N.pielikums_<keyword>_..."
# Maps keyword fragment → category (checked on normalised lowercase)
_PIELIKUMS_MAP: list[tuple[str, str]] = [
    # More specific fragments first (substring match on normalised filename)
    ("pieteikuma veidne",        "other"),
    ("pieteikuma_veidne",        "other"),
    ("pieteikums",               "other"),   # application / bid form annex
    ("pieteikuma",               "other"),
    ("tehniska specifikacija",   "techspec"),
    ("tehniska_specifikacija",   "techspec"),
    ("tehniskais piedavajums",   "techspec"),
    ("tehniskais_piedavajums",   "techspec"),
    ("finansu piedavajums",      "financial"),
    ("finansu_piedavajums",      "financial"),
    ("liguma projekts",          "ligums"),
    ("liguma_projekts",          "ligums"),
    ("pieredzes apliecinajums",  "other"),   # experience certificate
    ("apaksuznemeja",            "other"),   # subcontractor cert
    ("personala apliecinajums",  "other"),   # staff cert
]


def _has_numbered_pielikums(norm: str) -> bool:
    """True if filename contains N.pielikums / N pielikums (may be after ID prefix)."""
    return bool(re.search(r"\d+\s+pielikums\b", norm))


def _classify_numbered_annex(norm: str) -> str | None:
    """
    If this is a numbered-pielikums file, return category from annex keyword.
    Returns None if not a numbered annex pattern.
    """
    if not _has_numbered_pielikums(norm):
        return None
    for fragment, category in _PIELIKUMS_MAP:
        if fragment in norm:
            return category
    return "other"


def _filename_contradicts_row_type_lemums(norm: str) -> bool:
    """Inventory row often inherits 'final report' type for all annex rows — detect that."""
    if _classify_numbered_annex(norm) is not None:
        return True
    if "pieteikums" in norm or "pieteikuma" in norm:
        return True
    if "atbildes" in norm and "zinojums" not in norm and "lemums" not in norm:
        return True
    return False


def _lemums_filename_strength(norm: str) -> int:
    """Higher = more likely a real decision / final report (for tie-breaking)."""
    score = 0
    if "zinojums" in norm or "lemums" in norm or "komisijas lemums" in norm:
        score += 80
    if "stagefinalsummary" in norm or "final summary" in norm:
        score += 60
    if "pieteikums" in norm or "pieteikuma" in norm:
        score -= 100
    if _has_numbered_pielikums(norm) and score < 80:
        score -= 40
    return score


def _normalise(text: str) -> str:
    """
    Lowercase + diacritic fold + separator cleanup for robust matching.
    Heuristics sourced from keyword workbook guidance.
    """
    if text is None:
        return ""
    s = str(text).lower()
    # Latvian diacritic folding (unicode decomposition).
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    # Normalise separators/punctuation to spaces.
    s = re.sub(r"[_\-\./\\|:;,\(\)\[\]\{\}\"]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def classify_document(filename: str, doc_row_type: str = "", doc_row_title: str = "") -> str:
    """
    Classify a document into one of: nolikums / lemums / protocol / financial /
    ligums / techspec / other / skip.

    Resolution order (workbook-aligned: combine filename + row metadata):
      1. Filename patterns that always skip (containers, certs, PD.ANY)
      2. Numbered annex ``N[._-]pielikums_...`` anywhere in name (after ID prefix)
      3. doc_row_type — strong prior unless filename clearly contradicts inherited type
      4. doc_row_title keyword hints
      5. Filename keyword matching
      6. Default → "other"
    """
    name_lower = filename.lower()
    norm = _normalise(filename)

    # ── 1. Always-skip patterns ───────────────────────────────────────────────
    if any(pat in name_lower for pat in _SKIP_PATTERNS):
        return "skip"

    # ── 2. Numbered pielikums annex (must run before doc_row_type: EIS rows often
    #    inherit the parent document's doc_row_type for every extracted child file).
    annex_cat = _classify_numbered_annex(norm)
    if annex_cat is not None:
        return annex_cat

    # ── 3. doc_row_type (strong when not contradicted by filename structure) ─
    if doc_row_type and doc_row_type not in ("nan", ""):
        rtype = _normalise(doc_row_type)
        contradict = _filename_contradicts_row_type_lemums(norm)
        for fragment, category in _ROW_TYPE_MAP:
            if fragment in rtype:
                if category == "lemums" and contradict:
                    break
                return category
        # "Iepirkuma dokuments" falls through to filename analysis below

    # ── 4. doc_row_title keyword hints ────────────────────────────────────────
    if doc_row_title and doc_row_title not in ("nan", ""):
        tnorm = _normalise(doc_row_title)
        for category, keywords in _FILENAME_RULES:
            if any(_normalise(kw) in tnorm for kw in keywords):
                return category

    # ── 5. Filename keyword matching (normalised) ─────────────────────────────
    for category, keywords in _FILENAME_RULES:
        if any(kw in norm for kw in keywords):
            return category

    return "other"


def _resolve_doc_path(inventory_path: str, docs_base: Path, tender_id: int) -> Path | None:
    """
    Convert an inventory local_path value to an absolute Path.

    Handles three forms:
      a) Full absolute Windows path: C:\\...\\downloads\\{tid}\\filename.docx
      b) Relative path from downloads root: {tid}\\filename.docx  (master inventory)
      c) Bare filename: filename.docx  → assumed under docs_base/{tid}/
    Falls back to case-insensitive filename search under docs_base/{tid}/ if the
    direct path does not exist on disk.
    """
    if not inventory_path or not isinstance(inventory_path, str) or inventory_path == "nan":
        return None

    try:
        p = PureWindowsPath(inventory_path)
        parts = p.parts
        lower_parts = [x.lower() for x in parts]

        # (a) absolute path containing "downloads"
        if any("downloads" in x for x in lower_parts):
            idx = next(i for i, x in enumerate(lower_parts) if "downloads" in x)
            relative = Path(*parts[idx + 1:])
            candidate = docs_base / relative
            if candidate.exists():
                return candidate

        # (b) relative path starting with tender_id folder or just the filename
        # Try joining directly to docs_base
        candidate = docs_base / Path(*parts)
        if candidate.exists():
            return candidate

        # (c) bare filename — place under docs_base/{tid}/
        fname = p.name
        candidate = docs_base / str(tender_id) / fname
        if candidate.exists():
            return candidate

        # Last resort: case-insensitive search in the tender folder
        folder = docs_base / str(tender_id)
        if folder.is_dir():
            fname_lower = fname.lower()
            for f in folder.iterdir():
                if f.is_file() and f.name.lower() == fname_lower:
                    return f

    except Exception:
        pass
    return None


def reorder_documents_lean_reading_order(documents: list[dict]) -> list[dict]:
    """
    Order documents like the lean prompt processing chain: opening protocol(s)
    first, then decision/report, then contract, then any remaining context.
    """
    protocols = [d for d in documents if d.get("doc_category") == "protocol"]
    lem = [d for d in documents if d.get("doc_category") == "lemums"]
    lig = [d for d in documents if d.get("doc_category") == "ligums"]
    rest = [d for d in documents if d.get("doc_category") not in ("protocol", "lemums", "ligums")]
    return protocols + lem + lig + rest


def _safe_console_text(s: str) -> str:
    """Prevent Windows cp1257 print crashes on uncommon unicode characters."""
    try:
        enc = getattr(getattr(__import__("sys"), "stdout", None), "encoding", None) or "utf-8"
        return str(s).encode(enc, errors="replace").decode(enc, errors="replace")
    except Exception:
        return str(s)


def select_documents_for_tender(
    procurement_id: int,
    inv: pd.DataFrame,
    docs_base: Path,
    max_docs: int = 5,
    stage: str = "primary",
    exclude_filenames: set[str] | None = None,
    verbose: bool = True,
    doc_policy: str = "default",
) -> list[dict]:
    """
    Select the best documents for a tender, up to max_docs.

    Strategy:
      1. Pull all inventory rows for this tender.
      2. Skip container formats (edoc, zip …) if their extracted children are
         already present — prefer the extracted .docx/.pdf child.
      3. Classify each candidate by doc_row_type first, then filename.
      4. Resolve local_path → absolute path; skip rows whose file is missing.
      5. Supplement with a direct disk-scan of downloads/{pid}/ so tenders not
         yet in the inventory still get processed.
      6. De-duplicate by resolved filepath.
      7. Stage-aware selection:
         - default primary: nolikums + lemums (+ ligums). Add protocol/financial only if
           lemums missing; add techspec only if nolikums missing.
         - lean_nolot primary: never nolikums; lemums + ligums + all opening protocols
           that fit, then financial/techspec. Fallback omits nolikums.
      8. Print a compact transparency table so every run is auditable.
    """
    exclude_filenames = exclude_filenames or set()
    rows = inv[inv["procurement_id"] == procurement_id].copy()

    # Derive file extension column if missing (older inventory versions)
    if "file_type" not in rows.columns and "saved_filename" in rows.columns:
        rows["file_type"] = rows["saved_filename"].str.rsplit(".", n=1).str[-1].str.lower()
    if "file_format" not in rows.columns:
        rows["file_format"] = rows.get("file_type", pd.Series(dtype=str))

    # Collect container filenames that have extracted children so we can skip the
    # container row itself (prevent sending both .edoc/.zip and child .docx/.pdf).
    extracted_container_names: set[str] = set()
    if "extracted_from_archive" in rows.columns:
        child_rows = rows[rows["extracted_from_archive"].astype(str).str.lower() == "yes"]
        for col in ("extract_source_archive", "extract_chain"):
            if col in child_rows.columns:
                extracted_container_names.update(
                    child_rows[col].dropna().astype(str).str.split(";").explode().str.strip().tolist()
                )

    candidates: list[dict] = []
    seen_paths: set[Path] = set()

    # ── Pass 1: inventory-guided ──────────────────────────────────────────────
    for _, row in rows.iterrows():
        fname = str(row.get("saved_filename", ""))
        if not fname or fname == "nan":
            continue

        # Skip if this row IS the container and children exist
        fmt = str(row.get("file_format", row.get("file_type", ""))).lower()
        if fmt in _SKIP_FORMATS:
            continue
        if fname in extracted_container_names:
            # This is a container whose extracted children are already tracked.
            continue

        ext = Path(fname).suffix.lower()
        if ext not in SUPPORTED_EXTENSIONS:
            continue

        row_type = str(row.get("doc_row_type", ""))
        row_title = str(row.get("doc_row_title", row.get("title", "")))
        category = classify_document(fname, row_type, row_title)
        if category == "skip":
            continue

        local_path = str(row.get("local_path", ""))
        filepath = _resolve_doc_path(local_path, docs_base, procurement_id)
        if not filepath:
            continue
        if filepath in seen_paths:
            continue
        seen_paths.add(filepath)

        candidates.append({
            "filepath": filepath,
            "file_type": ext.lstrip("."),
            "label": fname,
            "filename": fname,
            "doc_category": category,
            "source": "inventory",
            "row_type": row_type,
                "row_title": row_title,
        })

    # ── Pass 2: disk scan (always runs — catches files not in inventory) ──────
    folder = docs_base / str(procurement_id)
    if folder.is_dir():
        for f in sorted(folder.iterdir()):
            if not f.is_file():
                continue
            if f.suffix.lower() not in SUPPORTED_EXTENSIONS:
                continue
            if f in seen_paths:
                continue
            category = classify_document(f.name, "", "")
            if category == "skip":
                continue
            seen_paths.add(f)
            candidates.append({
                "filepath": f,
                "file_type": f.suffix.lstrip(".").lower(),
                "label": f.name,
                "filename": f.name,
                "doc_category": category,
                "source": "disk",
                "row_type": "",
                "row_title": "",
            })

    if not candidates:
        return []

    if doc_policy == "lean_nolot":
        candidates = [d for d in candidates if d["doc_category"] != "nolikums"]

    # ── Sort by priority ──────────────────────────────────────────────────────
    prio_list = DOC_PRIORITY_ORDER_LEAN if doc_policy == "lean_nolot" else DOC_PRIORITY_ORDER
    priority_map = {cat: i for i, cat in enumerate(prio_list)}
    priority_map["other"] = len(prio_list)
    def _candidate_sort_key(d: dict):
        norm_name = _normalise(d["filename"])
        is_annex = 1 if _has_numbered_pielikums(norm_name) else 0
        has_nolikums = 0 if "nolikums" in norm_name else 1
        is_amendment = 1 if any(x in norm_name for x in ("grozij", "preciz", "updated")) else 0
        # For nolikums category, prefer the actual nolikums file over annexes/amendments.
        if d["doc_category"] == "nolikums":
            return (priority_map.get(d["doc_category"], 999), has_nolikums, is_annex, is_amendment, d["filename"])
        # For lemums: prefer real ziņojums/lēmums filenames over mis-tagged annexes (higher strength first).
        if d["doc_category"] == "lemums":
            strength = _lemums_filename_strength(norm_name)
            return (priority_map.get(d["doc_category"], 999), -strength, is_annex, d["filename"])
        return (priority_map.get(d["doc_category"], 999), is_annex, d["filename"])
    candidates.sort(key=_candidate_sort_key)

    # ── Stage-aware selection policy ──────────────────────────────────────────
    selected: list[dict] = []
    used_categories: set[str] = set()
    used_files: set[str] = set()
    used_paths: set[str] = set()

    def _pick_by_order(order: list[str], allow_repeats: bool = False):
        for target_cat in order:
            if len(selected) >= max_docs:
                return
            if not allow_repeats and target_cat in used_categories:
                continue
            for doc in candidates:
                if doc["filename"] in exclude_filenames or doc["filename"] in used_files:
                    continue
                pkey = str(doc["filepath"].resolve())
                if pkey in used_paths:
                    continue
                if doc["doc_category"] == target_cat:
                    selected.append(doc)
                    used_files.add(doc["filename"])
                    used_paths.add(pkey)
                    if target_cat != "other":
                        used_categories.add(target_cat)
                    break

    if stage == "primary":
        if doc_policy == "gemini_full_critical":
            # Gemini high-context policy: include ALL decision/report + ALL contract docs,
            # then all protocols that fit, then financial/techspec if there is room.
            for doc in candidates:
                if len(selected) >= max_docs:
                    break
                if doc["filename"] in exclude_filenames or doc["filename"] in used_files:
                    continue
                pkey = str(doc["filepath"].resolve())
                if pkey in used_paths:
                    continue
                if doc["doc_category"] in {"lemums", "ligums"}:
                    selected.append(doc)
                    used_files.add(doc["filename"])
                    used_paths.add(pkey)
                    used_categories.add(doc["doc_category"])
            for doc in candidates:
                if len(selected) >= max_docs:
                    break
                if doc["filename"] in exclude_filenames or doc["filename"] in used_files:
                    continue
                pkey = str(doc["filepath"].resolve())
                if pkey in used_paths:
                    continue
                if doc["doc_category"] == "protocol":
                    selected.append(doc)
                    used_files.add(doc["filename"])
                    used_paths.add(pkey)
                    used_categories.add("protocol")
            if len(selected) < max_docs:
                _pick_by_order(["financial", "techspec", "other"])
        elif doc_policy == "lean_nolot":
            # Decision + contract only for this narrow status task (no protocol usage).
            _pick_by_order(["lemums", "ligums"])
            if len(selected) < max_docs:
                _pick_by_order(["financial", "techspec"])
        else:
            # Legacy primary: nolikums + lemums + ligums, then gap-fill.
            _pick_by_order(["nolikums", "lemums", "ligums"])
            has_lemums = "lemums" in used_categories
            has_nolikums = "nolikums" in used_categories
            if not has_lemums:
                _pick_by_order(["protocol", "financial"])
            if not has_nolikums:
                _pick_by_order(["ligums", "techspec", "financial"])
    else:
        # Fallback: uncertainty-resolving documents (omit nolikums in lean policy).
        if doc_policy == "lean_nolot":
            fb_order = ["protocol", "financial", "ligums", "techspec", "lemums", "other"]
        else:
            fb_order = ["protocol", "financial", "ligums", "techspec", "lemums", "nolikums", "other"]
        _pick_by_order(fb_order, allow_repeats=True)

    # ── Transparency table ────────────────────────────────────────────────────
    if verbose:
        chosen_paths = {d["filepath"] for d in selected}
        print(f"    Candidates ({len(candidates)} total, {len(selected)} selected, stage={stage}):")
        for d in candidates:
            marker = "Y" if d["filepath"] in chosen_paths else "."
            src = d["source"][0].upper()   # I=inventory, D=disk
            line = f"      [{marker}][{src}] {d['doc_category']:10} {d['filename']}"
            print(_safe_console_text(line))

    return selected


# ═══════════════════════════════════════════════════════════════════════════════
# TEXT EXTRACTION
# ═══════════════════════════════════════════════════════════════════════════════
def _is_ole2(filepath: Path) -> bool:
    """Return True if file starts with OLE2 magic bytes (legacy .doc binary)."""
    try:
        return filepath.read_bytes()[:4] == b"\xd0\xcf\x11\xe0"
    except Exception:
        return False


def _extract_ole2_text(filepath: Path) -> str:
    """
    Extract text from a legacy OLE2 binary .doc file.
    Strategy (best → worst):
      1. Microsoft Word COM automation via pywin32 (requires Word installed).
      2. Raise so the caller can fall back to a PDF alternative.
    OLE2 binary Word format stores text in a complex piece-table structure that
    cannot be reliably extracted without a full DOC parser or Word itself.
    """
    # ── Strategy 1: Word COM (pywin32) ──────────────────────────────────────
    try:
        import win32com.client
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        try:
            doc = word.Documents.Open(str(filepath.resolve()), ReadOnly=True)
            text = doc.Content.Text
            doc.Close(False)
            if text and len(text.strip()) > 50:
                return text
        finally:
            word.Quit()
    except Exception:
        pass

    raise ValueError(
        f"OLE2 .doc cannot be read without Microsoft Word (pywin32 failed or not available): {filepath.name}"
    )


def extract_docx_text(filepath: Path) -> str:
    """
    Extract text from DOCX (OOXML) or legacy OLE2 .doc file.
    For .doc files: try python-docx first (works if OOXML renamed as .doc),
    then mammoth, then olefile raw extraction.
    """
    # OLE2 binary: python-docx will fail — go straight to specialist readers
    if _is_ole2(filepath):
        # Try mammoth (handles some .doc-as-docx cases gracefully)
        try:
            import mammoth
            with open(filepath, "rb") as fh:
                result = mammoth.extract_raw_text(fh)
            if result.value and len(result.value.strip()) > 50:
                return result.value
        except Exception:
            pass
        # olefile raw extraction
        text = _extract_ole2_text(filepath)
        if text and len(text.strip()) > 50:
            return text
        raise ValueError(f"OLE2 .doc unreadable by mammoth and olefile: {filepath.name}")

    # OOXML / ZIP-based (docx or doc saved as OOXML)
    doc = DocxDocument(str(filepath))
    parts = []
    for para in doc.paragraphs:
        t = para.text.strip()
        if t:
            parts.append(t)
    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
            if row_text:
                parts.append(row_text)
    return "\n".join(parts)


def build_content_blocks(documents: list[dict]) -> list:
    """Build API message content blocks from document list."""
    content = []
    for i, doc in enumerate(documents):
        label = f"── DOCUMENT {i+1} ({doc['doc_category'].upper()}): {doc['label']} ──\n"

        if doc["file_type"] in ("docx", "doc"):
            try:
                text = extract_docx_text(doc["filepath"])
                if text.strip():
                    content.append({"type": "text", "text": label + text})
                else:
                    print(f"    [WARN] Empty text: {doc['label']}")
            except Exception as e:
                print(f"    [WARN] Cannot read {doc['label']}: {e}")
                # Try PDF conversion or skip
                _try_pdf_fallback(doc, label, content)

        elif doc["file_type"] == "pdf":
            try:
                # Check if scanned
                n_chars = _count_pdf_text_chars(doc["filepath"])
                if n_chars < 100:
                    print(f"    [scanned_pdf] {doc['label']}: {n_chars} chars — rendering as images")
                    cat_max = PDF_IMAGE_MAX_PAGES_BY_CAT.get(doc["doc_category"], PDF_IMAGE_MAX_PAGES)
                    image_blocks = _render_pdf_as_images(doc["filepath"], max_pages=cat_max)
                    if image_blocks:
                        content.append({"type": "text", "text": label})
                        content.extend(image_blocks)
                    else:
                        # Fall back to document block
                        _add_pdf_document_block(doc["filepath"], label, content)
                else:
                    _add_pdf_document_block(doc["filepath"], label, content)
            except Exception as e:
                print(f"    [WARN] PDF error {doc['label']}: {e}")

    return content


def serialize_for_anthropic(content_blocks: list[dict]) -> list[dict]:
    """Provider serializer for Anthropic (current native block format)."""
    return content_blocks


def _pdf_b64_to_text(pdf_b64: str) -> str:
    """
    Convert base64 PDF bytes to extracted text for OpenAI text-only path.
    Keeps pipeline deterministic when direct PDF document blocks are unavailable.
    """
    try:
        from pdfminer.high_level import extract_text
        import tempfile
        raw = base64.standard_b64decode(pdf_b64)
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tf:
            tf.write(raw)
            temp_path = tf.name
        txt = extract_text(temp_path)
        try:
            Path(temp_path).unlink(missing_ok=True)
        except Exception:
            pass
        txt = (txt or "").strip()
        return txt[:120000] if txt else ""
    except Exception:
        return ""


def serialize_for_openai(content_blocks: list[dict], openai_multimodal: bool = False) -> list[dict]:
    """
    Serialize Anthropic-style content blocks to OpenAI chat content parts.
    - text blocks -> input text
    - document/pdf blocks -> extracted text from PDF bytes
    - image blocks -> image_url parts (optional; gated by openai_multimodal)
    """
    parts: list[dict] = []
    max_images = int(os.environ.get("OPENAI_MAX_IMAGE_PARTS", "12"))
    max_image_b64_chars = int(os.environ.get("OPENAI_MAX_IMAGE_B64_CHARS", "2500000"))
    image_count = 0
    for b in content_blocks:
        btype = b.get("type")
        if btype == "text":
            parts.append({"type": "text", "text": b.get("text", "")})
            continue
        if btype == "document":
            src = b.get("source", {})
            media = src.get("media_type", "")
            if media == "application/pdf":
                txt = _pdf_b64_to_text(src.get("data", ""))
                if txt:
                    parts.append({"type": "text", "text": f"[PDF_TEXT_EXTRACT]\n{txt}"})
                else:
                    parts.append({"type": "text", "text": "[PDF_TEXT_EXTRACT_FAILED]"})
            continue
        if btype == "image":
            if openai_multimodal:
                src = b.get("source", {})
                media = src.get("media_type", "image/jpeg")
                data = src.get("data", "")
                if data and image_count < max_images and len(data) <= max_image_b64_chars:
                    parts.append({
                        "type": "image_url",
                        "image_url": {"url": f"data:{media};base64,{data}"},
                    })
                    image_count += 1
                else:
                    parts.append({"type": "text", "text": "[SCANNED_PAGE_IMAGE_DROPPED_DUE_TO_PAYLOAD_GUARDRAIL]"})
            else:
                parts.append({"type": "text", "text": "[SCANNED_PAGE_IMAGE_OMITTED_IN_OPENAI_TEXT_MODE]"})
    return parts


def _add_pdf_document_block(pdf_path: Path, label: str, content: list):
    """Add a PDF as a base64 document block."""
    with open(pdf_path, "rb") as f:
        pdf_bytes = base64.standard_b64encode(f.read()).decode("utf-8")
    content.append({"type": "text", "text": label})
    content.append({
        "type": "document",
        "source": {
            "type": "base64",
            "media_type": "application/pdf",
            "data": pdf_bytes,
        }
    })


def _try_pdf_fallback(doc: dict, label: str, content: list):
    """
    Find the best PDF substitute when a DOCX/DOC fails to read.
    Preference order: PDFs with evaluation/decision keywords > all others.
    Never uses PD.ANY procurement-notice exports or digital-cert PDFs.
    Never reuses a PDF already present in content (deduplication).
    """
    folder = doc["filepath"].parent
    # Collect already-used PDF paths to avoid duplicates
    used_paths: set[str] = set()
    for block in content:
        if isinstance(block, dict) and block.get("type") == "document":
            src = block.get("source", {})
            # We track by label text injected just before
    # Simpler: track filenames we've already added
    used_filenames = {
        b.get("text", "").split(":")[-1].strip().split(" ")[0]
        for b in content if isinstance(b, dict) and b.get("type") == "text"
        and "──" in b.get("text", "")
    }

    _DECISION_KEYWORDS = ["lemums", "lēmums", "ziņojums", "zinojums",
                          "noslēguma", "nosleguma", "protokols", "atversanas"]
    _PDF_SKIP = ["pd.any", "_pd.any_", "document-cert", "propfis"]

    pdfs = [
        f for f in sorted(folder.iterdir())
        if f.suffix.lower() == ".pdf"
        and not any(s in f.name.lower() for s in _PDF_SKIP)
        and f.name not in used_filenames
    ]

    # Prefer decision/evaluation PDFs first
    preferred = [f for f in pdfs if any(kw in f.name.lower() for kw in _DECISION_KEYWORDS)]
    ordered = preferred + [f for f in pdfs if f not in preferred]

    for f in ordered:
        try:
            _add_pdf_document_block(f, label + f" [fallback: {f.name}]", content)
            print(f"    [fallback] Using PDF: {f.name}")
            return
        except Exception:
            pass
    print(f"    [WARN] No usable PDF fallback found for {doc['label']}")


def _count_pdf_text_chars(pdf_path: Path) -> int:
    """Count extractable text characters in PDF."""
    try:
        from pdfminer.high_level import extract_text
        text = extract_text(str(pdf_path))
        return len("".join(text.split()))
    except Exception:
        return 0


def _find_poppler_bin() -> str | None:
    """Directory containing pdftoppm (Windows: WinGet Poppler or POPPLER_PATH)."""
    env = os.environ.get("POPPLER_PATH", "").strip()
    if env:
        p = Path(env)
        exe = p / "pdftoppm.exe" if os.name == "nt" else p / "pdftoppm"
        if exe.exists():
            return str(p)
    w = shutil.which("pdftoppm")
    if w:
        return str(Path(w).resolve().parent)
    if os.name == "nt":
        local = Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "WinGet" / "Packages"
        if local.exists():
            for pkg in sorted(local.glob("oschwartz10612.Poppler*")):
                for cand in pkg.rglob("Library/bin"):
                    exe = cand / "pdftoppm.exe"
                    if exe.is_file():
                        return str(cand.resolve())
    return None


def _render_pdf_as_images(pdf_path: Path, max_pages: int | None = None) -> list:
    """Render PDF pages as image blocks for the API (JPEG to limit payload size)."""
    if max_pages is None:
        max_pages = PDF_IMAGE_MAX_PAGES
    try:
        from pdf2image import convert_from_path
        from PIL import Image

        poppler = _find_poppler_bin()
        kw = {"dpi": PDF_IMAGE_DPI, "last_page": max_pages}
        if poppler:
            kw["poppler_path"] = poppler
        pages = convert_from_path(str(pdf_path), **kw)
        blocks = []
        for page_img in pages:
            try:
                resample = Image.Resampling.LANCZOS
            except AttributeError:
                resample = Image.LANCZOS
            w, h = page_img.size
            if w > 1400:
                new_w = 1400
                page_img = page_img.resize(
                    (new_w, int(h * (new_w / w))),
                    resample=resample,
                )
            buf = io.BytesIO()
            rgb = page_img.convert("RGB")
            rgb.save(buf, format="JPEG", quality=82, optimize=True)
            img_b64 = base64.standard_b64encode(buf.getvalue()).decode("utf-8")
            blocks.append({
                "type": "image",
                "source": {
                    "type": "base64",
                    "media_type": "image/jpeg",
                    "data": img_b64,
                }
            })
        return blocks
    except Exception as e:
        print(f"    [scanned_pdf_render_failed] {e}")
        return []


# ═══════════════════════════════════════════════════════════════════════════════
# SYSTEM PROMPT — based on extraction_prompt_v4
# ═══════════════════════════════════════════════════════════════════════════════
SYSTEM_PROMPT = """\
You are a data extraction specialist for Latvian public procurement documents.
You read Latvian fluently. You extract structured data for a research dataset.
Output ONLY valid JSON — no markdown fences, no explanation, no preamble.

═══ TENDER-LEVEL VARIABLES (extract one row per lot; one row if no lots) ═══

2.1  award_value_type
  FINAL    — Fixed contract amount. Single supplier, no 'līdz', no framework.
  CEILING  — A fixed total ceiling stated in contract/nolikums; execution draws down via orders.
             Use for frameworks and unit-price contracts with a stated maximum.
  MAX_UNCERTAIN — A maximum is implied but cannot be confirmed from documents. Flag in coding_note.

2.2  pricing_structure
  LUMP_SUM  — Single total price for a defined scope.
  RATE_BASED — Bids are unit prices (EUR/hour, coefficient, synthetic sum of unit rates).
               Also when buyer publishes fixed tariff rates and bidders confirm.
  COMPLEX   — Mixed: bid has both lump-sum AND rate-based components affecting comparison.

2.3  award_method_type
  PRICE_COMPETITIVE   — All qualifying bidders compete on price. award_method_price_only=1 with genuine price competition.
  MEAT                — Weighted scoring: price criterion + quality criterion with explicitly allocated points.
                        MEAT is defined by structure: nolikums allocates specific quality points.
                        Binary quality criterion (experience: yes=N pts, no=0) still = MEAT if points allocated.
  QUALIFICATION_ONLY  — Buyer sets fixed prices/rates; bidders confirm agreement. Award to ALL qualifying.
                        Code price_weight=100, quality_weight=0, flag in coding_note.

  EIS conflict rules:
  - award_method_price_only=1 but nolikums has scoring table with quality → code MEAT, flag EIS misclassification.
  - award_method_price_only=0 but nolikums has no scoring table, buyer sets fixed prices → code QUALIFICATION_ONLY, flag.
  - award_method_price_only=0 and nolikums has scoring table with quality points → code MEAT.

2.4  price_weight / quality_weight
  Integer 0–100, from evaluation criteria table in nolikums. Must sum to 100.
  price_weight=100, quality_weight=0 if PRICE_COMPETITIVE or QUALIFICATION_ONLY.
  If nolikums gives raw point maxima (e.g. 30 price + 70 quality → price_weight=30, quality_weight=70).

2.5  ex_ante_deliverable_required
  1 if nolikums requires substantive pre-submission output (methodology, work sample, concept, prototype).
  0 otherwise. CVs, experience tables, reference lists, certificates do NOT qualify.

2.6  framework_agreement
  1 if tender establishes vispārīgā vienošanās or pamatvienošanās. Verify from nolikums, not EIS alone.

2.7  max_winners
  1 for non-framework. N for framework with stated max. "UNLIMITED" if all qualifying bidders admitted.
  NA if framework but max cannot be determined.

2.8  award_value
  FINAL: winning bid amount from lēmums/ziņojums.
  CEILING (non-framework): contract ceiling from contract or nolikums.
  CEILING (framework, per lot): per-lot ceiling if stated; procurement-wide ceiling if no per-lot breakdown.
  MAX_UNCERTAIN: highest stated ceiling from any document.
  NULL if only unit prices with no total stated.

2.9  bid_ceiling_value
  Populate ONLY if: (a) LUMP_SUM + nolikums explicitly states max bid price, OR
                    (b) RATE_BASED/CEILING + buyer publishes fixed max rate/tariff.
  NA in all other cases. Contract award_value is NOT bid_ceiling_value.

2.10 bidder_count
  Count of bids opened at opening meeting. Include disqualified. Exclude withdrawn.
  Source: opening protocol or financial proposal summary. 0 for terminated lots.

2.11 source_document / coding_note
  source_document: semicolon-separated filenames used.
  coding_note: Flag ONLY genuine ambiguities, conflicts, missing docs, forced approximations.
  Do not log clean coding rationale. NULL if nothing to flag. 1-2 sentences max.

═══ BID-LEVEL VARIABLES (one row per submitted bid) ═══

3.1  company_name — Verbatim registered name with legal form (SIA, AS, VAS, OU).
     Abbreviate 'Sabiedrība ar ierobežotu atbildību X' → SIA „X".
     Consortia: all members separated by semicolons. Omit 'Personu apvienība'.

3.2  secondary_bidders — Subcontractors / capacity reliance names. Semicolon-separated. NULL if none.

3.3  bidder_origin — Country code: LV / LT / EE / FI / ISO 3166-1 alpha-2.
     Combination of ALL primary bidder + secondary_bidders countries, separated by ";".
     SIA/AS/IK = LV. If cannot confirm origin, note it.

3.4  bid_amount — EUR total (LUMP_SUM), EUR/unit (RATE_BASED), coefficient (COEFFICIENT).

3.5  bid_status — WON / LOST / DISQUALIFIED / WITHDRAWN / UNKNOWN
     WON = awarded contract/framework rights. LOST = compliant but didn't win.
     DISQUALIFIED = rejected for non-compliance (populate disqualification_reason).
     WITHDRAWN = withdrew before evaluation (exclude from bidder_count).

3.6  evaluation_score_price / evaluation_score_quality
     Numeric 0–100 from ziņojums scoring table.
     NA if PRICE_COMPETITIVE or QUALIFICATION_ONLY.
     Normalize: evaluation_score_price = (raw_price_score / price_max) × price_weight
                evaluation_score_quality = (raw_quality_score / quality_max) × quality_weight

3.7  disqualification_reason — Verbatim Latvian phrase. Required if DISQUALIFIED. NA otherwise.

═══ MULTI-LOT RULES (when has_lots applies) ═══
- One tender_level row per lot, one set of bid_level rows per lot.
- lot_nr = sequential (1, 2, 3…). lot_id = procurement_id + '_L' + lot_nr.
- Extract per-lot: cpv_main, award_method_type, weights, award_value, bidder_count.
- Terminated lots (zero bids): bidder_count=0, award_value=NA, coding_note="Terminated — no bids received."

═══ WINNER IDENTIFICATION — apply in order, stop at first match ═══

RULE 1 — EXPLICIT STATUS COLUMN: "Statuss"/"Rezultāts"/"Lēmums" column →
  "Uzvarētājs"/"Piešķirts"/"Ieguvis tiesības" → WON
  "Noraidīts"/"Izslēgts"/"Diskvalificēts" → DISQUALIFIED
  else → LOST

RULE 2 — SCORING TABLE (no status column): highest score → WON, others → LOST.

RULE 3 — DECISION PARAGRAPH: "komisija nolēma izvēlēties [Company]" etc. → named company WON.

RULE 4 — SECTION HEADER: "piešķirtas līguma slēgšanas tiesības" section → ALL listed → WON.
  Framework agreements may have many winners — mark ALL of them WON.

RULE 5 — OPENING PROTOCOL ONLY: only prices, no evaluation → all UNKNOWN.

RULE 6 — CANCELLED: "pārtraukta" / "netika izvēlēts" → all LOST, note cancellation.

RULE 7 — MULTI-LOT: per-lot winners; one bid row per bidder per lot.

RULE 8 — LOWEST PRICE DEFAULT (only if Rules 1–4 fail AND document is final report):
  Lowest bid_amount → WON. Note "Winner inferred: lowest price."

═══ COMMON EDGE CASES ═══
- RATE_BASED + price-only → PRICE_COMPETITIVE + price_weight=100
- Framework ceiling = procurement-wide, not per lot → repeat on every lot row, flag in coding_note
- EIS shows MEAT but nolikums has no scoring table → code QUALIFICATION_ONLY, flag
- Consortium → all members in company_name (semicolons), NOT in secondary_bidders
- Natural person bidder → record verbatim, bidder_origin=LV, no SIA abbreviation
- Lot with zero bids → tender row only, bidder_count=0, no bid rows
- bid_ceiling_value for fixed-rate framework → sum of buyer-fixed rates as effective ceiling

═══ OUTPUT JSON SCHEMA ═══
{
  "tender_level": {
    "procurement_id": <int>,
    "lot_id": "<procurement_id>_L<lot_nr>",
    "lot_nr": <int>,
    "cpv_main": "<from EIS or lot-specific>",
    "award_value_type": "FINAL" | "CEILING" | "MAX_UNCERTAIN",
    "pricing_structure": "LUMP_SUM" | "RATE_BASED" | "COMPLEX",
    "award_method_type": "PRICE_COMPETITIVE" | "MEAT" | "QUALIFICATION_ONLY",
    "price_weight": <0-100>,
    "quality_weight": <0-100>,
    "ex_ante_deliverable_required": 0 | 1,
    "framework_agreement": 0 | 1,
    "max_winners": <int> | "UNLIMITED" | "NA",
    "award_value": <number or null>,
    "bid_ceiling_value": <number or "NA">,
    "bidder_count": <int>,
    "source_document": "<semicolon-separated filenames>",
    "coding_note": "<string or null>"
  },
  "bid_level": [
    {
      "company_name": "<verbatim>",
      "secondary_bidders": "<string or null>",
      "bidder_origin": "<country codes; separated>",
      "bid_amount": <number or null>,
      "bid_status": "WON" | "LOST" | "DISQUALIFIED" | "WITHDRAWN" | "UNKNOWN",
      "evaluation_score_price": <number or "NA">,
      "evaluation_score_quality": <number or "NA">,
      "disqualification_reason": "<Latvian text or NA>",
      "source_document": "<filename>",
      "coding_note": "<string or null>"
    }
  ],
  "flags": [
    {
      "field_name": "<variable name>",
      "issue": "<description>",
      "recommended_action": "<what to check>"
    }
  ]
}

For multi-lot tenders, tender_level should be a LIST of objects (one per lot).
For single-lot tenders, tender_level is a single object.

Return ONLY the JSON object. Start with { end with }."""


# ═══════════════════════════════════════════════════════════════════════════════
# EIS METADATA LOADING
# ═══════════════════════════════════════════════════════════════════════════════
def load_eis_metadata(gold_standard_path: Path) -> dict:
    """
    Load EIS-style metadata from a gold standard workbook, return dict keyed by procurement_id.
    Source sheets:
      - IUB_metadata (preferred)
      - population (fallback/backfill for IDs missing in IUB_metadata)
    """
    xls = pd.ExcelFile(gold_standard_path)
    frames = []
    if "IUB_metadata" in xls.sheet_names:
        frames.append(pd.read_excel(gold_standard_path, sheet_name="IUB_metadata"))
    if "population" in xls.sheet_names:
        frames.append(pd.read_excel(gold_standard_path, sheet_name="population"))
    if not frames:
        # Last resort: first sheet
        frames.append(pd.read_excel(gold_standard_path, sheet_name=0))

    # Prefer IUB_metadata values, then fill missing IDs from population.
    if len(frames) == 1:
        df = frames[0]
    else:
        df = pd.concat([frames[0], frames[1]], ignore_index=True)
    meta = {}
    for _, row in df.iterrows():
        pid = row.get("Iepirkuma_ID")
        if pd.isna(pid):
            continue
        pid = int(pid)
        if pid in meta:
            # Keep first occurrence (IUB_metadata preferred over population backfill)
            continue

        # Derive award_method_price_only from Uzvaretaja_izveles_metode
        method = str(row.get("Uzvaretaja_izveles_metode", ""))
        if "zemākās cenas" in method.lower() or "zemākās" in method.lower() or "tikai" in method.lower():
            award_method_price_only = 1
        else:
            award_method_price_only = 0

        has_lots = 1 if row.get("Ir_dalijums_dalas") == "Jā" or row.get("is_multi_lot") == True else 0

        pl = row.get("Planota_ligumcena", float("nan"))
        planota = pl if not pd.isna(pl) else None
        buyer_type = row.get("Pasutitaja_tips")
        if buyer_type is None or (isinstance(buyer_type, float) and pd.isna(buyer_type)):
            buyer_type = ""
        else:
            buyer_type = str(buyer_type)

        meta[pid] = {
            "procurement_id": pid,
            "procurement_title": str(row.get("Iepirkuma_nosaukums", "")),
            "buyer_name": str(row.get("Pasutitaja_nosaukums", "")),
            "buyer_type": buyer_type,
            "cpv_main": str(row.get("CPV_kods_galvenais_prieksmets", "")),
            "procedure_type": str(row.get("Proceduras_veids", "")),
            "award_method_price_only": award_method_price_only,
            "planota_ligumcena": planota,
            "framework_signal": bool(row.get("likely_framework", False)),
            "has_lots": has_lots,
        }
    return meta


def _discover_gold_standard_path(cwd: Path, explicit: str | None = None) -> Path | None:
    """
    Resolve a gold standard workbook path for EIS backfill.
    Priority:
      1) explicit --gold-standard
      2) common v12/v9/v8/v7 locations near repo root/current dir
    """
    if explicit:
        p = Path(explicit).resolve()
        return p if p.exists() else None

    candidates = [
        cwd.parent.parent / "gold_standard_v12.xlsx",
        cwd.parent.parent / "gold_standard_v9.xlsx",
        cwd.parent.parent / "gold_standard_v8.xlsx",
        cwd.parent.parent / "gold_standard_v7.xlsx",
        cwd.parent / "gold_standard_v12.xlsx",
        cwd.parent / "gold_standard_v9.xlsx",
        cwd.parent / "gold_standard_v8.xlsx",
        cwd.parent / "gold_standard_v7.xlsx",
        cwd / "gold_standard_v12.xlsx",
        cwd / "gold_standard_v9.xlsx",
        cwd / "gold_standard_v8.xlsx",
        cwd / "gold_standard_v7.xlsx",
    ]
    for p in candidates:
        if p.exists():
            return p
    return None


def _df_resolve_column(df: pd.DataFrame, *candidates: str) -> str | None:
    norm = {str(c).strip().lower().replace(" ", "_"): c for c in df.columns}
    for name in candidates:
        k = name.lower().replace(" ", "_")
        if k in norm:
            return norm[k]
    return None


def _cell_str(row: pd.Series, col: str | None, default: str = "") -> str:
    if col is None:
        return default
    v = row[col]
    if pd.isna(v):
        return default
    return str(v).strip()


def _cell_float_or_none(row: pd.Series, col: str | None):
    if col is None:
        return None
    v = row[col]
    if pd.isna(v):
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _parse_framework_signal(val) -> bool:
    if pd.isna(val):
        return False
    s = str(val).strip().lower()
    if s in ("1", "true", "yes", "jā", "ja", "t", "y", "x"):
        return True
    if s in ("0", "false", "no", "nē", "ne"):
        return False
    try:
        return float(s) != 0.0
    except (TypeError, ValueError):
        return s not in ("", "0", "false")


def _parse_has_lots_val(val) -> int:
    if pd.isna(val):
        return 0
    s = str(val).strip().lower()
    if s in ("1", "jā", "ja", "yes", "true", "y"):
        return 1
    if s in ("0", "nē", "ne", "no", "false", ""):
        return 0
    try:
        return 1 if int(float(s)) == 1 else 0
    except (TypeError, ValueError):
        return 0


def load_eis_slim(path: Path) -> dict:
    """
    Load slim EIS from CSV or XLSX (first sheet). Columns: procurement_id (or Iepirkuma_ID),
    optional buyer_name, buyer_type, cpv_main, procedure_type, procurement_title,
    award_method_price_only, planota_ligumcena, framework_signal, has_lots.
    Returns dict keyed by procurement_id, same structure as load_eis_metadata.
    """
    path = Path(path)
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path, encoding="utf-8-sig")
    else:
        df = pd.read_excel(path, sheet_name=0)
    df.columns = [str(c).strip() for c in df.columns]

    c_id = _df_resolve_column(df, "procurement_id", "iepirkuma_id", "tender_id")
    if c_id is None:
        raise ValueError("Slim EIS file must have procurement_id, Iepirkuma_ID, or tender_id")
    c_buyer = _df_resolve_column(df, "buyer_name", "pasutitaja_nosaukums")
    c_buyer_type = _df_resolve_column(df, "buyer_type", "pasutitaja_tips", "pircēja_tips")
    c_cpv = _df_resolve_column(df, "cpv_main", "cpv_kods_galvenais_prieksmets")
    c_proc = _df_resolve_column(df, "procedure_type", "proceduras_veids")
    c_title = _df_resolve_column(df, "procurement_title", "iepirkuma_nosaukums")
    c_ponly = _df_resolve_column(df, "award_method_price_only", "price_only")
    c_pl = _df_resolve_column(df, "planota_ligumcena", "planned_value")
    c_fw = _df_resolve_column(df, "framework_signal", "likely_framework")
    c_lots = _df_resolve_column(df, "has_lots", "ir_dalijums", "is_multi_lot")

    meta: dict = {}
    for _, row in df.iterrows():
        pid = row[c_id]
        if pd.isna(pid):
            continue
        pid = int(float(pid))
        ponly = row.get(c_ponly) if c_ponly else 1.0
        if pd.isna(ponly):
            award_method_price_only = 1
        else:
            try:
                award_method_price_only = int(float(ponly))
            except (TypeError, ValueError):
                award_method_price_only = 1
        hlv = _parse_has_lots_val(row[c_lots]) if c_lots is not None else 0
        fws = _parse_framework_signal(row[c_fw]) if c_fw is not None else False
        plv = _cell_float_or_none(row, c_pl)

        meta[pid] = {
            "procurement_id": pid,
            "procurement_title": _cell_str(row, c_title, ""),
            "buyer_name": _cell_str(row, c_buyer, ""),
            "buyer_type": _cell_str(row, c_buyer_type, ""),
            "cpv_main": _cell_str(row, c_cpv, ""),
            "procedure_type": _cell_str(row, c_proc, ""),
            "award_method_price_only": award_method_price_only,
            "planota_ligumcena": plv,
            "framework_signal": fws,
            "has_lots": hlv,
        }
    return meta


def load_bidder_rosters_from_gold(path: Path) -> dict[int, list[str]]:
    """
    Load mandatory per-tender bidder roster from gold workbook bid_level sheet.
    Returns {procurement_id: [company_name, ...]}.
    """
    if not path.exists():
        raise FileNotFoundError(f"Gold standard workbook not found: {path}")
    try:
        bid_df = pd.read_excel(path, sheet_name="bid_level", header=1)
    except Exception:
        bid_df = pd.read_excel(path, sheet_name="bid_level")
    c_pid = _df_resolve_column(bid_df, "procurement_id", "iepirkuma_id", "tender_id")
    c_name = _df_resolve_column(bid_df, "company_name", "uznemeja_nosaukums", "bidder_name")
    if c_pid is None or c_name is None:
        raise ValueError("Gold bid_level must contain procurement_id and company_name columns.")
    bid_df = bid_df[[c_pid, c_name]].copy()
    bid_df[c_pid] = pd.to_numeric(bid_df[c_pid], errors="coerce")
    bid_df = bid_df[bid_df[c_pid].notna()].copy()
    bid_df[c_pid] = bid_df[c_pid].astype(int)
    rosters: dict[int, list[str]] = {}
    for _, row in bid_df.iterrows():
        pid = int(row[c_pid])
        raw_name = str(row[c_name]).strip() if not pd.isna(row[c_name]) else ""
        if not raw_name:
            continue
        rosters.setdefault(pid, [])
        if raw_name not in rosters[pid]:
            rosters[pid].append(raw_name)
    return rosters


def format_eis_context(eis: dict, nolot_lean: bool = False) -> str:
    """Format EIS metadata as structured text for the user message."""
    lines = [
        "═══ EIS METADATA (confirmed ground truth — do not re-derive these) ═══",
        f"procurement_id: {eis['procurement_id']}",
        f"procurement_title: {eis.get('procurement_title', '')}",
        f"buyer_name: {eis.get('buyer_name', '')}",
    ]
    bt = eis.get("buyer_type", "")
    if str(bt).strip():
        lines.append(f"buyer_type: {bt}")
    fw_note = (
        "classifier signal — verify from lēmums / līgums (nolikums not in this document bundle)"
        if nolot_lean
        else "classifier signal — verify from nolikums"
    )
    lines.extend([
        f"cpv_main: {eis.get('cpv_main', '')}",
        f"procedure_type: {eis.get('procedure_type', '')}",
        f"award_method_price_only: {eis['award_method_price_only']}  (1=price-only, 0=MEAT signal from EIS)",
        f"planota_ligumcena: {eis.get('planota_ligumcena')}  (planned value from EIS — NOT the same as award_value)",
        f"framework_signal: {eis['framework_signal']}  ({fw_note})",
        f"has_lots: {eis['has_lots']}",
    ])
    if nolot_lean:
        lines.append(
            "Note: JSON tender_level.multi_winner_lot follows the extraction prompt (1 = multiple winners allowed on this lot). "
            "It is not required to match framework_signal above."
        )
    return "\n".join(lines)


# ═══════════════════════════════════════════════════════════════════════════════
# API CALL
# ═══════════════════════════════════════════════════════════════════════════════
_last_call_time = 0.0


def load_system_prompt_file(path: Path) -> str:
    """Read system prompt from UTF-8 markdown/text file (e.g. nolot_nomeat spec)."""
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"System prompt file not found: {p}")
    return p.read_text(encoding="utf-8")


def call_extraction_api_anthropic(
    documents: list[dict],
    eis_metadata: dict,
    procurement_id: int,
    client: anthropic.Anthropic,
    system_prompt: str,
    model_name: str,
    nolot_mode: bool = False,
    nolot_lean: bool = False,
) -> dict:
    """
    Send documents + EIS context to Anthropic, return parsed JSON.
    Returns {"result": dict|None, "error": str|None, "response_ms": int, "raw": str}
    """
    global _last_call_time
    start = time.time()

    # Rate limit
    elapsed = time.time() - _last_call_time
    wait = MIN_SECONDS_BETWEEN_CALLS - elapsed
    if wait > 0:
        time.sleep(wait)
    _last_call_time = time.time()

    # Build content
    content = []

    # 1. EIS metadata context
    eis_text = format_eis_context(eis_metadata, nolot_lean=nolot_lean)
    content.append({"type": "text", "text": eis_text})

    # 2. Document content blocks
    doc_blocks = build_content_blocks(documents)
    content.extend(serialize_for_anthropic(doc_blocks))

    # 3. Extraction instruction
    source_docs = "; ".join(d["filename"] for d in documents)
    if nolot_mode:
        if nolot_lean:
            instruction = f"""Extract tender-level and bid-level variables for procurement_id {procurement_id} only.

This variant: single lot — tender_level is ONE JSON object (not an array). Use lot_id = {procurement_id}_L1, lot_nr = 1 on tender_level and each bid_level row.
The document bundle intentionally excludes nolikums; use EIS award_method_price_only and the attached lēmums / līgums / opening protocols only.
Set evaluation_score_price and evaluation_score_quality to the string "NA" for every bid in bid_level (downstream Excel compatibility).

Source documents used: {source_docs}

Return ONLY valid JSON as in Section 6 of your system instructions. Start with {{ end with }}.
Set source_document to the actual filenames provided.
Do not include bidder_origin or bidder_is_latvian (not used in this variant).

Secondary bidder extraction hints:
- If documents mention apakšuzņēmējs / paļaujas uz citu personu kapacitāti / nodrošina speciālists, extract legal names into secondary_bidders.
- Consortium partners remain in company_name (semicolon-separated) and must NOT be duplicated in secondary_bidders.
- If subcontractor evidence exists but names are ambiguous, keep secondary_bidders null and add a flag."""
        else:
            instruction = f"""Extract tender-level and bid-level variables for procurement_id {procurement_id} only.

This variant: single lot — tender_level is ONE JSON object (not an array). Use lot_id = {procurement_id}_L1, lot_nr = 1.
Set evaluation_score_price and evaluation_score_quality to the string "NA" for every bid in bid_level.
Include price_weight and quality_weight in tender_level (typically 100 and 0 for price-only; adjust only if the nolikums encodes a different rule per your instructions).

Source documents used: {source_docs}

Return ONLY valid JSON as in Section 8 of your system instructions. Start with {{ end with }}.
Set source_document to the actual filenames provided.
Populate bidder_origin for every bid (SIA/AS/IK companies = LV).

Secondary bidder extraction hints:
- If documents mention apakšuzņēmējs / paļaujas uz citu personu kapacitāti / nodrošina speciālists, extract legal names into secondary_bidders.
- Consortium partners remain in company_name (semicolon-separated) and must NOT be duplicated in secondary_bidders.
- If subcontractor evidence exists but names are ambiguous, keep secondary_bidders null and add a flag."""
    else:
        instruction = f"""Extract ALL tender-level and bid-level variables from the documents above for procurement_id {procurement_id}.

Source documents used: {source_docs}

Return ONLY valid JSON matching the output schema. Start with {{ end with }}.
Apply winner identification rules in order (RULE 1 → RULE 8).
Set source_document to the actual filenames provided.
For lot_id use: {procurement_id}_L1 (or _L1, _L2 etc. for multi-lot).
Populate bidder_origin for every bid (SIA/AS/IK companies = LV)."""

    content.append({"type": "text", "text": instruction})

    # Check if we have any document content (not just EIS + instruction)
    if len(doc_blocks) == 0:
        elapsed_ms = int((time.time() - start) * 1000)
        return {"result": None, "error": "no_readable_documents", "response_ms": elapsed_ms, "raw": ""}

    def _retryable_request_error(exc: BaseException, attempt_idx: int, max_tries: int) -> bool:
        if attempt_idx >= max_tries - 1:
            return False
        if isinstance(exc, anthropic.APIStatusError):
            code = getattr(exc, "status_code", 0) or 0
            return code in (500, 502, 503, 504, 529)
        if isinstance(exc, anthropic.APIConnectionError):
            return True
        low = str(exc).lower()
        return any(s in low for s in ("502", "bad gateway", "503", "504", "529", "connection"))

    def _do_create(msgs: list):
        n_tries, max_tries = 0, 4
        while True:
            try:
                return client.messages.create(
                    model=model_name,
                    max_tokens=MAX_OUTPUT_TOKENS,
                    system=system_prompt,
                    messages=[{"role": "user", "content": msgs}],
                )
            except anthropic.AuthenticationError:
                raise
            except anthropic.RateLimitError:
                print(f"    [WARN] Rate limit — waiting 60s...")
                time.sleep(60)
                _last_call_time = 0
                continue
            except Exception as ex:
                if _retryable_request_error(ex, n_tries, max_tries):
                    w = min(45, 5 * (2 ** n_tries))
                    print(f"    [WARN] API request failed ({ex!s:.200s}) — retry in {w}s")
                    time.sleep(w)
                    n_tries += 1
                    if n_tries >= max_tries:
                        raise
                    continue
                raise

    try:
        response = _do_create(content)
        raw = response.content[0].text.strip()

        # Strip markdown fences if present
        if raw.startswith("```"):
            raw = raw.split("\n", 1)[1].rsplit("```", 1)[0].strip()

        result = json.loads(raw)
        elapsed_ms = int((time.time() - start) * 1000)
        return {"result": result, "error": None, "response_ms": elapsed_ms, "raw": raw}

    except json.JSONDecodeError as e:
        # Retry once with repair instruction
        print(f"    [WARN] JSON parse error ({e}), retrying...")
        try:
            elapsed2 = time.time() - _last_call_time
            if MIN_SECONDS_BETWEEN_CALLS - elapsed2 > 0:
                time.sleep(MIN_SECONDS_BETWEEN_CALLS - elapsed2)
            _last_call_time = time.time()

            retry_content = list(content)  # copy
            retry_content[-1] = {"type": "text", "text": instruction +
                "\n\nIMPORTANT: Return ONLY valid JSON. No markdown fences, no explanation. Start with { end with }."}

            retry_response = _do_create(retry_content)
            raw2 = retry_response.content[0].text.strip()
            if raw2.startswith("```"):
                raw2 = raw2.split("\n", 1)[1].rsplit("```", 1)[0].strip()
            result = json.loads(raw2)
            elapsed_ms = int((time.time() - start) * 1000)
            return {"result": result, "error": None, "response_ms": elapsed_ms, "raw": raw2}
        except Exception as e2:
            elapsed_ms = int((time.time() - start) * 1000)
            return {"result": None, "error": f"json_error_after_retry: {e2}", "response_ms": elapsed_ms, "raw": ""}

    except anthropic.RateLimitError:
        print(f"    [WARN] Rate limit — waiting 60s...")
        time.sleep(60)
        _last_call_time = 0
        return call_extraction_api_anthropic(
            documents, eis_metadata, procurement_id, client, system_prompt, model_name,
            nolot_mode=nolot_mode, nolot_lean=nolot_lean,
        )

    except (anthropic.AuthenticationError, anthropic.APIStatusError):
        raise  # main loop

    except Exception as e:
        elapsed_ms = int((time.time() - start) * 1000)
        return {"result": None, "error": f"api_error: {e}", "response_ms": elapsed_ms, "raw": ""}


def call_extraction_api_openai(
    documents: list[dict],
    eis_metadata: dict,
    procurement_id: int,
    client: OpenAI,
    system_prompt: str,
    model_name: str,
    nolot_mode: bool = False,
    openai_multimodal: bool = False,
    nolot_lean: bool = False,
    bidder_roster: list[str] | None = None,
) -> dict:
    """
    Send documents + EIS context to OpenAI Chat Completions, return parsed JSON.
    """
    global _last_call_time
    start = time.time()

    elapsed = time.time() - _last_call_time
    wait = MIN_SECONDS_BETWEEN_CALLS - elapsed
    if wait > 0:
        time.sleep(wait)
    _last_call_time = time.time()

    content = []
    eis_text = format_eis_context(eis_metadata, nolot_lean=nolot_lean)
    content.append({"type": "text", "text": eis_text})
    doc_blocks = build_content_blocks(documents)
    content.extend(doc_blocks)

    source_docs = "; ".join(d["filename"] for d in documents)
    if nolot_mode:
        if nolot_lean:
            roster_block = ""
            if bidder_roster:
                roster_lines = "\n".join(f"- {name}" for name in bidder_roster)
                roster_block = (
                    "\nAuthoritative bidder roster from GD bid_level (mandatory, do not add/remove rows):\n"
                    f"{roster_lines}\n"
                )
            instruction = f"""Extract tender-level and bid-level variables for procurement_id {procurement_id} only.

This variant: single lot — tender_level is ONE JSON object (not an array). Use lot_id = {procurement_id}_L1, lot_nr = 1 on tender_level and each bid_level row.
The document bundle intentionally excludes nolikums; use EIS award_method_price_only and the attached lēmums / līgums / opening protocols only.
Set evaluation_score_price and evaluation_score_quality to the string "NA" for every bid in bid_level (downstream Excel compatibility).

Source documents used: {source_docs}
{roster_block}

Return ONLY valid JSON as in Section 6 of your system instructions. Start with {{ end with }}.
Set source_document to the actual filenames provided.
Do not include bidder_origin or bidder_is_latvian (not used in this variant).
For each bidder in the GD roster, output exactly one bid_level row with company_name preserved from the roster.
Prioritize extracting only: bid_status, disqualification_reason, secondary_bidders.
All other bid fields may be null or \"NA\" if unknown.

Use this bundled two-step method internally (single API response):
A) Evidence micro-task: for each GD bidder, locate exact decision/report snippets indicating winner/loser/disqualification/withdrawal and nearby subcontractor/capacity-use mentions.
B) Classification micro-task: map those snippets to final bid_status and secondary_bidders using deterministic legal cues (decision/report has priority over opening protocol; contract only tie-breaks ambiguity).

Secondary bidder extraction hints:
- If documents mention apakšuzņēmējs / paļaujas uz citu personu kapacitāti / nodrošina speciālists, extract legal names into secondary_bidders.
- Consortium partners remain in company_name (semicolon-separated) and must NOT be duplicated in secondary_bidders.
- If subcontractor evidence exists but names are ambiguous, keep secondary_bidders null and add a flag."""
        else:
            instruction = f"""Extract tender-level and bid-level variables for procurement_id {procurement_id} only.

This variant: single lot — tender_level is ONE JSON object (not an array). Use lot_id = {procurement_id}_L1, lot_nr = 1.
Set evaluation_score_price and evaluation_score_quality to the string "NA" for every bid in bid_level.
Include price_weight and quality_weight in tender_level (typically 100 and 0 for price-only; adjust only if the nolikums encodes a different rule per your instructions).

Source documents used: {source_docs}

Return ONLY valid JSON as in Section 8 of your system instructions. Start with {{ end with }}.
Set source_document to the actual filenames provided.
Populate bidder_origin for every bid (SIA/AS/IK companies = LV).
Secondary bidder extraction hints:
- If documents mention apakšuzņēmējs / paļaujas uz citu personu kapacitāti / nodrošina speciālists, extract legal names into secondary_bidders.
- Consortium partners remain in company_name (semicolon-separated) and must NOT be duplicated in secondary_bidders.
- If subcontractor evidence exists but names are ambiguous, keep secondary_bidders null and add a flag."""
    else:
        instruction = f"""Extract ALL tender-level and bid-level variables from the documents above for procurement_id {procurement_id}.

Source documents used: {source_docs}

Return ONLY valid JSON matching the output schema. Start with {{ end with }}.
Set source_document to the actual filenames provided.
For lot_id use: {procurement_id}_L1 (or _L1, _L2 etc. for multi-lot).
Populate bidder_origin for every bid (SIA/AS/IK companies = LV)."""
    content.append({"type": "text", "text": instruction})

    openai_parts = serialize_for_openai(content, openai_multimodal=openai_multimodal)
    openai_content_mode = "multimodal" if any(p.get("type") == "image_url" for p in openai_parts) else "text_only"
    if not openai_parts:
        elapsed_ms = int((time.time() - start) * 1000)
        return {"result": None, "error": "no_readable_documents", "response_ms": elapsed_ms, "raw": ""}

    from openai import APIConnectionError as OAIConnectionError, RateLimitError as OAIRateLimitError, APIStatusError as OAIStatusError, AuthenticationError as OAIAuthError

    def _retryable_request_error(exc: BaseException, attempt_idx: int, max_tries: int) -> bool:
        if attempt_idx >= max_tries - 1:
            return False
        if isinstance(exc, OAIStatusError):
            code = getattr(exc, "status_code", 0) or 0
            return code in (429, 500, 502, 503, 504, 529)
        if isinstance(exc, OAIConnectionError):
            return True
        low = str(exc).lower()
        return any(s in low for s in ("429", "502", "bad gateway", "503", "504", "529", "connection", "timeout"))

    def _do_create():
        n_tries, max_tries = 0, 4
        token_param = "max_completion_tokens" if str(model_name).startswith("gpt-5") else "max_tokens"
        while True:
            try:
                kwargs = {
                    "model": model_name,
                    token_param: MAX_OUTPUT_TOKENS,
                    "temperature": 0,
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": openai_parts},
                    ],
                }
                return client.chat.completions.create(
                    **kwargs
                )
            except OAIAuthError:
                raise
            except OAIRateLimitError:
                print("    [WARN] OpenAI rate limit — waiting 60s...")
                time.sleep(60)
                continue
            except Exception as ex:
                if _retryable_request_error(ex, n_tries, max_tries):
                    w = min(45, 5 * (2 ** n_tries))
                    print(f"    [WARN] OpenAI request failed ({ex!s:.200s}) — retry in {w}s")
                    time.sleep(w)
                    n_tries += 1
                    if n_tries >= max_tries:
                        raise
                    continue
                raise

    try:
        response = _do_create()
        raw = (response.choices[0].message.content or "").strip()
        if raw.startswith("```"):
            raw = raw.split("\n", 1)[1].rsplit("```", 1)[0].strip()
        result = json.loads(raw)
        elapsed_ms = int((time.time() - start) * 1000)
        usage = getattr(response, "usage", None)
        prompt_tokens = int(getattr(usage, "prompt_tokens", 0) or 0) if usage is not None else 0
        completion_tokens = int(getattr(usage, "completion_tokens", 0) or 0) if usage is not None else 0
        total_tokens = int(getattr(usage, "total_tokens", prompt_tokens + completion_tokens) or (prompt_tokens + completion_tokens))
        return {
            "result": result, "error": None, "response_ms": elapsed_ms, "raw": raw, "content_mode": openai_content_mode,
            "prompt_tokens": prompt_tokens, "completion_tokens": completion_tokens, "total_tokens": total_tokens,
        }
    except json.JSONDecodeError as e:
        print(f"    [WARN] JSON parse error ({e}), retrying...")
        try:
            repair_parts = list(openai_parts)
            repair_parts.append({"type": "text", "text": "IMPORTANT: Return ONLY valid JSON. No markdown fences, no explanation. Start with { end with }."})
            token_param2 = "max_completion_tokens" if str(model_name).startswith("gpt-5") else "max_tokens"
            kwargs2 = {
                "model": model_name,
                token_param2: MAX_OUTPUT_TOKENS,
                "temperature": 0,
                "messages": [
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": repair_parts},
                ],
            }
            response2 = client.chat.completions.create(
                **kwargs2
            )
            raw2 = (response2.choices[0].message.content or "").strip()
            if raw2.startswith("```"):
                raw2 = raw2.split("\n", 1)[1].rsplit("```", 1)[0].strip()
            result = json.loads(raw2)
            elapsed_ms = int((time.time() - start) * 1000)
            usage2 = getattr(response2, "usage", None)
            prompt_tokens2 = int(getattr(usage2, "prompt_tokens", 0) or 0) if usage2 is not None else 0
            completion_tokens2 = int(getattr(usage2, "completion_tokens", 0) or 0) if usage2 is not None else 0
            total_tokens2 = int(getattr(usage2, "total_tokens", prompt_tokens2 + completion_tokens2) or (prompt_tokens2 + completion_tokens2))
            return {
                "result": result, "error": None, "response_ms": elapsed_ms, "raw": raw2, "content_mode": openai_content_mode,
                "prompt_tokens": prompt_tokens2, "completion_tokens": completion_tokens2, "total_tokens": total_tokens2,
            }
        except Exception as e2:
            elapsed_ms = int((time.time() - start) * 1000)
            return {"result": None, "error": f"json_error_after_retry: {e2}", "response_ms": elapsed_ms, "raw": "", "content_mode": openai_content_mode}
    except Exception as e:
        elapsed_ms = int((time.time() - start) * 1000)
        return {"result": None, "error": f"api_error: {e}", "response_ms": elapsed_ms, "raw": "", "content_mode": openai_content_mode}


def call_extraction_api_gemini(
    documents: list[dict],
    eis_metadata: dict,
    procurement_id: int,
    system_prompt: str,
    model_name: str,
    nolot_mode: bool = False,
    nolot_lean: bool = False,
    bidder_roster: list[str] | None = None,
) -> dict:
    """Send documents + EIS context to Gemini generateContent API."""
    start = time.time()
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        elapsed_ms = int((time.time() - start) * 1000)
        return {"result": None, "error": "missing_gemini_api_key", "response_ms": elapsed_ms, "raw": "", "content_mode": "text_only"}

    content = []
    eis_text = format_eis_context(eis_metadata, nolot_lean=nolot_lean)
    content.append({"type": "text", "text": eis_text})
    content.extend(build_content_blocks(documents))
    source_docs = "; ".join(d["filename"] for d in documents)
    roster_block = ""
    if bidder_roster:
        roster_block = "\n".join(f"- {name}" for name in bidder_roster)

    instruction = f"""Extract tender-level and bid-level variables for procurement_id {procurement_id} only.
Source documents used: {source_docs}
Authoritative bidder roster from GD bid_level (mandatory, do not add/remove rows):
{roster_block}
Return ONLY valid JSON as instructed by system prompt. Start with {{ end with }}.
Prioritize extracting only: bid_status, disqualification_reason, secondary_bidders."""
    content.append({"type": "text", "text": instruction})

    chunks: list[str] = [f"SYSTEM INSTRUCTIONS:\n{system_prompt}\n"]
    for b in content:
        if b.get("type") == "text":
            chunks.append(str(b.get("text", "")))
        elif b.get("type") == "document":
            src = b.get("source", {})
            if src.get("media_type") == "application/pdf":
                txt = _pdf_b64_to_text(src.get("data", ""))
                if txt:
                    chunks.append(f"[PDF_TEXT_EXTRACT]\n{txt}")
        elif b.get("type") == "image":
            chunks.append("[SCANNED_PAGE_IMAGE_OMITTED_IN_GEMINI_TEXT_MODE]")
    full_text = "\n\n".join(chunks)

    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent?key={api_key}"
    payload = {
        "contents": [{"parts": [{"text": full_text}]}],
        "generationConfig": {"temperature": 0},
    }
    try:
        resp = requests.post(url, headers={"Content-Type": "application/json"}, json=payload, timeout=180)
        data = resp.json()
        if resp.status_code != 200:
            elapsed_ms = int((time.time() - start) * 1000)
            return {"result": None, "error": f"api_error: {data}", "response_ms": elapsed_ms, "raw": "", "content_mode": "text_only"}
        raw = (
            data.get("candidates", [{}])[0]
            .get("content", {})
            .get("parts", [{}])[0]
            .get("text", "")
            .strip()
        )
        if raw.startswith("```"):
            raw = raw.split("\n", 1)[1].rsplit("```", 1)[0].strip()
        result = json.loads(raw)
        usage = data.get("usageMetadata", {})
        prompt_tokens = int(usage.get("promptTokenCount", 0) or 0)
        completion_tokens = int(usage.get("candidatesTokenCount", 0) or 0)
        total_tokens = int(usage.get("totalTokenCount", prompt_tokens + completion_tokens) or (prompt_tokens + completion_tokens))
        elapsed_ms = int((time.time() - start) * 1000)
        return {
            "result": result, "error": None, "response_ms": elapsed_ms, "raw": raw, "content_mode": "text_only",
            "prompt_tokens": prompt_tokens, "completion_tokens": completion_tokens, "total_tokens": total_tokens,
        }
    except Exception as e:
        elapsed_ms = int((time.time() - start) * 1000)
        return {"result": None, "error": f"api_error: {e}", "response_ms": elapsed_ms, "raw": "", "content_mode": "text_only"}


def call_extraction_api_provider(
    provider: str,
    documents: list[dict],
    eis_metadata: dict,
    procurement_id: int,
    client,
    system_prompt: str,
    model_name: str,
    nolot_mode: bool = False,
    openai_multimodal: bool = False,
    nolot_lean: bool = False,
    bidder_roster: list[str] | None = None,
) -> dict:
    """Provider-neutral extraction call entrypoint."""
    if provider == "openai":
        return call_extraction_api_openai(
            documents, eis_metadata, procurement_id, client, system_prompt, model_name,
            nolot_mode=nolot_mode, openai_multimodal=openai_multimodal, nolot_lean=nolot_lean, bidder_roster=bidder_roster,
        )
    if provider == "gemini":
        return call_extraction_api_gemini(
            documents, eis_metadata, procurement_id, system_prompt, model_name,
            nolot_mode=nolot_mode, nolot_lean=nolot_lean, bidder_roster=bidder_roster,
        )
    return call_extraction_api_anthropic(
            documents, eis_metadata, procurement_id, client, system_prompt, model_name,
            nolot_mode=nolot_mode, nolot_lean=nolot_lean,
        )


# ═══════════════════════════════════════════════════════════════════════════════
# OUTPUT WRITING
# ═══════════════════════════════════════════════════════════════════════════════
TENDER_LEVEL_COLS = [
    "procurement_id", "lot_id", "lot_nr", "cpv_main",
    "award_value_type", "pricing_structure", "award_method_type",
    "price_weight", "quality_weight", "ex_ante_deliverable_required",
    "multi_winner_lot", "max_winners", "award_value", "bid_ceiling_value",
    "bidder_count", "source_document", "coding_note",
]

BID_LEVEL_COLS = [
    "procurement_id", "lot_id", "company_name", "secondary_bidders",
    "bidder_origin", "bid_amount", "bid_status",
    "evaluation_score_price", "evaluation_score_quality",
    "disqualification_reason", "source_document", "coding_note",
]

FLAGS_COLS = [
    "procurement_id", "lot_id", "field_name", "issue", "recommended_action",
]

DOCUMENT_COVERAGE_COLS = [
    "procurement_id", "lot_id",
    "has_nolikums", "has_decision_or_report", "has_contract",
    "has_opening_protocol_or_bid_table", "missing_critical_documents",
]


def write_output(tender_rows: list[dict], bid_rows: list[dict],
                 flag_rows: list[dict], coverage_rows: list[dict], output_path: Path):
    """Write extraction results to Excel with tender, bid, flags, coverage sheets."""
    tl_df = pd.DataFrame(tender_rows)
    bl_df = pd.DataFrame(bid_rows)
    fl_df = pd.DataFrame(flag_rows)
    dc_df = pd.DataFrame(coverage_rows)

    # Ensure column order
    for col in TENDER_LEVEL_COLS:
        if col not in tl_df.columns:
            tl_df[col] = None
    tl_df = tl_df[[c for c in TENDER_LEVEL_COLS if c in tl_df.columns]]

    for col in BID_LEVEL_COLS:
        if col not in bl_df.columns:
            bl_df[col] = None
    bl_df = bl_df[[c for c in BID_LEVEL_COLS if c in bl_df.columns]]

    for col in FLAGS_COLS:
        if col not in fl_df.columns:
            fl_df[col] = None
    fl_df = fl_df[[c for c in FLAGS_COLS if c in fl_df.columns]]

    for col in DOCUMENT_COVERAGE_COLS:
        if col not in dc_df.columns:
            dc_df[col] = None
    dc_df = dc_df[[c for c in DOCUMENT_COVERAGE_COLS if c in dc_df.columns]]

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            tl_df.to_excel(writer, sheet_name="tender_level", index=False)
            bl_df.to_excel(writer, sheet_name="bid_level", index=False)
            fl_df.to_excel(writer, sheet_name="flags", index=False)
            dc_df.to_excel(writer, sheet_name="document_coverage", index=False)
        print(f"\n[OK] Output: {output_path}")
        print(f"     tender_level: {len(tl_df)} rows | bid_level: {len(bl_df)} rows | flags: {len(fl_df)} rows | document_coverage: {len(dc_df)} rows")
    except PermissionError:
        fallback = output_path.parent / f"extraction_v4_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        with pd.ExcelWriter(fallback, engine="openpyxl") as writer:
            tl_df.to_excel(writer, sheet_name="tender_level", index=False)
            bl_df.to_excel(writer, sheet_name="bid_level", index=False)
            fl_df.to_excel(writer, sheet_name="flags", index=False)
            dc_df.to_excel(writer, sheet_name="document_coverage", index=False)
        print(f"\n[OK] Output (fallback): {fallback}")


def _tender_multi_winner_lot_from_json(tl_item: dict):
    """
    tender_level.multi_winner_lot in JSON; accept legacy key framework_agreement.
    0/1 or null.
    """
    v = tl_item.get("multi_winner_lot")
    if v is not None and str(v).strip() != "":
        return v
    v = tl_item.get("framework_agreement")
    if v is not None and str(v).strip() != "":
        return v
    return None


def process_api_result(
    result: dict,
    procurement_id: int,
    eis_metadata: dict,
    source_filenames: list[str],
    nolot_mode: bool = False,
    nolot_lean: bool = False,
    bidder_roster: list[str] | None = None,
) -> tuple:
    """
    Convert API JSON into (tender_rows, bid_rows, flag_rows, coverage_rows) lists of dicts.
    In nolot_mode, default price_weight/quality_weight to 100/0 and bid NA scores to "NA".
    When nolot_lean, omit ex_ante_deliverable_required and bidder_origin (set null in output rows).
    """
    tender_rows = []
    bid_rows = []
    flag_rows = []
    coverage_rows = []

    if result is None:
        return tender_rows, bid_rows, flag_rows, coverage_rows

    # Handle tender_level — could be a dict (single lot) or list (multi-lot)
    tl = result.get("tender_level", {})
    if isinstance(tl, dict):
        tl_list = [tl]
    elif isinstance(tl, list):
        tl_list = tl
    else:
        tl_list = []

    for tl_item in tl_list:
        pw = tl_item.get("price_weight")
        qw = tl_item.get("quality_weight")
        if nolot_mode:
            if pw is None:
                pw = 100
            if qw is None:
                qw = 0
        row = {
            "procurement_id": procurement_id,
            "lot_id": tl_item.get("lot_id", f"{procurement_id}_L1"),
            "lot_nr": tl_item.get("lot_nr", 1),
            "cpv_main": tl_item.get("cpv_main", eis_metadata.get("cpv_main", "")),
            "award_value_type": tl_item.get("award_value_type"),
            "pricing_structure": tl_item.get("pricing_structure"),
            "award_method_type": tl_item.get("award_method_type"),
            "price_weight": pw,
            "quality_weight": qw,
            "ex_ante_deliverable_required": None if nolot_lean else tl_item.get("ex_ante_deliverable_required"),
            "multi_winner_lot": _tender_multi_winner_lot_from_json(tl_item),
            "max_winners": tl_item.get("max_winners"),
            "award_value": tl_item.get("award_value"),
            "bid_ceiling_value": tl_item.get("bid_ceiling_value"),
            "bidder_count": tl_item.get("bidder_count"),
            "source_document": tl_item.get("source_document", "; ".join(source_filenames)),
            "coding_note": tl_item.get("coding_note"),
        }
        tender_rows.append(row)

    # Optional document coverage block (v4 prompt)
    dc = result.get("document_coverage", {})
    if isinstance(dc, dict) and dc:
        missing = dc.get("missing_critical_documents", [])
        if isinstance(missing, list):
            missing = "; ".join(str(x) for x in missing)
        hop = dc.get("has_opening_protocol_or_bid_table")
        if hop is None:
            hop = dc.get("has_opening_protocol")
        coverage_rows.append({
            "procurement_id": procurement_id,
            "lot_id": tender_rows[0]["lot_id"] if tender_rows else f"{procurement_id}_L1",
            "has_nolikums": dc.get("has_nolikums"),
            "has_decision_or_report": dc.get("has_decision_or_report"),
            "has_contract": dc.get("has_contract"),
            "has_opening_protocol_or_bid_table": hop,
            "missing_critical_documents": missing,
        })

    # Handle bid_level
    bids = result.get("bid_level", [])
    if isinstance(bids, dict):
        bids = [bids]

    if bidder_roster:
        roster_set = set(bidder_roster)
        bids = [b for b in bids if str(b.get("company_name", "")).strip() in roster_set]
        existing = {str(b.get("company_name", "")).strip() for b in bids}
        for cname in bidder_roster:
            if cname not in existing:
                bids.append({
                    "company_name": cname,
                    "bid_status": "UNKNOWN",
                    "disqualification_reason": "NA",
                    "secondary_bidders": None,
                    "bid_amount": None,
                    "evaluation_score_price": "NA",
                    "evaluation_score_quality": "NA",
                })

    for bid in bids:
        esp = bid.get("evaluation_score_price")
        esq = bid.get("evaluation_score_quality")
        if nolot_mode:
            if esp is None:
                esp = "NA"
            if esq is None:
                esq = "NA"
        if nolot_lean:
            origin = None
        else:
            origin = bid.get("bidder_origin")
            if (origin is None or str(origin).strip() == "") and nolot_mode:
                bil = bid.get("bidder_is_latvian")
                s = str(bil).strip().upper() if bil is not None else ""
                if s in ("1", "TRUE"):
                    origin = "LV"
                elif s in ("0", "FALSE"):
                    origin = "NON_LV"
                elif s == "UNKNOWN" or bil is None:
                    origin = "UNKNOWN"
            if origin is None or str(origin).strip() == "":
                origin = "LV"
        row = {
            "procurement_id": procurement_id,
            "lot_id": bid.get("lot_id", tender_rows[0]["lot_id"] if tender_rows else f"{procurement_id}_L1"),
            "company_name": bid.get("company_name", ""),
            "secondary_bidders": bid.get("secondary_bidders"),
            "bidder_origin": origin,
            "bid_amount": bid.get("bid_amount"),
            "bid_status": bid.get("bid_status", "UNKNOWN"),
            "evaluation_score_price": esp,
            "evaluation_score_quality": esq,
            "disqualification_reason": bid.get("disqualification_reason"),
            "source_document": bid.get("source_document", "; ".join(source_filenames)),
            "coding_note": bid.get("coding_note"),
        }
        bid_rows.append(row)

    # Handle flags
    flags = result.get("flags", [])
    if isinstance(flags, dict):
        flags = [flags]
    if not isinstance(flags, list):
        flags = []
    for flag in flags:
        if not isinstance(flag, dict):
            continue
        row = {
            "procurement_id": procurement_id,
            "lot_id": flag.get("lot_id", tender_rows[0]["lot_id"] if tender_rows else f"{procurement_id}_L1"),
            "field_name": flag.get("field_name", ""),
            "issue": flag.get("issue", ""),
            "recommended_action": flag.get("recommended_action", ""),
        }
        flag_rows.append(row)

    return tender_rows, bid_rows, flag_rows, coverage_rows


def _to_float_or_none(v):
    try:
        if v is None:
            return None
        s = str(v).strip().replace(" ", "").replace(",", ".")
        if s == "" or s.lower() in ("na", "null", "none"):
            return None
        return float(s)
    except Exception:
        return None


def _extract_pdf_text_quick(pdf_path: Path) -> str:
    try:
        from pdfminer.high_level import extract_text
        t = extract_text(str(pdf_path)) or ""
        return t[:120000]
    except Exception:
        return ""


def _build_document_corpus(documents: list[dict]) -> str:
    """Best-effort text corpus from selected documents for anti-hallucination checks."""
    chunks = []
    for d in documents:
        try:
            p = d.get("filepath")
            ftype = d.get("file_type", "")
            if not p:
                continue
            if ftype in ("docx", "doc"):
                txt = extract_docx_text(Path(p))
                if txt:
                    chunks.append(txt[:50000])
            elif ftype == "pdf":
                txt = _extract_pdf_text_quick(Path(p))
                if txt:
                    chunks.append(txt[:50000])
        except Exception:
            continue
    return _normalise("\n".join(chunks))


def _build_document_corpus_raw(documents: list[dict]) -> str:
    """Best-effort raw text corpus for proximity heuristics."""
    chunks = []
    for d in documents:
        try:
            p = d.get("filepath")
            ftype = d.get("file_type", "")
            if not p:
                continue
            if ftype in ("docx", "doc"):
                txt = extract_docx_text(Path(p))
                if txt:
                    chunks.append(txt[:50000])
            elif ftype == "pdf":
                txt = _extract_pdf_text_quick(Path(p))
                if txt:
                    chunks.append(txt[:50000])
        except Exception:
            continue
    return "\n".join(chunks)


def _name_evidenced_in_corpus(company_name: str, corpus_norm: str) -> bool:
    if not company_name or not corpus_norm:
        return False
    n = _normalise(company_name)
    if n in corpus_norm:
        return True
    tokens = [t for t in re.split(r"\s+", n) if len(t) >= 4 and t not in {"sia", "as", "vas", "ik", "oy", "ou", "uab"}]
    if not tokens:
        return False
    hits = sum(1 for t in tokens if t in corpus_norm)
    return hits >= 2 or (hits >= 1 and len(tokens) == 1)


def _extract_secondary_candidates_near_primary(
    corpus_raw: str,
    primary_company: str,
    known_primary_names: set[str],
) -> list[str]:
    """
    Heuristic: secondary bidder is usually named near primary bidder in legal text blocks.
    """
    if not corpus_raw or not primary_company:
        return []
    lines = corpus_raw.splitlines()
    primary_norm = _normalise(primary_company)
    cue_terms = ("apakšuzņēm", "paļaujas uz", "kapacit", "nodrošina speciālist", "third party")
    legal_name_re = re.compile(
        r"\b(?:SIA|AS|PSIA|IK|ZS|Biedrība|UAB|OÜ|GmbH)\s+[\"“”„«»A-Za-zĀ-ž0-9\.\- _]+",
        flags=re.IGNORECASE,
    )
    out: list[str] = []
    for idx, line in enumerate(lines):
        ln = _normalise(line)
        if primary_norm not in ln:
            continue
        window = "\n".join(lines[max(0, idx - 2): min(len(lines), idx + 3)])
        wnorm = _normalise(window)
        if not any(t in wnorm for t in cue_terms):
            continue
        for m in legal_name_re.findall(window):
            cand = str(m).strip().strip(";,.")
            if not cand:
                continue
            if _normalise(cand) == primary_norm:
                continue
            if any(_normalise(cand) == _normalise(p) for p in known_primary_names):
                continue
            if cand not in out:
                out.append(cand)
    return out


def _normalize_extraction_result(
    result: dict,
    documents: list[dict],
    eis_metadata: dict,
    procurement_id: int,
    nolot_mode: bool = False,
    nolot_lean: bool = False,
    bidder_roster: list[str] | None = None,
) -> tuple[dict, list[dict]]:
    """
    Deterministic post-LLM normalization for high-risk fields.
    Returns (normalized_result, override_events).
    """
    if not result:
        return result, []

    overrides: list[dict] = []
    source_text = " ".join(
        _normalise(d.get("filename", "")) for d in documents
    )
    corpus_norm = _build_document_corpus(documents)

    tl = result.get("tender_level", {})
    tl_item = tl[0] if isinstance(tl, list) and tl else (tl if isinstance(tl, dict) else {})
    bids = result.get("bid_level", [])
    if isinstance(bids, dict):
        bids = [bids]
    flags = result.get("flags", [])
    if isinstance(flags, dict):
        flags = [flags]
    corpus_raw = _build_document_corpus_raw(documents)
    has_decision_doc = any((d.get("doc_category") == "lemums") for d in documents)
    has_contract_doc = any((d.get("doc_category") == "ligums") for d in documents)

    if bidder_roster:
        assigned: set[str] = set()
        reconciled: list[dict] = []
        for b in bids:
            model_name = str(b.get("company_name", "") or "").strip()
            best_name = None
            best_score = 0.0
            for gd_name in bidder_roster:
                score = name_pairing_score(model_name, gd_name)
                if score > best_score:
                    best_score = score
                    best_name = gd_name
            if best_name and best_score >= 0.84 and best_name not in assigned:
                b["company_name"] = best_name
                assigned.add(best_name)
                reconciled.append(b)
            else:
                flags.append({
                    "field_name": "company_name",
                    "issue": f"Model bidder name not confidently matched to GD roster: {model_name}",
                    "recommended_action": "Review decision/opening protocol naming and rerun with more documents if needed.",
                })
        for gd_name in bidder_roster:
            if gd_name in assigned:
                continue
            reconciled.append({
                "company_name": gd_name,
                "bid_status": "UNKNOWN",
                "disqualification_reason": "NA",
                "secondary_bidders": None,
                "bid_amount": None,
                "evaluation_score_price": "NA",
                "evaluation_score_quality": "NA",
                "coding_note": "Added from mandatory GD roster due to missing model row.",
            })
            flags.append({
                "field_name": "bid_level",
                "issue": f"Missing model row for GD bidder roster entry: {gd_name}",
                "recommended_action": "Check source documents for this bidder in opening protocol/decision table.",
            })
        bids = reconciled

    # Target-field validation for narrow pivot
    rejection_cues = ("noraid", "izslegt", "izslēgt", "neatbilst", "nepieskirt", "nepiešķirt", "izslēg")
    for b in bids:
        status = str(b.get("bid_status", "UNKNOWN") or "UNKNOWN").upper().strip()
        if status not in {"WON", "LOST", "DISQUALIFIED", "WITHDRAWN", "UNKNOWN"}:
            status = "UNKNOWN"
        b["bid_status"] = status
        if status == "DISQUALIFIED":
            dr = str(b.get("disqualification_reason", "") or "").strip()
            drn = _normalise(dr)
            if (not dr or dr.upper() in {"NA", "NULL", "NONE"}) or not any(c in drn for c in rejection_cues):
                b["disqualification_reason"] = "NA"
                b["bid_status"] = "LOST"
                flags.append({
                    "field_name": "bid_status",
                    "issue": f"DISQUALIFIED without bidder-specific rejection cue downgraded to LOST: {b.get('company_name')}",
                    "recommended_action": "Only use DISQUALIFIED when explicit rejection/exclusion evidence is present.",
                })
        else:
            b["disqualification_reason"] = "NA"

    # Status stabilization for legal-text extraction:
    # - if decision exists, UNKNOWN should usually resolve to LOST (or WON for single-bidder tenders)
    # - avoid mass DISQUALIFIED labels without bidder-specific reasons.
    if has_decision_doc and bids:
        won_count = sum(1 for b in bids if str(b.get("bid_status", "")).upper() == "WON")
        for b in bids:
            st = str(b.get("bid_status", "")).upper()
            if st != "UNKNOWN":
                continue
            if len(bids) == 1 and (has_decision_doc or has_contract_doc):
                b["bid_status"] = "WON"
                b["disqualification_reason"] = "NA"
                continue
            if won_count >= 1:
                b["bid_status"] = "LOST"
                b["disqualification_reason"] = "NA"
            else:
                cname = str(b.get("company_name", "") or "")
                if _name_evidenced_in_corpus(cname, corpus_norm):
                    b["bid_status"] = "LOST"
                    b["disqualification_reason"] = "NA"


    disq_rows = [b for b in bids if str(b.get("bid_status", "")).upper() == "DISQUALIFIED"]
    if bids and len(disq_rows) > max(1, int(0.5 * len(bids))):
        converted = 0
        for b in disq_rows:
            dr = str(b.get("disqualification_reason", "") or "").strip()
            if dr.upper() in {"", "NA", "NONE", "NULL"}:
                b["bid_status"] = "LOST"
                b["disqualification_reason"] = "NA"
                converted += 1
        if converted:
            flags.append({
                "field_name": "bid_status",
                "issue": f"Converted {converted} DISQUALIFIED rows to LOST due to missing bidder-specific reasons.",
                "recommended_action": "Verify disqualification clauses per bidder in decision report.",
            })

    # 1) ex_ante_deliverable_required hard-negative rule (not applied in lean variant)
    ex_ante = tl_item.get("ex_ante_deliverable_required")
    if not nolot_lean and str(ex_ante) in ("1", "1.0", "True", "true"):
        positive_terms = ("metodik", "prototip", "koncepc", "concept", "sample deliverable", "paraugs", "demonstr")
        negative_terms = ("tehnisk", "prasib", "atbilst", "kvalifik", "pieredz", "sertifikat", "apliecinaj", "cv")
        has_positive = any(t in source_text for t in positive_terms)
        has_negative = any(t in source_text for t in negative_terms)
        if not has_positive or has_negative:
            tl_item["ex_ante_deliverable_required"] = 0
            overrides.append({
                "procurement_id": procurement_id,
                "field_name": "ex_ante_deliverable_required",
                "original_value": ex_ante,
                "normalized_value": 0,
                "reason": "No distinct pre-submission output evidence; compliance/qualification wording dominates.",
            })

    # 2) award_value_type + pricing_structure by execution logic over labels
    award_value = _to_float_or_none(tl_item.get("award_value"))
    bid_amounts = []
    for b in bids:
        ba = _to_float_or_none(b.get("bid_amount"))
        if ba is not None:
            bid_amounts.append(ba)
    min_bid = min(bid_amounts) if bid_amounts else None
    atype = tl_item.get("award_value_type")
    pstruct = tl_item.get("pricing_structure")
    rate_signals = ("vienibas cena", "stundas likme", "cilvekdiena", "hour", "tarif", "rate", "drawdown", "call off")
    has_rate_signals = any(t in source_text for t in rate_signals)

    if award_value is not None and min_bid is not None:
        ratio = award_value / max(min_bid, 1e-9)
        # If award ~= winning bid and no rate evidence -> FINAL + LUMP_SUM
        if 0.85 <= ratio <= 1.2 and not has_rate_signals:
            if atype != "FINAL":
                overrides.append({
                    "procurement_id": procurement_id,
                    "field_name": "award_value_type",
                    "original_value": atype,
                    "normalized_value": "FINAL",
                    "reason": "Award amount approximately equals winning bid; no rate-based execution evidence.",
                })
                tl_item["award_value_type"] = "FINAL"
            if pstruct != "LUMP_SUM":
                overrides.append({
                    "procurement_id": procurement_id,
                    "field_name": "pricing_structure",
                    "original_value": pstruct,
                    "normalized_value": "LUMP_SUM",
                    "reason": "Execution signals do not indicate unit/rate draw-down.",
                })
                tl_item["pricing_structure"] = "LUMP_SUM"
        # If award >> bid and rate evidence exists -> CEILING + RATE_BASED
        if ratio >= 3.0 and has_rate_signals:
            if atype != "CEILING":
                overrides.append({
                    "procurement_id": procurement_id,
                    "field_name": "award_value_type",
                    "original_value": atype,
                    "normalized_value": "CEILING",
                    "reason": "Contract value far exceeds winning bid with rate/unit execution evidence.",
                })
                tl_item["award_value_type"] = "CEILING"
            if pstruct != "RATE_BASED":
                overrides.append({
                    "procurement_id": procurement_id,
                    "field_name": "pricing_structure",
                    "original_value": pstruct,
                    "normalized_value": "RATE_BASED",
                    "reason": "Rate/unit execution evidence takes precedence over stated total labels.",
                })
                tl_item["pricing_structure"] = "RATE_BASED"

    # 3) Winner contradiction handling (non-framework, price competitive)
    # Lean prompt forbids assigning WON from lowest price alone — never auto-swap.
    mwl = str(
        tl_item.get("multi_winner_lot", tl_item.get("framework_agreement", "0"))
    ) in ("1", "true", "True")
    method = str(tl_item.get("award_method_type", ""))
    if not nolot_lean and bids and not mwl and method == "PRICE_COMPETITIVE":
        numeric_bids = [(idx, _to_float_or_none(b.get("bid_amount"))) for idx, b in enumerate(bids)]
        numeric_bids = [(i, v) for i, v in numeric_bids if v is not None]
        won_idxs = [i for i, b in enumerate(bids) if str(b.get("bid_status", "")).upper() == "WON"]
        if numeric_bids and len(won_idxs) == 1:
            min_idx = min(numeric_bids, key=lambda x: x[1])[0]
            if won_idxs[0] != min_idx:
                old_won = bids[won_idxs[0]].get("company_name", "")
                new_won = bids[min_idx].get("company_name", "")
                bids[won_idxs[0]]["bid_status"] = "LOST"
                bids[min_idx]["bid_status"] = "WON"
                flags.append({
                    "field_name": "bid_status",
                    "issue": f"Winner contradiction auto-resolved: '{old_won}' -> '{new_won}' (lowest-price rule).",
                    "recommended_action": "Verify final decision document if multiple/contradictory reports exist.",
                })
                overrides.append({
                    "procurement_id": procurement_id,
                    "field_name": "winner_resolution",
                    "original_value": old_won,
                    "normalized_value": new_won,
                    "reason": "PRICE_COMPETITIVE non-framework: single WON bidder was not lowest numeric bid.",
                })

    # 4) Secondary bidder reconciliation + unresolved evidence flag
    sub_terms = ("apaksuznemej", "apakšuzņēmēj", "paļaujas uz", "nodrosina", "third party")
    source_has_sub_evidence = any(t in source_text for t in sub_terms)
    for b in bids:
        cname = str(b.get("company_name", "") or "")
        if ";" in cname:
            # consortium members stay in company_name; secondary should be null
            if b.get("secondary_bidders") not in (None, "", "NULL"):
                overrides.append({
                    "procurement_id": procurement_id,
                    "field_name": "secondary_bidders",
                    "original_value": b.get("secondary_bidders"),
                    "normalized_value": None,
                    "reason": "Consortium members belong in company_name, not secondary_bidders.",
                })
                b["secondary_bidders"] = None
    if source_has_sub_evidence and all((b.get("secondary_bidders") in (None, "", "NULL")) for b in bids):
        flags.append({
            "field_name": "secondary_bidders",
            "issue": "Potential subcontractor/capacity-use evidence in sources, but no secondary_bidders extracted.",
            "recommended_action": "Review ziņojums/lemums annexes for subcontractor names.",
        })

    # Rare/high-value recovery: if secondary entities are mentioned near primary bidder name.
    known_primary = {str(b.get("company_name", "") or "").strip() for b in bids}
    for b in bids:
        if b.get("secondary_bidders") not in (None, "", "NULL"):
            continue
        pname = str(b.get("company_name", "") or "").strip()
        near = _extract_secondary_candidates_near_primary(corpus_raw, pname, known_primary)
        if near:
            b["secondary_bidders"] = "; ".join(near[:3])
            flags.append({
                "field_name": "secondary_bidders",
                "issue": f"Recovered secondary_bidders via proximity heuristic for {pname}.",
                "recommended_action": "Verify proximity-linked entities in decision/report annex text.",
            })

    # 5) Anti-hallucination safeguard: drop unsupported non-winner bidders.
    supported_bids = []
    removed = []
    for b in bids:
        cname = str(b.get("company_name", "") or "")
        is_supported = _name_evidenced_in_corpus(cname, corpus_norm)
        if is_supported:
            supported_bids.append(b)
            continue
        cname_norm = _normalise(cname)
        # Keep explicit UNKNOWN placeholder bidder rows used for bidder_count consistency.
        if cname_norm in {"unknown", "nezinams", "nezināms"}:
            supported_bids.append(b)
            continue
        if str(b.get("bid_status", "")).upper() == "WON":
            # keep winner but mark uncertainty
            flags.append({
                "field_name": "company_name",
                "issue": f"Winner name not confidently evidenced in selected document text: {cname}",
                "recommended_action": "Re-check decision report or include additional source docs.",
            })
            supported_bids.append(b)
        else:
            removed.append(cname)
    if removed:
        overrides.append({
            "procurement_id": procurement_id,
            "field_name": "bid_level_rows",
            "original_value": len(bids),
            "normalized_value": len(supported_bids),
            "reason": f"Removed non-evidenced non-winner bidder rows: {', '.join(removed[:4])}",
        })
        flags.append({
            "field_name": "bid_level",
            "issue": "Potential hallucinated bidder rows removed due to missing text evidence.",
            "recommended_action": "Verify opening/financial summary tables; rerun with fallback docs if needed.",
        })
        bids = supported_bids

    # Back-compat: if model only returned framework_agreement, mirror to multi_winner_lot
    if tl_item.get("multi_winner_lot") is None and tl_item.get("framework_agreement") is not None:
        tl_item["multi_winner_lot"] = tl_item.get("framework_agreement")

    # write back
    if isinstance(result.get("tender_level"), list):
        result["tender_level"][0] = tl_item
    else:
        result["tender_level"] = tl_item
    result["bid_level"] = bids
    result["flags"] = flags
    return result, overrides


def _result_quality_score(
    t_rows: list[dict],
    b_rows: list[dict],
    f_rows: list[dict],
    docs: list[dict] | None = None,
    nolot_lean: bool = False,
) -> int:
    """Simple quality score to compare primary vs fallback extraction outputs."""
    score = 0
    score += len(t_rows) * 3
    score += len(b_rows) * 6
    score += sum(1 for b in b_rows if str(b.get("company_name", "")).strip()) * 2
    score += sum(1 for b in b_rows if b.get("bid_amount") not in (None, "", "NA")) * 2
    score -= len(f_rows) * 5
    # Strong guard: outputs from doc sets missing critical evidence should not win.
    if docs is not None:
        cats = {d.get("doc_category") for d in docs}
        if "lemums" not in cats:
            score -= 40
        if not nolot_lean and "nolikums" not in cats:
            score -= 40
    return score


def _merge_pass2_docs_with_primary_critical(
    primary_docs: list[dict],
    fallback_docs: list[dict],
    max_docs: int,
    nolot_lean: bool = False,
) -> list[dict]:
    """
    Build pass2 doc set as:
      (1) primary critical docs (nolikums, lemums, ligums) — lean: protocol, lemums, ligums
      (2) fallback uncertainty-resolving docs
      (3) optional remaining primary docs if room remains
    """
    out: list[dict] = []
    used_paths: set[str] = set()
    critical = {"protocol", "lemums", "ligums"} if nolot_lean else {"nolikums", "lemums", "ligums"}

    def _append_if_new(doc: dict):
        if len(out) >= max_docs:
            return
        p = str(doc.get("filepath"))
        if p in used_paths:
            return
        out.append(doc)
        used_paths.add(p)

    for d in primary_docs:
        if d.get("doc_category") in critical:
            _append_if_new(d)
    for d in fallback_docs:
        _append_if_new(d)
    for d in primary_docs:
        _append_if_new(d)
    return out


def _status_signature(b_rows: list[dict]) -> set[tuple[str, str]]:
    """
    Build comparable set of (normalized_name, status) tuples.
    Used for guarding winner/status overrides from weaker doc sets.
    """
    sig: set[tuple[str, str]] = set()
    for b in b_rows:
        name = _normalise(str(b.get("company_name", "") or ""))
        status = str(b.get("bid_status", "")).strip().upper()
        if name:
            sig.add((name, status))
    return sig


def _needs_fallback_pass(
    t_rows: list[dict],
    b_rows: list[dict],
    f_rows: list[dict],
    primary_docs: list[dict],
    nolot_lean: bool = False,
) -> tuple[bool, str]:
    """
    Decide whether to run a second extraction pass with additional documents.

    Reasons returned as the second tuple element (for logs / confidence_reason):
      - no_lemums_in_primary: decision/report doc missing from primary selection.
      - no_nolikums_in_primary: (non-lean only) nolikums missing from primary selection.
      - no_bid_rows: model returned no bid_level rows.
      - empty_bidder_names: all company_name fields empty.
      - missing_bid_amounts: every bid_amount empty/NA.
      - bidder_count_mismatch: tender bidder_count > number of bid rows returned.
      - award_value_bid_inconsistency: tender marked FINAL award_value far from any bid_amount.
      - no_winner_identified: no row with bid_status WON.
      - multiple_winners_nonframework: >1 WON but multi_winner_lot not 1.
      - model_flags_present: model returned a non-empty flags array (self-reported issues).
    """
    cats = {d.get("doc_category") for d in primary_docs}
    if "lemums" not in cats:
        return True, "no_lemums_in_primary"
    if not nolot_lean and "nolikums" not in cats:
        return True, "no_nolikums_in_primary"
    if not b_rows:
        return True, "no_bid_rows"
    if all(str(b.get("company_name", "")).strip() == "" for b in b_rows):
        return True, "empty_bidder_names"
    if all(b.get("bid_amount") in (None, "", "NA") for b in b_rows):
        return True, "missing_bid_amounts"
    if t_rows:
        t0 = t_rows[0]
        bc = _to_float_or_none(t0.get("bidder_count"))
        if bc is not None and bc > 0 and len(b_rows) < int(bc):
            return True, "bidder_count_mismatch"
        if str(t0.get("award_value_type", "")).upper() == "FINAL":
            av = _to_float_or_none(t0.get("award_value"))
            bid_vals = [_to_float_or_none(b.get("bid_amount")) for b in b_rows]
            bid_vals = [v for v in bid_vals if v is not None]
            if av is not None and bid_vals:
                closest = min(abs(av - v) for v in bid_vals)
                if closest > max(1.0, av * 0.15):
                    return True, "award_value_bid_inconsistency"
    won_count = sum(1 for b in b_rows if str(b.get("bid_status", "")).upper() == "WON")
    if won_count == 0:
        return True, "no_winner_identified"
    mwl0 = t_rows[0].get("multi_winner_lot", t_rows[0].get("framework_agreement", 0))
    if won_count > 1 and t_rows and str(mwl0) not in ("1", "true", "True"):
        return True, "multiple_winners_nonframework"
    if len(f_rows) > 0:
        return True, "model_flags_present"
    return False, ""


# ═══════════════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════════════
def main():
    parser = argparse.ArgumentParser(description="Procurement extraction v4 — Sonnet")
    parser.add_argument("--provider", choices=["anthropic", "openai", "gemini"], default="anthropic",
                        help="LLM provider path (default: anthropic)")
    parser.add_argument("--model-anthropic", default=ANTHROPIC_MODEL,
                        help="Anthropic model name override")
    parser.add_argument("--model-openai", default=OPENAI_MODEL,
                        help="OpenAI model name override")
    parser.add_argument("--model-gemini", default="gemini-2.5-flash",
                        help="Gemini model name override")
    parser.add_argument("--openai-multimodal", action="store_true",
                        help="With --provider openai: include scanned PDF images as multimodal inputs")
    parser.add_argument("--docs-path", required=True, help="Path to downloads folder")
    parser.add_argument("--inventory", default=None, help="Path to inventory.xlsx or CSV")
    parser.add_argument("--nolot-nomeat", action="store_true",
                        help="Use nolot/no-MEAT prompt file + slim EIS (no full gold standard)")
    parser.add_argument("--system-prompt", default=None,
                        help="Path to system prompt .md (default: nolot_nomeat/extraction_prompt_nomeat_nolot_lean_v1.md)")
    parser.add_argument("--eis", default=None,
                        help="Slim EIS CSV/XLSX (default: nolot_nomeat/eis_slim.csv when --nolot-nomeat)")
    parser.add_argument("--gold-standard", default=None,
                        help="Path to gold standard workbook. In nolot mode v4 narrow pivot expects v12 for mandatory bidder roster.")
    parser.add_argument("--procurement-ids", default=None,
                        help="Comma-separated IDs (default: nolot batch or CPV-79 set by mode)")
    parser.add_argument("--skip-nolot-gates", action="store_true",
                        help="With --nolot-nomeat: do not skip tenders that fail has_lots=0 / price-only check")
    parser.add_argument("--nolot-lean", action="store_true",
                        help="With --nolot-nomeat: exclude nolikums; send lemums+ligums+all opening protocols that fit (also on when --system-prompt filename contains 'lean')")
    parser.add_argument("--no-nolot-lean", action="store_true",
                        help="With --nolot-nomeat: force legacy nolikums-inclusive document selection even for lean-named prompts")
    parser.add_argument("--dry-run", action="store_true",
                        help="Show document selection without calling API")
    parser.add_argument("--max-docs", type=int, default=5,
                        help="Max documents per tender (default: 5)")
    parser.add_argument(
        "--two-pass-docs",
        action="store_true",
        help="With --nolot-nomeat: enable second API pass with extra documents. For lean prompts this is off unless you pass this flag.",
    )
    parser.add_argument(
        "--single-pass-docs",
        action="store_true",
        help="With --nolot-nomeat: force single pass (disables second pass even for non-lean nolot).",
    )
    parser.add_argument("--output", default=None,
                        help="Output .xlsx filename (defaults by mode)")
    parser.add_argument("--use-config-key", action="store_true",
                        help="Use fallback key in config for active provider; ignore provider env key")
    args = parser.parse_args()

    docs_base = Path(args.docs_path).resolve()
    if not docs_base.exists():
        print(f"[ERROR] docs-path not found: {docs_base}")
        return

    cwd = Path(".").resolve()
    nolot_mode = bool(args.nolot_nomeat)
    # Legacy nolot primary policy expects nolikums + lemums + ligums; lean policy uses lemums + ligums + protocols.
    if nolot_mode and args.max_docs < 3:
        print(f"[WARN] --max-docs={args.max_docs} too small for core documents; raising to 3.")
        args.max_docs = 3

    if args.inventory:
        inv_path = Path(args.inventory).resolve()
    else:
        # Auto-discovery: prefer the master inventory (outputs/) over older CSV snapshots
        _candidates = [
            cwd / "inventory.xlsx",                       # master copied here
            cwd.parent / "outputs" / "inventory.xlsx",   # outputs/ alongside Parser_2
            cwd.parent / "inventory.xlsx",                # Dati root
            cwd / "inventory_v3.xlsx",                   # legacy fallback
        ]
        inv_path = next((p for p in _candidates if p.exists()), None)
        if inv_path is None:
            print("[ERROR] Inventory not found. Pass --inventory PATH")
            print("  Searched:", [str(p) for p in _candidates])
            return
    if not inv_path.exists():
        print(f"[ERROR] Inventory not found: {inv_path}")
        return

    if inv_path.suffix.lower() == ".csv":
        inv = pd.read_csv(inv_path)
    else:
        inv = pd.read_excel(inv_path)
    if "file_type" not in inv.columns:
        inv["file_type"] = inv["saved_filename"].str.rsplit(".", n=1).str[-1].str.lower()

    # EIS + system prompt by mode
    if nolot_mode:
        eis_path = Path(args.eis).resolve() if args.eis else _DEFAULT_NOLOT_EIS
        active_prompt_path = Path(args.system_prompt).resolve() if args.system_prompt else _DEFAULT_NOLOT_PROMPT
        if not eis_path.exists():
            print(f"[ERROR] Slim EIS file not found: {eis_path}")
            return
        print(f"Loading slim EIS: {eis_path.name}")
        eis_meta = load_eis_slim(eis_path)
        if not eis_meta:
            print("[ERROR] Slim EIS file contains no valid procurement_id rows")
            return
        try:
            system_prompt_text = load_system_prompt_file(active_prompt_path)
        except FileNotFoundError as e:
            print(f"[ERROR] {e}")
            return
        if args.procurement_ids:
            target_ids = [int(x.strip()) for x in args.procurement_ids.split(",")]
        else:
            target_ids = list(NOLOT_NOMEAT_TARGET_IDS)

        # Long-run convenience: when running custom IDs in nolot mode, automatically
        # backfill missing EIS rows from gold_standard_v9/v8/v7 so a separate slim file
        # is not mandatory for every new batch.
        missing_ids = [pid for pid in target_ids if pid not in eis_meta]
        if missing_ids:
            gs_backfill = _discover_gold_standard_path(cwd, args.gold_standard)
            if gs_backfill is not None:
                try:
                    print(f"Backfilling missing EIS metadata from: {gs_backfill.name}")
                    gs_meta = load_eis_metadata(gs_backfill)
                    n_before = len(missing_ids)
                    for mid in missing_ids:
                        if mid in gs_meta:
                            eis_meta[mid] = gs_meta[mid]
                    still_missing = [pid for pid in target_ids if pid not in eis_meta]
                    print(f"  Backfill matched {n_before - len(still_missing)}/{n_before} missing IDs")
                    if still_missing:
                        print(f"  Still missing in EIS metadata: {still_missing}")
                except Exception as e:
                    print(f"[WARN] Gold standard backfill failed: {e}")
            else:
                print("[WARN] Missing EIS metadata for some IDs and no gold standard workbook found for backfill.")
                print("       Provide --gold-standard PATH to enable automatic backfill.")
        out_default = "extraction_nolot_nomeat.xlsx"
    else:
        gs_path = Path(args.gold_standard).resolve() if args.gold_standard else cwd.parent / "gold_standard_v7.xlsx"
        if not gs_path.exists():
            gs_path = cwd / "gold_standard_v7.xlsx"
        if not gs_path.exists():
            print(f"[ERROR] Gold standard not found: {gs_path} (use --nolot-nomeat for slim EIS without gold file)")
            return
        print(f"Loading EIS metadata: {gs_path.name}")
        eis_meta = load_eis_metadata(gs_path)
        system_prompt_text = SYSTEM_PROMPT
        active_prompt_path = None
        if args.procurement_ids:
            target_ids = [int(x.strip()) for x in args.procurement_ids.split(",")]
        else:
            target_ids = list(LEGACY_TARGET_IDS)
        out_default = "extraction_v4_cpv79_test.xlsx"

    bidder_rosters: dict[int, list[str]] = {}
    if nolot_mode:
        gs_v12_path = Path(args.gold_standard).resolve() if args.gold_standard else _DEFAULT_GOLD_V12
        if not gs_v12_path.exists():
            print(f"[ERROR] Mandatory v12 gold workbook for bidder roster not found: {gs_v12_path}")
            print("       Pass --gold-standard PATH (gold_standard_v12.xlsx).")
            return
        try:
            bidder_rosters = load_bidder_rosters_from_gold(gs_v12_path)
            print(f"Loaded GD bidder rosters from: {gs_v12_path.name} ({len(bidder_rosters)} tenders)")
        except Exception as e:
            print(f"[ERROR] Failed to load bidder rosters from gold workbook: {e}")
            return

    nolot_lean = False
    if nolot_mode:
        if args.no_nolot_lean:
            nolot_lean = False
        elif args.nolot_lean:
            nolot_lean = True
        elif active_prompt_path is not None and "lean" in active_prompt_path.name.lower():
            nolot_lean = True

    if args.output:
        output_path = Path(args.output)
    else:
        if args.provider == "openai":
            suffix = "openai_multimodal" if args.openai_multimodal else "openai_text"
        else:
            suffix = "anthropic"
        stem = Path(out_default).stem
        output_path = Path(f"{stem}_{suffix}.xlsx")

    print(f"Loading inventory: {inv_path.name}")

    print(f"\n{'='*60}")
    mode_lbl = "NOLOT / NO-MEAT" if nolot_mode else "LEGACY (gold IUB)"
    active_provider = args.provider
    if active_provider == "openai":
        active_model = args.model_openai
    elif active_provider == "gemini":
        active_model = args.model_gemini
    else:
        active_model = args.model_anthropic
    print(f"EXTRACTION V4 — {mode_lbl} — {len(target_ids)} tenders — Provider: {active_provider} — Model: {active_model}")
    if nolot_mode and active_prompt_path is not None:
        print(f"System prompt: {active_prompt_path.name}")
        if nolot_lean:
            print("Document policy: LEAN (no nolikums; opening protocol(s) + lēmums + līgums)")
    print(f"{'='*60}\n")

    # Validate API key (unless dry run) for active provider.
    if not args.dry_run:
        if active_provider == "openai":
            if args.use_config_key:
                effective_key = FALLBACK_OPENAI_API_KEY
                print("API key: config.py fallback only (--use-config-key; OPENAI_API_KEY ignored)")
            else:
                effective_key = OPENAI_API_KEY
                if os.environ.get("OPENAI_API_KEY", "").strip():
                    print("API key: OPENAI_API_KEY environment")
                else:
                    print("API key: config.py OpenAI fallback (OPENAI_API_KEY not set)")
            if not effective_key or not effective_key.startswith("sk-"):
                print("[ERROR] Invalid OpenAI API key. Set OPENAI_API_KEY or fallback key in config.py.")
                return
            client = OpenAI(api_key=effective_key)
        elif active_provider == "gemini":
            gem_key = os.environ.get("GEMINI_API_KEY", "").strip()
            if not gem_key:
                print("[ERROR] Missing GEMINI_API_KEY environment variable.")
                return
            print("API key: GEMINI_API_KEY environment")
            client = None
        else:
            if args.use_config_key:
                effective_key = FALLBACK_ANTHROPIC_API_KEY
                print("API key: config.py only (--use-config-key; ANTHROPIC_API_KEY ignored for this run)")
            else:
                effective_key = ANTHROPIC_API_KEY
                if os.environ.get("ANTHROPIC_API_KEY", "").strip():
                    print("API key: ANTHROPIC_API_KEY environment (overrides config.py fallback) — 401? try --use-config-key")
                else:
                    print("API key: config.py fallback (ANTHROPIC_API_KEY not set)")
            if not effective_key or not effective_key.startswith("sk-ant-"):
                print("[ERROR] Invalid Anthropic API key. Set ANTHROPIC_API_KEY or fallback key in config.py.")
                return
            client = anthropic.Anthropic(api_key=effective_key)
    else:
        client = None

    # Main loop
    all_tender_rows = []
    all_bid_rows = []
    all_flag_rows = []
    all_coverage_rows = []
    log_rows = []
    normalization_overrides = []

    for i, pid in enumerate(target_ids, 1):
        print(f"[{i}/{len(target_ids)}] Tender {pid}")
        confidence_reason = ""

        # Get EIS metadata
        eis = eis_meta.get(pid)
        if not eis:
            print(f"    [WARN] No EIS metadata — skipping")
            log_rows.append({"tender_id": pid, "status": "skipped", "error": "no_eis_metadata",
                           "docs": "", "response_ms": 0, "timestamp": datetime.now().isoformat(),
                           "provider": active_provider, "model": active_model,
                           "openai_multimodal": bool(args.openai_multimodal),
                           "content_mode": "n/a", "confidence_reason": "no_eis_metadata"})
            continue

        if nolot_mode and not args.skip_nolot_gates:
            if int(eis.get("has_lots", 0)) not in (0,):
                print(f"    [SKIP] has_lots={eis.get('has_lots')} (expected 0 for this prompt)")
                log_rows.append({"tender_id": pid, "status": "skipped", "error": "gate_has_lots",
                                 "docs": "", "response_ms": 0, "timestamp": datetime.now().isoformat(),
                                 "provider": active_provider, "model": active_model,
                                 "openai_multimodal": bool(args.openai_multimodal),
                                 "content_mode": "n/a", "confidence_reason": "gate_has_lots"})
                continue
            if int(eis.get("award_method_price_only", 0)) != 1:
                print(f"    [SKIP] award_method_price_only={eis.get('award_method_price_only')} (expected 1)")
                log_rows.append({"tender_id": pid, "status": "skipped", "error": "gate_not_price_only",
                                 "docs": "", "response_ms": 0, "timestamp": datetime.now().isoformat(),
                                 "provider": active_provider, "model": active_model,
                                 "openai_multimodal": bool(args.openai_multimodal),
                                 "content_mode": "n/a", "confidence_reason": "gate_not_price_only"})
                continue

        bidder_roster = bidder_rosters.get(pid, []) if nolot_mode else []
        if nolot_mode and not bidder_roster:
            print("    [SKIP] No mandatory GD bidder roster for tender in gold v12 bid_level")
            log_rows.append({"tender_id": pid, "status": "skipped", "error": "no_gd_bidder_roster",
                             "docs": "", "response_ms": 0, "timestamp": datetime.now().isoformat(),
                             "provider": active_provider, "model": active_model,
                             "openai_multimodal": bool(args.openai_multimodal),
                             "content_mode": "n/a", "confidence_reason": "no_gd_bidder_roster"})
            continue

        # Select primary documents
        doc_policy = "gemini_full_critical" if active_provider == "gemini" else ("lean_nolot" if nolot_lean else "default")
        documents = select_documents_for_tender(
            pid, inv, docs_base, args.max_docs, stage="primary", doc_policy=doc_policy
        )
        if nolot_lean and documents:
            documents = reorder_documents_lean_reading_order(documents)

        if not documents:
            print(f"    [WARN] No documents found — skipping")
            log_rows.append({"tender_id": pid, "status": "skipped", "error": "no_documents",
                           "docs": "", "response_ms": 0, "timestamp": datetime.now().isoformat(),
                           "provider": active_provider, "model": active_model,
                           "openai_multimodal": bool(args.openai_multimodal),
                           "content_mode": "n/a", "confidence_reason": "no_documents"})
            continue

        doc_summary = [(d["doc_category"], d["filename"]) for d in documents]
        print(f"    Documents: {doc_summary}")

        if args.dry_run:
            print(f"    EIS: price_only={eis['award_method_price_only']}, "
                  f"framework={eis['framework_signal']}, lots={eis['has_lots']}")
            log_rows.append({"tender_id": pid, "status": "dry_run", "error": "",
                           "docs": "; ".join(d["filename"] for d in documents),
                           "response_ms": 0, "timestamp": datetime.now().isoformat(),
                           "provider": active_provider, "model": active_model,
                           "openai_multimodal": bool(args.openai_multimodal),
                           "content_mode": "dry_run", "confidence_reason": "dry_run"})
            continue

        # Call API (primary pass)
        try:
            api_result = call_extraction_api_provider(
                provider=active_provider,
                documents=documents,
                eis_metadata=eis,
                procurement_id=pid,
                client=client,
                system_prompt=system_prompt_text,
                model_name=active_model,
                nolot_mode=nolot_mode,
                openai_multimodal=args.openai_multimodal,
                nolot_lean=nolot_lean,
                bidder_roster=bidder_roster,
            )
        except Exception as e:
            print(f"\n[FATAL] API error: {e}")
            if all_tender_rows or all_bid_rows:
                write_output(all_tender_rows, all_bid_rows, all_flag_rows, all_coverage_rows, output_path)
            return

        if api_result["error"]:
            print(f"    [ERROR] {api_result['error']}")
            log_rows.append({"tender_id": pid, "status": "error",
                           "error": api_result["error"],
                           "docs": "; ".join(d["filename"] for d in documents),
                           "response_ms": api_result["response_ms"],
                           "prompt_tokens": api_result.get("prompt_tokens", 0),
                           "completion_tokens": api_result.get("completion_tokens", 0),
                           "total_tokens": api_result.get("total_tokens", 0),
                           "timestamp": datetime.now().isoformat(),
                           "provider": active_provider, "model": active_model,
                           "openai_multimodal": bool(args.openai_multimodal),
                           "content_mode": api_result.get("content_mode", "text_only"),
                           "confidence_reason": "api_error"})
            continue

        # Normalize + process primary result
        source_fnames = [d["filename"] for d in documents]
        normalized_primary, overrides_primary = _normalize_extraction_result(
            api_result["result"], documents, eis, pid, nolot_mode=nolot_mode, nolot_lean=nolot_lean, bidder_roster=bidder_roster
        )
        for ov in overrides_primary:
            ov["provider"] = active_provider
            ov["model"] = active_model
        normalization_overrides.extend(overrides_primary)
        t_rows, b_rows, f_rows, c_rows = process_api_result(
            normalized_primary, pid, eis, source_fnames, nolot_mode=nolot_mode, nolot_lean=nolot_lean, bidder_roster=bidder_roster,
        )

        # Optional second pass: lean runs default to a single API call; legacy nolot keeps two-pass unless --single-pass-docs.
        # Opt-in for lean: --two-pass-docs. Opt-out for legacy nolot: --single-pass-docs.
        use_pass2 = nolot_mode and not args.single_pass_docs and (args.two_pass_docs or not nolot_lean)
        if use_pass2:
            need_pass2, reason = _needs_fallback_pass(t_rows, b_rows, f_rows, documents, nolot_lean=nolot_lean)
            if need_pass2:
                confidence_reason = reason
                primary_files = {d["filename"] for d in documents}
                fallback_docs = select_documents_for_tender(
                    pid, inv, docs_base, max_docs=max(args.max_docs, 5),
                    stage="fallback", exclude_filenames=primary_files, verbose=True,
                    doc_policy=doc_policy,
                )
                if fallback_docs:
                    pass2_docs = _merge_pass2_docs_with_primary_critical(
                        primary_docs=documents,
                        fallback_docs=fallback_docs,
                        max_docs=max(args.max_docs, 5),
                        nolot_lean=nolot_lean,
                    )
                    if nolot_lean:
                        pass2_docs = reorder_documents_lean_reading_order(pass2_docs)
                    print(f"    [PASS2] Triggered ({reason}) — retrying with fallback docs: "
                          f"{[d['filename'] for d in pass2_docs]}")
                    try:
                        pass2_api_result = call_extraction_api_provider(
                            provider=active_provider,
                            documents=pass2_docs,
                            eis_metadata=eis,
                            procurement_id=pid,
                            client=client,
                            system_prompt=system_prompt_text,
                            model_name=active_model,
                            nolot_mode=nolot_mode,
                            openai_multimodal=args.openai_multimodal,
                            nolot_lean=nolot_lean,
                            bidder_roster=bidder_roster,
                        )
                    except Exception as e:
                        print(f"\n[FATAL] API error in pass2: {e}")
                        if all_tender_rows or all_bid_rows:
                            write_output(all_tender_rows, all_bid_rows, all_flag_rows, output_path)
                        return

                    if not pass2_api_result["error"]:
                        p2_source_fnames = [d["filename"] for d in pass2_docs]
                        normalized_pass2, overrides_pass2 = _normalize_extraction_result(
                            pass2_api_result["result"], pass2_docs, eis, pid,
                            nolot_mode=nolot_mode, nolot_lean=nolot_lean, bidder_roster=bidder_roster,
                        )
                        for ov in overrides_pass2:
                            ov["provider"] = active_provider
                            ov["model"] = active_model
                        normalization_overrides.extend(overrides_pass2)
                        p2_t_rows, p2_b_rows, p2_f_rows, p2_c_rows = process_api_result(
                            normalized_pass2, pid, eis, p2_source_fnames,
                            nolot_mode=nolot_mode, nolot_lean=nolot_lean, bidder_roster=bidder_roster,
                        )
                        score1 = _result_quality_score(t_rows, b_rows, f_rows, docs=documents, nolot_lean=nolot_lean)
                        score2 = _result_quality_score(p2_t_rows, p2_b_rows, p2_f_rows, docs=pass2_docs, nolot_lean=nolot_lean)
                        cats_p2 = {d.get("doc_category") for d in pass2_docs}
                        status_changed = _status_signature(p2_b_rows) != _status_signature(b_rows)
                        # Guard: do not accept winner/status changes from pass2 if no decision doc.
                        if score2 > score1 and not (status_changed and "lemums" not in cats_p2):
                            print(f"    [PASS2] Accepted (score {score1} -> {score2})")
                            t_rows, b_rows, f_rows, c_rows = p2_t_rows, p2_b_rows, p2_f_rows, p2_c_rows
                            source_fnames = p2_source_fnames
                            api_result = pass2_api_result
                        else:
                            if status_changed and "lemums" not in cats_p2:
                                print(f"    [PASS2] Rejected: status changes without lemums in pass2 docs; keeping primary")
                            else:
                                print(f"    [PASS2] Rejected (score {score1} vs {score2}); keeping primary")
                    else:
                        print(f"    [PASS2] Error: {pass2_api_result['error']} (keeping primary)")

        all_tender_rows.extend(t_rows)
        all_bid_rows.extend(b_rows)
        all_flag_rows.extend(f_rows)
        all_coverage_rows.extend(c_rows)

        n_bids = len(b_rows)
        n_lots = len(t_rows)
        ms = api_result["response_ms"]
        print(f"    [OK] {n_lots} lot(s), {n_bids} bid(s) — {ms}ms")

        # Show key extracted values
        for tl in t_rows:
            print(f"         award_method={tl.get('award_method_type')}, "
                  f"pricing={tl.get('pricing_structure')}, "
                  f"award_value={tl.get('award_value')}, "
                  f"multi_winner_lot={tl.get('multi_winner_lot')}")
        for bl in b_rows:
            status_str = bl.get('bid_status', '?')
            amt_str = bl.get('bid_amount', '?')
            print(f"         {bl.get('company_name', '?')[:50]} | {amt_str} | {status_str}")

        log_rows.append({"tender_id": pid, "status": "success", "error": "",
                       "docs": "; ".join(source_fnames),
                       "response_ms": ms, "timestamp": datetime.now().isoformat(),
                       "prompt_tokens": api_result.get("prompt_tokens", 0),
                       "completion_tokens": api_result.get("completion_tokens", 0),
                       "total_tokens": api_result.get("total_tokens", 0),
                       "provider": active_provider, "model": active_model,
                       "openai_multimodal": bool(args.openai_multimodal),
                       "content_mode": api_result.get("content_mode", "text_only"),
                       "confidence_reason": confidence_reason or "primary_confident"})

        # Save raw JSON for debugging
        raw_dir = Path("raw_responses")
        raw_dir.mkdir(exist_ok=True)
        with open(raw_dir / f"{pid}.json", "w", encoding="utf-8") as f:
            f.write(api_result.get("raw", ""))

    # Write final output
    if all_tender_rows or all_bid_rows:
        write_output(all_tender_rows, all_bid_rows, all_flag_rows, all_coverage_rows, output_path)

    # Write log
    if log_rows:
        log_path = Path("extraction_nolot_nomeat_log.csv") if nolot_mode else Path("extraction_v4_log.csv")
        with open(log_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=["tender_id", "status", "error",
                                                     "docs", "response_ms", "prompt_tokens", "completion_tokens", "total_tokens", "timestamp",
                                                     "provider", "model", "openai_multimodal",
                                                     "content_mode", "confidence_reason"])
            writer.writeheader()
            writer.writerows(log_rows)
        print(f"[OK] Log: {log_path}")

    # Write deterministic normalization override report
    if normalization_overrides:
        over_path = Path("normalization_overrides.csv")
        pd.DataFrame(normalization_overrides).to_csv(over_path, index=False, encoding="utf-8-sig")
        print(f"[OK] Normalization overrides: {over_path} ({len(normalization_overrides)} rows)")

    print(f"\n{'='*60}")
    print(f"DONE — {len(all_tender_rows)} tender rows, {len(all_bid_rows)} bid rows, {len(all_flag_rows)} flags, {len(all_coverage_rows)} coverage rows")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
