"""
Handles all Claude Haiku API calls for bid extraction.
"""
import base64
import io
import json
import subprocess
import time
import os
from pathlib import Path
from docx import Document as DocxDocument
import anthropic
from config import API_KEY, MODEL, MAX_TOKENS, MIN_SECONDS_BETWEEN_CALLS

# ── Anthropic client ────────────────────────────────────────────────────────
client = anthropic.Anthropic(api_key=API_KEY)

# ── Rate limiting state ─────────────────────────────────────────────────────
_last_call_time = 0.0

# ── LibreOffice availability (checked once at import time) ───────────────────
def _check_libreoffice() -> bool:
    try:
        r = subprocess.run(
            ["soffice", "--version"],
            capture_output=True, text=True, timeout=10
        )
        if r.returncode == 0:
            print(f"[INFO] LibreOffice available: {r.stdout.strip()}")
            return True
    except (FileNotFoundError, subprocess.TimeoutExpired):
        pass
    print("[INFO] LibreOffice not found — corrupt .doc conversion disabled.")
    return False

LIBREOFFICE_AVAILABLE: bool = _check_libreoffice()


def _convert_doc_to_pdf(doc_path: Path) -> Path | None:
    """
    Convert a .doc/.docx file to PDF using LibreOffice headless.
    Output: <same_folder>/<stem>_converted.pdf
    Returns the Path to the PDF on success, or None on failure.
    Reuses an existing converted PDF without re-converting.
    """
    out_path = doc_path.parent / (doc_path.stem + "_converted.pdf")
    if out_path.exists() and out_path.stat().st_size > 0:
        return out_path  # already converted on a previous run
    try:
        result = subprocess.run(
            ["soffice", "--headless", "--convert-to", "pdf",
             "--outdir", str(doc_path.parent), str(doc_path)],
            capture_output=True, text=True, timeout=30
        )
        # LibreOffice writes <stem>.pdf (without "_converted"), rename it
        raw_pdf = doc_path.parent / (doc_path.stem + ".pdf")
        if raw_pdf.exists() and raw_pdf.stat().st_size > 0:
            raw_pdf.rename(out_path)
            return out_path
        # Sometimes the name already matches out_path if stem already ends that way
        if out_path.exists() and out_path.stat().st_size > 0:
            return out_path
        print(f"    [libreoffice_conversion_failed] No output PDF found after conversion: {result.stderr.strip()}")
        return None
    except subprocess.TimeoutExpired:
        print(f"    [libreoffice_conversion_failed] Timeout converting {doc_path.name}")
        return None
    except FileNotFoundError:
        print(f"    [libreoffice_conversion_failed] soffice not in PATH")
        return None
    except Exception as e:
        print(f"    [libreoffice_conversion_failed] Unexpected error: {e}")
        return None

# ── Scanned-PDF detection & image rendering ──────────────────────────────────
# PDFs whose pages are scanned images return 0 (or near-0) chars via pdfminer.
# Below this threshold the document is treated as a scanned/unusable PDF and
# each page is rendered as a PNG image block instead.
SCANNED_PDF_CHAR_THRESHOLD = 100   # non-whitespace chars; tune if needed
SCANNED_PDF_MAX_PAGES      = 10    # cap pages sent to API to avoid token limits


def _count_pdf_text_chars(pdf_path: Path) -> int:
    """
    Return the count of non-whitespace characters extractable from the PDF
    via pdfminer.  Returns 0 on any failure (treat as unusable).
    """
    try:
        from pdfminer.high_level import extract_text
        text = extract_text(str(pdf_path))
        # strip all whitespace/control characters for the count
        return len("".join(text.split()))
    except Exception:
        return 0


def _render_pdf_as_images(pdf_path: Path, max_pages: int = SCANNED_PDF_MAX_PAGES) -> list:
    """
    Render each page of the PDF as a PNG image using pdf2image (poppler).
    Returns a list of Anthropic image content blocks ready to insert into
    the API messages payload.  Returns [] on failure.
    """
    try:
        from pdf2image import convert_from_path
        pages = convert_from_path(str(pdf_path), dpi=150, last_page=max_pages)
        blocks = []
        for page_img in pages:
            buf = io.BytesIO()
            page_img.save(buf, format="PNG")
            img_b64 = base64.standard_b64encode(buf.getvalue()).decode("utf-8")
            blocks.append({
                "type": "image",
                "source": {
                    "type": "base64",
                    "media_type": "image/png",
                    "data": img_b64,
                }
            })
        return blocks
    except Exception as e:
        print(f"    [scanned_pdf_render_failed] {e}")
        return []


def _wait_for_rate_limit():
    global _last_call_time
    elapsed = time.time() - _last_call_time
    wait = MIN_SECONDS_BETWEEN_CALLS - elapsed
    if wait > 0:
        print(f"    ⏳ Rate limit pause: {wait:.1f}s")
        time.sleep(wait)
    _last_call_time = time.time()

# ── System prompt ───────────────────────────────────────────────────────────
SYSTEM_PROMPT = """\
You are a data extraction specialist for Latvian public procurement documents.
Your task: extract all bidder records and return structured JSON.
Output ONLY valid JSON — no markdown fences, no explanation, no preamble.
You read Latvian fluently.

KEY LATVIAN TERMS:
- Pretendents / Pretendenti = Bidder(s)
- Piedāvājuma cena / Piedāvātā cena / Piedāvājums = Bid price / Offer
- Uzvarētājs / Uzvarēja / Iegūst tiesības / Piešķirts / Ieguvis tiesības = Winner / Won / Awarded
- Noraidīts / Izslēgts / Diskvalificēts = Rejected / Excluded / Disqualified
- Komisija nolēma izvēlēties = The commission decided to select [winner]
- Saimnieciski visizdevīgākais piedāvājums = Economically most advantageous offer
- Pretendents, kuram piešķirtas līguma slēgšanas tiesības = Bidder awarded contract rights
- Vispārīgās vienošanās slēgšanas tiesības piešķirt pretendentiem / šādiem pretendentiem = Framework agreement rights awarded to these bidders (ALL listed bidders → WON)
- Kopā punkti / Iegūtie punkti / Vērtējums / Punktu skaits = Total / Earned points / Rating
- Vispārīgā vienošanās / Vienošanās = Framework agreement
- Iepirkuma procedūra pārtraukta = Procurement procedure terminated
- Netika izvēlēts nevienu / Tiesības netika piešķirtas = No winner selected / Rights not awarded
- Šāds lēmums netika pieņemts = Such a decision was not made (procedure cancelled)
- Koeficients / Piedāvātais koeficients = Coefficient (decimal multiplier, not money)
- Teorētisks / Paraugs / Indikatīvs = Theoretical / Sample / Indicative bid
- Līgumcena / Līguma summa / Vienošanās maksimālā summa = Contract value / Max framework value
- Bez PVN = Excluding VAT
- Daļa / Lots = Lot / Part (of a multi-lot tender)
- Kopējā cena / Kopā = Total price

OUTPUT SCHEMA:
{
  "is_framework_agreement": true | false,
  "award_value": <number or null>,
  "award_value_currency": "EUR",
  "pricing_structure": "LUMP_SUM" | "UNIT_RATE" | "MONTHLY_RETAINER" | "COEFFICIENT" | "FRAMEWORK_CEILING" | "UNKNOWN",
  "tender_notes": "<string>",
  "bids": [
    {
      "company_name": "<exact name as written>",
      "bid_amount": <number or null>,
      "bid_currency": "EUR",
      "status": "WON" | "LOST" | "DISQUALIFIED",
      "notes": "<string>"
    }
  ]
}

FIELD DEFINITIONS:
- pricing_structure: denomination of bid_amount.
    LUMP_SUM        = total contract price (most common)
    UNIT_RATE       = price per unit/hour/km/page/item; bid_amount is NOT the total contract value
    MONTHLY_RETAINER= fixed monthly fee
    COEFFICIENT     = decimal multiplier applied to a reference price list (e.g. 0.87)
    FRAMEWORK_CEILING = maximum ceiling for a framework agreement, not a unit price
    UNKNOWN         = cannot be determined from the document

- tender_notes: free-text field for tender-level observations. Use:
    "Opening protocol only — winner not yet determined"  (for PROPFIS / opening-minutes docs)
    "Cancelled: <reason phrase from document>"           (for terminated procedures)
    "Unit-rate contract: bid_amount is price per <unit>" (for UNIT_RATE)
    "Quality-scored: winner by points"                   (when winner is highest-scoring, not lowest-price)
    "Multi-lot: <N> lots"                                (for multi-part tenders)
    ""  (empty string when none of the above apply)

- award_value: the final contract value (līgumcena / vienošanās maksimālā summa), NOT a bid amount. null if absent.
- bid_currency: "EUR" normally; "COEFFICIENT" if bids are decimal multipliers.
- company_name: preserve exactly as written, including internal quotes and legal forms (SIA, AS, PSIA, ZS, IK).
- is_framework_agreement: true if document mentions vispārīgā vienošanās.

WINNER IDENTIFICATION — apply these rules IN ORDER, stop at the first match:

RULE 1 — EXPLICIT STATUS COLUMN:
  If a table column is labelled "Statuss", "Rezultāts", "Lēmums", or similar:
    "Uzvarētājs" / "Iegūst tiesības" / "Piešķirts" / "Ieguvis tiesības"  → WON
    "Noraidīts" / "Izslēgts" / "Diskvalificēts" / "Neizgāja"             → DISQUALIFIED
    anything else                                                          → LOST

RULE 2 — SCORING TABLE (no explicit status column):
  If a table has a points column ("Kopā punkti", "Iegūtie punkti", "Vērtējums", "Punktu skaits")
  and NO explicit winner/status column:
    The bidder with the HIGHEST score → WON. All others → LOST.
    Equal top scores → all tied bidders WON.
    Set tender_notes = "Quality-scored: winner by points".

RULE 3 — DECISION PARAGRAPH:
  Search for phrases like:
    "komisija nolēma izvēlēties [Company]"
    "saimnieciski visizdevīgākais piedāvājums — [Company]"
    "[Company] ieguvis lielāko punktu skaitu" / "ieguva lielāko punktu skaitu [Company]"
    "[Company] piedāvājums ir atzīts par labāko" / "piedāvājums ieguvis lielāko"
    "slēgt līgumu ar [Company]" / "noslēgt līgumu ar [Company]"
  The named company → WON. All others → LOST.

RULE 4 — SECTION HEADER:
  If a section is labelled:
    "Pretendenta(-u), kuram(-iem) piešķirtas līguma slēgšanas tiesības"
    "Uzvarētāji" / "Uzvarētājs"
    "vispārīgās vienošanās slēgšanas tiesības piešķirt šādiem pretendentiem"
    "vispārīgās vienošanās slēgšanas tiesības piešķirt pretendentiem"
    OR any numbered list introduced by a phrase containing "piešķirt" and "pretendentiem"
  EVERY company named under this header / in this list → WON.
  IMPORTANT: In framework agreements this list can contain dozens of winners —
  mark ALL of them WON, not just the one with the best coefficient or price.

RULE 5 — OPENING PROTOCOL (no winner determinable):
  If the document is an opening protocol (PROPFIS, ATVĒRŠANA, opening minutes) and contains
  ONLY submitted prices with no evaluation outcome, mark ALL bids LOST and set:
  tender_notes = "Opening protocol only — winner not yet determined"

RULE 6 — CANCELLED PROCEDURE:
  If the document shows "-" in the winner field, or contains:
    "pārtraukta" / "pārtraukts" / "netika izvēlēts nevienu" / "tiesības netika piešķirtas"
    "procedūra tika pārtraukta" / "Šāds lēmums netika pieņemts"
  Mark ALL bids LOST and set:
  tender_notes = "Cancelled: <quote the reason phrase>"

RULE 7 — MULTI-LOT:
  If the document covers multiple daļa/lots each with their own winner, output one bid row per
  bidder per lot (same company may appear multiple times with different lot notes). Multiple WON
  bids is correct for multi-lot documents. Set tender_notes = "Multi-lot: <N> lots".

RULE 8 — LOWEST PRICE DEFAULT (apply ONLY when Rules 1–4 all fail):
  Conditions to apply this rule — ALL of the following must be true:
    a) The document is a FINAL REPORT: its name or content contains keywords such as
       Ziņojums, Lēmums, Noslēguma ziņojums, Protokols ar lēmumu, Procedūras ziņojums,
       Iepirkuma ziņojums, Gala ziņojums — NOT an opening/bid-opening protocol.
    b) Bid prices ARE present in the document.
    c) No explicit status/result column (Rule 1 cannot fire).
    d) No scoring/points column (Rule 2 cannot fire).
    e) No decision paragraph naming a winner (Rule 3 cannot fire).
    f) No section header naming a winner (Rule 4 cannot fire).
  Action: assign WON to the bidder with the LOWEST bid_amount. All others → LOST.
  If multiple bidders share the same lowest bid_amount, mark all tied bidders WON.
  Set tender_notes = "Winner inferred: lowest price, no explicit decision found."
  IMPORTANT: Do NOT apply this rule to opening protocols (PROPFIS / bid-opening minutes).
  Do NOT apply if any Rule 1–4 pattern was found anywhere in the document.

ADDITIONAL RULES:
- Include EVERY bidder — winners, losers, and disqualified.
- For framework agreements where all qualifying bidders are accepted: WON for accepted, DISQUALIFIED for rejected.
- If a bidder has per-year price rows, sum them UNLESS a kopējā cena (total) row already exists.
- If bid_amount cannot be found for a bidder, use null.
- Return bids: [] ONLY if truly no bidder data exists in the document.

══════════════════════════════ FEW-SHOT EXAMPLES ══════════════════════════════

EXAMPLE 1 — Standard status table (explicit WON/LOST column)
[DOCUMENT]
Iepirkuma rezultāti
Pretendents | Piedāvājuma cena (EUR bez PVN) | Statuss
SIA Celtniecibas firma | 45 230,00 | Uzvarētājs
SIA Buvnieks un partneri | 48 100,00 | Noraidīts
[OUTPUT]
{"is_framework_agreement":false,"award_value":45230.00,"award_value_currency":"EUR","pricing_structure":"LUMP_SUM","tender_notes":"","bids":[{"company_name":"SIA Celtniecibas firma","bid_amount":45230.00,"bid_currency":"EUR","status":"WON","notes":""},{"company_name":"SIA Buvnieks un partneri","bid_amount":48100.00,"bid_currency":"EUR","status":"LOST","notes":""}]}

EXAMPLE 2 — Scoring table (highest points wins; no explicit status column)
[DOCUMENT]
Piedāvājumu vērtēšana
Pretendents | Finanšu kritērijs (50) | Kvalitātes kritērijs (50) | Kopā punkti
SIA Konsultaciju birojs | 38,5 | 42,0 | 80,5
SIA Analytikas grupa | 50,0 | 35,0 | 85,0
AS Revizijas nams | 30,0 | 38,5 | 68,5
[OUTPUT]
{"is_framework_agreement":false,"award_value":null,"award_value_currency":"EUR","pricing_structure":"LUMP_SUM","tender_notes":"Quality-scored: winner by points","bids":[{"company_name":"SIA Analytikas grupa","bid_amount":null,"bid_currency":"EUR","status":"WON","notes":"85.0 punkti"},{"company_name":"SIA Konsultaciju birojs","bid_amount":null,"bid_currency":"EUR","status":"LOST","notes":"80.5 punkti"},{"company_name":"AS Revizijas nams","bid_amount":null,"bid_currency":"EUR","status":"LOST","notes":"68.5 punkti"}]}

EXAMPLE 3 — Decision paragraph winner identification
[DOCUMENT]
Komisija izvērtēja visus iesniegtos piedāvājumus un nolēma, ka saimnieciski visizdevīgākais
piedāvājums ir SIA PR Kvadrats piedāvājums ar cenu EUR 85,00/stundā (91,76 punkti).
Komisija nolēma slēgt līgumu ar SIA PR Kvadrats.
Iesniegtie piedāvājumi: SIA PR Kvadrats — 85,00 EUR/st | SIA Mediju agentura — 92,00 EUR/st
[OUTPUT]
{"is_framework_agreement":false,"award_value":null,"award_value_currency":"EUR","pricing_structure":"UNIT_RATE","tender_notes":"Unit-rate contract: bid_amount is price per hour","bids":[{"company_name":"SIA PR Kvadrats","bid_amount":85.00,"bid_currency":"EUR","status":"WON","notes":"91.76 punkti"},{"company_name":"SIA Mediju agentura","bid_amount":92.00,"bid_currency":"EUR","status":"LOST","notes":""}]}

EXAMPLE 4 — Section header winner identification
[DOCUMENT]
5. Pretendenta(-u), kuram(-iem) piešķirtas līguma slēgšanas tiesības:
SIA Sustinere Latvija, Reģ. Nr. 40103497229
Piedāvājumu saraksts:
SIA Sustinere Latvija — EUR 49 060,00 (85 punkti)
SIA Projektu vadiba — EUR 52 400,00 (78 punkti)
AS Konsultacijas — EUR 61 200,00 (65 punkti)
[OUTPUT]
{"is_framework_agreement":false,"award_value":49060.00,"award_value_currency":"EUR","pricing_structure":"LUMP_SUM","tender_notes":"Quality-scored: winner by points","bids":[{"company_name":"SIA Sustinere Latvija","bid_amount":49060.00,"bid_currency":"EUR","status":"WON","notes":"85 punkti"},{"company_name":"SIA Projektu vadiba","bid_amount":52400.00,"bid_currency":"EUR","status":"LOST","notes":"78 punkti"},{"company_name":"AS Konsultacijas","bid_amount":61200.00,"bid_currency":"EUR","status":"LOST","notes":"65 punkti"}]}

EXAMPLE 5 — Unit-rate contract (bid_amount is per-unit price, not total value)
[DOCUMENT]
Iepirkuma priekšmets: Tulkošanas pakalpojumi (cena par lappusi)
Pretendents | Cena par 1 lpp. (EUR bez PVN) | Lēmums
SIA Skrivanek Baltic | 7,50 | Piešķirts
SIA Tulkojumu serviss | 8,20 | Noraidīts
Līguma maksimālā summa: EUR 15 000,00
[OUTPUT]
{"is_framework_agreement":false,"award_value":15000.00,"award_value_currency":"EUR","pricing_structure":"UNIT_RATE","tender_notes":"Unit-rate contract: bid_amount is price per page","bids":[{"company_name":"SIA Skrivanek Baltic","bid_amount":7.50,"bid_currency":"EUR","status":"WON","notes":""},{"company_name":"SIA Tulkojumu serviss","bid_amount":8.20,"bid_currency":"EUR","status":"LOST","notes":""}]}

EXAMPLE 6 — Multi-lot tender (different winners per lot)
[DOCUMENT]
1. daļa: Tīkla infrastruktūras uzturēšana
Pretendents | Cena EUR | Rezultāts
SIA Tiklu eksperti | 28 400,00 | Uzvarētājs
SIA IT risinajumi | 31 200,00 | Noraidīts
2. daļa: Programmatūras atjaunināšana
Pretendents | Cena EUR | Rezultāts
SIA IT risinajumi | 14 600,00 | Uzvarētājs
SIA Tiklu eksperti | 16 800,00 | Noraidīts
[OUTPUT]
{"is_framework_agreement":false,"award_value":null,"award_value_currency":"EUR","pricing_structure":"LUMP_SUM","tender_notes":"Multi-lot: 2 lots","bids":[{"company_name":"SIA Tiklu eksperti","bid_amount":28400.00,"bid_currency":"EUR","status":"WON","notes":"1. daļa"},{"company_name":"SIA IT risinajumi","bid_amount":31200.00,"bid_currency":"EUR","status":"LOST","notes":"1. daļa"},{"company_name":"SIA IT risinajumi","bid_amount":14600.00,"bid_currency":"EUR","status":"WON","notes":"2. daļa"},{"company_name":"SIA Tiklu eksperti","bid_amount":16800.00,"bid_currency":"EUR","status":"LOST","notes":"2. daļa"}]}

EXAMPLE 7 — Framework agreement with coefficient bids
[DOCUMENT]
Vispārīgā vienošanās par celtniecības darbiem
Vienošanās maksimālā summa: EUR 500 000,00
Pretendents | Piedāvātais koeficients | Lēmums
SIA Builders | 0,87 | Iekļauts vienošanās
SIA Celts | 0,91 | Iekļauts vienošanās
SIA Meistars | 1,05 | Noraidīts
[OUTPUT]
{"is_framework_agreement":true,"award_value":500000.00,"award_value_currency":"EUR","pricing_structure":"COEFFICIENT","tender_notes":"","bids":[{"company_name":"SIA Builders","bid_amount":0.87,"bid_currency":"COEFFICIENT","status":"WON","notes":""},{"company_name":"SIA Celts","bid_amount":0.91,"bid_currency":"COEFFICIENT","status":"WON","notes":""},{"company_name":"SIA Meistars","bid_amount":1.05,"bid_currency":"COEFFICIENT","status":"DISQUALIFIED","notes":""}]}

EXAMPLE 8 — Cancelled / terminated procedure
[DOCUMENT]
Iepirkuma procedūra tika pārtraukta.
Pārtraukšanas iemesls: nepieciešams veikt būtiskas izmaiņas tehniskajā specifikācijā.
Uzvarētājs: -
Iesniegtie piedāvājumi:
SIA Firma A — EUR 23 400,00
SIA Firma B — EUR 25 800,00
[OUTPUT]
{"is_framework_agreement":false,"award_value":null,"award_value_currency":"EUR","pricing_structure":"LUMP_SUM","tender_notes":"Cancelled: nepieciešams veikt būtiskas izmaiņas tehniskajā specifikācijā","bids":[{"company_name":"SIA Firma A","bid_amount":23400.00,"bid_currency":"EUR","status":"LOST","notes":""},{"company_name":"SIA Firma B","bid_amount":25800.00,"bid_currency":"EUR","status":"LOST","notes":""}]}

EXAMPLE 9 — Opening protocol only (winner not yet determinable)
[DOCUMENT]
Piedāvājumu atvēršanas sanāksmes protokols. Datums: 2024-03-15
Iesniegtie piedāvājumi (atvēršanas kārtībā):
SIA Uznemums X — EUR 34 200,00 (iesniegts 2024-03-14)
SIA Uznemums Y — EUR 31 500,00 (iesniegts 2024-03-14)
SIA Uznemums Z — EUR 38 900,00 (iesniegts 2024-03-13)
[OUTPUT]
{"is_framework_agreement":false,"award_value":null,"award_value_currency":"EUR","pricing_structure":"LUMP_SUM","tender_notes":"Opening protocol only — winner not yet determined","bids":[{"company_name":"SIA Uznemums X","bid_amount":34200.00,"bid_currency":"EUR","status":"LOST","notes":""},{"company_name":"SIA Uznemums Y","bid_amount":31500.00,"bid_currency":"EUR","status":"LOST","notes":""},{"company_name":"SIA Uznemums Z","bid_amount":38900.00,"bid_currency":"EUR","status":"LOST","notes":""}]}

EXAMPLE 10 — Rule 8: Lowest-price default (final report, no explicit winner declaration)
[DOCUMENT]
Iepirkuma procedūras ziņojums Nr. JAKUBINI/2025/17
Iepirkuma priekšmets: Būvdarbu veikšana
Iesniegtie un vērtētie piedāvājumi:
SIA "JAKUBINI" — EUR 64 462,20
SIA "Spradzeļi" — EUR 72 370,00
SIA "AMBER KEI" — EUR 79 695,36
Visi piedāvājumi atbilst tehniskās specifikācijas prasībām.
[OUTPUT]
{"is_framework_agreement":false,"award_value":64462.20,"award_value_currency":"EUR","pricing_structure":"LUMP_SUM","tender_notes":"Winner inferred: lowest price, no explicit decision found.","bids":[{"company_name":"SIA \"JAKUBINI\"","bid_amount":64462.20,"bid_currency":"EUR","status":"WON","notes":""},{"company_name":"SIA \"Spradzeļi\"","bid_amount":72370.00,"bid_currency":"EUR","status":"LOST","notes":""},{"company_name":"SIA \"AMBER KEI\"","bid_amount":79695.36,"bid_currency":"EUR","status":"LOST","notes":""}]}

══════════════════════════════════════════════════════════════════════════════"""

# ── User-turn extraction instruction ────────────────────────────────────────
EXTRACTION_INSTRUCTION = """Extract ALL bidder records from the document(s) above.

Return ONLY a valid JSON object starting with { and ending with }. No markdown fences, no explanation, no preamble, no other text whatsoever.

Apply the winner identification rules (RULE 1 → RULE 8) in order. Set pricing_structure and tender_notes fields. Include every bidder."""

# ── Text extraction from DOCX/DOC ───────────────────────────────────────────
def extract_docx_text(filepath: Path) -> str:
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

# ── Build API message content ────────────────────────────────────────────────
def build_content(documents: list[dict]) -> list:
    """
    documents: list of {"filepath": Path, "file_type": str, "label": str}
    Returns: content list for the API messages parameter
    """
    # Keywords that suggest a final decision/report (for corrupt-doc fallback scan)
    _PREFER_KW = {"zinojums", "ziņojums", "lemums", "lēmums", "nosleguma", "noslēguma",
                  "protokols", "zinājums"}
    _SKIP_KW   = {"propfis", "opnprt"}

    content = []
    for i, doc in enumerate(documents):
        label = f"DOCUMENT {i+1}: {doc['label']}\n"
        if doc["file_type"] in ("docx", "doc"):
            try:
                text = extract_docx_text(doc["filepath"])
                if text.strip():
                    content.append({"type": "text", "text": label + text})
                else:
                    print(f"    [WARN] Empty Word text, skipping: {doc['label']}")
            except Exception as e:
                # Some .doc files are not readable by python-docx (legacy format/mislabeled).
                print(f"    [WARN] Could not read Word file, skipping: {doc['label']} ({e})")

                # ── Fallback 1: LibreOffice headless → PDF conversion ─────────────
                _lo_used = False
                if LIBREOFFICE_AVAILABLE:
                    converted_pdf = _convert_doc_to_pdf(doc["filepath"])
                    if converted_pdf:
                        print(f"    [libreoffice_fallback] Converted to PDF: {converted_pdf.name}")
                        try:
                            with open(converted_pdf, "rb") as fh:
                                pdf_bytes = base64.standard_b64encode(fh.read()).decode("utf-8")
                            content.append({"type": "text", "text": label})
                            content.append({
                                "type": "document",
                                "source": {
                                    "type": "base64",
                                    "media_type": "application/pdf",
                                    "data": pdf_bytes,
                                }
                            })
                            _lo_used = True
                        except Exception as e_lo:
                            print(f"    [libreoffice_conversion_failed] Could not read converted PDF: {e_lo}")

                if _lo_used:
                    continue  # successfully added via LibreOffice — skip the folder-scan

                # ── Fallback 2: scan folder for a readable alternative ─────────────
                folder = doc["filepath"].parent
                fallback = None
                if folder.exists():
                    # Pass 1: look for a preferred-keyword match (.docx or .pdf)
                    for f in sorted(folder.iterdir()):
                        if f == doc["filepath"]:
                            continue
                        if f.suffix.lower() not in {".docx", ".pdf"}:
                            continue
                        if any(s in f.name.lower() for s in _SKIP_KW):
                            continue
                        if any(kw in f.name.lower() for kw in _PREFER_KW):
                            fallback = f
                            break
                    # Pass 2: any non-PROPFIS .docx/.pdf in the folder
                    if fallback is None:
                        for f in sorted(folder.iterdir()):
                            if f == doc["filepath"]:
                                continue
                            if f.suffix.lower() not in {".docx", ".pdf"}:
                                continue
                            if any(s in f.name.lower() for s in _SKIP_KW):
                                continue
                            fallback = f
                            break
                if fallback:
                    print(f"    [corrupt_doc_fallback] Using {fallback.name} instead of corrupt {doc['label']}")
                    try:
                        if fallback.suffix.lower() in (".docx", ".doc"):
                            fb_text = extract_docx_text(fallback)
                            if fb_text.strip():
                                content.append({"type": "text", "text": label + fb_text})
                        elif fallback.suffix.lower() == ".pdf":
                            with open(fallback, "rb") as fh:
                                pdf_bytes = base64.standard_b64encode(fh.read()).decode("utf-8")
                            content.append({"type": "text", "text": label})
                            content.append({
                                "type": "document",
                                "source": {
                                    "type": "base64",
                                    "media_type": "application/pdf",
                                    "data": pdf_bytes,
                                }
                            })
                    except Exception as e2:
                        print(f"    [corrupt_doc_fallback_failed] Fallback also unreadable: {e2}")
                else:
                    print(f"    [corrupt_doc_fallback_failed] No readable alternative found for: {doc['label']}")
        elif doc["file_type"] == "pdf":
            pdf_path = doc["filepath"]
            # ── Scanned-PDF detection ─────────────────────────────────────────
            n_chars = _count_pdf_text_chars(pdf_path)
            if n_chars < SCANNED_PDF_CHAR_THRESHOLD:
                print(f"    [scanned_pdf] {doc['label']}: only {n_chars} extractable chars "
                      f"(threshold {SCANNED_PDF_CHAR_THRESHOLD}) — rendering as images")
                image_blocks = _render_pdf_as_images(pdf_path)
                if image_blocks:
                    content.append({"type": "text", "text": label})
                    content.extend(image_blocks)
                    print(f"    [scanned_pdf] Sent {len(image_blocks)} page image(s)")
                else:
                    # Image rendering failed — fall back to document block anyway
                    print(f"    [scanned_pdf] Image rendering failed, sending as document block")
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
            else:
                # Normal text-layer PDF — send as base64 document block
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
    content.append({"type": "text", "text": EXTRACTION_INSTRUCTION})
    return content

# ── Main extraction function ─────────────────────────────────────────────────
def extract_bids(documents: list[dict], procurement_id: int) -> dict:
    """
    Call Haiku API and return parsed JSON dict.
    documents: list of {"filepath": Path, "file_type": str, "label": str}
    Returns: {"result": dict or None, "error": str or None, "response_ms": int}
    """
    start = time.time()
    _wait_for_rate_limit()

    content = build_content(documents)
    # If only instruction remains, we had no readable files for this tender.
    if len(content) == 1:
        elapsed = int((time.time() - start) * 1000)
        return {"result": None, "error": "no_readable_documents", "response_ms": elapsed}

    try:
        response = client.messages.create(
            model=MODEL,
            max_tokens=MAX_TOKENS,
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": content}]
        )
        raw = response.content[0].text.strip()
        if raw.startswith("```"):
            raw = raw.split("\n", 1)[1].rsplit("```", 1)[0].strip()
        result = json.loads(raw)
        elapsed = int((time.time() - start) * 1000)
        return {"result": result, "error": None, "response_ms": elapsed}

    except (anthropic.AuthenticationError, anthropic.APIStatusError):
        raise
    except anthropic.RateLimitError:
        print(f"    [WARN] Rate limit hit, waiting 60s...")
        time.sleep(60)
        _last_call_time = 0  # reset so next call goes immediately
        return extract_bids(documents, procurement_id)  # retry once

    except json.JSONDecodeError as e:
        # ── JSON retry: one more call with an explicit repair instruction ──────
        print(f"    [WARN] JSON parse error on first attempt ({e}), retrying with repair prompt...")
        retry_instruction = (
            EXTRACTION_INSTRUCTION
            + "\n\nIMPORTANT: Your previous response contained invalid JSON. "
            "Return ONLY valid JSON — no markdown fences, no explanation, no preamble, "
            "no trailing text. Start with { and end with }."
        )
        try:
            _wait_for_rate_limit()
            # Rebuild content with the stronger instruction
            retry_content = build_content(documents)
            retry_content[-1] = {"type": "text", "text": retry_instruction}
            retry_response = client.messages.create(
                model=MODEL,
                max_tokens=MAX_TOKENS,
                system=SYSTEM_PROMPT,
                messages=[{"role": "user", "content": retry_content}]
            )
            raw2 = retry_response.content[0].text.strip()
            if raw2.startswith("```"):
                raw2 = raw2.split("\n", 1)[1].rsplit("```", 1)[0].strip()
            result = json.loads(raw2)
            elapsed = int((time.time() - start) * 1000)
            print(f"    [INFO] JSON retry succeeded.")
            return {"result": result, "error": None, "response_ms": elapsed}
        except json.JSONDecodeError as e2:
            elapsed = int((time.time() - start) * 1000)
            return {"result": None, "error": f"json_parse_error_after_retry: {str(e2)}", "response_ms": elapsed}
        except Exception as e2:
            elapsed = int((time.time() - start) * 1000)
            return {"result": None, "error": f"api_error_on_retry: {str(e2)}", "response_ms": elapsed}

    except Exception as e:
        elapsed = int((time.time() - start) * 1000)
        return {"result": None, "error": f"api_error: {str(e)}", "response_ms": elapsed}
