# Procurement Parser — Engineering Overview

**Purpose:** Brief for the lead project engineer before broader processing sessions.  
**Project:** Latvian public procurement bid-level data extraction pipeline.  
**Last updated:** February 2025.

---

## 1. Project Goal

Extract structured bid-level data from Latvian procurement documents (Word/PDF) using the Claude Haiku API. Output must align with a gold-standard schema for dissertation research.

**Input:** Excel inventory (`inventory_v3.xlsx`) + local document folders.  
**Output:** `bid_level_extracted.xlsx` (bid-level rows) + `extraction_log.csv` (run log).

---

## 2. Architecture

```
┌─────────────────────────────────────────────────────────────────────────────┐
│  parse_procurement.py (main entry point)                                    │
│  - Loads inventory Excel                                                    │
│  - Selects tenders (--gold-only, --procurement-ids, or all)                 │
│  - For each tender: get_documents_for_tender() → extract_bids() → process   │
│  - add_parse_status() vs gold standard                                      │
│  - write_output() + write_log()                                              │
└─────────────────────────────────────────────────────────────────────────────┘
         │                    │                    │
         ▼                    ▼                    ▼
┌──────────────┐    ┌──────────────────┐    ┌──────────────────┐
│ path_utils   │    │ extractor         │    │ processor        │
│ - resolve_   │    │ - build_content   │    │ - process_result │
│   doc_path   │    │ - extract_bids    │    │ - add_parse_     │
│              │    │ (Claude Haiku API) │    │   status         │
└──────────────┘    └──────────────────┘    │ - validate       │
         │                    │              │ - write_output   │
         │                    │              │ - write_log      │
         │                    │              └──────────────────┘
         │                    │
         ▼                    ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│  config.py (API key, model, rate limits)                                     │
│  inventory_v3.xlsx (Inventory, bid_level, tender_level sheets)               │
│  downloads/ (numbered subfolders: 156048/, 157387/, …)                       │
└─────────────────────────────────────────────────────────────────────────────┘
```

**Data flow:**
1. **Inventory** → which documents exist per tender (paths, types).
2. **path_utils** → map inventory paths to local `docs_base/tender_id/filename`.
3. **extractor** → read DOCX/DOC/PDF, send to Haiku, get JSON.
4. **processor** → convert JSON to rows, add Sample_bid/General_agreement, validate vs gold, add Parse_status.
5. **Output** → Excel + CSV.

---

## 3. File Layout

| File | Role |
|------|------|
| `parse_procurement.py` | Main script. CLI, tender loop, document selection, orchestration. |
| `extractor.py` | Haiku API calls. Text extraction (DOCX/DOC), PDF base64, rate limiting, JSON retry. |
| `processor.py` | Post-processing, validation, name matching, output writing. |
| `path_utils.py` | Resolve inventory paths to local paths (handles `downloads/` and numbered subfolders). |
| `config.py` | API key (env or file), model, rate limits. |
| `diagnose.py` | Standalone: check that documents exist on disk before running parser. |
| `requirements.txt` | Python dependencies. |

---

## 4. Dependencies

```
anthropic>=0.40.0   # Claude API client
python-docx         # Word (.docx/.doc) text extraction
pandas              # DataFrames, Excel I/O
openpyxl            # Excel engine for pandas
```

**Standard library:** `pathlib`, `json`, `time`, `csv`, `re`, `unicodedata`, `base64`, `argparse`, `datetime`, `os`.

---

## 5. Configuration (`config.py`)

| Setting | Purpose |
|---------|---------|
| `API_KEY` | From `ANTHROPIC_API_KEY` env var, else placeholder. |
| `MODEL` | `claude-haiku-4-5-20251001` |
| `MAX_TOKENS` | 4096 |
| `MIN_SECONDS_BETWEEN_CALLS` | 13 (free tier ~5 req/min) |
| `MAX_INPUT_TOKENS_PER_CALL` | 4500 |

**API key:** Must be set before running. PowerShell: `$env:ANTHROPIC_API_KEY='sk-ant-...'`

---

## 6. Document Selection Logic

**Priority (lower = preferred):**
1. Procurement stage final report  
2. Opening meeting final financial proposal  
3. Opening meeting protocol  

**Supported formats:** `docx`, `doc`, `pdf`.  
**Excluded:** mimetype files, unreadable Word files (skipped with warning).

**Path resolution:** Inventory may use Google Drive–style paths. `path_utils.resolve_doc_path()`:
- If path contains `downloads` → use segment after `downloads`.
- Else → `docs_base / tender_id / filename` (numbered subfolders).

---

## 7. Extraction (Haiku)

- **DOCX/DOC:** Text via `python-docx` (paragraphs + tables). Unreadable files skipped.
- **PDF:** Base64-encoded, sent as document block.
- **Output schema:** `{ is_framework_agreement, award_value, award_value_currency, bids: [{ company_name, bid_amount, bid_currency, status, notes }] }`.
- **Status values:** `WON`, `LOST`, `DISQUALIFIED`.
- **Retry:** On JSON parse failure, retry with stricter prompt; strip markdown fences if present.
- **Rate limiting:** `MIN_SECONDS_BETWEEN_CALLS` between calls; 60s pause on `RateLimitError`.

---

## 8. Post-Processing (processor.py)

- **process_result:** Map Haiku JSON → output rows. Assign `bidder_seq` by ascending `bid_amount`.
- **Sample_bid:** Framework + coefficient/small amount; or notes with “teorētisks”/“paraugs”; or amount &lt; 10% of award.
- **General_agreement:** From `is_framework_agreement`.
- **add_parse_status:** Per-row validation vs gold: `OK`, `N/A`, `Name not in gold`, `Amount mismatch`, `Status mismatch`, `Amount & status mismatch`.
- **validate:** Name/amount/status match rates; combined score (40% name, 40% amount, 20% status); 80% threshold for PASS.

**Name matching:** Diacritics stripped, legal forms (SIA, AS, PSIA, ZS, IK) normalized, quotes/brackets removed. Substring and core-name matching used.

---

## 9. Output Files

| File | Contents |
|------|----------|
| `bid_level_extracted.xlsx` | Sheet `bid_level`: tender_id, bidder_seq, company_name, bid_amount, currency, Status, Award_value, Source_Document, Sample_bid, General_agreement, Notes, **Parse_status** |
| `extraction_log.csv` | tender_id, filename, file_type, doc_type, status, bids_found, api_response_ms, error_message, timestamp |

**File locking:** If default output files are open (e.g. in Excel), script writes timestamped backups (`bid_level_extracted_YYYYMMDD_HHMMSS.xlsx`, `extraction_log_YYYYMMDD_HHMMSS.csv`).

---

## 10. Excel Input Schema (inventory_v3.xlsx)

| Sheet | Role |
|-------|------|
| **Inventory** | procurement_id, doc_row_type, file_type, saved_filename, local_path |
| **bid_level** | Gold standard: tender_id, company_name, bid_amount, Status |
| **tender_level** | Fallback award_value (tender_id, award_amount) |

---

## 11. CLI Usage

```bash
# From procurement_parser/
cd procurement_parser

# Set API key (PowerShell)
$env:ANTHROPIC_API_KEY='sk-ant-...'

# Diagnose before run (no API calls)
python diagnose.py --docs-path "C:\...\Dati\downloads"

# Run gold-standard tenders only
python parse_procurement.py --docs-path "C:\...\Dati\downloads" --gold-only

# Run specific tenders
python parse_procurement.py --docs-path "C:\...\Dati\downloads" --procurement-ids 156048,157387

# Run all tenders in inventory
python parse_procurement.py --docs-path "C:\...\Dati\downloads"
```

---

## 12. Design Principles

1. **Single folder:** All code and config in `procurement_parser/`; inventory and docs paths configurable.
2. **Fail-safe:** Unreadable Word files skipped; PermissionError → timestamped backup output.
3. **Validation:** Per-row `Parse_status` and aggregate validation report vs gold.
4. **Rate limiting:** Built-in pauses to respect Anthropic free tier.
5. **Windows-friendly:** ASCII-only console output where possible; path handling for Windows paths and numbered subfolders.

---

## 13. Preparation for Broader Processing

**Before scaling:**
1. Run `diagnose.py` to confirm documents exist for target tenders.
2. Ensure `ANTHROPIC_API_KEY` is set in the session.
3. Close `bid_level_extracted.xlsx` if open (or rely on timestamped backup).
4. Consider API costs: each tender = 1–2 API calls; rate limit ~5/min on free tier.

**Potential extensions:**
- Batch/resume: process in chunks, persist progress.
- Parallel workers: multiple API keys or higher tier for concurrency.
- Additional document types or extraction fields.
- Different output formats (CSV, database).

---

## 14. Known Limitations

- `.doc` (legacy Word) may fail if file is mislabeled or corrupted; such files are skipped.
- PDFs sent as base64; large PDFs may hit token limits.
- Validation assumes gold standard columns: `tender_id`, `company_name`, `bid_amount`, `Status`.
- Console encoding: avoid Unicode symbols in print statements on some Windows terminals.
