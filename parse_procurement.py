"""
Main entry point. Reads inventory, selects documents, calls Haiku, writes output.

Usage:
  python parse_procurement.py --docs-path ./downloads --gold-only
  python parse_procurement.py --docs-path ./downloads --procurement-ids 156048,157387
  python parse_procurement.py --docs-path ./downloads
"""
import argparse
import zipfile
import pandas as pd
from pathlib import Path
from datetime import datetime

import anthropic
from config import API_KEY
from path_utils import resolve_doc_path
from extractor import extract_bids
from processor import process_result, validate, print_validation, write_output, write_log, add_parse_status

# ── Document type priority ────────────────────────────────────────────────────
DOC_PRIORITY = {
    "Procurement stage final report": 0,
    "Opening meeting final financial proposal": 1,
    "Opening meeting protocol": 2,
    "Contract": 3,  # lowest-priority fallback when no report/protocol is readable
}
SUPPORTED_FILE_TYPES = {"docx", "doc", "pdf", "edoc", "edocx"}

# New inventory uses Latvian doc types; map to English for selection logic
LATVIAN_TO_ENGLISH = {
    "Iepirkuma dokuments": "Procurement documents",
    "Līguma dokuments": "Contract",
    "Iepirkuma posma gala ziņojums": "Procurement stage final report",
    "Atvēršanas sanāksmes finanšu piedāvājumu kopsavilkums": "Opening meeting final financial proposal",
    "Komisijas atbilde": "Commission respond",
    "Atvēršanas sanāksmes protokols": "Opening meeting protocol",
}


# ── edoc fallback helpers ─────────────────────────────────────────────────────
# When an inventory entry has file_type 'edoc'/'edocx', the EIS scraper has already
# extracted the archive contents to the same folder (extract_to_same_folder=True in
# extract_all_archives_in_directory). These helpers find the extracted document.

_EDOC_TYPES = {"edoc", "edocx"}
_EDOC_SKIP = {"propfis", "opnprt"}           # opening-protocol / financial-summary filenames
_EDOC_PREFER = {                              # keywords suggesting a final report or decision
    "zinojums", "ziņojums", "zinājums",
    "lemums", "lēmums",
    "nosleguma", "noslēguma",
}


def _scan_folder_for_docs(folder: Path) -> list:
    """Return non-PROPFIS .docx/.doc/.pdf files in folder, sorted."""
    candidates = []
    for f in sorted(folder.iterdir()):
        if f.suffix.lower() not in {".docx", ".doc", ".pdf"}:
            continue
        name_l = f.name.lower()
        if any(s in name_l for s in _EDOC_SKIP):
            continue
        candidates.append(f)
    return candidates


def _find_extracted_from_edoc(edoc_resolved_path: Path):
    """
    Given the resolved path of an .edoc inventory entry (e.g. downloads/115083/foo.edoc),
    find the extracted document in the same folder.  Two strategies:

    1. Scan the folder for already-extracted .docx/.doc/.pdf (the EIS scraper does this
       automatically via extract_to_same_folder=True when it runs).
    2. If nothing found but the .edoc file itself exists, extract it on-the-fly to the
       same folder using zipfile (consistent with the scraper's own extraction logic).

    Returns (Path, file_type_str) or None.
    Prefers filenames with final-report/decision keywords; skips PROPFIS/opening-protocol files.
    """
    folder = edoc_resolved_path.parent
    if not folder.exists():
        return None

    # ── Strategy 1: already-extracted sibling ────────────────────────────────
    candidates = _scan_folder_for_docs(folder)

    # ── Strategy 2: on-the-fly extraction ────────────────────────────────────
    if not candidates and edoc_resolved_path.exists():
        try:
            with zipfile.ZipFile(edoc_resolved_path) as zf:
                for member in zf.namelist():
                    # Only extract root-level documents (skip META-INF/* etc.)
                    if "/" in member:
                        continue
                    if Path(member).suffix.lower() in {".docx", ".doc", ".pdf"}:
                        zf.extract(member, folder)
                        print(f"    [edoc] Extracted on-the-fly: {member}")
        except Exception as e:
            print(f"    [WARN] Could not extract {edoc_resolved_path.name}: {e}")
        candidates = _scan_folder_for_docs(folder)

    if not candidates:
        return None

    # Prefer files whose names suggest a final report / decision
    for f in candidates:
        if any(kw in f.name.lower() for kw in _EDOC_PREFER):
            return f, f.suffix.lstrip(".")

    # If there is exactly one non-skipped candidate, use it
    if len(candidates) == 1:
        return candidates[0], candidates[0].suffix.lstrip(".")

    return None


def load_inventory(inv_path: Path) -> pd.DataFrame:
    """Load inventory (CSV or XLSX), derive file_type, normalize doc_row_type."""
    if inv_path.suffix.lower() == ".csv":
        inv = pd.read_csv(inv_path)
    else:
        inv = pd.read_excel(inv_path)
    if "file_type" not in inv.columns:
        inv["file_type"] = inv["saved_filename"].str.rsplit(".", n=1).str[-1].str.lower()
    inv["doc_row_type"] = inv["doc_row_type"].map(LATVIAN_TO_ENGLISH).fillna(inv["doc_row_type"])
    return inv

def get_documents_for_tender(procurement_id: int, inv: pd.DataFrame, docs_base: Path) -> list[dict]:
    """
    Returns list of document dicts to send to Haiku for this tender.
    Each dict: {"filepath": Path, "file_type": str, "label": str, "filename": str, "doc_type": str}
    """
    rows = inv[inv["procurement_id"] == procurement_id].copy()
    rows = rows[rows["doc_row_type"].isin(DOC_PRIORITY.keys())]
    rows = rows[rows["file_type"].isin(SUPPORTED_FILE_TYPES)]
    # Skip mimetype files (container metadata, ~31 bytes)
    rows = rows[~rows["saved_filename"].str.lower().str.contains("mimetype", na=False)]

    if rows.empty:
        return []

    rows["priority"] = rows["doc_row_type"].map(DOC_PRIORITY)
    rows = rows.sort_values("priority")

    # Always include the highest-priority document
    docs = []
    best = rows.iloc[0]
    best_path = resolve_doc_path(best["local_path"], docs_base, tender_id=procurement_id)

    best_file_type = best["file_type"]
    if best_file_type in _EDOC_TYPES:
        extracted = _find_extracted_from_edoc(best_path) if best_path else None
        if extracted:
            best_path, best_file_type = extracted
            print(f"    [edoc] Using extracted sibling: {best_path.name}")
        else:
            print(f"    [WARN] edoc with no extracted sibling found: {best['saved_filename']}")
            best_path = None

    if best_path and best_path.exists():
        docs.append({
            "filepath": best_path,
            "file_type": best_file_type,
            "label": best["saved_filename"],
            "filename": best["saved_filename"],
            "doc_type": best["doc_type"] if "doc_type" in best else best["doc_row_type"],
        })

    # If best doc is a decision/report, also include financial proposal if available
    best_name_lower = best["saved_filename"].lower()
    is_decision = any(kw in best_name_lower for kw in ["lēmums", "lemums", "zinojums", "ziņojums"])
    is_protocol = "protokols" in best_name_lower

    if is_decision and not is_protocol:
        financial_rows = rows[rows["doc_row_type"] == "Opening meeting final financial proposal"]
        for _, fin_row in financial_rows.iterrows():
            fin_path = resolve_doc_path(fin_row["local_path"], docs_base, tender_id=procurement_id)
            fin_file_type = fin_row["file_type"]
            if fin_file_type in _EDOC_TYPES:
                extracted = _find_extracted_from_edoc(fin_path) if fin_path else None
                if extracted:
                    fin_path, fin_file_type = extracted
                else:
                    fin_path = None
            if fin_path and fin_path.exists():
                docs.append({
                    "filepath": fin_path,
                    "file_type": fin_file_type,
                    "label": fin_row["saved_filename"],
                    "filename": fin_row["saved_filename"],
                    "doc_type": fin_row["doc_row_type"],
                })
                break  # one financial proposal is enough

    return docs

def main():
    parser = argparse.ArgumentParser(description="Procurement bid extractor using Claude Haiku")
    parser.add_argument("--docs-path", required=True, help="Path to local downloads folder")
    parser.add_argument("--inventory", type=str, default=None,
                        help="Path to inventory file (CSV or XLSX). Default: auto-detect inventory_updated.csv or inventory.xlsx")
    parser.add_argument("--procurement-ids", help="Comma-separated tender IDs to process (default: all)")
    parser.add_argument("--gold-only", action="store_true",
                        help="Only process tenders that have gold standard entries")
    args = parser.parse_args()

    docs_base = Path(args.docs_path).resolve()
    if not docs_base.exists():
        print(f"❌ docs-path does not exist: {docs_base}")
        return
    if not API_KEY or API_KEY == "your-api-key-here" or not API_KEY.startswith("sk-ant-"):
        print("[ERROR] API key is missing or invalid format.")
        print("Set it before running:")
        print("  PowerShell: $env:ANTHROPIC_API_KEY='sk-ant-...'\n")
        return

    # ── Load inventory and gold standard ───────────────────────────────────────
    cwd = Path(".").resolve()
    if args.inventory:
        inv_path = Path(args.inventory).resolve()
    else:
        inv_path = cwd / "inventory_updated.csv"
        if not inv_path.exists():
            inv_path = cwd / "inventory.xlsx"
    if not inv_path.exists():
        print(f"[ERROR] Inventory not found: {inv_path}")
        print("Copy inventory_updated.csv or inventory.xlsx into procurement_parser/, or use --inventory PATH")
        return
    print(f"Loading inventory: {inv_path.name}")
    inv = load_inventory(inv_path)
    gold = pd.read_excel(cwd / "inventory_v3.xlsx", sheet_name="bid_level", header=0)
    tender_l = pd.read_excel(cwd / "inventory_v3.xlsx", sheet_name="tender_level", header=0)

    # ── Determine which tenders to process ───────────────────────────────────
    if args.procurement_ids:
        target_ids = [int(x.strip()) for x in args.procurement_ids.split(",")]
    elif args.gold_only:
        target_ids = sorted(gold["tender_id"].dropna().astype(int).unique().tolist())
    else:
        target_ids = sorted(inv["procurement_id"].dropna().astype(int).unique().tolist())

    print(f"🎯 Processing {len(target_ids)} tenders: {target_ids}\n")

    # ── Main loop ─────────────────────────────────────────────────────────────
    all_rows = []
    log_rows = []
    processed_count = 0
    output_path = Path("bid_level_extracted.xlsx")
    log_path = Path("extraction_log.csv")

    def checkpoint():
        """Write current state to disk."""
        add_parse_status(all_rows, gold)
        write_output(all_rows, output_path)
        write_log(log_rows, log_path)

    for procurement_id in target_ids:
        print(f"[{procurement_id}] Starting...")

        # Get tender_level row for fallback award_value
        tl_rows = tender_l[tender_l["tender_id"] == procurement_id]
        tl_row = tl_rows.iloc[0] if not tl_rows.empty else None

        # Get documents
        documents = get_documents_for_tender(procurement_id, inv, docs_base)

        if not documents:
            print(f"[{procurement_id}] [WARN] No supported documents found - skipping")
            log_rows.append({
                "tender_id": procurement_id,
                "filename": "",
                "file_type": "",
                "doc_type": "",
                "status": "skipped",
                "bids_found": 0,
                "api_response_ms": 0,
                "error_message": "no supported documents found",
                "timestamp": datetime.now().isoformat(),
            })
            processed_count += 1
            if processed_count % 50 == 0:
                checkpoint()
                print(f"    [CHECKPOINT] Saved {processed_count} tenders")
            continue

        filenames = [d["filename"] for d in documents]
        print(f"[{procurement_id}] Documents: {filenames}")

        try:
            result = extract_bids(documents, procurement_id)
        except (anthropic.AuthenticationError, anthropic.APIStatusError) as e:
            print(f"\n[ERROR] API credits exhausted or authentication failed: {e}")
            if all_rows or log_rows:
                checkpoint()
            n = len(log_rows)
            print(f"API credits exhausted. Saved results for {n} tenders processed so far.")
            return

        if result["error"]:
            print(f"[{procurement_id}] [ERROR] API error: {result['error']}")
            log_rows.append({
                "tender_id": procurement_id,
                "filename": "; ".join(filenames),
                "file_type": documents[0]["file_type"],
                "doc_type": documents[0]["doc_type"],
                "status": "api_error",
                "bids_found": 0,
                "api_response_ms": result["response_ms"],
                "error_message": result["error"],
                "timestamp": datetime.now().isoformat(),
            })
            processed_count += 1
            if processed_count % 50 == 0:
                checkpoint()
                print(f"    [CHECKPOINT] Saved {processed_count} tenders")
            continue

        # Post-process
        rows = process_result(
            procurement_id,
            result["result"],
            filenames,
            tl_row,
        )

        bids_found = len(rows)
        print(f"[{procurement_id}] [OK] Extracted {bids_found} bids in {result['response_ms']}ms")
        all_rows.extend(rows)

        log_rows.append({
            "tender_id": procurement_id,
            "filename": "; ".join(filenames),
            "file_type": documents[0]["file_type"],
            "doc_type": documents[0]["doc_type"],
            "status": "success",
            "bids_found": bids_found,
            "api_response_ms": result["response_ms"],
            "error_message": "",
            "timestamp": datetime.now().isoformat(),
        })
        processed_count += 1

        if processed_count % 50 == 0:
            checkpoint()
            print(f"    [CHECKPOINT] Saved {processed_count} tenders")

    # ── Add parse status vs gold standard, then write outputs ──────────────────
    all_rows = add_parse_status(all_rows, gold)
    print("\n" + "="*60)
    extracted_df = write_output(all_rows)
    write_log(log_rows)

    # ── Validate if gold standard tenders were processed ─────────────────────
    gold_tenders_processed = set(target_ids) & set(gold["tender_id"].dropna().astype(int))
    if gold_tenders_processed and extracted_df is not None:
        print("\nRunning validation against gold standard...")
        v = validate(extracted_df, gold)
        print_validation(v)

if __name__ == "__main__":
    main()
