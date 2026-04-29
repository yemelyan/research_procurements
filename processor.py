"""
Post-processing: converts raw Haiku JSON into output rows,
applies Sample_bid / General_agreement / Award_value rules,
and writes bid_level_extracted.xlsx + extraction_log.csv
"""
import re
import csv
import unicodedata
import pandas as pd
from pathlib import Path
from datetime import datetime

# ── Company name normalisation for matching ──────────────────────────────────
LEGAL_FORM_PATTERN = r"\b(?:s\.?i\.?a\.?|a\.?s\.?|p\.?s\.?i\.?a\.?|z\.?s\.?|i\.?k\.?)\b"


def _strip_diacritics(value: str) -> str:
    normalized = unicodedata.normalize("NFKD", value)
    return "".join(ch for ch in normalized if not unicodedata.combining(ch))


def normalise_name(name: str) -> str:
    if not isinstance(name, str):
        return ""
    n = _strip_diacritics(name.lower())
    # Handle curly quotes / brackets / punctuation variants and mojibake replacement chars.
    n = n.replace("�", " ")
    n = re.sub(r"[\"'`“”„‟«»()\[\]{}<>]", " ", n)
    n = re.sub(r"[_.,;:!/\\|@#$%^&*+=?~-]", " ", n)
    # Standardize legal form tokens.
    n = re.sub(r"\bs\.?i\.?a\.?\b", "sia", n)
    n = re.sub(r"\ba\.?s\.?\b", "as", n)
    n = re.sub(r"\bp\.?s\.?i\.?a\.?\b", "psia", n)
    n = re.sub(r"\bz\.?s\.?\b", "zs", n)
    n = re.sub(r"\bi\.?k\.?\b", "ik", n)
    n = re.sub(r'\s+', ' ', n).strip()
    return n

def names_match(a: str, b: str) -> bool:
    na, nb = normalise_name(a), normalise_name(b)
    if not na or not nb:
        return False
    if na == nb or na in nb or nb in na:
        return True

    # Secondary match: ignore legal form placement (e.g., "SIA X" vs "X, SIA").
    core_a = re.sub(LEGAL_FORM_PATTERN, " ", na)
    core_b = re.sub(LEGAL_FORM_PATTERN, " ", nb)
    core_a = re.sub(r"\s+", " ", core_a).strip()
    core_b = re.sub(r"\s+", " ", core_b).strip()
    if not core_a or not core_b:
        return False
    return core_a == core_b or core_a in core_b or core_b in core_a


def add_parse_status(rows: list[dict], gold_df: pd.DataFrame) -> list[dict]:
    """
    Add a Parse_status column to each row: "OK" (100% match), "N/A" (tender not in gold),
    or specifics: "Name not in gold", "Amount mismatch", "Status mismatch", "Amount & status mismatch".
    """
    if gold_df is None or gold_df.empty:
        for r in rows:
            r["Parse_status"] = "N/A"
        return rows

    gold_tenders = set(gold_df["tender_id"].dropna().astype(int))
    out = []
    for r in rows:
        tid = r.get("tender_id")
        if tid not in gold_tenders:
            r["Parse_status"] = "N/A"
            out.append(r)
            continue
        gld = gold_df[gold_df["tender_id"] == tid]
        company = r.get("company_name", "")
        bid_amount = r.get("bid_amount")
        status = str(r.get("Status", "")).strip().upper()
        best = None
        for _, gr in gld.iterrows():
            if names_match(str(gr.get("company_name", "")), company):
                best = gr
                break
        if best is None:
            r["Parse_status"] = "Name not in gold"
            out.append(r)
            continue
        ga = best.get("bid_amount")
        gs = str(best.get("Status", "")).strip().upper()
        amount_ok = False
        if ga is not None and bid_amount is not None and ga != 0:
            amount_ok = abs(float(ga) - float(bid_amount)) / abs(float(ga)) <= 0.01
        elif (ga is None or (isinstance(ga, float) and pd.isna(ga))) and (bid_amount is None or (isinstance(bid_amount, float) and pd.isna(bid_amount))):
            amount_ok = True
        status_ok = status == gs
        if amount_ok and status_ok:
            r["Parse_status"] = "OK"
        elif not amount_ok and not status_ok:
            r["Parse_status"] = "Amount & status mismatch"
        elif not amount_ok:
            r["Parse_status"] = "Amount mismatch"
        else:
            r["Parse_status"] = "Status mismatch"
        out.append(r)
    return out


# ── Post-process a single tender's API result ────────────────────────────────
def process_result(procurement_id: int, api_result: dict,
                   source_filenames: list[str],
                   tender_level_row: pd.Series | None) -> list[dict]:
    """
    Converts raw Haiku JSON dict into a list of output row dicts.
    """
    bids = api_result.get("bids", [])
    is_framework = api_result.get("is_framework_agreement", False)
    api_award_value = api_result.get("award_value")
    api_award_currency = api_result.get("award_value_currency", "EUR")

    # Award value: prefer Haiku, fall back to tender_level sheet
    award_value = api_award_value
    if award_value is None and tender_level_row is not None:
        award_value = tender_level_row.get("award_amount")

    # Check if tender name in IUB data suggests framework agreement
    source_doc_str = " ; ".join(source_filenames)

    # New top-level fields added in v2 prompt
    pricing_structure = api_result.get("pricing_structure", "UNKNOWN") or "UNKNOWN"
    tender_notes = api_result.get("tender_notes", "") or ""

    rows = []
    for i, bid in enumerate(bids):
        company = bid.get("company_name", "")
        bid_amount = bid.get("bid_amount")
        bid_currency = bid.get("bid_currency", "EUR")
        status = bid.get("status", "LOST").upper()
        notes_raw = bid.get("notes", "") or ""

        # Validate status
        if status not in ("WON", "LOST", "DISQUALIFIED"):
            status = "LOST"

        # ── Sample_bid detection ──────────────────────────────────────────────
        # A "sample bid" is a placeholder / theoretical price used in framework
        # agreements, not a genuine competitive offer.
        sample_bid = False

        # Coefficient bids in framework agreements are always indicative placeholders
        if is_framework and bid_currency == "COEFFICIENT":
            sample_bid = True

        # Very small nominal amounts in framework agreements (e.g. EUR 1 test bids)
        if is_framework and bid_amount is not None and bid_amount < 500:
            sample_bid = True

        # Explicit keywords in notes (LLM flagged it)
        if any(kw in notes_raw.lower() for kw in
               ["teorētisks", "paraugs", "indikatīvs", "theoretical", "sample", "indicative"]):
            sample_bid = True

        # bid_amount << award_value heuristic — ONLY fire for framework agreements.
        # For non-framework unit-rate contracts the bid_amount is a per-unit price
        # (e.g. EUR 85/hour) which is legitimately far below the contract ceiling;
        # firing here would produce false positives for UNIT_RATE / MONTHLY_RETAINER.
        if (is_framework and
                pricing_structure not in ("UNIT_RATE", "MONTHLY_RETAINER") and
                award_value and bid_amount and
                award_value > 0 and bid_amount < award_value / 10):
            sample_bid = True

        rows.append({
            "tender_id": procurement_id,
            "bidder_seq": i + 1,
            "company_name": company,
            "bid_amount": bid_amount,
            "currency": bid_currency,
            "Status": status,
            "Award_value": award_value,
            "Source_Document": source_doc_str,
            "Sample_bid": sample_bid,
            "General_agreement": is_framework,
            "Pricing_structure": pricing_structure,
            "Tender_notes": tender_notes,
            "Notes": notes_raw,
        })

    # Re-assign bidder_seq by bid_amount ascending (None amounts go last)
    rows_sorted = sorted(rows, key=lambda r: (r["bid_amount"] is None, r["bid_amount"] or 0))
    for i, r in enumerate(rows_sorted):
        r["bidder_seq"] = i + 1

    return rows_sorted

# ── Validation ───────────────────────────────────────────────────────────────
def validate(extracted_df: pd.DataFrame, gold_df: pd.DataFrame) -> dict:
    common_tenders = set(extracted_df["tender_id"]) & set(gold_df["tender_id"])
    if not common_tenders:
        return {"error": "No common tenders to validate"}

    total_gold = 0
    total_matched = 0
    total_amount_ok = 0
    total_status_ok = 0
    per_tender = []

    for tid in sorted(common_tenders):
        ext = extracted_df[extracted_df["tender_id"] == tid]
        gld = gold_df[gold_df["tender_id"] == tid]
        gold_bids = len(gld)
        total_gold += gold_bids

        name_matches = 0
        amount_ok = 0
        status_ok = 0
        mismatches = []

        for _, gold_row in gld.iterrows():
            best_match = None
            for _, ext_row in ext.iterrows():
                if names_match(str(gold_row["company_name"]), str(ext_row["company_name"])):
                    best_match = ext_row
                    break

            if best_match is not None:
                name_matches += 1
                total_matched += 1
                # Amount check: within 1%
                ga, ea = gold_row.get("bid_amount"), best_match.get("bid_amount")
                if ga is not None and ea is not None and ga != 0:
                    if abs(float(ga) - float(ea)) / abs(float(ga)) <= 0.01:
                        amount_ok += 1
                        total_amount_ok += 1
                elif ga is None and ea is None:
                    amount_ok += 1
                    total_amount_ok += 1
                # Status check
                if str(gold_row.get("Status","")).upper() == str(best_match.get("Status","")).upper():
                    status_ok += 1
                    total_status_ok += 1
            else:
                mismatches.append(str(gold_row["company_name"])[:40])

        per_tender.append({
            "tender_id": tid,
            "gold_bids": gold_bids,
            "extracted_bids": len(ext),
            "name_matches": f"{name_matches}/{gold_bids}",
            "amount_ok": f"{amount_ok}/{name_matches}" if name_matches else "0/0",
            "status_ok": f"{status_ok}/{name_matches}" if name_matches else "0/0",
            "mismatches": ", ".join(mismatches) if mismatches else "",
        })

    nm_rate   = total_matched / total_gold if total_gold else 0
    amt_rate  = total_amount_ok / total_matched if total_matched else 0
    stat_rate = total_status_ok / total_matched if total_matched else 0
    combined  = nm_rate * 0.40 + amt_rate * 0.40 + stat_rate * 0.20

    return {
        "per_tender": per_tender,
        "name_match_rate": nm_rate,
        "amount_accuracy": amt_rate,
        "status_accuracy": stat_rate,
        "combined_score": combined,
        "total_gold": total_gold,
        "total_matched": total_matched,
    }

def print_validation(v: dict):
    if "error" in v:
        print(f"\n[WARN] Validation error: {v['error']}")
        return

    print("\n" + "="*60)
    print("VALIDATION REPORT")
    print("="*60)
    print(f"{'tender_id':<10} {'gold':>5} {'extr':>5} {'names':>7} {'amounts':>8} {'status':>7}  mismatches")
    print("-"*80)
    for r in v["per_tender"]:
        print(f"{r['tender_id']:<10} {r['gold_bids']:>5} {r['extracted_bids']:>5} "
              f"{r['name_matches']:>7} {r['amount_ok']:>8} {r['status_ok']:>7}  {r['mismatches'][:50]}")
    print("-"*80)
    print(f"\nName match rate:   {v['name_match_rate']*100:.1f}%")
    print(f"Amount accuracy:   {v['amount_accuracy']*100:.1f}%")
    print(f"Status accuracy:   {v['status_accuracy']*100:.1f}%")
    print(f"Combined score:    {v['combined_score']*100:.1f}%  (threshold: 80%)")
    if v["combined_score"] >= 0.80:
        print("\n[PASS]")
        print("<promise>PARSER_DONE</promise>")
    else:
        print("\n[FAIL] See mismatches above to improve extraction")

# ── Write outputs ─────────────────────────────────────────────────────────────
def write_output(rows: list[dict], output_path: Path = Path("bid_level_extracted.xlsx")):
    if not rows:
        print("[WARN] No rows to write")
        return
    df = pd.DataFrame(rows)
    col_order = ["tender_id","bidder_seq","company_name","bid_amount","currency",
                 "Status","Award_value","Source_Document","Sample_bid","General_agreement",
                 "Pricing_structure","Tender_notes","Notes","Parse_status"]
    df = df[[c for c in col_order if c in df.columns]]
    try:
        df.to_excel(output_path, index=False, sheet_name="bid_level")
    except PermissionError:
        # File is open elsewhere (e.g. Excel); write to timestamped backup.
        fallback = output_path.parent / f"bid_level_extracted_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        df.to_excel(fallback, index=False, sheet_name="bid_level")
        print(f"\n[OK] Output written: {fallback}  ({len(df)} rows)  (default file was in use)")
        return df
    print(f"\n[OK] Output written: {output_path}  ({len(df)} rows)")
    return df

def write_log(log_rows: list[dict], log_path: Path = Path("extraction_log.csv")):
    if not log_rows:
        return
    try:
        with open(log_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=[
                "tender_id","filename","file_type","doc_type",
                "status","bids_found","api_response_ms","error_message","timestamp"
            ])
            writer.writeheader()
            writer.writerows(log_rows)
        print(f"[OK] Log written: {log_path}  ({len(log_rows)} rows)")
    except PermissionError:
        fallback = log_path.parent / f"extraction_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        with open(fallback, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=[
                "tender_id","filename","file_type","doc_type",
                "status","bids_found","api_response_ms","error_message","timestamp"
            ])
            writer.writeheader()
            writer.writerows(log_rows)
        print(f"[OK] Log written: {fallback}  ({len(log_rows)} rows)  (default file was in use)")
