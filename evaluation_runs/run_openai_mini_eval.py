#!/usr/bin/env python3
"""
Run a strict gold-standard mini evaluation (OpenAI provider) for nolot/no-MEAT extraction.

What this script does:
1) Builds the tender ID set from gold_standard_v9.xlsx where award_method_type=PRICE_COMPETITIVE.
2) Excludes any tender IDs used in prompt examples (parsed from the active prompt file).
3) Runs extraction_v4.py with --provider openai on the resulting ID set.
4) Produces evaluation artifacts in a timestamped run folder:
   - extraction output workbook (prompt-compatible sheets)
   - evaluation_overview.json
   - per_field_accuracy.csv
   - per_case_error_log.csv
   - coding_note_failure_review.csv
   - run_metadata.json
   - extraction_stdout.log / extraction_stderr.log
   Bidder pairing: by default, gold↔extracted rows are matched with strict `names_match` first, then
   a high-similarity pass (`name_pairing_score` ≥ threshold) so minor label differences do not
   count as a missing bidder. `evaluation_overview.json` includes `bidder_detection` (lenient) and
   `bidder_detection.strict` (names_match only). Rows paired only via similarity get `fuzzy_name_pairing` in
   the per-case error log (informational, not a coding-note failure).
"""

from __future__ import annotations

import csv
import json
import math
import argparse
import re
import subprocess
import sys
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl.styles import PatternFill


PROJECT_ROOT = Path(__file__).resolve().parents[3]
PARSER_DIR = Path(__file__).resolve().parents[1]
if str(PARSER_DIR) not in sys.path:
    sys.path.insert(0, str(PARSER_DIR))
from company_name_utils import normalize_company_name, names_match, name_pairing_score

PROMPT_PATH_DEFAULT = PROJECT_ROOT / "Parser_2" / "nolot_nomeat" / "extraction_prompt_nomeat_nolot_lean_v2.md"
GOLD_PATH = PROJECT_ROOT / "gold_standard_v12.xlsx"
DOCS_PATH = PROJECT_ROOT / "downloads"
INVENTORY_PATH = PROJECT_ROOT / "inventory.xlsx"
EXTRACTION_SCRIPT = PARSER_DIR / "extraction_v4.py"

# When strict `names_match` fails, pair gold↔extracted if token/sequence similarity is high enough and
# the best candidate is clearly better than the runner-up (avoids ambiguous 1:1 false links).
FUZZY_BIDDER_NAME_MIN_SIMILARITY = 0.84
FUZZY_BIDDER_NAME_AMBIGUITY_GAP = 0.04

# User-approved strict mini-eval set (gold-standard filtered, prompt examples excluded).
STRICT_TARGET_IDS_38 = [
    99723, 100770, 107275, 113920, 114643, 114779, 114845, 114854, 114877, 115260,
    115296, 115314, 115417, 115426, 115842, 115952, 116196, 117427, 118368, 118575,
    118597, 118921, 118971, 119172, 119763, 119841, 121252, 122084, 123370, 125837,
    129732, 132042, 132083, 133171, 137372, 138937, 144180, 148763,
]

# Narrow pivot: score only bidder-level target fields + bidder detection coverage.
TENDER_LEVEL_EVAL_FIELDS: list[str] = []


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    s = str(value).strip()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.lower()
    s = re.sub(r"\s+", " ", s)
    return s


def to_num(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    s = str(value).strip().replace(" ", "").replace(",", ".")
    if not s or s.lower() in {"na", "null", "none"}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def numeric_match(a: Any, b: Any, rel_tol: float = 0.01) -> bool:
    na, nb = to_num(a), to_num(b)
    if na is None and nb is None:
        return True
    if na is None or nb is None:
        return False
    if na == 0:
        return abs(nb) <= 1e-9
    return abs(na - nb) / abs(na) <= rel_tol


def is_na_like(value: Any) -> bool:
    s = normalize_text(value)
    return s in {"", "na", "null", "none", "nan"}


def reason_present(value: Any) -> bool:
    return not is_na_like(value)


def max_winners_match(gold_value: Any, extracted_value: Any) -> bool:
    g_num = to_num(gold_value)
    e_num = to_num(extracted_value)
    if g_num is not None and e_num is not None:
        return int(round(g_num)) == int(round(e_num))
    return normalize_text(gold_value) == normalize_text(extracted_value)


def parse_prompt_example_ids(prompt_path: Path) -> set[int]:
    txt = prompt_path.read_text(encoding="utf-8")
    ids: set[int] = set()
    for g1, g2 in re.findall(r"ID\s*(\d{5,6})|ID(\d{5,6})", txt):
        ids.add(int(g1 or g2))
    return ids


def parse_pass2_status(stdout_log_path: Path) -> dict[int, dict[str, Any]]:
    """
    Parse extraction stdout and return per-tender pass2 metadata:
      { tender_id: {pass2_triggered: bool, pass2_accepted: bool, pass2_reason: str|None} }
    """
    out: dict[int, dict[str, Any]] = {}
    if not stdout_log_path.exists():
        return out
    text = stdout_log_path.read_text(encoding="utf-8", errors="replace")
    current_tid: int | None = None
    for raw in text.splitlines():
        line = raw.strip()
        m_tid = re.search(r"Tender\s+(\d+)", line)
        if m_tid:
            current_tid = int(m_tid.group(1))
            out.setdefault(
                current_tid,
                {"pass2_triggered": False, "pass2_accepted": False, "pass2_reason": None},
            )
            continue
        if current_tid is None:
            continue
        if "[PASS2] Triggered" in line:
            out[current_tid]["pass2_triggered"] = True
            m_reason = re.search(r"\[PASS2\] Triggered \(([^)]+)\)", line)
            if m_reason:
                out[current_tid]["pass2_reason"] = m_reason.group(1)
        elif "[PASS2] Accepted" in line:
            out[current_tid]["pass2_accepted"] = True
        elif "[PASS2] Rejected" in line and not out[current_tid].get("pass2_reason"):
            out[current_tid]["pass2_reason"] = "rejected"
    return out


def load_gold_tables(gold_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    tender = pd.read_excel(gold_path, sheet_name="tender_level", header=1)
    bid = pd.read_excel(gold_path, sheet_name="bid_level", header=1)

    tender["procurement_id"] = pd.to_numeric(tender["procurement_id"], errors="coerce")
    bid["procurement_id"] = pd.to_numeric(bid["procurement_id"], errors="coerce")
    tender = tender[tender["procurement_id"].notna()].copy()
    bid = bid[bid["procurement_id"].notna()].copy()
    tender["procurement_id"] = tender["procurement_id"].astype(int)
    bid["procurement_id"] = bid["procurement_id"].astype(int)
    return tender, bid


def build_target_ids(
    tender_gold: pd.DataFrame, bid_gold: pd.DataFrame, excluded_example_ids: set[int]
) -> list[int]:
    method = (
        tender_gold["award_method_type"]
        .astype(str)
        .str.split(";")
        .str[0]
        .str.upper()
        .str.strip()
    )
    mask = method.eq("PRICE_COMPETITIVE")
    # Strict no-lot, price-only gates for this prompt variant.
    if "award_method_price_only" in tender_gold.columns:
        mask &= pd.to_numeric(tender_gold["award_method_price_only"], errors="coerce").fillna(-1).eq(1)
    if "has_lots" in tender_gold.columns:
        mask &= pd.to_numeric(tender_gold["has_lots"], errors="coerce").fillna(-1).eq(0)
    candidate_ids = sorted(
        tender_gold.loc[mask, "procurement_id"].dropna().astype(int).unique().tolist()
    )
    # Keep only IDs that actually have bid-level gold annotations.
    bid_ids = set(pd.to_numeric(bid_gold["procurement_id"], errors="coerce").dropna().astype(int).tolist())
    return [tid for tid in candidate_ids if tid in bid_ids and tid not in excluded_example_ids]


def run_extraction(
    target_ids: list[int],
    run_dir: Path,
    prompt_path: Path,
    provider: str,
    model_openai: str,
    model_gemini: str,
) -> Path:
    out_path = run_dir / "extraction_nolot_nomeat_openai_eval.xlsx"
    stdout_path = run_dir / "extraction_stdout.log"
    stderr_path = run_dir / "extraction_stderr.log"
    ids_csv = ",".join(str(x) for x in target_ids)

    cmd = [
        "python",
        str(EXTRACTION_SCRIPT),
        "--provider", provider,
        "--nolot-nomeat",
        "--system-prompt", str(prompt_path),
        "--docs-path", str(DOCS_PATH),
        "--inventory", str(INVENTORY_PATH),
        "--gold-standard", str(GOLD_PATH),
        "--procurement-ids", ids_csv,
        "--output", str(out_path),
    ]
    if provider == "openai":
        cmd.extend(["--model-openai", model_openai])
    elif provider == "gemini":
        cmd.extend(["--model-gemini", model_gemini])
    proc = subprocess.run(
        cmd,
        cwd=PARSER_DIR,
        text=True,
        encoding="utf-8",
        errors="replace",
        capture_output=True,
    )
    stdout_path.write_text(proc.stdout or "", encoding="utf-8")
    stderr_path.write_text(proc.stderr or "", encoding="utf-8")
    if proc.returncode != 0:
        raise RuntimeError(f"extraction_v4.py failed with exit code {proc.returncode}")
    if not out_path.exists():
        raise RuntimeError("Extraction completed but expected output file was not created.")
    return out_path


def summarize_extraction_log() -> dict[str, Any]:
    log_path = PARSER_DIR / "extraction_nolot_nomeat_log.csv"
    if not log_path.exists():
        return {}
    df = pd.read_csv(log_path)
    out: dict[str, Any] = {}
    if "model" in df.columns and not df.empty:
        out["model_values"] = sorted(set(str(x) for x in df["model"].dropna().tolist()))
    for c in ("prompt_tokens", "completion_tokens", "total_tokens"):
        if c in df.columns:
            out[f"sum_{c}"] = int(pd.to_numeric(df[c], errors="coerce").fillna(0).sum())
    return out


@dataclass
class MatchRow:
    tender_id: int
    company_name_gold: str
    company_name_extracted: str
    bid_status_gold: Any
    bid_status_extracted: Any
    bid_amount_gold: Any
    bid_amount_extracted: Any
    bidder_origin_gold: Any
    bidder_origin_extracted: Any
    secondary_bidders_gold: Any
    secondary_bidders_extracted: Any
    disqualification_reason_gold: Any
    disqualification_reason_extracted: Any
    coding_note_gold: Any
    coding_note_extracted: Any
    # "exact" = names_match; "fuzzy" = lenient pairing only (see name_pairing_score / thresholds).
    name_match_tier: str = "exact"
    name_pairing_score: float = 1.0


def _find_extracted_bidder_row(
    g_name: Any,
    e_t: pd.DataFrame,
    used_extracted_idx: set[int],
    use_fuzzy: bool,
) -> tuple[int | None, str, float]:
    """
    Map one gold `company_name` to an unused extracted row.
    Returns (e_index, tier, score) with tier in exact|fuzzy|none.
    """
    for e_idx, e_row in e_t.iterrows():
        if e_idx in used_extracted_idx:
            continue
        if names_match(g_name, e_row.get("company_name")):
            return e_idx, "exact", 1.0
    if not use_fuzzy:
        return None, "none", 0.0
    candidates: list[tuple[int, float]] = []
    for e_idx, e_row in e_t.iterrows():
        if e_idx in used_extracted_idx:
            continue
        sim = name_pairing_score(g_name, e_row.get("company_name"))
        if sim >= FUZZY_BIDDER_NAME_MIN_SIMILARITY:
            candidates.append((e_idx, sim))
    if not candidates:
        return None, "none", 0.0
    candidates.sort(key=lambda x: -x[1])
    best_idx, best_sim = candidates[0]
    if len(candidates) == 1:
        return best_idx, "fuzzy", best_sim
    if best_sim - candidates[1][1] >= FUZZY_BIDDER_NAME_AMBIGUITY_GAP:
        return best_idx, "fuzzy", best_sim
    return None, "none", 0.0


def evaluate(
    extracted_path: Path,
    tender_gold_full: pd.DataFrame,
    bid_gold_full: pd.DataFrame,
    target_ids: list[int],
    run_dir: Path,
) -> None:
    tender_gold = tender_gold_full[tender_gold_full["procurement_id"].isin(target_ids)].copy()
    bid_gold = bid_gold_full[bid_gold_full["procurement_id"].isin(target_ids)].copy()

    tender_ext = pd.read_excel(extracted_path, sheet_name="tender_level")
    bid_ext = pd.read_excel(extracted_path, sheet_name="bid_level")
    flags_ext = pd.read_excel(extracted_path, sheet_name="flags")
    tender_ext["procurement_id"] = pd.to_numeric(tender_ext["procurement_id"], errors="coerce")
    bid_ext["procurement_id"] = pd.to_numeric(bid_ext["procurement_id"], errors="coerce")
    tender_ext = tender_ext[tender_ext["procurement_id"].notna()].copy()
    bid_ext = bid_ext[bid_ext["procurement_id"].notna()].copy()
    tender_ext["procurement_id"] = tender_ext["procurement_id"].astype(int)
    bid_ext["procurement_id"] = bid_ext["procurement_id"].astype(int)

    tender_fields = list(TENDER_LEVEL_EVAL_FIELDS)
    # Gold may use multi_winner_lot, "Multi-winner lot", or legacy framework_agreement until fully migrated.
    tender_gold_field_map: dict[str, str] = {}

    error_rows: list[dict[str, Any]] = []
    field_stats: dict[str, dict[str, int]] = {}

    def bump(field: str, ok: bool, evaluable: bool = True) -> None:
        if not evaluable:
            return
        s = field_stats.setdefault(field, {"total": 0, "correct": 0})
        s["total"] += 1
        if ok:
            s["correct"] += 1

    # Tender-level eval (1 row per target ID expected).
    for tid in target_ids:
        g_rows = tender_gold[tender_gold["procurement_id"] == tid]
        e_rows = tender_ext[tender_ext["procurement_id"] == tid]
        if g_rows.empty:
            continue
        g = g_rows.iloc[0]
        if e_rows.empty:
            for field in tender_fields:
                bump(f"tender.{field}", False)
                error_rows.append(
                    {
                        "tender_id": tid,
                        "level": "tender",
                        "entity_key": f"{tid}_L1",
                        "field": field,
                        "expected": g.get(field),
                        "extracted": None,
                        "error_type": "missing_tender_row",
                    }
                )
            continue
        e = e_rows.iloc[0]
        for field in tender_fields:
            gold_field = tender_gold_field_map.get(field, field)
            gv = g.get(gold_field)
            if field == "multi_winner_lot" and (gv is None or (isinstance(gv, float) and pd.isna(gv))):
                for alt in ("Multi-winner lot", "multi_winner_lot", "framework_agreement"):
                    if alt in g.index:
                        gv = g.get(alt)
                        break
            ev = e.get(field)
            if field in {"award_value", "price_weight", "quality_weight", "bidder_count"}:
                ok = numeric_match(gv, ev)
            elif field in {"multi_winner_lot"}:
                ok = numeric_match(gv, ev, rel_tol=0.0)
            elif field == "award_method_type":
                g0 = normalize_text(str(gv).split(";")[0].strip()) if gv is not None else ""
                e0 = normalize_text(str(ev).split(";")[0].strip()) if ev is not None else ""
                ok = g0 == e0
            else:
                ok = normalize_text(gv) == normalize_text(ev)
            evaluable = not is_na_like(gv)
            bump(f"tender.{field}", ok, evaluable=evaluable)
            if evaluable and not ok:
                error_rows.append(
                    {
                        "tender_id": tid,
                        "level": "tender",
                        "entity_key": e.get("lot_id", f"{tid}_L1"),
                        "field": field,
                        "expected": gv,
                        "extracted": ev,
                        "error_type": "mismatch",
                    }
                )

    # Bid-level matching by company name within tender.
    matched_rows: list[MatchRow] = []
    total_gold_bids = 0
    total_extracted_bids = 0
    total_name_matches = 0
    unmatched_gold = 0
    unmatched_extracted = 0

    total_name_matches_strict = 0
    unmatched_gold_strict = 0

    for tid in target_ids:
        g_t = bid_gold[bid_gold["procurement_id"] == tid].copy()
        e_t = bid_ext[bid_ext["procurement_id"] == tid].copy()
        total_gold_bids += len(g_t)
        total_extracted_bids += len(e_t)

        # Strict (names_match only) — headline comparison vs lenient below.
        used_strict: set[int] = set()
        for _, g_row in g_t.iterrows():
            m_idx, tier_s, _ = _find_extracted_bidder_row(
                g_row.get("company_name"), e_t, used_strict, use_fuzzy=False
            )
            if m_idx is None:
                unmatched_gold_strict += 1
            else:
                used_strict.add(m_idx)
                total_name_matches_strict += 1

        # Lenient: exact match first, else high-similarity pair if unambiguous.
        used_extracted_idx: set[int] = set()
        for g_idx, g_row in g_t.iterrows():
            g_name = g_row.get("company_name")
            match_idx, pair_tier, pair_score = _find_extracted_bidder_row(
                g_name, e_t, used_extracted_idx, use_fuzzy=True
            )
            if match_idx is None:
                unmatched_gold += 1
                error_rows.append(
                    {
                        "tender_id": tid,
                        "level": "bid",
                        "entity_key": g_name,
                        "field": "company_name",
                        "expected": g_name,
                        "extracted": None,
                        "error_type": "missing_bidder_in_extraction",
                    }
                )
                continue

            used_extracted_idx.add(match_idx)
            total_name_matches += 1
            e_row = e_t.loc[match_idx]
            if pair_tier == "fuzzy":
                error_rows.append(
                    {
                        "tender_id": tid,
                        "level": "bid",
                        "entity_key": g_name,
                        "field": "company_name",
                        "expected": g_name,
                        "extracted": e_row.get("company_name"),
                        "error_type": "fuzzy_name_pairing",
                    }
                )
            matched_rows.append(
                MatchRow(
                    tender_id=tid,
                    company_name_gold=str(g_name),
                    company_name_extracted=str(e_row.get("company_name")),
                    bid_status_gold=g_row.get("bid_status"),
                    bid_status_extracted=e_row.get("bid_status"),
                    bid_amount_gold=g_row.get("bid_amount"),
                    bid_amount_extracted=e_row.get("bid_amount"),
                    bidder_origin_gold=g_row.get("Bidder_Origin"),
                    bidder_origin_extracted=e_row.get("bidder_origin"),
                    secondary_bidders_gold=g_row.get("Secondary_bidders"),
                    secondary_bidders_extracted=e_row.get("secondary_bidders"),
                    disqualification_reason_gold=g_row.get("disqualification_reason"),
                    disqualification_reason_extracted=e_row.get("disqualification_reason"),
                    coding_note_gold=g_row.get("extraction_notes"),
                    coding_note_extracted=e_row.get("coding_note"),
                    name_match_tier=pair_tier,
                    name_pairing_score=float(pair_score),
                )
            )

        # Extra extracted rows not matched to gold.
        extra = [idx for idx in e_t.index if idx not in used_extracted_idx]
        unmatched_extracted += len(extra)
        for idx in extra:
            e_row = e_t.loc[idx]
            error_rows.append(
                {
                    "tender_id": tid,
                    "level": "bid",
                    "entity_key": e_row.get("company_name"),
                    "field": "company_name",
                    "expected": None,
                    "extracted": e_row.get("company_name"),
                    "error_type": "extra_bidder_not_in_gold",
                }
            )

    # Field metrics on matched bidder rows.
    for m in matched_rows:
        checks = {
            "bid.company_name": names_match(m.company_name_gold, m.company_name_extracted),
            "bid.bid_status": normalize_text(m.bid_status_gold) == normalize_text(m.bid_status_extracted),
            "bid.secondary_bidders": normalize_text(m.secondary_bidders_gold) == normalize_text(m.secondary_bidders_extracted),
            # Narrow pivot metric: evaluate disqualification reason by presence/absence, not text-exact wording.
            "bid.disqualification_reason": reason_present(m.disqualification_reason_gold) == reason_present(m.disqualification_reason_extracted),
        }
        for field, ok in checks.items():
            bump(field, ok)
            if not ok:
                error_rows.append(
                    {
                        "tender_id": m.tender_id,
                        "level": "bid",
                        "entity_key": m.company_name_gold,
                        "field": field.replace("bid.", ""),
                        "expected": {
                            "bid_status": m.bid_status_gold,
                            "secondary_bidders": m.secondary_bidders_gold,
                            "disqualification_reason": m.disqualification_reason_gold,
                        }[field.replace("bid.", "")],
                        "extracted": {
                            "bid_status": m.bid_status_extracted,
                            "secondary_bidders": m.secondary_bidders_extracted,
                            "disqualification_reason": m.disqualification_reason_extracted,
                        }[field.replace("bid.", "")],
                        "error_type": "mismatch",
                    }
                )

    # Detection metrics (default headline = lenient pairing; strict = names_match only for pairing).
    precision = (total_name_matches / total_extracted_bids) if total_extracted_bids else 0.0
    recall = (total_name_matches / total_gold_bids) if total_gold_bids else 0.0
    f1 = (2 * precision * recall / (precision + recall)) if (precision + recall) else 0.0
    precision_strict = (total_name_matches_strict / total_extracted_bids) if total_extracted_bids else 0.0
    recall_strict = (total_name_matches_strict / total_gold_bids) if total_gold_bids else 0.0
    f1_strict = (2 * precision_strict * recall_strict / (precision_strict + recall_strict)) if (
        precision_strict + recall_strict
    ) else 0.0

    # Per-field accuracy table.
    per_field_rows: list[dict[str, Any]] = []
    for field, stats in sorted(field_stats.items()):
        total = stats["total"]
        correct = stats["correct"]
        per_field_rows.append(
            {
                "field": field,
                "correct": correct,
                "total": total,
                "accuracy": (correct / total) if total else None,
            }
        )
    pd.DataFrame(per_field_rows).to_csv(run_dir / "per_field_accuracy.csv", index=False, encoding="utf-8-sig")

    # Per-case error log.
    err_df = pd.DataFrame(error_rows)
    if err_df.empty:
        err_df = pd.DataFrame(columns=["tender_id", "level", "entity_key", "field", "expected", "extracted", "error_type"])
    err_df.to_csv(run_dir / "per_case_error_log.csv", index=False, encoding="utf-8-sig")

    # Coding-note focused review for prompt iteration.
    note_errors = err_df[
        err_df["error_type"].astype(str).isin(["missing_tender_row", "missing_bidder_in_extraction", "extra_bidder_not_in_gold"])
    ].copy()
    if not flags_ext.empty:
        flags_agg = (
            flags_ext.groupby("procurement_id", dropna=False)["issue"]
            .apply(lambda s: " | ".join(str(x) for x in s.dropna().tolist()))
            .reset_index()
            .rename(columns={"issue": "model_flags_issues"})
        )
        note_errors = note_errors.merge(
            flags_agg,
            left_on="tender_id",
            right_on="procurement_id",
            how="left",
        ).drop(columns=["procurement_id"], errors="ignore")
    note_errors.to_csv(run_dir / "coding_note_failure_review.csv", index=False, encoding="utf-8-sig")

    overview = {
        "run_timestamp": datetime.now().isoformat(),
        "target_tender_count": len(target_ids),
        "target_ids": target_ids,
        "extracted_tender_rows": int(len(tender_ext)),
        "extracted_bid_rows": int(len(bid_ext)),
        "gold_tender_rows": int(len(tender_gold)),
        "gold_bid_rows": int(len(bid_gold)),
        "bidder_detection": {
            "precision": precision,
            "recall": recall,
            "f1": f1,
            "name_pairing": "lenient (exact `names_match` or high name_pairing_score; see fuzzy_name_pairing rows)",
            "gold_bids": total_gold_bids,
            "extracted_bids": total_extracted_bids,
            "matched_bids": total_name_matches,
            "unmatched_gold_bids": unmatched_gold,
            "unmatched_extracted_bids": unmatched_extracted,
            "fuzzy_name_pairing_rows": int(
                sum(1 for r in error_rows if str(r.get("error_type", "")) == "fuzzy_name_pairing")
            ),
            "strict": {
                "precision": precision_strict,
                "recall": recall_strict,
                "f1": f1_strict,
                "matched_bids": total_name_matches_strict,
                "unmatched_gold_bids": unmatched_gold_strict,
            },
        },
        "error_counts": {
            "total_errors": int(len(err_df)),
            "tenders_with_any_error": int(err_df["tender_id"].nunique()) if not err_df.empty else 0,
            "coding_note_related_errors": 0,
        },
        "artifacts": {
            "per_field_accuracy_csv": "per_field_accuracy.csv",
            "per_case_error_log_csv": "per_case_error_log.csv",
            "coding_note_failure_review_csv": "coding_note_failure_review.csv",
            "extraction_output_xlsx": extracted_path.name,
        },
    }
    (run_dir / "evaluation_overview.json").write_text(json.dumps(overview, ensure_ascii=False, indent=2), encoding="utf-8")
    pass2_meta = parse_pass2_status(run_dir / "extraction_stdout.log")
    _write_excel_review_pack(
        run_dir=run_dir,
        tender_ext=tender_ext,
        bid_ext=bid_ext,
        per_field_df=pd.DataFrame(per_field_rows),
        per_case_df=err_df,
        coding_note_df=note_errors,
        overview=overview,
        matched_rows=matched_rows,
        pass2_meta=pass2_meta,
    )


def _write_excel_review_pack(
    run_dir: Path,
    tender_ext: pd.DataFrame,
    bid_ext: pd.DataFrame,
    per_field_df: pd.DataFrame,
    per_case_df: pd.DataFrame,
    coding_note_df: pd.DataFrame,
    overview: dict[str, Any],
    matched_rows: list[MatchRow],
    pass2_meta: dict[int, dict[str, Any]],
) -> None:
    """Write one Excel workbook with review sheets + color-coded tender/bid accuracy."""
    review_path = run_dir / "evaluation_review_pack.xlsx"

    tender_ann = tender_ext.copy()
    bid_ann = bid_ext.copy()

    # Pass2 trace tags for easier review/audit.
    tender_ann["pass2_triggered"] = tender_ann["procurement_id"].map(
        lambda x: pass2_meta.get(int(x), {}).get("pass2_triggered", False)
    )
    tender_ann["pass2_accepted"] = tender_ann["procurement_id"].map(
        lambda x: pass2_meta.get(int(x), {}).get("pass2_accepted", False)
    )
    tender_ann["pass2_reason"] = tender_ann["procurement_id"].map(
        lambda x: pass2_meta.get(int(x), {}).get("pass2_reason")
    )
    bid_ann["pass2_triggered"] = bid_ann["procurement_id"].map(
        lambda x: pass2_meta.get(int(x), {}).get("pass2_triggered", False)
    )
    bid_ann["pass2_accepted"] = bid_ann["procurement_id"].map(
        lambda x: pass2_meta.get(int(x), {}).get("pass2_accepted", False)
    )
    bid_ann["pass2_reason"] = bid_ann["procurement_id"].map(
        lambda x: pass2_meta.get(int(x), {}).get("pass2_reason")
    )

    tender_errors = per_case_df[per_case_df["level"].astype(str).eq("tender")].copy() if not per_case_df.empty else pd.DataFrame()
    bid_errors = per_case_df[per_case_df["level"].astype(str).eq("bid")].copy() if not per_case_df.empty else pd.DataFrame()

    tender_minor = {"price_weight", "quality_weight"}
    tender_critical = {
        "award_method_type", "award_value", "multi_winner_lot", "bidder_count",
    }
    tender_review_fields = list(TENDER_LEVEL_EVAL_FIELDS)
    bid_review_fields = ["company_name", "bid_status", "secondary_bidders", "disqualification_reason"]

    tender_status: list[str] = []
    tender_comment: list[str] = []
    for _, row in tender_ann.iterrows():
        tid = int(row["procurement_id"])
        terr = tender_errors[tender_errors["tender_id"] == tid] if not tender_errors.empty else pd.DataFrame()
        fields = terr["field"].astype(str).tolist() if not terr.empty else []
        if not fields:
            tender_status.append("GREEN")
            tender_comment.append("Full match on evaluable tender fields.")
            continue
        critical_hits = [f for f in fields if f in tender_critical or f not in tender_minor]
        if critical_hits:
            tender_status.append("RED")
            tender_comment.append(
                "Critical mismatch: " + "; ".join(sorted(set(critical_hits[:6])))
            )
        else:
            tender_status.append("YELLOW")
            tender_comment.append(
                "Slight mismatch only: " + "; ".join(sorted(set(fields[:6])))
            )

    tender_ann["accuracy_status"] = tender_status
    tender_ann["accuracy_logic_commentary"] = tender_comment
    # Per-cell accuracy status columns.
    for f in tender_review_fields:
        tender_ann[f"acc_{f}"] = "GREEN"

    # Build quick lookup for matched bid rows.
    matched_map: dict[tuple[int, str], MatchRow] = {}
    for m in matched_rows:
        matched_map[(m.tender_id, normalize_company_name(m.company_name_extracted))] = m

    bid_status_out: list[str] = []
    bid_comment_out: list[str] = []
    for _, row in bid_ann.iterrows():
        tid = int(row["procurement_id"])
        key = (tid, normalize_company_name(row.get("company_name")))
        berr = bid_errors[
            (bid_errors["tender_id"] == tid)
            & (bid_errors["entity_key"].astype(str).map(normalize_company_name) == key[1])
        ] if not bid_errors.empty else pd.DataFrame()

        if not berr.empty and "extra_bidder_not_in_gold" in set(berr["error_type"].astype(str)):
            bid_status_out.append("RED")
            bid_comment_out.append("No matching bidder row in gold standard.")
            continue

        m = matched_map.get(key)
        if m is None:
            bid_status_out.append("RED")
            bid_comment_out.append("Missing or unmatched against gold bidder record.")
            continue

        name_ok = names_match(m.company_name_gold, m.company_name_extracted)
        checks = {
            "company_name": name_ok,
            "bid_status": normalize_text(m.bid_status_gold) == normalize_text(m.bid_status_extracted),
            "disqualification_reason": reason_present(m.disqualification_reason_gold) == reason_present(m.disqualification_reason_extracted),
            "secondary_bidders": normalize_text(m.secondary_bidders_gold) == normalize_text(m.secondary_bidders_extracted),
        }
        failed = [k for k, ok in checks.items() if not ok]
        if not failed:
            bid_status_out.append("GREEN")
            bid_comment_out.append("Full match on matched bidder fields.")
            continue
        critical_failed = [k for k in failed if k in {"bid_status", "disqualification_reason"}]
        if critical_failed:
            bid_status_out.append("RED")
            bid_comment_out.append("Critical mismatch: " + "; ".join(critical_failed))
        elif m.name_match_tier == "fuzzy" and "company_name" in failed and not critical_failed:
            bid_status_out.append("YELLOW")
            other = [k for k in failed if k != "company_name"]
            bid_comment_out.append(
                "Lenient name pairing + field diffs: " + "; ".join(other)
                if other
                else "Lenient name pairing: gold vs extracted company string differs slightly."
            )
        else:
            bid_status_out.append("YELLOW")
            bid_comment_out.append("Slight mismatch only: " + "; ".join(failed))

    bid_ann["accuracy_status"] = bid_status_out
    bid_ann["accuracy_logic_commentary"] = bid_comment_out
    # Per-cell accuracy status columns.
    for f in bid_review_fields:
        bid_ann[f"acc_{f}"] = "GREEN"

    # Populate per-cell statuses from error log (row-level context-aware).
    if not tender_errors.empty:
        for _, er in tender_errors.iterrows():
            tid = int(er["tender_id"])
            f = str(er["field"])
            if f not in tender_review_fields:
                continue
            idx = tender_ann.index[tender_ann["procurement_id"] == tid]
            if len(idx) == 0:
                continue
            severity = "RED"
            if f in tender_minor and str(er.get("error_type", "")) == "mismatch":
                severity = "YELLOW"
            tender_ann.loc[idx, f"acc_{f}"] = severity

    # Build map from extracted row index -> matched row object for precise cell statuses.
    matched_by_idx: dict[int, MatchRow] = {}
    for i, row in bid_ann.iterrows():
        key = (int(row["procurement_id"]), normalize_company_name(row.get("company_name")))
        m = matched_map.get(key)
        if m is not None:
            matched_by_idx[i] = m

    for i, row in bid_ann.iterrows():
        m = matched_by_idx.get(i)
        if m is None:
            # Extra/unmatched bidders are red across reviewed bid fields.
            for f in bid_review_fields:
                bid_ann.at[i, f"acc_{f}"] = "RED"
            continue
        name_ok = names_match(m.company_name_gold, m.company_name_extracted)
        checks = {
            "company_name": name_ok,
            "bid_status": normalize_text(m.bid_status_gold) == normalize_text(m.bid_status_extracted),
            "secondary_bidders": normalize_text(m.secondary_bidders_gold) == normalize_text(m.secondary_bidders_extracted),
            "disqualification_reason": reason_present(m.disqualification_reason_gold) == reason_present(m.disqualification_reason_extracted),
        }
        for f, ok in checks.items():
            if ok:
                bid_ann.at[i, f"acc_{f}"] = "GREEN"
            elif f == "company_name" and m.name_match_tier == "fuzzy":
                bid_ann.at[i, f"acc_{f}"] = "YELLOW"
            else:
                bid_ann.at[i, f"acc_{f}"] = "RED"

    # Missing bidders expected in gold but not extracted.
    missing_gold = per_case_df[
        per_case_df["error_type"].astype(str).eq("missing_bidder_in_extraction")
    ].copy() if not per_case_df.empty else pd.DataFrame()

    overview_rows = [
        {"metric": "target_tender_count", "value": overview.get("target_tender_count")},
        {"metric": "extracted_tender_rows", "value": overview.get("extracted_tender_rows")},
        {"metric": "gold_tender_rows", "value": overview.get("gold_tender_rows")},
        {"metric": "extracted_bid_rows", "value": overview.get("extracted_bid_rows")},
        {"metric": "gold_bid_rows", "value": overview.get("gold_bid_rows")},
        {"metric": "bidder_precision", "value": overview.get("bidder_detection", {}).get("precision")},
        {"metric": "bidder_recall", "value": overview.get("bidder_detection", {}).get("recall")},
        {"metric": "bidder_f1", "value": overview.get("bidder_detection", {}).get("f1")},
        {
            "metric": "bidder_f1_strict",
            "value": (overview.get("bidder_detection", {}) or {}).get("strict", {}).get("f1"),
        },
        {"metric": "total_errors", "value": overview.get("error_counts", {}).get("total_errors")},
    ]
    overview_df = pd.DataFrame(overview_rows)

    with pd.ExcelWriter(review_path, engine="openpyxl") as writer:
        tender_ann.to_excel(writer, index=False, sheet_name="tender_level_review")
        bid_ann.to_excel(writer, index=False, sheet_name="bid_level_review")
        overview_df.to_excel(writer, index=False, sheet_name="evaluation_overview")
        per_field_df.to_excel(writer, index=False, sheet_name="per_field_accuracy")
        per_case_df.to_excel(writer, index=False, sheet_name="per_case_error_log")
        coding_note_df.to_excel(writer, index=False, sheet_name="coding_note_review")
        missing_gold.to_excel(writer, index=False, sheet_name="missing_gold_bidders")

        # Also include raw extraction sheets for convenience in one file.
        tender_ext.to_excel(writer, index=False, sheet_name="tender_level_raw")
        bid_ext.to_excel(writer, index=False, sheet_name="bid_level_raw")

    # Color-code overall status + per-cell accuracy status columns.
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter

    wb = load_workbook(review_path)
    status_fill = {
        "GREEN": PatternFill(fill_type="solid", start_color="C6EFCE", end_color="C6EFCE"),
        "YELLOW": PatternFill(fill_type="solid", start_color="FFEB9C", end_color="FFEB9C"),
        "RED": PatternFill(fill_type="solid", start_color="FFC7CE", end_color="FFC7CE"),
    }
    for ws_name in ("tender_level_review", "bid_level_review"):
        ws = wb[ws_name]
        headers = [c.value for c in ws[1]]
        if "accuracy_status" not in headers:
            continue
        status_cols = [i + 1 for i, h in enumerate(headers) if str(h).startswith("acc_") or h == "accuracy_status"]
        if not status_cols:
            continue

        # Map helper status columns to the actual output field columns.
        acc_to_value_col: dict[int, int] = {}
        for i, h in enumerate(headers):
            h = str(h)
            if h.startswith("acc_"):
                base_field = h[4:]
                if base_field in headers:
                    acc_to_value_col[i + 1] = headers.index(base_field) + 1

        for r in range(2, ws.max_row + 1):
            for c in status_cols:
                val = ws.cell(r, c).value
                if val in status_fill:
                    ws.cell(r, c).fill = status_fill[val]
                    # Also color the actual output value cell for this field.
                    value_col = acc_to_value_col.get(c)
                    if value_col is not None:
                        ws.cell(r, value_col).fill = status_fill[val]

        # Hide intermediary per-cell status matrix columns (acc_...).
        for c in acc_to_value_col:
            ws.column_dimensions[get_column_letter(c)].hidden = True
    wb.save(review_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Run mini eval for nolot prompt/model variants.")
    parser.add_argument("--prompt-path", default=str(PROMPT_PATH_DEFAULT), help="Prompt file path")
    parser.add_argument("--provider", choices=["openai", "gemini"], default="openai", help="Extraction provider")
    parser.add_argument("--model-openai", default="gpt-4.1-mini", help="OpenAI model for extraction run")
    parser.add_argument("--model-gemini", default="gemini-2.5-flash", help="Gemini model for extraction run")
    parser.add_argument("--max-targets", type=int, default=0, help="If >0, evaluate only first N strict target tenders")
    args = parser.parse_args()

    prompt_path = Path(args.prompt_path).resolve()

    if not GOLD_PATH.exists():
        raise FileNotFoundError(f"Gold standard file not found: {GOLD_PATH}")
    if not prompt_path.exists():
        raise FileNotFoundError(f"Prompt file not found: {prompt_path}")
    if not EXTRACTION_SCRIPT.exists():
        raise FileNotFoundError(f"Extraction script not found: {EXTRACTION_SCRIPT}")

    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = Path(__file__).resolve().parent / f"run_{run_id}"
    run_dir.mkdir(parents=True, exist_ok=False)

    tender_gold, bid_gold = load_gold_tables(GOLD_PATH)
    example_ids = parse_prompt_example_ids(prompt_path)
    computed_target_ids = build_target_ids(tender_gold, bid_gold, example_ids)
    target_ids = list(STRICT_TARGET_IDS_38)
    if args.max_targets and args.max_targets > 0:
        target_ids = target_ids[: args.max_targets]
    if set(target_ids) - set(computed_target_ids):
        raise RuntimeError("Approved strict 38 set contains IDs not present in current computed gold filter.")
    if set(target_ids) & set(example_ids):
        raise RuntimeError("Approved strict 38 set overlaps with prompt example IDs.")

    with open(run_dir / "target_ids.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["procurement_id"])
        for tid in target_ids:
            writer.writerow([tid])

    meta = {
        "gold_path": str(GOLD_PATH),
        "prompt_path": str(prompt_path),
        "provider": args.provider,
        "model_openai": args.model_openai,
        "model_gemini": args.model_gemini,
        "docs_path": str(DOCS_PATH),
        "inventory_path": str(INVENTORY_PATH),
        "extraction_script": str(EXTRACTION_SCRIPT),
        "excluded_prompt_example_ids": sorted(example_ids),
        "computed_target_ids_count": len(computed_target_ids),
        "computed_target_ids": computed_target_ids,
        "selection_mode": "user_approved_strict_38",
        "target_ids_count": len(target_ids),
        "target_ids": target_ids,
    }
    (run_dir / "run_metadata.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")

    extraction_output = run_extraction(
        target_ids,
        run_dir,
        prompt_path=prompt_path,
        provider=args.provider,
        model_openai=args.model_openai,
        model_gemini=args.model_gemini,
    )
    evaluate(extraction_output, tender_gold, bid_gold, target_ids, run_dir)
    run_meta = summarize_extraction_log()
    if run_meta:
        ov_path = run_dir / "evaluation_overview.json"
        if ov_path.exists():
            overview = json.loads(ov_path.read_text(encoding="utf-8"))
            overview["run_settings"] = {
                "provider": args.provider,
                "model_openai": args.model_openai,
                "model_gemini": args.model_gemini,
                "prompt_path": str(prompt_path),
            }
            overview["token_usage"] = {
                "prompt_tokens": run_meta.get("sum_prompt_tokens", 0),
                "completion_tokens": run_meta.get("sum_completion_tokens", 0),
                "total_tokens": run_meta.get("sum_total_tokens", 0),
            }
            overview["model_reported_in_log"] = run_meta.get("model_values", [])
            ov_path.write_text(json.dumps(overview, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[OK] Evaluation run completed: {run_dir}")


if __name__ == "__main__":
    main()
