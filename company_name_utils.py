import difflib
import re
import unicodedata
from typing import Any


LEGAL_FORM_PATTERN = r"\b(?:sia|as|psia|zs|ik|siia|iu|oy|ou|uab|ab|gmbh|sro|s\.r\.o\.?)\b"


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    s = str(value).strip()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.lower()
    s = re.sub(r"\s+", " ", s)
    return s


def normalize_company_name(value: Any) -> str:
    s = normalize_text(value)
    s = s.replace("�", " ")
    s = re.sub(r"[\"'`“”„‟«»()\[\]{}<>]", " ", s)
    s = re.sub(r"[_.,;:!/\\|@#$%^&*+=?~-]", " ", s)
    s = re.sub(r"\bs\.?i\.?a\.?\b", "sia", s)
    s = re.sub(r"\ba\.?s\.?\b", "as", s)
    s = re.sub(r"\bp\.?s\.?i\.?a\.?\b", "psia", s)
    s = re.sub(r"\bz\.?s\.?\b", "zs", s)
    s = re.sub(r"\bi\.?k\.?\b", "ik", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def names_match(a: Any, b: Any) -> bool:
    na, nb = normalize_company_name(a), normalize_company_name(b)
    if not na or not nb:
        return False
    if na == nb or na in nb or nb in na:
        return True
    core_a = re.sub(LEGAL_FORM_PATTERN, " ", na)
    core_b = re.sub(LEGAL_FORM_PATTERN, " ", nb)
    core_a = re.sub(r"\s+", " ", core_a).strip()
    core_b = re.sub(r"\s+", " ", core_b).strip()
    if not core_a or not core_b:
        return False
    return core_a == core_b or core_a in core_b or core_b in core_a


def name_pairing_score(a: Any, b: Any) -> float:
    if names_match(a, b):
        return 1.0
    na, nb = normalize_company_name(a), normalize_company_name(b)
    if not na or not nb:
        return 0.0
    ta, tb = set(na.split()), set(nb.split())
    jacc = (len(ta & tb) / len(ta | tb)) if ta and tb else 0.0
    seq = difflib.SequenceMatcher(None, na, nb).ratio()
    return 0.45 * jacc + 0.55 * seq
