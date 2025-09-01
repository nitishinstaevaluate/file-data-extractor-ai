import re
from difflib import SequenceMatcher
from typing import Dict, List, Tuple, Optional

# Normalize label text for matching
def normalize_label(s: str) -> str:
    s = (s or "").lower()
    s = s.replace("&", " and ")
    s = s.replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"')
    s = s.replace("–", "-").replace("—", "-")
    # remove punctuation except spaces and hyphens
    s = re.sub(r"[^a-z0-9\s\-]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

# Classify sheet into one of the canonical kinds the glossary supports
def detect_sheet_kind(sheet_name: str) -> str:
    n = normalize_label(sheet_name)
    if "cash" in n:
        return "Cash Flow"
    if "profit" in n or "p l" in n or "p&l" in n or "income" in n:
        return "P&L"
    if "balance" in n or n == "bs" or "b s" in n:
        return "BS"
    return "Generic"

def get_row_glossary() -> Dict[str, Dict[str, List[str]]]:
    """
    Canonical financial line-items with common synonyms.
    Keys are canonical labels; values are lists of synonyms you may see in inputs.
    Grouped per sheet kind for better precision.
    """
    return {
        "BS": {
            "Equity share capital": [
                "share capital", "equity capital", "paid up share capital", "issued capital", "shareholder's funds", "equity share capital"
            ],
            "Other equity": [
                "reserves and surplus", "retained earnings", "reserves", "surplus", "other equity", "reserves & surplus"
            ],
            "Non-current borrowings": [
                "long term borrowings", "long-term borrowings", "term loans (non current)", "noncurrent borrowings"
            ],
            "Current borrowings": [
                "short-term borrowings", "short term borrowings", "working capital loans", "cash credit"
            ],
            "Trade payables": [
                "trade creditors", "accounts payable", "creditors"
            ],
            "Trade receivables": [
                "debtors", "accounts receivable", "sundry debtors"
            ],
            "Inventories": [
                "stock", "inventory", "closing stock", "finished goods", "wip", "work in progress", "closing stock of finished goods", "closing stock of raw material", "closing stock of packaging material"
            ],
            "Cash and cash equivalents": [
                "cash and bank balances", "cash at bank", "cash in hand", "bank balances", "cash & bank balances", "cash & bank"
            ],
            "Property, plant and equipment": [
                "ppe", "fixed assets", "tangible assets", "plant and machinery", "property plant equipment", "property, plant and equipments", "property, plant and equiments and intangible assets", "property plant & equipment"
            ],
            "Intangible assets": [
                "intangibles", "software", "goodwill", "intangible assets"
            ],
            "Capital work-in-progress": [
                "cwip", "capital work in progress"
            ],
            "Other current assets": [
                "other current assets", "advances", "prepaid expenses", "balance with revenue authorities", "tax deducted at source", "interest receivable", "prepaid insurance", "advance to suppliers"
            ],
            "Other current liabilities": [
                "other current liabilities", "statutory dues", "duties and tax payable", "creditor for expenses", "advance from customers", "bank overdraft", "others"
            ],
            "Deferred tax assets (net)": [
                "deferred tax asset", "dta"
            ],
            "Deferred tax liabilities (net)": [
                "deferred tax liability", "dtl"
            ],
            "Short-term provisions": [
                "short term provisions", "provisions", "provision for expenses", "provision for damaged goods", "provision for gratuity"
            ],
            "Long-term provisions": [
                "long term provisions", "provision for gratuity (non current)", "non current provisions"
            ],
            "Other financial liabilities": [
                "other financial liabilities (current)", "creditor for expenses (current)", "other payables"
            ],
            "Total Assets": [
                "total of assets", "total asset"
            ],
            "Total Equity and Liabilities": [
                "total equity & liabilities", "total liabilities and equity", "total of liabilities and equity"
            ],
        },
        "P&L": {
            "Revenue from Operations": [
                "sales", "turnover", "operating revenue", "revenue", "sale of products", "revenue from operations (gross)", "revenue from operations/sales"
            ],
            "Other Operating Income": [
                "operating other income", "other operating income"
            ],
            "Other Income": [
                "non operating income", "other non operating income", "misc income", "other non-operating income", "miscellaneous income", "investment income", "interest income", "profit on sale of property, plant & equipment", "profit on sale of intangible asset", "franchise fees", "profit on sale of equipment", "export sales"
            ],
            "Cost of materials consumed": [
                "raw materials consumed", "consumption of raw materials", "cost of good sold", "cost of goods sold", "cogs"
            ],
            "Purchase of Stock-in-Trade": [
                "purchase of traded goods", "purchase of stock in trade"
            ],
            "Changes in inventories of finished goods, work-in-progress and stock-in-trade": [
                "changes in inventories", "inventory change", "stock adjustments", "change in stock", "changes in inventory"
            ],
            "Employee benefits expense": [
                "salaries and wages", "staff cost", "employee cost", "personnel expenses", "employee benefit expense"
            ],
            "Finance costs": [
                "interest cost", "interest expense", "finance cost", "finance costs"
            ],
            "Depreciation and amortisation expense": [
                "depreciation", "amortization", "depreciation & amortization", "depreciation and amortisation expenses"
            ],
            "Other expenses": [
                "administrative expenses", "selling expenses", "overheads", "misc expenses"
            ],
            "Total Income": [
                "total revenue", "revenue (total)", "total income"
            ],
            "Total Expense": [
                "total expenses", "total expense"
            ],
            "Profit before tax": [
                "pbt", "profit before taxation", "profit before tax and exceptional items", "profit before tax, prior period items and exceptional items"
            ],
            "Profit for the year": [
                "pat", "profit after tax", "net profit"
            ],
            "Earnings per equity share": [
                "eps", "earnings per share"
            ],
        },
        "Cash Flow": {
            "Profit before Interest tax and exceptional items": [
                "profit before interest and tax", "ebit before exceptional items", "operating profit before working capital", "profit before interest tax and exceptional items"
            ],
            "Depreciation & Amortization": [
                "depreciation and amortisation", "depreciation", "amortization"
            ],
            "Finance cost": [
                "interest paid", "finance costs", "interest expense"
            ],
            "(Increase) / Decrease in inventories": [
                "change in inventories", "inventory movement"
            ],
            "(Increase) / Decrease in trade receivables": [
                "change in debtors", "change in accounts receivable"
            ],
            "Increase / (Decrease) in trade payables": [
                "change in creditors", "change in accounts payable"
            ],
            "(Increase) / Decrease in Other Current Assets": [
                "change in other current assets", "change in advances"
            ],
            "(Increase) / Decrease in Loans & Advances": [
                "change in loans and advances"
            ],
            "(Increase) / Decrease in Tax Assets": [
                "change in tax assets"
            ],
            "Increase / (Decrease) in  other payables": [
                "change in other payables"
            ],
            "Increase / (Decrease) in provisions and other current Liabilities": [
                "change in provisions and other current liabilities"
            ],
            "Increase / (Decrease) in Non-Current Liabilities": [
                "change in non-current liabilities"
            ],
            "Increase / (Decrease) in Tax Liabilities": [
                "change in tax liabilities"
            ],
            "Income taxes paid": [
                "tax paid", "income tax paid"
            ],
            "Purchase/Sale of property, plant & equipment": [
                "capex", "purchase of ppe", "sale of fixed assets"
            ],
            "Proceeds/Repayment from long-term borrowings": [
                "long term loans (net)", "term loans (net)"
            ],
            "Proceeds/Repayment Short-term borrowings": [
                "short term loans (net)", "working capital loans (net)"
            ],
            "Net cash from operating activities": [
                "net cash from operations", "cfo"
            ],
            "Net cash used in investing activities": [
                "cfi", "net cash from investing"
            ],
            "Net cash used in financing activities": [
                "cff", "net cash from financing"
            ],
            "Cash and cash equivalents at end of period (IV+V)": [
                "closing cash and cash equivalents", "cash at end"
            ],
        },
        "Generic": {}
    }

def merge_dynamic_glossary(base: Dict[str, Dict[str, List[str]]], dynamic: Dict[str, Dict[str, List[str]]]) -> Dict[str, Dict[str, List[str]]]:
    """
    Merge a dynamically mined glossary into the base glossary.
    For overlapping canonical keys, extend the synonyms list with new unique entries.
    """
    out: Dict[str, Dict[str, List[str]]] = {k: {kk: list(vv) for kk, vv in v.items()} for k, v in base.items()}
    for sheet_kind, canon_map in (dynamic or {}).items():
        dst = out.setdefault(sheet_kind, {})
        for canon, syns in (canon_map or {}).items():
            if canon not in dst:
                dst[canon] = list(dict.fromkeys(syns or []))
            else:
                cur = dst[canon]
                for s in (syns or []):
                    if s not in cur:
                        cur.append(s)
    return out

def _best_match(candidate: str, choices: List[str]) -> Tuple[Optional[str], float]:
    """
    Fuzzy match candidate against choices using normalized labels.
    Returns (best_choice, score 0..1)
    """
    cand_n = normalize_label(candidate)
    if not choices:
        return None, 0.0
    best = None
    best_score = 0.0
    for ch in choices:
        ch_n = normalize_label(ch)
        score = SequenceMatcher(None, cand_n, ch_n).ratio()
        # bonus for substring containment
        if cand_n and ch_n and (cand_n in ch_n or ch_n in cand_n):
            score = max(score, 0.95)
        if score > best_score:
            best, best_score = ch, score
    return best, best_score

def map_label_to_required(label: str, required_rows: List[str], sheet_kind: str, high=0.85, low=0.70) -> Tuple[Optional[str], float, str]:
    """
    Try to map an arbitrary label to one of the required_rows for this template sheet.
    Strategy:
      1) Exact normalized match with any required row.
      2) Glossary: if label closely matches any canonical or its synonyms (fuzzy), map to that canonical then to closest required row.
      3) Pure fuzzy best-match to any required row.
    Returns (matched_required_row_or_None, confidence_score, strategy_used)
    """
    if not label:
        return None, 0.0, "empty"
    req = list(required_rows or [])
    if not req:
        return None, 0.0, "no-required"

    # 1) Exact normalized match
    lab_n = normalize_label(label)
    for r in req:
        if normalize_label(r) == lab_n:
            return r, 1.0, "exact"

    glossary = get_row_glossary().get(sheet_kind, {})

    # 2) Glossary-based mapping (allow fuzzy match to canon/synonyms)
    for canon, syns in glossary.items():
        all_keys = [canon] + list(syns or [])
        # quick exact check
        if any(normalize_label(s) == lab_n for s in all_keys):
            best, score = _best_match(canon, req)
            if best and score >= low:
                return best, min(0.97, max(score, 0.90)), "glossary"
        # fuzzy check against canon+synonyms
        syn_choice, syn_score = _best_match(label, all_keys)
        if syn_choice and syn_score >= max(0.83, low):
            best, score = _best_match(canon, req)
            if best and score >= low:
                # confidence blends synonym match and required-row match
                conf = min(0.97, max(0.88, 0.5 * syn_score + 0.5 * score))
                return best, conf, "glossary-fuzzy"

    # 3) Fuzzy to required rows
    best, score = _best_match(label, req)
    if best and score >= high:
        return best, score, "fuzzy-high"
    if best and score >= low:
        return best, score, "fuzzy-low"

    return None, score or 0.0, "no-match"