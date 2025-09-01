import os
import re
import math
from typing import Dict, List, Any, Optional
import pandas as pd

# Canonical sheet names aligned to your template
SHEET_ALIASES = {
    "bs": "BS",
    "balance sheet": "BS",
    "balancesheet": "BS",
    "b/s": "BS",
    "p&l": "P&L",
    "p and l": "P&L",
    "p l": "P&L",
    "profit & loss": "P&L",
    "profit and loss": "P&L",
    "profit loss": "P&L",
    "cash flow": "Cash Flow",
    "cashflow": "Cash Flow",
    "cash flow statement": "Cash Flow",
}

# Common header aliases
HEADER_ALIASES = {
    "sr no": "Sr no.",
    "sr no.": "Sr no.",
    "sr. no": "Sr no.",
    "sr. no.": "Sr no.",
    "note no": "Note No.",
    "note no.": "Note No.",
    "particular": "Particulars",
    "particulars": "Particulars",
    "cash and bank balances": "Cash and Bank Balances",
    "revenue from operations": "Revenue from Operations",
    "other income": "Other Income",
}

# Detect years anywhere in header text (e.g., "FY 23-24", "As at Mar 31, 2024", "2024-25")
YEAR_PAT = re.compile(r"(?i).*?(\d{4})(?:\s*[-/–—]\s*(\d{2}|\d{4}))?.*")

def _clean_text(s: Any) -> Any:
    if not isinstance(s, str):
        return s
    s = s.strip()
    s = s.replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"')
    s = s.replace("–", "-").replace("—", "-")
    s = re.sub(r"\s+", " ", s)
    return s

def _canon_year_header(s: str) -> str:
    s_clean = _clean_text(s or "")
    m = YEAR_PAT.match(s_clean)
    if not m:
        return s_clean
    y1 = int(m.group(1))
    y2_raw = m.group(2)
    if not y2_raw:
        return f"{y1}"
    # if 2-digit, assume next fiscal year (e.g., 2024-25 -> 2024-2025)
    if len(y2_raw) == 2:
        return f"{y1}-{y1+1}"
    return f"{y1}-{int(y2_raw)}"

def _is_year_col(name: str) -> bool:
    return bool(YEAR_PAT.match(_clean_text(str(name or ""))))

def _alias_header(name: Any) -> Any:
    if not isinstance(name, str):
        return name
    base = _clean_text(name).lower()
    if base in HEADER_ALIASES:
        return HEADER_ALIASES[base]
    # canonicalize year-like headers
    return _canon_year_header(name)

def _parse_numeric_indian(v: Any) -> Optional[float]:
    """
    Convert '1,23,45,678.90', '(1,234)', '-', '' -> float or None.
    """
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return 0.0 if (isinstance(v, float) and math.isclose(v, 0.0, abs_tol=1e-12)) else float(v)
    s = str(v).strip()
    if s in ("", "-"):
        return None
    s = s.replace("–", "-").replace("—", "-")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1]
    s = re.sub(r"[,\s₹$€£]", "", s)
    try:
        num = float(s)
    except Exception:
        return None
    return -num if neg else num

def _find_header_row(preview: pd.DataFrame) -> int:
    """
    Detect header row by looking for 'Particulars' and/or year columns.
    """
    best_idx, best_score = 0, -1
    for i in range(min(len(preview), 15)):
        row = preview.iloc[i].astype(str).tolist()
        row_lower = [(_clean_text(x) or "").lower() for x in row]
        score = 0
        if any("particular" in c for c in row_lower):
            score += 3
        score += sum(1 for c in row if _is_year_col(str(c)))
        if score > best_score:
            best_score, best_idx = score, i
    return best_idx

def _make_unique_columns(cols: List[Any]) -> List[Any]:
    """
    Ensure column names are unique by appending ' (2)', ' (3)', etc. when duplicates occur.
    Keeps original order.
    """
    seen: Dict[Any, int] = {}
    out: List[Any] = []
    for c in cols:
        key = c
        if key in seen:
            seen[key] += 1
            out.append(f"{c} ({seen[key]})")
        else:
            seen[key] = 1
            out.append(c)
    return out

def _coalesce_duplicate_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Merge duplicate-named columns by taking the first non-null value left-to-right.
    Returns a new DataFrame with a single column per name, preserving the first occurrence position.
    """
    if df.columns.is_unique:
        return df
    # Build mapping: name -> list of positions
    name_to_pos: Dict[str, List[int]] = {}
    for idx, name in enumerate(df.columns):
        name_to_pos.setdefault(name, []).append(idx)

    new_cols: List[str] = []
    out = pd.DataFrame(index=df.index)

    added = set()
    for idx, name in enumerate(df.columns):
        if name in added:
            continue
        positions = name_to_pos.get(name, [idx])
        if len(positions) == 1:
            out[name] = df.iloc[:, positions[0]]
        else:
            block = df.iloc[:, positions]
            # coalesce left-to-right
            ser = block.bfill(axis=1).iloc[:, 0]
            out[name] = ser
        new_cols.append(name)
        added.add(name)
    out.columns = new_cols
    return out

def _normalize_df(df: pd.DataFrame) -> pd.DataFrame:
    # Normalize headers
    new_cols = []
    for c in df.columns:
        c2 = _alias_header(c) if isinstance(c, str) else c
        c2 = _clean_text(c2) if isinstance(c2, str) else c2
        new_cols.append(c2)
    df = df.copy()
    df.columns = new_cols

    # Coalesce duplicate-named columns after aliasing (prevents df[col] -> DataFrame)
    df = _coalesce_duplicate_columns(df)

    # After coalescing, ensure names are unique in case aliasing created duplicates that still collide later
    if not df.columns.is_unique:
        df.columns = _make_unique_columns(list(df.columns))

    # Trim string cells
    for col in list(df.columns):
        serieslike = df[col]
        # If duplicate names still caused a DataFrame, reduce to Series
        if isinstance(serieslike, pd.DataFrame):
            serieslike = serieslike.bfill(axis=1).iloc[:, 0]
            df[col] = serieslike
        if serieslike.dtype == object:
            df[col] = serieslike.map(lambda x: _clean_text(x))

    # Numeric coercion for year columns; heuristic for mostly-numeric columns
    for col in list(df.columns):
        serieslike = df[col]
        if isinstance(serieslike, pd.DataFrame):
            serieslike = serieslike.bfill(axis=1).iloc[:, 0]
            df[col] = serieslike

        if _is_year_col(str(col)):
            df[col] = df[col].map(_parse_numeric_indian)
        else:
            series = df[col]
            if series.dtype == object:
                sample = series.dropna().astype(str).head(40).tolist()
                if sample:
                    numish = sum(1 for s in sample if _parse_numeric_indian(s) is not None)
                    if numish / len(sample) >= 0.7:
                        df[col] = df[col].map(_parse_numeric_indian)
    return df

def _normalize_sheet_name(name: str) -> str:
    base = _clean_text(name or "").lower()
    return (
        SHEET_ALIASES.get(base)
        or SHEET_ALIASES.get(base.replace(".", ""))
        or SHEET_ALIASES.get(base.replace(" ", ""))
        or name
    )

class DataNormalizer:
    """
    Detect header row, normalize headers (years, aliases), coerce numeric strings,
    and standardize sheet names to match template expectations.
    """

    def normalize_excel(self, file_path: str) -> Dict[str, pd.DataFrame]:
        xl = pd.ExcelFile(file_path)
        out: Dict[str, pd.DataFrame] = {}
        for sheet in xl.sheet_names:
            preview = pd.read_excel(file_path, sheet_name=sheet, header=None, nrows=15)
            header_row = _find_header_row(preview)
            df = pd.read_excel(file_path, sheet_name=sheet, header=header_row)
            df = df.dropna(axis=1, how="all")
            df.columns = [c if c is not None and str(c).strip() != "" else f"col_{i+1}" for i, c in enumerate(df.columns)]
            df = df.dropna(how="all")
            df = _normalize_df(df)
            norm_name = _normalize_sheet_name(sheet)
            out[norm_name] = df
        return out

    def write_normalized_copy(self, file_path: str, out_dir: str = "uploads/normalized") -> str:
        os.makedirs(out_dir, exist_ok=True)
        base = os.path.splitext(os.path.basename(file_path))[0]
        out_path = os.path.join(out_dir, f"{base}__normalized.xlsx")
        sheets = self.normalize_excel(file_path)
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            for name, df in sheets.items():
                keep_cols = [c for c in df.columns if not df[c].isna().all()]
                df.loc[:, keep_cols].to_excel(writer, sheet_name=(name[:31] or "Sheet1"), index=False)
        return out_path