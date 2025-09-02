import os
import re
import json
import uuid
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
from ingest import extract_any_sources
from openpyxl import load_workbook
from difflib import get_close_matches

YEAR_PAT = re.compile(r"(?i).*?(\d{4})(?:\s*[-/–—/]\s*(\d{2}|\d{4}))?.*")

SHEET_ALIASES = {
    "balance sheet": "BS",
    "balancesheet": "BS",
    "bs": "BS",
    "b/s": "BS",
    "profit & loss": "P&L",
    "profit and loss": "P&L",
    "p&l": "P&L",
    "p l": "P&L",
    "p and l": "P&L",
    "cash flow": "Cash Flow",
    "cashflow": "Cash Flow",
    "cash flow statement": "Cash Flow",
}


def _clean_text(s: Any) -> str:
    s = "" if s is None else str(s)
    s = s.strip()
    s = s.replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"')
    s = s.replace("–", "-").replace("—", "-")
    s = re.sub(r"\s+", " ", s)
    return s


def _is_year_col(name: str) -> bool:
    return bool(YEAR_PAT.match(_clean_text(name)))


def _canon_year(name: str) -> str:
    m = YEAR_PAT.match(_clean_text(name))
    if not m:
        return _clean_text(name)
    y1 = int(m.group(1))
    y2_raw = m.group(2)
    if not y2_raw:
        return f"{y1}"
    if len(y2_raw) == 2:
        return f"{y1}-{y1+1}"
    return f"{y1}-{int(y2_raw)}"


def _alias_sheet(name: str) -> str:
    base = _clean_text(name).lower()
    return SHEET_ALIASES.get(base) or SHEET_ALIASES.get(base.replace(" ", "")) or name


def _find_header_row(preview: pd.DataFrame) -> int:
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


def extract_source_snapshot(xlsx_path: str, max_rows_per_sheet: int = 60) -> Dict[str, List[Dict[str, Any]]]:
    xl = pd.ExcelFile(xlsx_path)
    out: Dict[str, List[Dict[str, Any]]] = {}
    for sheet in xl.sheet_names:
        try:
            preview = pd.read_excel(xlsx_path, sheet_name=sheet, header=None, nrows=15)
            header_row = _find_header_row(preview)
            df = pd.read_excel(xlsx_path, sheet_name=sheet, header=header_row)
            df = df.dropna(how="all")
            # Keep only first max_rows_per_sheet to control token size
            sample = df.head(max_rows_per_sheet)
            out[sheet] = sample.fillna("").astype(object).to_dict(orient="records")
        except Exception:
            continue
    return out


def analyze_template(template_path: str) -> Dict[str, Dict[str, Any]]:
    """
    Return a minimal structure per sheet for ["BS", "P&L", "Cash Flow"]:
    - headers: list of column names
    - label_col: column name to match row labels (fallback to first col)
    - years: list of detected year-like column names
    """
    xl = pd.ExcelFile(template_path)
    targets = ["BS", "P&L", "Cash Flow"]
    info: Dict[str, Dict[str, Any]] = {}
    for target in targets:
        if target not in xl.sheet_names:
            continue
        preview = pd.read_excel(template_path, sheet_name=target, header=None, nrows=15)
        header_row = _find_header_row(preview)
        df = pd.read_excel(template_path, sheet_name=target, header=header_row)
        cols = [str(c) for c in df.columns]
        label_col = None
        for c in cols:
            if "particular" in _clean_text(c).lower():
                label_col = c
                break
        if label_col is None:
            label_col = cols[0] if cols else "Particulars"
        year_cols = [c for c in cols if _is_year_col(c)]
        # Collect label list (below header, non-empty in label_col)
        labels: List[str] = []
        if label_col in df.columns:
            ser = df[label_col].fillna("").astype(str).map(_clean_text)
            labels = [x for x in ser.tolist() if x]
        info[target] = {
            "headers": cols,
            "label_col": label_col,
            "years": year_cols,
            "labels": labels[:400],  # cap to keep tokens reasonable
        }
    return info


def build_azure_mapping_prompt(source_snapshot: Dict[str, List[Dict[str, Any]]], template_info: Dict[str, Dict[str, Any]], extra_texts: Optional[Dict[str, str]] = None) -> List[Dict[str, str]]:
    """Build messages for chat.completions to request a JSON mapping."""
    # Truncate per-sheet rows in text to limit token size
    def sheet_block(name: str, rows: List[Dict[str, Any]], limit: int = 40) -> str:
        head = rows[:limit]
        return f"Sheet: {name}\nRows (first {len(head)}):\n" + "\n".join([str(r) for r in head])

    tpl_desc_lines = []
    for sheet, meta in template_info.items():
        labels_preview = ", ".join(meta.get("labels", [])[:60])
        tpl_desc_lines.append(
            f"Template Sheet: {sheet}\nLabel Column: {meta.get('label_col')}\nYear Columns: {meta.get('years')}\nRequired Labels (examples): {labels_preview}\n"
        )
    tpl_desc = "\n".join(tpl_desc_lines)

    src_blocks = []
    for sheet, rows in source_snapshot.items():
        src_blocks.append(sheet_block(sheet, rows))
    # Include all sheets (each sheet already limited to 40 rows)
    src_text = "\n\n".join(src_blocks)
    text_block = ""
    if extra_texts:
        parts = []
        for name, text in extra_texts.items():
            parts.append(f"Text: {name}\n{text}")
        text_block = "\n\nSOURCE TEXT EXCERPTS:\n" + "\n\n".join(parts)

    system = (
        "You are a financial analyst. Produce a strict JSON mapping to fill the TEMPLATE sheets (BS, P&L, Cash Flow) "
        "using values from ALL SOURCE sheets. Use reasonable label synonyms. If multiple fiscal years are present in "
        "SOURCE, map them to template year columns. Only output JSON, no markdown."
    )
    user = (
        f"TEMPLATE STRUCTURE:\n{tpl_desc}\n\nSOURCE SNAPSHOT (tables):\n{src_text}{text_block}\n\n"
        "Return a JSON object of the form: {\n  \"sheets\": {\n    \"BS\": [ {\"Particulars\": <one of template labels>, \"<template-year>\": <number>, ...}, ...],\n"
        "    \"P&L\": [ ... ],\n    \"Cash Flow\": [ ... ]\n  }\n}\n"
        "Guidelines:\n"
        "- Use the template's exact year headers; when needed, canonicalize year-like headers (e.g., 2023-24 => 2023-2024).\n"
        "- Only produce rows that exist in the template labels for that sheet.\n"
        "- If a target row in the template is a formula-calculated line, you may omit it; the workbook will compute it.\n"
        "- Numbers must be numeric (no commas).\n"
        "- CASH FLOW: Use the indirect method when explicit cash-flow tables are absent in SOURCE: derive CFO from P&L net profit plus non-cash adjustments and changes in working capital (Δ current assets/liabilities from BS). Derive CFI/CFF from movements in long-term assets and financing (equity/debt) in BS across years. Use available SOURCE evidence, otherwise leave formula-driven rows to the template.\n"
    )
    return [
        {"role": "system", "content": system},
        {"role": "user", "content": user},
    ]


def write_mapping_to_template(template_path: str, mapping: Dict[str, Any], output_path: str) -> None:
    wb = load_workbook(template_path)
    def safe_float(v: Any) -> Optional[float]:
        try:
            if isinstance(v, (int, float)):
                return float(v)
            s = _clean_text(v)
            if s == "":
                return None
            s = s.replace(",", "")
            return float(s)
        except Exception:
            return None

    for raw_sheet_name, rows in (mapping.get("sheets") or {}).items():
        sheet_name = _alias_sheet(raw_sheet_name)
        if sheet_name not in wb.sheetnames:
            # try exact fallback without alias
            if raw_sheet_name in wb.sheetnames:
                sheet_name = raw_sheet_name
            else:
                continue
        ws = wb[sheet_name]
        # Try to find header row by locating the row with "Particular" keyword
        header_row_idx = None
        for i in range(1, min(ws.max_row, 20) + 1):
            row_vals = [(_clean_text(ws.cell(i, j).value)) for j in range(1, ws.max_column + 1)]
            if any("particular" in v.lower() for v in row_vals if v):
                header_row_idx = i
                break
        if header_row_idx is None:
            header_row_idx = 1
        # Build header map
        headers: List[str] = []
        for j in range(1, ws.max_column + 1):
            headers.append(_clean_text(ws.cell(header_row_idx, j).value))
        # Label column
        label_col_idx = 1
        for j, name in enumerate(headers, start=1):
            if "particular" in name.lower():
                label_col_idx = j
                break
        # Year columns lookup (both original and canonical)
        year_col_map: Dict[str, int] = {}
        year_canon_map: Dict[str, int] = {}
        for j, name in enumerate(headers, start=1):
            if _is_year_col(name):
                year_col_map[name] = j
                year_canon_map[_canon_year(name)] = j
        # Build label -> row index map
        label_to_row: Dict[str, int] = {}
        label_keys: List[str] = []
        for i in range(header_row_idx + 1, ws.max_row + 1):
            val = _clean_text(ws.cell(i, label_col_idx).value)
            if val:
                key = val.lower()
                label_to_row[key] = i
                label_keys.append(key)

        # Write rows
        for item in rows or []:
            # Accept several possible label keys
            label = _clean_text(item.get("Particulars") or item.get("Label") or item.get("Account") or item.get("Row") or "")
            if not label:
                continue
            row_idx = label_to_row.get(label.lower())
            if not row_idx and label_keys:
                # fuzzy match to nearest template label
                matches = get_close_matches(label.lower(), label_keys, n=1, cutoff=0.75)
                if matches:
                    row_idx = label_to_row.get(matches[0])
            if not row_idx:
                continue
            # Iterate over mapping keys and find year-like keys to map to template columns
            for k, v in (item or {}).items():
                if k in ("Particulars", "Label", "Account", "Row"):
                    continue
                if not isinstance(k, str):
                    continue
                if _is_year_col(k):
                    col_idx = year_col_map.get(k) or year_canon_map.get(_canon_year(k))
                    if not col_idx:
                        continue
                    num = safe_float(v)
                    if num is None:
                        continue
                    cell = ws.cell(row=row_idx, column=col_idx)
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        continue
                    cell.value = num

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)


def _parse_json_loose(content: str) -> Dict[str, Any]:
    try:
        return json.loads(content)
    except Exception:
        cleaned = content.strip().replace("```json", "").replace("```", "").strip()
        try:
            return json.loads(cleaned)
        except Exception:
            # last resort: slice between first { and last }
            start = cleaned.find("{")
            end = cleaned.rfind("}")
            if start != -1 and end != -1 and end > start:
                return json.loads(cleaned[start : end + 1])
            raise


def azure_fill_with_llm(source_path: str, template_path: str, openai_client, debug_dir: str = "debug", output_path: Optional[str] = None, additional_sources: Optional[List[str]] = None) -> str:
    """
    Use Azure OpenAI (chat.completions) to produce a JSON mapping from a compact source snapshot
    and minimal template info, then write values into a copy of the template.
    Returns: path to the filled workbook.
    """
    # Ingest all sources (primary + additionals)
    src_paths: List[str] = [source_path]
    if additional_sources:
        src_paths.extend([p for p in additional_sources if p and os.path.exists(p)])
    any_sources = extract_any_sources(src_paths)
    # Backward compatible: map table sources to the expected structure (per "sheet-like" key)
    snapshot = {k: v for k, v in any_sources.get("tables", {}).items()}
    extra_texts = any_sources.get("texts", {})
    tpl_info = analyze_template(template_path)
    messages = build_azure_mapping_prompt(snapshot, tpl_info, extra_texts)
    resp = openai_client.make_chat_completion(messages=messages, temperature=0.2, max_tokens=4000)

    # Extract content and parse JSON
    content = None
    try:
        choices = resp.get("choices") or []
        if choices:
            content = choices[0].get("message", {}).get("content")
    except Exception:
        pass
    if not content:
        raise RuntimeError(f"Azure response invalid: {resp.get('error') or 'no content'}")

    mapping = _parse_json_loose(content)
    # Persist debug
    try:
        os.makedirs(debug_dir, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:6]
        dbg_path = os.path.join(debug_dir, f"azure_{stamp}.json")
        with open(dbg_path, "w", encoding="utf-8") as f:
            json.dump({
                "messages": messages,
                "response": resp,
                "parsed": mapping,
            }, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    if not output_path:
        ts_out = os.path.join("document", f"filled_azure.xlsx")
    else:
        ts_out = output_path
    write_mapping_to_template(template_path, mapping, ts_out)
    return ts_out
