import os
import re
import json
import math
import logging
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from api_client import OpenAPIClient
from metadata_cache import MetadataCache
from row_glossary import get_row_glossary, detect_sheet_kind, map_label_to_required, merge_dynamic_glossary
import pdfplumber

logger = logging.getLogger(__name__)

# Detect years appearing anywhere in header or text (e.g., "FY 23-24", "As at 31 Mar 2024", "2024-25")
YEAR_COL_RE = re.compile(r"(?i).*?(\d{4})(?:\s*[-/–—\/]\s*(\d{2}|\d{4}))?.*")
LABEL_HEADER_CANDIDATES = [
    "particulars","particular","description","account","line item","item",
    "sr no","sr no.","sr. no","sr. no."
]

MONTHS = {
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}

def _clean_text(s: Any) -> Any:
    if not isinstance(s, str):
        return s
    s = s.replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"')
    s = s.replace("–", "-").replace("—", "-")
    s = re.sub(r"\s+", " ", s.strip())
    return s

def _is_year_header(h: Any) -> bool:
    if not isinstance(h, (str, int)):
        return False
    return bool(YEAR_COL_RE.match(str(h).strip()))

def _canon_year_header(h: str) -> str:
    m = YEAR_COL_RE.match(str(h).strip())
    if not m:
        return str(h)
    y1 = int(m.group(1))
    y2 = m.group(2)
    if not y2:
        return f"{y1}"
    if len(y2) == 2:
        return f"{y1}-{y1+1}"
    return f"{y1}-{int(y2)}"

def _num(v: Any) -> Optional[float]:
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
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
        x = float(s)
        return -x if neg else x
    except Exception:
        return None

def _fiscal_from_dateish(text: str) -> Optional[str]:
    """
    Try to infer a fiscal-year header (YYYY-YYYY+1) from free text like 'As at March 31, 2024'
    Fiscal year assumed Apr-Mar.
    """
    t = str(text or "").lower()
    y_m = re.search(r"(\d{4})", t)
    if not y_m:
        return None
    y = int(y_m.group(1))
    mon = None
    for name, mnum in MONTHS.items():
        if re.search(rf"\b{name}\b", t):
            mon = mnum
            break
    if mon is None:
        return f"{y}"
    if mon >= 4:  # Apr..Dec => fiscal y-(y+1)
        return f"{y}-{y+1}"
    else:        # Jan..Mar => fiscal (y-1)-y
        return f"{y-1}-{y}"

def _match_to_template_year(key: str, template_year_headers: List[str]) -> Optional[str]:
    """
    Map a 'year-ish' key (e.g., 'FY 24-25', 'As at March 31, 2024') to one of template_year_headers.
    Returns the exact header string from template_year_headers if a reasonable match is found.
    """
    if not template_year_headers:
        return None
    tpl = [str(h) for h in template_year_headers]
    tpl_canon = {h: _canon_year_header(h) for h in tpl}
    tpl_set = set(tpl)

    k_raw = str(key or "")
    k = _canon_year_header(k_raw)

    # 1) Exact header match
    if k_raw in tpl_set:
        return k_raw
    # 2) Canonical match (e.g., '2024-25' -> '2024-2025')
    for h, hc in tpl_canon.items():
        if k == hc:
            return h
    # 3) Single-year '2024' -> choose header that begins or ends with 2024
    m = re.search(r"(\d{4})", k_raw)
    if m:
        y = m.group(1)
        for h in tpl:
            if h.startswith(y) or h.endswith(y):
                return h
    # 4) Try date-ish fiscal inference
    fy = _fiscal_from_dateish(k_raw)
    if fy:
        for h, hc in tpl_canon.items():
            if fy == hc:
                return h
    return None

class ExcelProcessor:
    """Template-agnostic Excel mapping using OpenAI with robust template analysis, glossary hints, and accuracy metrics."""

    def __init__(self):
        self.openai_client = OpenAPIClient()
        self.cache = MetadataCache()
        self.template_path = "/Users/anirudhmalik/Desktop/test_dextra/test-new-approach/template.xlsx"  # optional legacy path

    # ----------------- Source metadata -----------------
    def extract_source_metadata(self, file_path: str) -> Dict[str, Any]:
        logger.info(f"Extracting source metadata from: {file_path}")
        ext = os.path.splitext(file_path)[1].lower()
        meta: Dict[str, Any] = {"file_path": file_path, "sheets": {}}
        if ext in (".xlsx", ".xls"):
            excel = pd.ExcelFile(file_path)
            for sheet_name in excel.sheet_names:
                df = pd.read_excel(file_path, sheet_name=sheet_name)
                headers: List[str] = [str(h) for h in df.columns.tolist()]
                dtypes = {str(col): str(dtype) for col, dtype in df.dtypes.items()}
                # include more than 10 to improve LLM coverage, but cap to control token size
                sample_rows = df.head(60).where(pd.notnull(df.head(60)), None).to_dict("records")
                meta["sheets"][sheet_name] = {
                    "headers": headers,
                    "dtypes": dtypes,
                    "row_count": int(len(df)),
                    "sample_rows": sample_rows,
                }
            return meta
        elif ext in (".pdf",):
            # PDF: take full text per page for LLM parsing
            pages_text: List[str] = []
            try:
                with pdfplumber.open(file_path) as pdf:
                    for i, page in enumerate(pdf.pages, start=1):
                        text = page.extract_text() or ""
                        pages_text.append(f"=== Page {i} ===\n{text}")
            except Exception as e:
                logger.warning(f"pdfplumber failed to extract text from {file_path}: {e}")
            meta["pdf_text"] = "\n\n".join(pages_text).strip()
            meta["pages"] = len(pages_text)
            return meta
        else:
            meta["sheets"]["Document"] = {
                "headers": ["Text"],
                "dtypes": {"Text": "str"},
                "row_count": 0,
                "sample_rows": [],
            }
            return meta

    # ----------------- Template analysis -----------------
    def analyze_template_file(self, template_path: str) -> Dict[str, Any]:
        logger.info(f"Analyzing uploaded template structure: {template_path}")
        wb = openpyxl.load_workbook(template_path, data_only=True)
        out: Dict[str, Any] = {"file_path": template_path, "sheets": {}}

        for sheet_name in wb.sheetnames:
            ws: Worksheet = wb[sheet_name]
            header_row = self._detect_header_row(ws)
            headers = self._read_headers(ws, header_row)
            label_col_idx, label_header = self._detect_label_column(headers)
            year_headers, year_col_indices = self._detect_year_columns(headers)
            row_positions, empty_rows = self._collect_row_positions(ws, header_row, label_col_idx)
            out["sheets"][sheet_name] = {
                "sheet_kind": detect_sheet_kind(sheet_name),
                "header_row": header_row,
                "headers": headers,
                "label_header": label_header,
                "label_col_idx": label_col_idx,
                "year_headers": year_headers,
                "year_col_indices": year_col_indices,
                "row_positions": row_positions,
                "empty_row_indices": empty_rows,
                "required_rows": list(row_positions.keys()),
            }
        return out

    def _detect_header_row(self, ws: Worksheet) -> int:
        best_row = 1
        best_score = -1
        max_check = min(ws.max_row, 30)
        for r in range(1, max_check + 1):
            values = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
            text_vals = [(_clean_text(v) if isinstance(v, str) else v) for v in values]
            lows = [str(v).lower() if v is not None else "" for v in text_vals]
            score = 0
            if any(any(k in cell for k in LABEL_HEADER_CANDIDATES) for cell in lows):
                score += 3
            score += sum(1 for v in text_vals if _is_year_header(v))
            if score > best_score:
                best_score, best_row = score, r
        return best_row

    def _read_headers(self, ws: Worksheet, header_row: int) -> List[str]:
        headers: List[str] = []
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=header_row, column=c).value
            v = _clean_text(v) if isinstance(v, str) else (str(v) if v is not None else "")
            headers.append(v)
        return headers

    def _detect_label_column(self, headers: List[str]) -> Tuple[int, str]:
        for idx, h in enumerate(headers, start=1):
            if str(h).strip().lower() in LABEL_HEADER_CANDIDATES:
                return idx, h
        for idx, h in enumerate(headers, start=1):
            if not _is_year_header(h) and str(h).strip() != "":
                return idx, h
        return 1, headers[0] if headers else "Particulars"

    def _detect_year_columns(self, headers: List[str]) -> Tuple[List[str], List[int]]:
        year_headers: List[str] = []
        year_indices: List[int] = []
        for idx, h in enumerate(headers, start=1):
            if _is_year_header(h):
                year_headers.append(_canon_year_header(h))
                year_indices.append(idx)
        return year_headers, year_indices

    def _collect_row_positions(self, ws: Worksheet, header_row: int, label_col_idx: int) -> Tuple[Dict[str, int], List[int]]:
        positions: Dict[str, int] = {}
        empty_rows: List[int] = []
        for r in range(header_row + 1, ws.max_row + 1):
            v = ws.cell(row=r, column=label_col_idx).value
            if v is None or str(v).strip() == "":
                empty_rows.append(r)
                continue
            label = _clean_text(str(v))
            if label not in positions:
                positions[label] = r
        return positions, empty_rows

    # ----------------- LLM prompt and mapping -----------------
    def create_mapping_prompt_from_metadata(self, source_meta: Dict[str, Any], template_meta: Dict[str, Any]) -> Tuple[str, bool]:
        # PDF mode detection
        pdf_text: str = str(source_meta.get("pdf_text") or "").strip()
        pdf_mode = len(pdf_text) > 0

        aggregates: Dict[str, Any] = {}
        source_path = source_meta.get("file_path") or source_meta.get("normalized_file_path") or source_meta.get("original_file_path")
        if (not pdf_mode) and source_path and os.path.exists(source_path):
            try:
                aggregates = self.compute_source_aggregates(source_path)
            except Exception:
                aggregates = {}

        template_schema = {}
        sheet_kind_map = {}
        for s_name, s_meta in (template_meta.get("sheets") or {}).items():
            template_schema[s_name] = {
                "label_header": s_meta.get("label_header"),
                "required_rows": s_meta.get("required_rows", []),
                "year_headers": s_meta.get("year_headers", []),
                "headers": s_meta.get("headers", []),
            }
            sheet_kind_map[s_name] = s_meta.get("sheet_kind") or detect_sheet_kind(s_name)

        # Excel-only candidate labels
        candidate_labels: Dict[str, Any] = {}
        if not pdf_mode:
            src_sheets = (source_meta.get("sheets") or {})
            for s_name, s_meta in src_sheets.items():
                headers: List[str] = [str(h) for h in (s_meta.get("headers") or [])]
                cand_header: Optional[str] = None
                for h in headers:
                    if not h:
                        continue
                    if _is_year_header(h):
                        continue
                    hl = str(h).strip().lower()
                    if hl in LABEL_HEADER_CANDIDATES or "particular" in hl or "description" in hl or "account" in hl or "item" in hl:
                        cand_header = h
                        break
                if cand_header is None:
                    for h in headers:
                        if h and not _is_year_header(h):
                            cand_header = h
                            break
                examples: List[str] = []
                seen = set()
                if cand_header:
                    for row in (s_meta.get("sample_rows") or []):
                        if not isinstance(row, dict):
                            continue
                        v = row.get(cand_header)
                        if isinstance(v, str):
                            t = _clean_text(v)
                        else:
                            t = v if v is None else str(v)
                        if t and str(t).strip() and str(t) not in seen:
                            seen.add(str(t))
                            examples.append(str(t))
                        if len(examples) >= 50:
                            break
                candidate_labels[s_name] = {
                    "candidate_label_header": cand_header or "",
                    "example_labels": examples,
                    "headers": headers,
                }

        # Dynamic glossary + merge
        dynamic_glossary = self.mine_dynamic_glossary_from_dir("samples")
        merged_glossary = merge_dynamic_glossary(get_row_glossary(), dynamic_glossary)

        # Few-shot hints
        few_shot = [
            {"source_label": "Revenue from operations (Gross)", "maps_to": "Revenue from Operations"},
            {"source_label": "Cost of good sold", "maps_to": "Cost of materials consumed"},
            {"source_label": "Employee Benefit Expense", "maps_to": "Employee benefits expense"},
            {"source_label": "Finance Cost", "maps_to": "Finance costs"},
            {"source_label": "Depreciation and Amortisation expenses", "maps_to": "Depreciation and amortisation expense"},
            {"source_label": "Trade Receivables", "maps_to": "Trade receivables"},
            {"source_label": "Cash and Bank Balances", "maps_to": "Cash and cash equivalents"},
        ]

        if pdf_mode:
            prompt = f"""
You are a financial statement mapping expert.

TASK:
- Parse the following unstructured PDF text (financial statements) and map values into the TEMPLATE rows and year columns.
- For each TEMPLATE sheet:
  - Use its exact label header (label_header).
  - Only produce rows whose label equals one from required_rows.
  - Use year_headers exactly, with numeric values only.

Important parsing rules:
- Numbers may appear with Indian digit groupings and commas (e.g., 1,23,45,678.90) or as (1,234) for negatives; convert to plain numbers.
- If multiple periods are present (e.g., 'As at March 31, 2024', 'FY 2024-25'), align them to TEMPLATE year_headers by fiscal normalization (Apr-Mar).
- Do not invent rows not in required_rows. If uncertain, omit.

Row Glossary Hints (by sheet kind) to resolve synonyms:
{json.dumps(merged_glossary, ensure_ascii=False, indent=2)}

Sheet kinds for this TEMPLATE:
{json.dumps(sheet_kind_map, ensure_ascii=False, indent=2)}

FEW-SHOT LABEL MAPPING HINTS:
{json.dumps(few_shot, ensure_ascii=False, indent=2)}

RETURN ONLY VALID JSON:
{{
  "sheets": {{
    "<TemplateSheetName>": [
      {{
        "<LABEL_HEADER_FROM_TEMPLATE>": "<one of required_rows>",
        "<YEAR_HEADER_1>": <number>,
        "<YEAR_HEADER_2>": <number>
      }}
    ]
  }}
}}

SOURCE_PDF_TEXT:
{source_meta.get("pdf_text", "")}

TEMPLATE_SCHEMA:
{json.dumps(template_schema, ensure_ascii=False, indent=2)}
"""
            return prompt, True

        # Excel-mode prompt
        prompt = f"""
You are a financial Excel mapping expert.

TASK:
- Read SOURCE metadata/samples and map values into TEMPLATE rows and year columns.
- For each TEMPLATE sheet:
  - Use its exact label header (label_header).
  - Only produce rows whose label equals one from required_rows.
  - Use year_headers exactly, with numeric values only.

Row Glossary Hints (by sheet kind) to resolve synonyms:
{json.dumps(merged_glossary, ensure_ascii=False, indent=2)}

Sheet kinds for this TEMPLATE:
{json.dumps(sheet_kind_map, ensure_ascii=False, indent=2)}

 FEW-SHOT LABEL MAPPING HINTS (use as guidance, not strict rules):
 {json.dumps(few_shot, ensure_ascii=False, indent=2)}

 SOURCE CANDIDATE LABELS (per sheet):
 {json.dumps(candidate_labels, ensure_ascii=False, indent=2)}

RETURN ONLY VALID JSON:
{{
  "sheets": {{
    "<TemplateSheetName>": [
      {{
        "<LABEL_HEADER_FROM_TEMPLATE>": "<one of required_rows>",
        "<YEAR_HEADER_1>": <number>,
        "<YEAR_HEADER_2>": <number>
      }}
    ]
  }}
}}

Rules:
- Never invent rows that are not present in required_rows.
- If uncertain, omit the row or the specific year key.
- Prefer totals/summaries if the required row implies aggregation (e.g., 'Total Assets').
- Map source labels to the nearest required row using the hints and candidate labels.

SOURCE (metadata + samples):
{json.dumps({"sheets": source_meta.get("sheets", {})}, ensure_ascii=False, indent=2)}

TEMPLATE_SCHEMA:
{json.dumps(template_schema, ensure_ascii=False, indent=2)}
"""
        return prompt, False

    def mine_dynamic_glossary_from_dir(self, dir_path: str) -> Dict[str, Dict[str, List[str]]]:
        out: Dict[str, Dict[str, List[str]]] = {}
        try:
            if not os.path.isdir(dir_path):
                return out
            for name in os.listdir(dir_path):
                fpath = os.path.join(dir_path, name)
                if not os.path.isfile(fpath):
                    continue
                ext = os.path.splitext(name)[1].lower()
                if ext in (".xlsx", ".xls"):
                    try:
                        xl = pd.ExcelFile(fpath)
                        for sheet in xl.sheet_names:
                            try:
                                df = pd.read_excel(fpath, sheet_name=sheet)
                            except Exception:
                                continue
                            sheet_kind = detect_sheet_kind(sheet)
                            labels: List[str] = []
                            for col in df.columns:
                                col_s = str(col).strip()
                                if col_s and not _is_year_header(col_s):
                                    low = col_s.lower()
                                    if low in LABEL_HEADER_CANDIDATES or "particular" in low or "description" in low or "account" in low or "item" in low or low == "text":
                                        col_vals = df[col].dropna().astype(str).head(200).tolist()
                                        for v in col_vals:
                                            v2 = _clean_text(v)
                                            if v2 and v2 not in labels:
                                                labels.append(v2)
                                        break
                            if labels:
                                dst = out.setdefault(sheet_kind, {})
                                for lab in labels[:200]:
                                    if lab not in dst:
                                        dst[lab] = [lab]
                    except Exception:
                        continue
                # PDFs skipped for dynamic mining
        except Exception:
            return out
        return out

    def map_with_llm_from_metadata(self, source_meta: Dict[str, Any], template_meta: Dict[str, Any]) -> Dict[str, Any]:
        prompt, pdf_mode = self.create_mapping_prompt_from_metadata(source_meta, template_meta)

        os.makedirs("debug", exist_ok=True)
        dbg_id = f"mapping_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{str(abs(hash(prompt)))[-6:]}"
        dbg_dir = os.path.join("debug", dbg_id)
        os.makedirs(dbg_dir, exist_ok=True)

        logger.info(f"[LLM] mapping start; debug={dbg_dir}")
        with open(os.path.join(dbg_dir, "prompt.txt"), "w", encoding="utf-8") as f:
            f.write(prompt)

        messages = [
            {"role": "system", "content": "You transform financial data to match a given template. Return only valid JSON."},
            {"role": "user", "content": prompt},
        ]
        temperature = 0.1 if pdf_mode else 0.2
        resp = self.openai_client.make_chat_completion(messages=messages, temperature=temperature, max_tokens=6000)
        content = resp.get("choices", [{}])[0].get("message", {}).get("content", "") or ""

        with open(os.path.join(dbg_dir, "raw_response.txt"), "w", encoding="utf-8") as f:
            f.write(content)

        if content.strip().startswith("```json"):
            content = content.strip()[7:]
        if content.strip().endswith("```"):
            content = content.strip()[:-3]

        with open(os.path.join(dbg_dir, "cleaned_response.json"), "w", encoding="utf-8") as f:
            f.write(content)

        data = json.loads(content)
        normalized = self.normalize_and_repair_mapping(data, template_meta)

        # Excel-only: deterministic fallback to fill gaps
        try:
            if not pdf_mode:
                fallback = self._build_rule_based_mapping(source_meta, template_meta)
                normalized = self._merge_mappings(normalized, fallback, template_meta)
        except Exception as e:
            logger.warning(f"Rule-based fallback mapping failed: {e}")

        with open(os.path.join(dbg_dir, "normalized_mapping.json"), "w", encoding="utf-8") as f:
            json.dump(normalized, f, ensure_ascii=False, indent=2)

        metrics = self.evaluate_mapping_accuracy(source_meta, template_meta, normalized)
        normalized["_debug"] = {"id": dbg_id, "dir": dbg_dir}
        normalized["_metrics"] = metrics
        return normalized

    # ----------------- Aggregations -----------------
    def _detect_year_columns_simple(self, headers: List[str]) -> List[str]:
        return [str(h) for h in headers if _is_year_header(h)]

    def compute_source_aggregates(self, file_path: str) -> Dict[str, Any]:
        excel = pd.ExcelFile(file_path)
        agg: Dict[str, Any] = {"sheets": {}}
        for sheet_name in excel.sheet_names:
            df = pd.read_excel(file_path, sheet_name=sheet_name)
            if df.empty:
                continue
            headers = [str(h) for h in df.columns]
            year_cols = self._detect_year_columns_simple(headers)
            sheet_info: Dict[str, Any] = {"year_columns": year_cols, "column_totals": {}, "by_particulars": []}
            for col in headers:
                try:
                    col_series = pd.to_numeric(df[col], errors="coerce")
                    s = float(col_series.sum(skipna=True))
                    if not pd.isna(s) and s != 0.0:
                        sheet_info["column_totals"][col] = s
                except Exception:
                    continue
            if "Particulars" in df.columns and year_cols:
                try:
                    numeric_df = df.copy()
                    for yc in year_cols:
                        numeric_df[yc] = pd.to_numeric(numeric_df[yc], errors="coerce")
                    grp = numeric_df.groupby("Particulars")[year_cols].sum(min_count=1).reset_index()
                    sheet_info["by_particulars"] = grp.where(pd.notnull(grp), None).to_dict("records")
                except Exception:
                    pass
            agg["sheets"][sheet_name] = sheet_info
        return agg

    # ----------------- Normalize & repair LLM mapping -----------------
    def normalize_and_repair_mapping(self, mapping: Dict[str, Any], template_meta: Dict[str, Any]) -> Dict[str, Any]:
        sheets_in = mapping.get("sheets") or {}
        out: Dict[str, List[Dict[str, Any]]] = {}
        tpl_sheets = template_meta.get("sheets") or {}

        for s_name, tmeta in tpl_sheets.items():
            rows_in = sheets_in.get(s_name) or []
            if not isinstance(rows_in, list):
                rows_in = []
            label_header: str = str(tmeta.get("label_header") or "Particulars")
            req_rows: List[str] = list(tmeta.get("required_rows") or [])
            year_headers: List[str] = [str(h) for h in (tmeta.get("year_headers") or [])]
            sheet_kind: str = tmeta.get("sheet_kind") or detect_sheet_kind(s_name)

            fixed_rows: List[Dict[str, Any]] = []
            for r in rows_in:
                if not isinstance(r, dict):
                    continue
                # figure label
                label = r.get(label_header) or r.get("Particulars") or r.get("Description") or r.get("label")
                if not label:
                    continue

                # Map the label to an exact required row using glossary + fuzzy
                mapped_label, conf, strategy = map_label_to_required(str(label), req_rows, sheet_kind)
                if not mapped_label:
                    continue

                fixed: Dict[str, Any] = {label_header: mapped_label}

                # Retarget any year-like keys to template headers
                tmp_years: Dict[str, float] = {}
                for k, v in r.items():
                    if k in (label_header, "Particulars", "Description", "label"):
                        continue
                    val = _num(v)
                    if val is None:
                        continue
                    # If the key is already an exact template header, keep it
                    if str(k) in year_headers:
                        tmp_years[str(k)] = val
                        continue
                    # If the key looks like a year-ish key, try to map
                    if _is_year_header(k) or re.search(r"(?i)(fy|as at|as of|year ended|period ended|ytd|quarter)", str(k)):
                        target = _match_to_template_year(str(k), year_headers)
                        if target:
                            tmp_years[target] = val

                # Fallback: if nothing matched and only one year in template, and exactly one numeric in row — place it.
                if not tmp_years and len(year_headers) == 1:
                    numerics = []
                    for kk, vv in r.items():
                        if kk in (label_header, "Particulars", "Description", "label"):
                            continue
                        nv = _num(vv)
                        if nv is not None:
                            numerics.append(nv)
                    if len(numerics) == 1:
                        tmp_years[year_headers[0]] = numerics[0]

                # Apply year values
                for yh, val in tmp_years.items():
                    fixed[yh] = val

                # keep if at least one year present
                if any((yh in fixed) for yh in year_headers):
                    fixed_rows.append(fixed)

            out[s_name] = fixed_rows
        return {"sheets": out}

    # ----------------- Deterministic Excel fallback -----------------
    def _guess_label_column_from_headers(self, headers: List[str]) -> Optional[str]:
        for h in headers:
            if not h:
                continue
            if _is_year_header(h):
                continue
            hl = str(h).strip().lower()
            if hl in LABEL_HEADER_CANDIDATES or "particular" in hl or "description" in hl or "account" in hl or "item" in hl:
                return h
        for h in headers:
            if h and not _is_year_header(h):
                return h
        return None

    def _build_rule_based_mapping(self, source_meta: Dict[str, Any], template_meta: Dict[str, Any]) -> Dict[str, Any]:
        """
        Read the normalized Excel and build a direct mapping using glossary+fuzzy without LLM.
        """
        normalized_path = source_meta.get("normalized_file_path") or source_meta.get("file_path") or ""
        if not (normalized_path and os.path.exists(normalized_path)):
            return {"sheets": {}}

        xl = pd.ExcelFile(normalized_path)
        # Load all DFs
        src_sheets_df: Dict[str, pd.DataFrame] = {}
        for sheet in xl.sheet_names:
            try:
                df = pd.read_excel(normalized_path, sheet_name=sheet)
                src_sheets_df[sheet] = df
            except Exception:
                continue

        out: Dict[str, List[Dict[str, Any]]] = {}
        for tpl_sheet, tmeta in (template_meta.get("sheets") or {}).items():
            tpl_kind = tmeta.get("sheet_kind") or detect_sheet_kind(tpl_sheet)
            label_header = str(tmeta.get("label_header") or "Particulars")
            req_rows: List[str] = list(tmeta.get("required_rows") or [])
            year_headers: List[str] = [str(h) for h in (tmeta.get("year_headers") or [])]

            # Pick best source sheet by kind/name proximity
            best_src_name = None
            best_src_score = -1
            for s_name in src_sheets_df.keys():
                k = detect_sheet_kind(s_name)
                score = 1 if k == tpl_kind and k != "Generic" else 0
                name_low = s_name.lower()
                if tpl_sheet.lower() in name_low:
                    score += 0.5
                if score > best_src_score:
                    best_src_score = score
                    best_src_name = s_name

            if not best_src_name:
                out[tpl_sheet] = []
                continue

            df = src_sheets_df[best_src_name]
            headers = [str(h) for h in df.columns]
            label_col = self._guess_label_column_from_headers(headers)
            if not label_col:
                out[tpl_sheet] = []
                continue

            # Detect year cols in this source sheet
            src_year_cols = [h for h in headers if _is_year_header(h)]

            rows_out: List[Dict[str, Any]] = []
            seen_labels = set()
            for _, row in df.iterrows():
                raw_label = row.get(label_col)
                if raw_label is None or str(raw_label).strip() == "":
                    continue
                label = _clean_text(str(raw_label))
                if not label or label in seen_labels:
                    continue
                seen_labels.add(label)

                mapped_label, conf, strat = map_label_to_required(label, req_rows, tpl_kind)
                if not mapped_label:
                    continue

                # Collect numeric values across year columns and retarget to template headers
                tmp_years: Dict[str, float] = {}
                for yc in src_year_cols:
                    val = _num(row.get(yc))
                    if val is None:
                        continue
                    target = _match_to_template_year(str(yc), year_headers)
                    if target:
                        tmp_years[target] = tmp_years.get(target, 0.0) + float(val)

                if not tmp_years and len(year_headers) == 1:
                    # Single-year template fallback: scan all numeric values in row
                    nums = []
                    for col_name, v in row.items():
                        if col_name == label_col:
                            continue
                        nv = _num(v)
                        if nv is not None:
                            nums.append(nv)
                    if len(nums) == 1:
                        tmp_years[year_headers[0]] = nums[0]

                if not tmp_years:
                    continue

                out_row: Dict[str, Any] = {label_header: mapped_label}
                out_row.update({yh: val for yh, val in tmp_years.items()})
                rows_out.append(out_row)

            out[tpl_sheet] = rows_out
        return {"sheets": out}

    def _merge_mappings(self, primary: Dict[str, Any], fallback: Dict[str, Any], template_meta: Dict[str, Any]) -> Dict[str, Any]:
        """
        Merge fallback rows into primary mapping for any missing labels or missing year cells.
        Primary wins on conflicts.
        """
        p_sheets = primary.get("sheets") or {}
        f_sheets = fallback.get("sheets") or {}
        out: Dict[str, List[Dict[str, Any]]] = {}

        for s_name, tmeta in (template_meta.get("sheets") or {}).items():
            label_header: str = str(tmeta.get("label_header") or "Particulars")
            year_headers: List[str] = [str(h) for h in (tmeta.get("year_headers") or [])]

            p_rows = p_sheets.get(s_name) or []
            f_rows = f_sheets.get(s_name) or []

            # Index primary by label
            p_map: Dict[str, Dict[str, Any]] = {}
            for r in p_rows:
                if isinstance(r, dict) and label_header in r:
                    p_map[str(r[label_header])] = dict(r)

            for fr in f_rows:
                if not isinstance(fr, dict) or label_header not in fr:
                    continue
                lbl = str(fr[label_header])
                if lbl not in p_map:
                    p_map[lbl] = dict(fr)
                else:
                    # Fill missing year values only
                    for yh in year_headers:
                        if yh not in p_map[lbl] and yh in fr:
                            p_map[lbl][yh] = fr[yh]

            out[s_name] = list(p_map.values())

        return {"sheets": out}

    # ----------------- Accuracy evaluation -----------------
    def evaluate_mapping_accuracy(self, source_meta: Dict[str, Any], template_meta: Dict[str, Any], mapping: Dict[str, Any]) -> Dict[str, Any]:
        tpl_sheets = (template_meta.get("sheets") or {})
        map_sheets = (mapping.get("sheets") or {})

        tpl_names = set(tpl_sheets.keys())
        map_names = set(map_sheets.keys())
        sheet_coverage = len(tpl_names & map_names) / max(1, len(tpl_names))

        per_sheet_row_fill = {}
        row_fill_rates: List[float] = []
        numeric_cells_total = 0
        numeric_cells_parsed = 0

        for s in tpl_names:
            tmeta = tpl_sheets.get(s, {})
            label_header = str(tmeta.get("label_header") or "Particulars")
            required_rows: List[str] = list(tmeta.get("required_rows") or [])
            year_headers: List[str] = [str(h) for h in (tmeta.get("year_headers") or [])]

            produced = map_sheets.get(s, [])
            produced_labels = set()
            parsed_cells = 0
            total_cells = 0
            for r in produced or []:
                if not isinstance(r, dict):
                    continue
                lbl = r.get(label_header)
                if lbl:
                    produced_labels.add(str(lbl))
                for y in year_headers:
                    if y in r:
                        total_cells += 1
                        v = r.get(y)
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            parsed_cells += 1

            matched_required = len(set(required_rows) & produced_labels) if required_rows else len(produced_labels)
            required_count = len(required_rows) if required_rows else max(1, len(produced_labels))
            row_fill = matched_required / max(1, required_count)
            per_sheet_row_fill[s] = round(row_fill, 4)
            row_fill_rates.append(row_fill)
            numeric_cells_total += total_cells
            numeric_cells_parsed += parsed_cells

        avg_row_fill = (sum(row_fill_rates) / len(row_fill_rates)) if row_fill_rates else 0.0
        numeric_parse_rate = (numeric_cells_parsed / numeric_cells_total) if numeric_cells_total else 1.0

        # Source aggregates (Excel only; PDFs likely lack structured aggregates)
        try:
            source_path = source_meta.get("file_path") or source_meta.get("normalized_file_path") or source_meta.get("original_file_path")
            src_agg = self.compute_source_aggregates(source_path) if source_path and os.path.exists(source_path) else {"sheets": {}}
        except Exception:
            src_agg = {"sheets": {}}

        src_totals_by_year: Dict[str, float] = {}
        for sh, info in (src_agg.get("sheets") or {}).items():
            for col, tot in (info.get("column_totals") or {}).items():
                if col and isinstance(tot, (int, float)) and YEAR_COL_RE.match(str(col)):
                    key = _canon_year_header(col)
                    src_totals_by_year[key] = src_totals_by_year.get(key, 0.0) + float(tot)

        map_totals_by_year: Dict[str, float] = {}
        for s, rows in (map_sheets or {}).items():
            tmeta = tpl_sheets.get(s, {})
            year_headers = [str(h) for h in (tmeta.get("year_headers") or [])]
            for r in rows or []:
                for y in year_headers:
                    v = r.get(y)
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        map_totals_by_year[y] = map_totals_by_year.get(y, 0.0) + float(v)

        overlap_years = set(src_totals_by_year.keys()) & set(map_totals_by_year.keys())
        ratios: List[float] = []
        for y in overlap_years:
            a = abs(src_totals_by_year.get(y, 0.0))
            b = abs(map_totals_by_year.get(y, 0.0))
            denom = max(a, b, 1.0)
            sim = 1.0 - (abs(a - b) / denom)
            ratios.append(sim)
        aggregates_consistency = sum(ratios) / len(ratios) if ratios else 0.5

        w_sheet = 0.2
        w_rows = 0.35
        w_numeric = 0.2
        w_agg = 0.25
        overall = (w_sheet * sheet_coverage + w_rows * avg_row_fill + w_numeric * numeric_parse_rate + w_agg * aggregates_consistency) * 100.0

        return {
            "score": round(overall, 2),
            "sheet_coverage": round(sheet_coverage, 4),
            "avg_required_row_fill": round(avg_row_fill, 4),
            "numeric_parse_rate": round(numeric_parse_rate, 4),
            "aggregates_consistency": round(aggregates_consistency, 4),
            "per_sheet": {
                s: {
                    "required_row_fill": per_sheet_row_fill.get(s, 0.0),
                    "produced_rows": len((map_sheets.get(s) or [])),
                }
                for s in (tpl_sheets.keys())
            },
        }

    # ----------------- Write mapped values back into provided template -----------------
    def write_output_from_mapping(self, template_path: str, mapping: Dict[str, Any], output_path: str) -> str:
        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        wb = openpyxl.load_workbook(template_path)
        tpl_meta = self.analyze_template_file(template_path)
        map_sheets = mapping.get("sheets", {})

        for sheet_name, rows in (map_sheets or {}).items():
            if sheet_name not in wb.sheetnames:
                continue
            ws: Worksheet = wb[sheet_name]
            s_meta = tpl_meta["sheets"].get(sheet_name, {})
            header_row: int = int(s_meta.get("header_row") or 1)
            row_positions: Dict[str, int] = s_meta.get("row_positions") or {}

            # detect year columns on the live sheet
            header_texts = [ws.cell(row=header_row, column=c).value for c in range(1, ws.max_column + 1)]
            header_texts = [_clean_text(h) if isinstance(h, str) else (str(h) if h is not None else "") for h in header_texts]
            year_idx_map: Dict[str, int] = {}
            for c, h in enumerate(header_texts, start=1):
                if _is_year_header(h):
                    year_idx_map[_canon_year_header(h)] = c

            for r in rows or []:
                # label value already mapped to template exact label
                label_val = None
                for k, v in r.items():
                    if not _is_year_header(k):
                        label_val = v if isinstance(v, str) else r.get("Particulars") or r.get("Description")
                        break
                if not label_val:
                    continue
                row_idx = row_positions.get(str(label_val))
                if not row_idx:
                    continue
                for yh, col_idx in year_idx_map.items():
                    if yh in r:
                        val = r.get(yh)
                        if isinstance(val, (int, float)) and not isinstance(val, bool):
                            ws.cell(row=row_idx, column=col_idx, value=float(val))

        wb.save(output_path)
        return output_path

    # ----------------- Legacy one-shot -----------------
    def process_uploaded_file(self, normalized_source_path: str) -> str:
        source_meta = self.extract_source_metadata(normalized_source_path)
        template_meta = self.analyze_template_file(self.template_path)
        mapping = self.map_with_llm_from_metadata(source_meta, template_meta)
        out_name = f"mapped_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        out_path = os.path.join("document", out_name)
        self.write_output_from_mapping(self.template_path, mapping, out_path)
        return out_path