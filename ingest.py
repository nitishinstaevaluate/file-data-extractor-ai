import os
from typing import Any, Dict, List, Tuple

import pandas as pd


def _read_excel_tables(path: str, max_rows: int = 60) -> Dict[str, List[Dict[str, Any]]]:
    out: Dict[str, List[Dict[str, Any]]] = {}
    try:
        xl = pd.ExcelFile(path)
    except Exception:
        return out
    for sheet in xl.sheet_names:
        try:
            df = pd.read_excel(path, sheet_name=sheet)
            if not isinstance(df, pd.DataFrame):
                continue
            df = df.dropna(how="all")
            sample = df.head(max_rows)
            out[f"{os.path.basename(path)}::{sheet}"] = sample.fillna("").astype(object).to_dict(orient="records")
        except Exception:
            continue
    return out


def _read_csv_tables(path: str, max_rows: int = 60) -> Dict[str, List[Dict[str, Any]]]:
    out: Dict[str, List[Dict[str, Any]]] = {}
    try:
        df = pd.read_csv(path)
        if isinstance(df, pd.DataFrame):
            df = df.dropna(how="all")
            sample = df.head(max_rows)
            out[os.path.basename(path)] = sample.fillna("").astype(object).to_dict(orient="records")
    except Exception:
        pass
    return out


def _read_pdf_tables_and_text(path: str, max_rows_per_table: int = 40, max_text_chars: int = 12000) -> Tuple[Dict[str, List[Dict[str, Any]]], str]:
    tables: Dict[str, List[Dict[str, Any]]] = {}
    text_chunks: List[str] = []
    try:
        import pdfplumber
    except Exception:
        # pdfplumber not installed; skip
        return tables, ""

    try:
        with pdfplumber.open(path) as pdf:
            for i, page in enumerate(pdf.pages, start=1):
                # Extract tables
                try:
                    page_tables = page.extract_tables() or []
                except Exception:
                    page_tables = []
                for t_idx, table in enumerate(page_tables, start=1):
                    if not table or len(table) < 2:
                        continue
                    headers = table[0]
                    rows = table[1:]
                    # normalize row length to headers
                    norm_rows = []
                    for row in rows[:max_rows_per_table]:
                        if len(row) < len(headers):
                            row = row + [None] * (len(headers) - len(row))
                        norm_rows.append({str(headers[j] or f"col{j}"): (row[j] if j < len(row) else None) for j in range(len(headers))})
                    key = f"{os.path.basename(path)}::p{i}::t{t_idx}"
                    tables[key] = norm_rows
                # Extract text
                try:
                    txt = page.extract_text() or ""
                    if txt:
                        text_chunks.append(txt)
                except Exception:
                    pass
        text = "\n\n".join(text_chunks)
        if len(text) > max_text_chars:
            text = text[:max_text_chars] + "\n... (truncated)"
        return tables, text
    except Exception:
        return tables, ""


def _read_txt_text(path: str, max_text_chars: int = 12000) -> str:
    try:
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            data = f.read()
            if len(data) > max_text_chars:
                data = data[:max_text_chars] + "\n... (truncated)"
            return data
    except Exception:
        return ""


def extract_any_sources(paths: List[str], max_rows_per_table: int = 60, max_text_chars: int = 12000) -> Dict[str, Any]:
    """
    Read a collection of heterogeneous files and return a normalized representation:
    {
      "tables": { name: [ {col: val, ...}, ... ], ... },
      "texts": { name: "text excerpt", ... }
    }
    """
    tables: Dict[str, List[Dict[str, Any]]] = {}
    texts: Dict[str, str] = {}
    for p in paths:
        ext = os.path.splitext(p)[1].lower()
        if ext in (".xlsx", ".xlsm", ".xls"):
            tables.update(_read_excel_tables(p, max_rows=max_rows_per_table))
        elif ext == ".csv":
            tables.update(_read_csv_tables(p, max_rows=max_rows_per_table))
        elif ext == ".pdf":
            t, txt = _read_pdf_tables_and_text(p, max_rows_per_table=max_rows_per_table, max_text_chars=max_text_chars)
            tables.update(t)
            if txt:
                texts[os.path.basename(p)] = txt
        elif ext in (".txt", ".md", ".rtf"):
            txt = _read_txt_text(p, max_text_chars=max_text_chars)
            if txt:
                texts[os.path.basename(p)] = txt
        else:
            # Fallback: try CSV read, else treat as text
            added = False
            try:
                t = _read_csv_tables(p, max_rows=max_rows_per_table)
                if t:
                    tables.update(t)
                    added = True
            except Exception:
                pass
            if not added:
                txt = _read_txt_text(p, max_text_chars=max_text_chars)
                if txt:
                    texts[os.path.basename(p)] = txt
    return {"tables": tables, "texts": texts}
