# Excel Mapper: End-to-End Algorithm, Implementation & Code Guide

## Table of Contents

1. [Project Purpose](#project-purpose)
2. [Overall Approach](#overall-approach)
3. [User Workflow: How it Works](#user-workflow-how-it-works)
4. [Detailed Pipeline Steps](#detailed-pipeline-steps)
    - [1. Template Analysis](#1-template-analysis)
    - [2. Source Data Normalization](#2-source-data-normalization)
    - [3. LLM Mapping](#3-llm-mapping)
    - [4. Post-processing & Row Glossary](#4-post-processing--row-glossary)
    - [5. Writeback to Template](#5-writeback-to-template)
    - [6. Scoring and Metrics](#6-scoring-and-metrics)
5. [Key Files & Their Roles](#key-files--their-roles)
6. [How the Scores Are Computed](#how-the-scores-are-computed)
7. [Typical Issues & How to Improve Accuracy](#typical-issues--how-to-improve-accuracy)
8. [Extending for Your Own Requirements](#extending-for-your-own-requirements)
9. [Glossary](#glossary)
10. [Detailed Code Walkthrough](#detailed-code-walkthrough)

---

## Project Purpose

This system is designed to automatically map financial data from a user's arbitrary Excel file (the "source") into any user-supplied Excel template (the "template"), regardless of their row and column structure or naming conventions, using LLMs and a domain-specific label glossary.

---

## Overall Approach

- **Template-agnostic:** No assumptions about row/column order, counts, or labels.
- **AI-powered mapping:** Uses OpenAI/Azure LLMs to understand and align financial line items, even when names differ.
- **Row glossary & fuzzy logic:** Maps synonyms and similar labels for robust matching.
- **Auto accuracy scoring:** Computes how well the mapping covered the template, with numeric and aggregate sanity checks.
- **Full trace/debug:** Every mapping is logged for research and improvement.

---

## User Workflow: How it Works

1. **Upload Source:** User uploads their raw Excel file (e.g., downloaded from Tally, ERP, etc.).
2. **Upload Template:** User uploads the Excel template that defines the desired output format.
3. **Run Mapping:** The system analyzes both, uses the LLM to map, writes the mapped output into a copy of the template, and returns the file and accuracy metrics.
4. **Review Results:** User downloads the mapped file, checks metrics, and can tune the glossary or workflow for improved results.

---

## Detailed Pipeline Steps

### 1. Template Analysis

- **Goal:** Learn the structure of the uploaded template.
- **How:** The system examines each worksheet in the template Excel:
    - Detects the header row (where column names like "Particulars", "Description", and year columns appear).
    - Identifies which column is the label column and which are year columns.
    - Collects all required row labels (line-items that need to be filled).
- **Output:** A JSON schema for each sheet:  
  ```json
  {
    "sheet_name": {
      "label_header": "Particulars",
      "required_rows": ["Share Capital", "Other Equity", ...],
      "year_headers": ["2023-24", "2024-25", ...]
    }
  }
  ```

### 2. Source Data Normalization

- **Goal:** Clean and standardize the raw input Excel data for robust AI understanding.
- **How:** For each worksheet:
    - Standardizes sheet names (e.g., "Balance Sheet" → "BS").
    - Cleans up column headers (removes extra punctuation, normalizes cases, etc.).
    - Normalizes year columns (e.g., "2022–23", "2022/23" → "2022-2023").
    - Converts all number columns (removes commas, parses negatives, handles Indian number system and parentheses).
- **Output:** A structured summary (metadata + samples) for each sheet.

### 3. LLM Mapping

- **Goal:** Use an LLM to align the source data to the template structure.
- **How:** The system sends the template schema, source metadata, and a detailed prompt (including the row glossary) to the LLM:
    - The prompt instructs the LLM to fill only the required rows/years for each template sheet, using synonyms as needed.
    - The LLM responds with a JSON mapping, e.g.:
      ```json
      {
        "sheets": {
          "BS": [
            {"Particulars": "Share Capital", "2024-25": 1230000, "2023-24": 1120000},
            ...
          ]
        }
      }
      ```

### 4. Post-processing & Row Glossary

- **Goal:** Ensure that each mapped row label matches the template exactly, using domain knowledge.
- **How:**
    - Each LLM-produced row is matched to a required template row using:
        1. **Exact match** after normalization.
        2. **Row glossary:** Maps common synonyms (e.g., "Reserves & Surplus" → "Other equity").
        3. **Fuzzy matching:** Uses string similarity for near-matches.
    - Rows that cannot be confidently mapped are dropped.
- **Output:** Cleaned mapping, ready for writing into the template.

### 5. Writeback to Template

- **Goal:** Write the mapped numbers into the precise cells of the template for each mapped row/year.
- **How:** For each mapped row:
    - Find the row index for the label in the template.
    - Find the column index for each year header.
    - Write the number into the correct cell.
- **Output:** A new Excel file, identical in format to the template, but with mapped values filled in.

### 6. Scoring and Metrics

After mapping, the system computes several metrics:

- **sheet_coverage:** Fraction of template sheets that were mapped.
- **avg_required_row_fill:** Average fraction of required rows (per sheet) that were filled with data.
- **numeric_parse_rate:** Fraction of mapped cells that are proper numbers.
- **aggregates_consistency:** How closely the totals by year in the mapped output match totals in the input.
- **per_sheet:** For each sheet, shows produced rows and required row fill %.
- **score:** Weighted sum of all metrics (0–100), summarizing mapping quality.

---

## Key Files & Their Roles

| File                | Role                                                                                         |
|---------------------|---------------------------------------------------------------------------------------------|
| `app.py`            | Flask API server, endpoints for upload, mapping, download                                   |
| `excel_processor.py`| Core class for analyzing templates, normalizing sources, mapping via LLM, scoring, writeback|
| `row_glossary.py`   | Maps synonyms/fuzzy matches between source and template row labels                          |
| `data_normalizer.py`| (Optional) Additional cleaning/standardization code                                         |
| `api_client.py`     | Handles OpenAI/Azure/Anthropic API calls                                                    |
| `metadata_cache.py` | Caches intermediate artifacts (source/template metadata, mapping results, etc.)             |
| `templates/`        | Holds Flask HTML templates for the web UI                                                   |
| `document/`         | Holds uploaded templates and generated mapped files                                         |
| `uploads/`          | Holds uploaded source files and normalized versions                                         |
| `debug/`            | Stores mapping prompts, LLM responses, and diagnostics for review                          |

---

## How the Scores Are Computed

### 1. **sheet_coverage**
- **How:** The system compares the set of sheets in the template with those that have mapping results.
- **Result:** If all template sheets are mapped, score is 1.0; if only half, 0.5, etc.

### 2. **avg_required_row_fill**
- **How:** For each sheet, it counts the number of required rows (from the template) that have at least one mapped value and divides by total required rows.
- **Result:** High value = most template line-items were filled.

### 3. **numeric_parse_rate**
- **How:** Counts all mapped cells that should be numbers and checks if they are indeed numbers, not empty or strings.
- **Result:** Measures correctness of number parsing and LLM output.

### 4. **aggregates_consistency**
- **How:** For each year column, sums up all values in the mapped output and compares against the sum for that year in the input (normalized).
- **Result:** 1.0 means mapped and input totals match; less means they differ.

### 5. **score**
- **How:** A weighted sum of above metrics, e.g.:
  ```
  score = (0.2 * sheet_coverage + 0.35 * avg_required_row_fill + 
           0.2 * numeric_parse_rate + 0.25 * aggregates_consistency) * 100
  ```
- **Result:** 0–100 summarizing overall mapping quality.

---

## Typical Issues & How to Improve Accuracy

- **Low required_row_fill:** Expand the row glossary for your use-case; add more synonyms for template row names.
- **Low aggregates_consistency:** Check if input data is missing rows or totals, or if the LLM is misinterpreting line items.
- **Cash Flow not filled:** If your source lacks a matching sheet, nothing will be mapped.
- **Debug output:** Always check the `debug/` directory for the mapping prompt and LLM response to see what was attempted and matched.

---

## Extending for Your Own Requirements

1. **Add more synonyms in `row_glossary.py`** for your domain or template.
2. **Modify the scoring weights** in `excel_processor.py` for your use-case.
3. **Add more cleaning/normalization logic** in `data_normalizer.py` if your input files are especially dirty.
4. **Integrate with other AI providers** by extending `api_client.py`.

---

## Glossary

- **Template:** The Excel file that defines the desired output format.
- **Source:** The raw Excel file provided by the user.
- **Row Glossary:** A mapping of domain synonyms to canonical template row labels.
- **Normalized Source:** Cleaned and standardized representation of the source Excel data.
- **Mapping:** The process of aligning source data to the template structure.
- **Required Row:** A line-item present in the template that must be filled.
- **Metrics:** Quantitative scores summarizing mapping quality.

---

## Detailed Code Walkthrough

### `excel_processor.py`

#### **Template Analysis**
```python
def analyze_template_file(self, template_path: str) -> Dict[str, Any]:
    # Reads the Excel file using openpyxl.
    # For each sheet:
    #   - Detects the header row by looking for label/year columns.
    #   - Identifies the label column (e.g., "Particulars").
    #   - Identifies year columns (columns labeled as years).
    #   - Gathers a list of all required row labels (i.e., all non-empty rows below the header).
    #   - Collects the row index for each required row, so values can be written back exactly.
    # Returns a dict with all this metadata for each template sheet.
```
- **Why:** Allows the system to work with any template, regardless of layout.

#### **Source Data Normalization**
```python
def extract_source_metadata(self, file_path: str) -> Dict[str, Any]:
    # Reads the user's source Excel file using pandas.
    # For each sheet:
    #   - Extracts column headers, data types, and a sample of rows.
    #   - Cleans up headers (e.g., standardizes "Sr No.", "Particulars", etc.).
    #   - Standardizes year columns and normalizes numbers.
    # Returns a dict summarizing the structure and data of the input file.
```
- **Why:** Ensures all data is in a format the LLM can understand and map.

#### **LLM Mapping**
```python
def create_mapping_prompt_from_metadata(self, source_meta, template_meta):
    # Constructs a detailed prompt for the LLM:
    #   - Describes the template schema (which rows/columns to fill).
    #   - Includes a glossary of synonyms for row labels.
    #   - Provides source data metadata and sample rows.
    #   - Instructs the LLM to only output valid JSON using the template's structure.
    # Returns the prompt string.
```
- **Why:** Ensures the LLM knows exactly what is required and how to structure its output.

#### **Post-processing & Row Glossary**
```python
def normalize_and_repair_mapping(self, mapping, template_meta):
    # For each mapped row from the LLM:
    #   - Attempts to match the row label to the required template row using:
    #       1. Exact normalized match.
    #       2. Row glossary lookup (domain synonyms).
    #       3. Fuzzy string matching.
    #   - Discards rows that can't be confidently matched.
    #   - Coerces all mapped year values to numbers.
    # Returns a cleaned mapping ready for writeback.
```
- **Why:** Maximizes accuracy even when LLM output is imperfect.

#### **Writeback to Template**
```python
def write_output_from_mapping(self, template_path, mapping, output_path):
    # Opens the uploaded template in openpyxl.
    # For each mapped row/year:
    #   - Finds the correct row and column index in the template.
    #   - Writes the value into the corresponding cell, preserving styles.
    # Saves the result as a new Excel file.
```
- **Why:** Ensures the final output matches the user's desired format.

#### **Scoring**
```python
def evaluate_mapping_accuracy(self, source_meta, template_meta, mapping):
    # Computes metrics for the mapping:
    #   - sheet_coverage: Fraction of template sheets filled.
    #   - avg_required_row_fill: Average % of required rows filled.
    #   - numeric_parse_rate: % of mapped cells that are valid numbers.
    #   - aggregates_consistency: How closely mapped year totals match input totals.
    #   - score: Weighted sum of the above.
    # Returns a metrics dict.
```
- **Why:** Gives the user clear feedback on mapping quality and areas for improvement.

---

### `row_glossary.py`

- **Contains canonical mappings and synonyms** for all domain (financial/accounting) line-items, grouped by sheet type (e.g., "BS", "P&L").
- **normalize_label:** Cleans and standardizes labels for robust matching.
- **map_label_to_required:** Given a candidate label and required rows, attempts exact/glossary/fuzzy matching and reports the confidence and strategy used.

---

### `api_client.py`

- **Handles communication with OpenAI/Azure/Anthropic APIs**.
- Abstracts away API differences so the rest of the code can always call `make_chat_completion`.

---

### `metadata_cache.py`

- **Implements a simple file-based cache** for storing source/template metadata and mapping results.
- Useful for debugging, reproducibility, and speeding up repeated experiments.

---

### `app.py`

- **Implements the Flask API.**
    - `/api/upload/source`: Normalizes and extracts metadata from uploaded source files.
    - `/api/upload/template`: Analyzes uploaded templates for structure.
    - `/api/map`: Runs the mapping and returns the mapped file and metrics.
    - `/api/download/`: Allows users to download mapped files.

---