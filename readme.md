# Excel Template Filler (OpenAI Code Interpreter)

Minimal Flask app that accepts a source Excel and a template Excel, sends both to OpenAI with Code Interpreter, and returns a filled workbook (Balance Sheet, P&L, Cash Flow) preserving template formulas.

## Endpoint

- POST `/api/fill-template`
  - form-data:
    - `source`: .xlsx or .xls
    - `template`: .xlsx or .xls
    - `output_name` (optional)
  - response: JSON with `download_url` pointing to the generated file.

The root `/` serves a tiny web UI for manual upload/testing.

## Setup

Create `.env` with:

```
OPENAI_PROVIDER=openai
OPENAI_API_KEY=sk-...
OPENAI_MODEL=gpt-4o-mini
```

Install deps and run:

```bash
pip install -r requirement.txt
python -m flask --app app run --port 5001 --debug
```

Open http://localhost:5001 and use the form.

## Notes

- Requires OpenAI Responses API with Code Interpreter capability on the chosen model.
- Azure OpenAI is not supported for this flow.