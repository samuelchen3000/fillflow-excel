# FillFlow Excel Plugin

Pipeline for detecting and mapping fillable fields in Excel forms, producing FillFlow-compatible JSON payloads.

## Overview

FillFlow automates web-based form filling. This plugin extends that capability to Excel-based forms (`.xlsx`) by:

1. **Structural extraction** — Reads cell values, styles, merges, borders, and data validation via openpyxl
2. **Cell classification** — Classifies each cell as `label`, `section_header`, `fillable_field`, `likely_fillable`, `prefilled_data`, `merged_secondary`, or `empty`
3. **Field mapping** — Resolves each fillable cell to its nearest label (left neighbor, walking through merged cells, then top neighbor)
4. **Tracker detection** — Identifies repeating row sections (education, certifications) with header-based column labels and row indexing
5. **FillFlow payload generation** — Outputs a JSON payload matching the web form field schema with type inference, name slugification, and required-field heuristics

## Pipeline Architecture

```
Excel File (.xlsx)
    │
    ▼
┌──────────────────────┐
│  openpyxl extraction  │  values, styles, merges, borders, validation
└──────────┬───────────┘
           ▼
┌──────────────────────┐
│  Cell classification  │  label / fillable / section_header / etc.
└──────────┬───────────┘
           ▼
┌──────────────────────┐
│  Field mapping        │  label → cell address resolution
└──────────┬───────────┘
           ▼
┌──────────────────────┐
│  Payload generation   │  FillFlow-compatible JSON
└──────────────────────┘
```

## Quick Start

```bash
pip install openpyxl

# Generate FillFlow payload
python excel_markdown_pipeline.py examples/employee_info_form.xlsx

# Markdown encoding only
python excel_markdown_pipeline.py my_form.xlsx "Sheet1" markdown

# FillFlow payload only
python excel_markdown_pipeline.py my_form.xlsx "Sheet1" payload
```

## Python API

```python
from excel_markdown_pipeline import ExcelToMarkdownEncoder

encoder = ExcelToMarkdownEncoder("my_form.xlsx")
sheet = "Sheet1"

# SpreadsheetLLM-style markdown (for LLM inference layer)
print(encoder.to_markdown(sheet))

# FillFlow JSON payload
payload = encoder.to_fillflow_payload(sheet)

# Raw field map
field_map = encoder.get_field_map(sheet)

# All detected fillable cells with metadata
fillable = encoder.get_fillable_fields(sheet)
```

## Output Schema

The `to_fillflow_payload()` output matches the FillFlow web form schema:

```json
{
  "filepath": "form.xlsx",
  "title": "Employee Information Form",
  "context": "Employee Information Form with sections: ...",
  "fields": [
    {
      "selector": "B4",
      "label": "First Name",
      "type": "text",
      "name": "first_name",
      "required": true,
      "section": "PERSONAL INFORMATION"
    },
    {
      "selector": "A24",
      "label": "Degree",
      "type": "text",
      "name": "degree_0",
      "required": false,
      "group": "EDUCATION",
      "row_index": 0
    }
  ],
  "max_retries": 2,
  "relevant_files": null
}
```

### Field type inference

| Label pattern | Inferred type |
|---|---|
| date, dob, birthday, start date, expiration | `date` |
| email, e-mail | `email` |
| phone, tel, fax, mobile | `tel` |
| salary, wage, amount, price, cost | `number` |
| address, street, description, notes | `textarea` |
| Cells with data validation dropdowns | `select` |
| Everything else | `text` |

### Excel-specific extensions

- **`selector`** — Cell address (e.g. `B4`) instead of CSS selector
- **`group`** — Section name for tracker-style repeating rows
- **`row_index`** — Zero-indexed row within a tracker group
- **`section`** — Parent section for non-grouped fields

## Examples

See `examples/` for:
- `employee_info_form.xlsx` — Sample multi-section form with personal info, address, employment, education (tracker), certifications (tracker), and signature
- `fillflow_payload.json` — Generated payload (56 fields, 100% label coverage)
- `form_markdown_encoding.md` — SpreadsheetLLM-style markdown encoding

## Customization

### Adding input fill colors

Forms use different background colors for input cells. Register new ones:

```python
ExcelToMarkdownEncoder.INPUT_FILL_COLORS.add("00D9E2F3")
```

### Adding required field patterns

```python
import re
ExcelToMarkdownEncoder.REQUIRED_PATTERNS = re.compile(
    r"first.?name|last.?name|email|start.?date|ssn|employee.?id",
    re.I,
)
```

## Dependencies

- Python 3.8+
- openpyxl
