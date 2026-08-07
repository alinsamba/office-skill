# Office Suite Skills

A bundle of five skills covering the file types most office/document work touches. Each skill is self-contained (`SKILL.md` + any `scripts/`, reference docs, and its own `LICENSE.txt`) and can be dropped independently into a skills directory — installing all five just means you never have to think about which one applies before starting a task with mixed file types.

| Folder | Covers | Deliverable stays as |
|---|---|---|
| `docx/` | Word documents & templates — reports, letters, contracts, letterheads, tracked changes, comments, fillable forms | `.docx` / `.dotx` |
| `pdf/` | Merge/split/rotate, text & table extraction, OCR, watermarks, encryption, form filling | `.pdf` |
| `pptx/` | Slide decks & templates — creation, editing, speaker notes, charts, design QA | `.pptx` / `.potx` |
| `xlsx/` | Spreadsheets & financial models — formulas, formatting, charts, multi-tab workbooks | `.xlsx` / `.xlsm` / `.xltx` |
| `csv/` | Plain delimited data — cleaning, merging, validating, reshaping, format conversion | `.csv` / `.tsv` / JSON / Parquet |

## Routing: which skill for this task?

Route by **what the deliverable is**, not by what file happens to be lying around:

- User wants a **polished, readable document** (headings, letterhead, prose) → `docx`
- User wants a **fixed-layout, printable, or portable** file, or is manipulating an existing PDF → `pdf`
- User wants **slides** → `pptx`
- User wants a **formatted spreadsheet** — formulas, multiple tabs, charts, colored cells, a financial model → `xlsx`
- User wants **just the data** — cleaned, merged, filtered, validated, or converted between flat formats, with no formatting/formula requirement → `csv`
- User hands you a `.csv` but wants a **formatted, chartable workbook out** → start in `csv` for cleaning if the source is messy, then finish in `xlsx` for formulas/formatting — the `xlsx` skill's pandas section reads CSV natively, so a clean file can skip `csv` entirely.
- User hands you a `.pdf` of a table and wants a `.xlsx` → `pdf` skill's `pdfplumber` table extraction, then `xlsx` for final formatting.
- User wants text pulled out of a `.docx`/`.pptx` to paste elsewhere → the relevant skill's **Read** row (`pandoc`, `markitdown`) — don't reach for creation tooling just to read.

When a task spans two file types (e.g. "pull the table from this PDF into a formatted Excel report", "turn this spreadsheet into a slide deck"), read both relevant `SKILL.md` files before writing any code — the handoff point (e.g. "recalculate before treating xlsx values as final") is usually spelled out in the receiving skill's requirements section, not the source one.

## Shared conventions across all five

- **Never `pip install`/`npm install` before trying the import/require** — every skill's core library (`docx`, `pptxgenjs`, `openpyxl`, `pypdf`/`pdfplumber`, `pandas`) is preinstalled. Only install if the import actually fails, and then only the missing package.
- **Verify by rendering, not by reading your own code.** Every format that produces a visual document (`docx`, `pptx`, `pdf`, and `xlsx` when charts are involved) gets converted to PDF/images via `scripts/office/soffice.py` and inspected — visually, fresh, as if seeing it for the first time — before it's called done.
- **Validate before delivering.** `docx`, `pptx`, and `xlsx` each have a `scripts/office/validate.py` (schema/relationship/content-type checks) or equivalent (`recalc.py` for formula errors in `xlsx`) — run it and fix what it names rather than shipping on a "looks right in the code" assumption.
- **State assumptions where the reader will see them**, not just in your own reasoning — a cell comment, a document footnote, a data-cleaning report of dropped/changed rows. Silent transformations are the most common source of user-visible surprises across every format here.
- **Match an existing file's conventions when editing it.** Don't impose a fresh style, font, or structure on a document/sheet/deck the user already has a system for — find their pattern (a style, a color-coding convention, a template) and follow it.

## Dependencies (union of all five)

- **Node (npm, preinstalled):** `docx`, `pptxgenjs`
- **Python (pip, preinstalled):** `pandas`, `openpyxl`, `markitdown`, `pypdf`, `pdfplumber`, `reportlab`, `Pillow`, `defusedxml`, `lxml`
- **Python (pip, install-if-needed):** `csvkit`, `pyarrow`, `duckdb`, `pytesseract` + `pdf2image` (OCR)
- **System:** LibreOffice (`soffice`, always via each skill's `scripts/office/soffice.py` wrapper — a bare `soffice` call hangs in this sandbox), `pdftoppm`/`pdftotext`/`pdfimages` (Poppler), `qpdf`, `xmllint`

## Layout

```
office-suite/
├── README.md          (this file)
├── docx/   SKILL.md + scripts/ + LICENSE.txt
├── pdf/    SKILL.md + REFERENCE.md + FORMS.md + scripts/ + LICENSE.txt
├── pptx/   SKILL.md + scripts/ + LICENSE.txt
├── xlsx/   SKILL.md + scripts/ + LICENSE.txt
└── csv/    SKILL.md + LICENSE.txt
```
