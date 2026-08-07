---
name: csv
description: "Use this skill for any task centered on plain delimited text data — .csv, .tsv, or pipe/semicolon-delimited files — where the deliverable is the data itself (cleaned, merged, filtered, reshaped, validated, or converted), not a formatted spreadsheet. Triggers include: 'clean this csv', 'merge these two csvs', 'dedupe rows', 'convert csv to json/parquet', 'what's wrong with this data file', 'validate this export', or any mention of a .csv/.tsv path. If the user wants cell colors, formulas, charts, or multiple tabs, or explicitly asks for an .xlsx, use the xlsx skill instead — that skill's pandas section also covers CSV I/O. Use this skill when the file stays a CSV/TSV (or becomes JSON/Parquet/another flat format) throughout."
license: Proprietary. LICENSE.txt has complete terms
---

# CSV / TSV processing

Delimited text has no schema, no types, and no formatting — most CSV bugs are encoding, delimiter, or quoting mismatches invisible until you load the file. Diagnose before transforming.

| Task | Approach |
|---|---|
| **Inspect** structure before touching data | `csvkit` (`csvstat`, `csvlook`) or a quick `pandas` load with `nrows=5` |
| **Clean / transform / merge** | `pandas` |
| **Very large files** (doesn't fit in memory) | `pandas` with `chunksize=`, or `csvkit`/`awk`/`duckdb` streaming |
| **Validate against a schema** | `pandas` + explicit `dtype`/`assert`, or `pandera` if installed |
| **Convert to JSON/Parquet/Excel** | `pandas` `to_json` / `to_parquet` / `to_excel` (Excel output → hand off to the `xlsx` skill's requirements) |

> `pandas` is preinstalled. `csvkit` and `pyarrow` (needed for Parquet) may not be — `pip install csvkit pyarrow --break-system-packages` only if an import/command fails.

## Diagnose before you load

Guessing the delimiter, encoding, or header row wrong silently produces a "successful" load with garbage columns. Check first:

```bash
file data.csv                       # encoding hint (ASCII/UTF-8/ISO-8859 …)
head -5 data.csv                    # eyeball delimiter, quoting, header row
python -c "import csv; print(csv.Sniffer().sniff(open('data.csv').read(4096)).delimiter)"
wc -l data.csv                      # row count sanity check vs what pandas reports
```

- **BOM:** a file starting with `\xef\xbb\xbf` (UTF-8 BOM, common from Excel exports) needs `encoding="utf-8-sig"` or the first column header comes back mangled (`ï»¿Name` instead of `Name`).
- **Non-UTF-8 exports** (Windows/Excel origin) are often `latin-1`/`cp1252` — a `UnicodeDecodeError` on `utf-8` is the tell; retry with `encoding="latin-1"` and verify accented characters look right, don't just silently swallow the error.
- **Delimiter isn't always a comma** — European exports commonly use `;` (because `,` is the decimal separator), and `.tsv` uses tabs. Pass `sep=None, engine="python"` to let pandas sniff it, or check with the Sniffer snippet above.
- **Ragged rows** (wrong field count) throw `ParserError: Error tokenizing data`. Don't blindly pass `on_bad_lines="skip"` — first open the named bad line and understand *why* (unescaped delimiter inside a field, truncated export, stray newline) so you're not silently dropping good rows.

## Loading correctly

```python
import pandas as pd

df = pd.read_csv(
    "data.csv",
    encoding="utf-8-sig",      # handles BOM harmlessly even if absent
    dtype=str,                 # read everything as string first — see below
    keep_default_na=False,     # don't silently turn "NA", "N/A", "None" into NaN
    na_values=[""],            # define exactly what counts as missing
)
```

- **`dtype=str` on first read, then cast deliberately.** Pandas' automatic type inference silently mangles common cases: a ZIP code `"02134"` becomes `2134`, a phone number becomes scientific notation, an ID column with one blank cell becomes `float64` (`1.0` instead of `1`). Read everything as string, inspect, then `pd.to_numeric`/`pd.to_datetime` column-by-column with `errors="raise"` so a bad value surfaces instead of silently becoming `NaN`.
- **`keep_default_na=False` + explicit `na_values`** — pandas' default NA list (`"NA"`, `"N/A"`, `"NULL"`, `"None"`, `"n/a"`, `"-"`, …) is often wrong for real-world data: a country-code column with a legitimate value `"NA"` (Namibia) gets silently nulled otherwise.
- **Leading zeros, mixed-type columns, and thousands separators** (`"1,234"`) all need explicit handling — `thousands=","` on read, or strip and cast after.

## Cleaning operations

```python
# Dedupe — decide and state which columns define a "duplicate" and which row of a dup group survives
df = df.drop_duplicates(subset=["email"], keep="first")

# Trim whitespace and normalize case for join/dedupe keys specifically — don't blanket-strip every column
# without checking whether any field's whitespace or case is meaningful (free-text notes, codes).
df["email"] = df["email"].str.strip().str.lower()

# Standardize inconsistent categorical values (typos, casing, abbreviations) — inspect first
df["state"].value_counts()   # surfaces "NY" vs "New York" vs "ny" before you decide the mapping
df["state"] = df["state"].replace({"New York": "NY", "ny": "NY"})

# Report what changed — never clean silently
print(f"Dropped {before - len(df)} duplicate rows on 'email'")
```

**Always report row counts before/after any filter, dedupe, or drop** — a silent 40% row loss from a bad join or overly aggressive filter is the most common way cleaned data goes wrong unnoticed.

## Merging / joining multiple CSVs

```python
# Stacking same-schema files (e.g. monthly exports)
import glob
dfs = [pd.read_csv(f, dtype=str) for f in glob.glob("exports/*.csv")]
combined = pd.concat(dfs, ignore_index=True)
assert set().union(*[set(d.columns) for d in dfs]) == set(dfs[0].columns), "schema mismatch across files"

# Joining on a key — check cardinality first or you'll silently fan-out rows
print(df1["id"].duplicated().sum(), df2["id"].duplicated().sum())
merged = df1.merge(df2, on="id", how="left", indicator=True)
print(merged["_merge"].value_counts())   # how many rows matched vs left_only vs right_only
```

`indicator=True` is the cheapest way to catch a join that silently dropped rows (`how="inner"` hiding unmatched keys) or duplicated them (a many-to-many key you assumed was one-to-one).

## Large files that don't fit in memory

```python
# Stream + aggregate without loading the whole file
total = 0
for chunk in pd.read_csv("huge.csv", chunksize=100_000, dtype=str):
    total += len(chunk[chunk["status"] == "active"])

# Or let DuckDB query the file directly (fast, no full load, SQL syntax)
import duckdb
duckdb.sql("SELECT status, COUNT(*) FROM 'huge.csv' GROUP BY status").show()
```

`duckdb` may need installing (`pip install duckdb --break-system-packages`) but handles multi-GB CSVs comfortably and can also read/write Parquet directly, useful for a CSV→Parquet conversion on a file too large for pandas.

## Validating a data export

State explicitly what "valid" means before checking — a CSV has no built-in constraints, so validation is always your own assertions:

```python
assert df["id"].is_unique, "duplicate IDs found"
assert df["email"].str.contains("@").all(), "malformed emails"
assert df["amount"].astype(float).ge(0).all(), "negative amounts"
missing = df.isna().sum()
print(missing[missing > 0])   # per-column missing-value counts
```

Report failures with the offending rows (`df[~condition]`), not just a pass/fail — the user needs to know *which* rows to fix.

## Converting formats

```python
df.to_json("out.json", orient="records", indent=2)
df.to_parquet("out.parquet", index=False)          # needs pyarrow
df.to_excel("out.xlsx", index=False)                # hand off to xlsx skill's formatting/formula requirements if the ask is a polished spreadsheet, not just a format change
```

For a straight **CSV → XLSX with formulas, formatting, multiple tabs, or charts**, this skill only covers the conversion step — read the `xlsx` skill for everything downstream (recalculation, formula-compatibility limits, financial-model conventions).

## Quick reference

| Symptom | Likely cause | Fix |
|---|---|---|
| Header row looks like `ï»¿Name` | UTF-8 BOM | `encoding="utf-8-sig"` |
| `UnicodeDecodeError` | Non-UTF-8 export | try `encoding="latin-1"` or `cp1252` |
| ZIP/ID column loses leading zeros | Auto type inference | `dtype=str` on read |
| `ParserError: tokenizing data` | Ragged rows, unescaped delimiter | inspect the named line before skipping |
| One real value silently became `NaN` | Default `na_values` list too aggressive | `keep_default_na=False` + explicit `na_values` |
| Row count changed unexpectedly after merge | Duplicate join keys (fan-out) or `how=` mismatch | `merge(..., indicator=True)`, check `_merge` counts |
| Everything in one column | Wrong delimiter assumed | `sep=None, engine="python"` or `csv.Sniffer` |

## Dependencies

`pandas` (pip, preinstalled) · `csvkit`, `pyarrow`, `duckdb` (pip — install only if an import/command fails and the task needs them)
