# Data Migration Validator

A **100% local** CLI tool for verifying record-level accuracy after migrating data from
Software A to Software B. No data is ever sent to an external API, AI model, or remote
service. Every finding is traceable to a specific deterministic algorithm.

---

## Requirements

- Python 3.8+
- Install dependencies:

```bash
pip install pandas openpyxl tabulate colorama
```

---

## Quick Start

```bash
# Generate demo files and validate them in one step
python data_validator.py --demo

# Or generate the files separately, then validate
python generate_demo.py
python data_validator.py --a crm_export.csv --b erp_import.csv
```

---

## CLI Reference

```
python data_validator.py --a <file> --b <file> [options]

Required:
  --a FILE          Source file (Software A export)
  --b FILE          Target file (Software B import)

Optional:
  --pk COLUMN       Primary key column name in A (auto-detected if omitted)
  --mode            Value comparison mode: exact | trim | ci | numeric
                    Default: trim
  --map-mode        Column mapping strategy: auto | positional | exact
                    Default: auto
  --threshold FLOAT Similarity score cutoff for auto mapping (0.0–1.0)
                    Default: 0.35
  --report PATH     Export a self-contained HTML report
  --csv PATH        Export field-level diffs as CSV
  --demo            Generate demo files and run validation on them
```

---

## Supported File Formats

| Extension | Format                  |
|-----------|-------------------------|
| `.csv`    | Comma-separated values  |
| `.tsv`    | Tab-separated values    |
| `.json`   | JSON array of objects   |
| `.xlsx`   | Excel workbook          |

---

## Column Mapping Strategies (`--map-mode`)

### `auto` (default)
Combines two algorithms, weighted equally:

1. **Levenshtein edit distance** — counts character-level insertions, deletions, and
   substitutions between lowercased column names. Normalised to `[0, 1]`.
2. **Jaccard token overlap** — splits names on underscores and spaces, computes
   intersection/union of token sets.

Combined score: `0.5 × edit_similarity + 0.5 × jaccard`. Pairs are assigned greedily
(highest score first) with a configurable threshold (default 0.35).

**Example:** `customer_name` → `client_name`
- edit similarity ≈ 0.54, jaccard (tokens: `{customer,name}` vs `{client,name}`) = 0.33
- combined ≈ 0.44 → **accepted**

### `positional`
Pairs columns by index order. Column 1 in A → Column 1 in B, regardless of name.
Use when schemas are identical in order but names have changed.

### `exact`
Requires identical column names. Any column in A without an exact match in B is flagged
as unmapped.

---

## Value Comparison Modes (`--mode`)

| Mode      | Algorithm                                              |
|-----------|--------------------------------------------------------|
| `exact`   | Strict string equality                                 |
| `trim`    | Strip leading/trailing whitespace, then compare        |
| `ci`      | Lowercase + trim, then compare                         |
| `numeric` | Parse as float, round to 4 decimal places, compare     |

---

## Primary Key Detection

If `--pk` is omitted, the tool scans column names for these patterns (case-insensitive):

```
id, _id, pk, key, uuid, order_id, record_id, ref, code
```

The shortest matching column name is chosen as the most canonical PK.

---

## Row Status Classifications

| Status        | Meaning                                        |
|---------------|------------------------------------------------|
| `pass`        | All fields match under the chosen mode         |
| `fail`        | One or more fields differ; diffs listed        |
| `missing_in_b`| PK found in A but not in B (dropped record)    |
| `extra_in_b`  | PK found in B but not in A (ghost record)      |

---

## Migration Verdict

| Pass Rate | Verdict                                      |
|-----------|----------------------------------------------|
| 100%      | READY TO MIGRATE                             |
| ≥ 90%     | MINOR FIXES NEEDED                           |
| ≥ 70%     | SIGNIFICANT ISSUES — fix before migrating    |
| < 70%     | BLOCKED — data quality too low               |

---

## Report Outputs

### HTML Report (`--report path.html`)
A self-contained single-file HTML report with:
- Stat cards: pass rate, failing rows, missing/extra counts
- Color-coded progress bar and verdict
- Three tabbed sections: Schema Map, Row Results, Column Stats
- Row results capped at 500 rows (noted if truncated)
- Privacy badge confirming no external data transmission

```bash
python data_validator.py --a crm_export.csv --b erp_import.csv --report report.html
```

### CSV Diff (`--csv path.csv`)
One row per field-level difference. Columns: `pk, status, col_a, col_b, val_a, val_b`.
Useful for programmatic post-processing or importing into a spreadsheet.

```bash
python data_validator.py --a crm_export.csv --b erp_import.csv --csv diff.csv
```

---

## Demo Data (`generate_demo.py`)

Generates two CSV files simulating a CRM → ERP migration with six seeded errors:

| # | Order     | Error                                    | Expected Detection              |
|---|-----------|------------------------------------------|---------------------------------|
| 1 | ORD-002   | Amount `3400.75` → `3400.8` (rounding)  | numeric precision mismatch      |
| 2 | ORD-007   | Quantity `3` → `4` (off by one)          | numeric mismatch on qty         |
| 3 | ORD-010   | Status `refunded` → `REFUNDED`           | case normalisation issue        |
| 4 | ORD-013   | Row dropped entirely from B              | missing_in_b                    |
| 5 | ORD-999   | Ghost row in B with no match in A        | extra_in_b                      |
| 6 | ORD-011   | Trailing spaces on `customer_name` in B  | whitespace / padding issue      |

---

## Example Runs

```bash
# Default trim mode — catches whitespace but not case issues
python data_validator.py --a crm_export.csv --b erp_import.csv

# Case-insensitive mode — catches Error 3 (uppercase status)
python data_validator.py --a crm_export.csv --b erp_import.csv --mode ci

# Numeric mode — catches rounding issues more precisely
python data_validator.py --a crm_export.csv --b erp_import.csv --mode numeric

# Full report with all exports
python data_validator.py \
  --a crm_export.csv \
  --b erp_import.csv \
  --mode trim \
  --map-mode auto \
  --report report.html \
  --csv diff.csv

# Force exact column name matching
python data_validator.py --a file_a.csv --b file_b.csv --map-mode exact

# Specify primary key explicitly
python data_validator.py --a file_a.csv --b file_b.csv --pk record_id

# Lower similarity threshold (more lenient auto-mapping)
python data_validator.py --a file_a.csv --b file_b.csv --threshold 0.25
```

---

## Architecture & Auditability

Every finding in the console output and HTML report is derived from one of these
deterministic algorithms — no machine learning, no external services:

| Component              | Algorithm                                         |
|------------------------|---------------------------------------------------|
| Column auto-mapping    | Levenshtein DP + Jaccard token set similarity     |
| PK detection           | Regex pattern scan on column names                |
| Value comparison       | String equality / float rounding                  |
| Mismatch cause inference | Deterministic rule chain (case → whitespace → float → substring → default) |
| Verdict                | Pass rate threshold comparison                    |

The source code is commented above every major function with the algorithm name and
rationale, making the tool fully auditable.

---

## Privacy

This tool operates entirely within your local environment. It reads only the files you
specify on the command line and writes only the output files you specify. It makes no
network requests of any kind.
