# SheetKeyPilot

Local, evidence-first reconciliation of plan and actual Excel/CSV tables. [Русский](README.md)

Compare records by a composite key (resource ID, date, shift), not row order. Identify missing or extra records, duplicate keys, inconsistent fields and unknown statuses. Every finding includes a reason and references to its source rows. It is not a payroll/legal decision engine and does not infer a no-show simply from a missing record.

## Setup

Python 3.12 or later. Windows PowerShell:
```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install .
.\.venv\Scripts\python.exe -m sheetkeypilot gui
```

Linux:
```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install .
python -m sheetkeypilot gui
```

The desktop interface requires Tkinter and a display. On some Linux distributions the Tk package is installed separately. The CLI has no display requirement. If using the Windows commands without activating the environment, invoke the virtual environment Python executable in place of python below.

## Try the fictional example

```sh
python -m sheetkeypilot check --plan examples/plan.xlsx --actual examples/actual.xlsx --profile examples/profile.json --output report.xlsx
```

For CSV, use examples/plan.csv, examples/actual.csv and examples/profile-csv.json. An installed package also provides the sheetkeypilot command. The sample yields seven findings: two confirmed, one explicit no-show, one missing actual, one extra actual, one conflict and one unconfirmed. Exit code 0 means the report was successfully generated, not that no discrepancies exist. Exit code 2 indicates incorrect inputs, arguments or inability to produce the report. The generated sample report is included at `examples/example-report.xlsx`.

## Profile and findings

See examples/profile.json for column mappings, sheet names, header rows (1-based), typed composite keys (id/date/shift/text), accepted textual date formats, shift aliases, night-shift date convention (start/end), explicit present/no-show status aliases and optional comparison fields. IDs are case-sensitive; only surrounding whitespace and Unicode NFC are normalized, with no fuzzy matching or Cyrillic/Latin look-alike folding. Shift and status aliases are case-insensitive; unknown statuses are unconfirmed. Text IDs with leading zeros should remain text; 0007 and 7 may represent distinct resources. End-date night shifts are aligned with start dates.

| Status | Meaning |
|---|---|
| confirmed | Matching key and explicit presence |
| explicit_no_show | A configured explicit no-show value |
| missing_actual | No matching actual record; not proof of absence |
| extra_actual | No matching planned record |
| duplicate | Ambiguous key due to duplicate records |
| invalid | Invalid/missing required value or formula in a checked field |
| unconfirmed | Incomplete comparison data or unknown status |
| conflict | Contradictory comparison fields |

The output is a new XLSX workbook. Input files are not changed and existing output files are not overwritten.

## Limitations and privacy

This MVP handles ordinary XLSX and CSV tables, not legacy XLS, XLSM/macros, Excel calculation, external links, conditional formatting or color-based business rules. Use explicit status values; red formatting is not sufficient evidence. Ensure unique unambiguous headers and required values.

MVP limits: 20 MiB per input file, 120 MiB total expanded XLSX archive, at most 50,000 rows, 128 columns and 500,000 cells per input table; 500,000 report data cells, a 1 MiB JSON profile and header row 1–500. Split oversized inputs into smaller batches. Safe report creation requires a filesystem supporting hard links (e.g. NTFS or ext4); try a local destination directory if your filesystem does not support this.

Files are processed locally with no account, upload or telemetry. The report contains raw source values and row references; review before sharing it with anyone else. Share only synthetic reproductions for bug reporting, not workplace data, real identities, identifiers, private paths or credentials.

## Tests

```sh
python -m pip install ".[test]"
python -m pytest -q
```

Regenerate the fictional fixture files with `python examples/generate_examples.py` (overwrites those demo files only). MIT licensed. Version 0.1.0, MVP; verify output before relying on it.
