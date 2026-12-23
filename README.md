<div align="center">

# Excel & CSV Cleaner

### Find out which rows were excluded and why.

**Python · openpyxl** &nbsp; · &nbsp; 5 rows · 2 accepted · 3 flagged

[Demo](#demo) &nbsp; / &nbsp; [Architecture](#architecture) &nbsp; / &nbsp; [Run locally](#run-locally) &nbsp; / &nbsp; [Limits](#limits)

</div>

![5 rows · 2 accepted · 3 flagged from synthetic sample data](overview.svg)

## Demo

A single bad row should not make an entire contact list unusable. This tool keeps the first complete copy of each row and gives reviewers the original row number for every exception.

| Source | Before | Destination | Reason |
|---|---|---|---|
| 2 | `001, Kim ` | Clean | Trimmed name, ID preserved |
| 3 | `001,Kim` | Review | Same values after trimming |
| 4 | `002,` | Review | Missing name |
| 5 | `003,Ali,extra` | Review | Unexpected column |
| 6 | `004,=1` | Clean | Formula stored as text |

The **Audit** tab includes a bar chart and counts so you can reconcile the export with its source.

## Architecture

```mermaid
flowchart TD
 A[UTF-8 CSV or first Excel sheet] --> B[Check headers and trim text]
 B --> C{Complete and unique?}
 C -->|Yes| D[Clean]
 C -->|No| E[Review with source row]
 D --> F[Audit chart and totals]
 E --> F
```

## Run locally

```bash
python -m pip install -r requirements.txt
python clean.py sample.csv report.xlsx
python verify.py
```

Open **report.xlsx** in Excel. Choose a new output filename for each run. [sample.csv](sample.csv) supplies the inputs. [clean.py](clean.py) produces all three sheets. [verify.py](verify.py) checks counts, text safety and preservation of 001 through a second Excel import.

## Limits

Every column is required. Matching is exact and case-sensitive after trimming. Blank or duplicate headers stop the import. Original styling and formula execution are not preserved. The tool loads rows into memory.
