# sheet-analyst

[English](README.md) | [简体中文](README.zh-CN.md)

A zero-dependency Agent Skill and CLI that cleans, profiles, aggregates and charts CSV / TSV / Excel (`.xlsx`) spreadsheets. Runs on the Python 3.8+ standard library alone — no `pip install`, no pandas, no openpyxl, no matplotlib, no network access.

## Highlights

- **Zero setup**: copy the folder and run `python scripts/analyze_sheet.py <file>`.
- **Real cleaning**: header normalization, whitespace trimming, missing-token detection, blank/duplicate row removal, numeric & date coercion, optional numeric imputation.
- **Real profiling**: per-column type inference, missing/distinct counts, numeric min/max/mean/median/sum/stdev, and top category frequencies.
- **Grouped aggregates**: `sum`, `mean`, `count`, `min`, `max` by one or more columns.
- **Charts without plotting libraries**: standalone SVG bar charts and histograms, plus a self-contained HTML report that opens offline.
- **Agent Skill ready**: `SKILL.md` with YAML frontmatter and procedural instructions for AI agents.

## Requirements

Python 3.8 or newer. No third-party packages.

## Quick start

```bash
# 1. Get the code (click "Code" > "Download ZIP" on GitHub, or clone this repository)
git clone <repository-url>
cd sheet-analyst

# 2. Run on the messy sample CSV
python scripts/analyze_sheet.py examples/sales.csv \
  --outdir output/demo \
  --group region --value amount --agg sum

# 3. Open output/demo/report.html in a browser
```

Also works directly on `.xlsx`:

```bash
python scripts/analyze_sheet.py examples/sales.xlsx \
  --outdir output/xlsx_demo --sheet Sales \
  --group category --value amount --agg sum
```

Regenerate the sample workbook with the standard library only:

```bash
python scripts/make_example_xlsx.py
```

### Sample run

On `examples/sales.csv` (24 raw rows), the default cleaning produces:

```text
Rows   : 24 -> 22 (1 blank, 1 duplicates removed)
Columns: 11 | Missing cells: 3
Charts : 3
```

The sample deliberately contains a messy header (` order_id `), an empty row, a duplicated order, mixed date formats (`2026-01-05`, `2026/01/06`, `2026-01-07 09:15:00`), currency strings (`$189.00`), padded numbers (` 39.90 `), and missing markers (`N/A`, `null`, `-`).

## Output files

| File | Description |
| --- | --- |
| `cleaned.csv` | Cleaned table, UTF-8 with BOM (opens cleanly in Excel) |
| `summary.json` | Machine-readable cleaning log, column profile, group summary, chart list |
| `summary.md` | Human-readable Markdown report |
| `group_summary.csv` | Aggregated results (when `--group` is used) |
| `charts/*.svg` | Standalone vector charts |
| `report.html` | Self-contained visual report with embedded SVG charts |

## Options

| Option | Description |
| --- | --- |
| `--outdir PATH` | Output directory (default: `<input_stem>_analysis`) |
| `--sheet NAME` | Worksheet name for `.xlsx` (default: first sheet) |
| `--encoding ENC` | Force text encoding (default: auto-detect) |
| `--delimiter DELIM` | Force CSV delimiter (default: auto-detect) |
| `--group COL[,COL]` | Group-by column(s) |
| `--value COL` | Numeric column to aggregate |
| `--agg {sum,mean,count,min,max}` | Aggregation function (default: `sum`) |
| `--top N` | Maximum categories per bar chart (default: `8`) |
| `--bins N` | Histogram bins (default: `8`) |
| `--no-dedupe` | Keep duplicate rows |
| `--fill-missing {none,zero,mean,median,mode}` | Fill missing numeric values (default: `none`) |
| `--chart {auto,bar,hist,none}` | Chart mode (default: `auto`) |
| `--no-report` | Skip HTML report |

See [references/cli_reference.md](references/cli_reference.md) for detection rules, type inference, output schema and limitations.

## Use as an Agent Skill

This repository is a self-contained skill package: `SKILL.md` tells an AI agent when to trigger the skill and which commands to run, while `scripts/analyze_sheet.py` performs the deterministic work.

To install locally in WorkBuddy, copy the folder into `~/.workbuddy/skills/sheet-analyst/` (or `python scripts/package_skill.py` from the skill-creator toolkit to produce a distributable zip).

## Tests

```bash
python -m unittest discover -s tests -v
```

## Project layout

```text
sheet-analyst/
├── SKILL.md                      # Agent Skill definition
├── README.md                     # English documentation
├── README.zh-CN.md               # Chinese documentation
├── LICENSE                       # MIT
├── scripts/
│   ├── analyze_sheet.py          # Zero-dependency analysis CLI
│   └── make_example_xlsx.py      # Standard-library .xlsx generator
├── examples/
│   ├── sales.csv                 # Messy sample CSV
│   └── sales.xlsx                # Sample Excel workbook
├── references/
│   └── cli_reference.md          # Detailed CLI & format reference
└── tests/
    └── test_analyze_sheet.py     # Standard-library unit tests
```

## Limitations

- Reads `.xlsx` (OOXML), not legacy binary `.xls` or encrypted workbooks.
- Does not evaluate Excel formulas; cached values are read when present.
- Loads the entire table into memory; split very large files before analysis.

## License

MIT — see [LICENSE](LICENSE).
