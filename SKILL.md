---
name: sheet-analyst
description: Clean, profile, aggregate and chart CSV, TSV and Excel (.xlsx) spreadsheets using only the Python standard library. This skill should be used when a user asks to inspect, clean, deduplicate, summarize, group-aggregate or visualize tabular data from a spreadsheet file, or when an agent needs a deterministic zero-install script to produce cleaned CSV, JSON/Markdown summaries, standalone SVG charts and a self-contained HTML report.
agent_created: true
---

# Sheet Analyst

## Overview

Turn a messy CSV, TSV or `.xlsx` file into a cleaned dataset, a column profile, grouped aggregates and ready-to-view charts. The bundled CLI uses only the Python 3.8+ standard library, so it runs offline with no `pip install` and no pandas, openpyxl or matplotlib.

## When to use

- A user provides a spreadsheet and asks for cleaning, deduplication, missing-value handling or a data profile.
- A user asks for grouped totals/averages/counts by one or more columns.
- A user wants charts or a shareable report without installing packages.
- An agent needs deterministic, repeatable tabular analysis with machine-readable JSON output.

## Quick start

Run the bundled script directly on an input file:

```bash
python scripts/analyze_sheet.py examples/sales.csv \
  --outdir output/demo \
  --group region --value amount --agg sum
```

For Excel workbooks, optionally select a worksheet by name:

```bash
python scripts/analyze_sheet.py examples/sales.xlsx \
  --outdir output/xlsx_demo --sheet Sales --group category --value amount --agg sum
```

## Workflow

1. **Inspect the input.** Check the file extension (`.csv`, `.tsv`, `.txt`, `.xlsx`). For `.xlsx`, list available sheet names if the user did not specify one; the default is the first sheet.
2. **Run the analysis script.** Start with the default options (`--chart auto`). Add `--group`, `--value` and `--agg` when the user asks for a breakdown. Use `--encoding`, `--delimiter` or `--sheet` only when auto-detection is wrong.
3. **Tune cleaning when needed.** Missing tokens (`""`, `NA`, `N/A`, `null`, `none`, `nan`, `-`, `--`) are normalized to empty cells. Duplicate rows and blank rows are removed by default. Use `--no-dedupe` to keep duplicates and `--fill-missing {zero,mean,median,mode}` to impute numeric gaps.
4. **Present the outputs.** Read `summary.md` or `summary.json` for exact figures, and open `report.html` for a self-contained visual report. Charts are standalone SVG files under `charts/`.
5. **Report caveats.** State how many rows were removed, how many missing cells remain, and which column types were inferred. Never present imputed values as original data.

## Outputs

| File | Purpose |
| --- | --- |
| `cleaned.csv` | Cleaned data, UTF-8 with BOM for Excel compatibility |
| `summary.json` | Machine-readable source info, cleaning log, column profile, group summary, chart list |
| `summary.md` | Human-readable Markdown summary |
| `group_summary.csv` | Grouped aggregates (only when `--group` is used) |
| `charts/*.svg` | Standalone vector charts: grouped/bar charts and numeric histograms |
| `report.html` | Self-contained HTML report with embedded charts; opens offline |

## Key options

| Option | Effect |
| --- | --- |
| `--outdir PATH` | Output directory; defaults to `<input_stem>_analysis` |
| `--group COL[,COL]` | Group-by column(s); supports multiple keys |
| `--value COL` | Numeric column to aggregate |
| `--agg {sum,mean,count,min,max}` | Aggregation function (default `sum`) |
| `--top N` / `--bins N` | Bar-chart categories / histogram bins (default `8`) |
| `--chart {auto,bar,hist,none}` | Chart selection mode (default `auto`) |
| `--no-dedupe` | Disable duplicate-row removal |
| `--fill-missing {none,zero,mean,median,mode}` | Numeric missing-value imputation (default `none`) |
| `--no-report` | Skip HTML report generation |

See `references/cli_reference.md` for full details, detection rules and limitations.

## Bundled resources

- `scripts/analyze_sheet.py` - main zero-dependency CLI (read, clean, profile, aggregate, chart, report).
- `scripts/make_example_xlsx.py` - regenerates `examples/sales.xlsx` with the standard library only.
- `examples/sales.csv`, `examples/sales.xlsx` - intentionally messy sample data with blank rows, duplicates, mixed date formats, currency strings and missing tokens.
- `references/cli_reference.md` - detection rules, type inference, output schema and limitations.
