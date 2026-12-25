# CLI Reference

## Supported inputs

| Format | Extension | Notes |
| --- | --- | --- |
| CSV / TSV | `.csv`, `.tsv`, `.txt` | Encoding auto-detected from `utf-8-sig`, `utf-8`, `gb18030`, `cp1252`, `latin-1`; delimiter detected with `csv.Sniffer` and a fallback to `,`, tab, `;`, `|`. |
| Excel | `.xlsx` | ZIP + XML reader using `zipfile` and `xml.etree.ElementTree`. Supports shared strings, inline strings, numeric/boolean cells, and Excel date serials via `xl/styles.xml` number formats. First worksheet by default; select another with `--sheet NAME`. |

Legacy binary `.xls`, `.xlsm` macros, encrypted workbooks, and calculated formula results are not supported.

## Cleaning rules

1. Header whitespace is collapsed and stripped; duplicate column names get `_2`, `_3` suffixes; empty headers become `column_N`.
2. Leading/trailing whitespace is stripped from every cell.
3. Tokens matching `""`, `NA`, `N/A`, `null`, `none`, `nan`, `-`, `--` (case-insensitive) become missing values.
4. Fully blank rows are removed.
5. Column types are inferred from up to 500 non-empty values: `boolean`, `integer`, `float`, `date`, `text`, or `empty`. A column is numeric/date when at least 90% of sampled values parse.
6. Numeric parsing accepts thousands separators, currency symbols (`$`, `€`, `£`, `¥`) and accounting negatives like `(12.50)`.
7. Date parsing normalizes `YYYY-MM-DD`, `YYYY/MM/DD`, `YYYY.MM.DD`, timestamps, `MM/DD/YYYY` and Excel date serials to `YYYY-MM-DD`.
8. Exact duplicate rows (after coercion) are removed unless `--no-dedupe` is set.
9. `--fill-missing` imputes only numeric columns; text and date columns are left untouched.

## Aggregation and chart selection

- `--group` accepts one or more comma-separated columns. `--value` selects the numeric column; `--agg` defaults to `sum` and supports `sum`, `mean`, `count`, `min`, `max`.
- With `--agg count`, `--value` is optional and rows are counted.
- In `--chart auto` mode:
  1. A horizontal bar chart of grouped aggregates when `--group` is supplied.
  2. A histogram of the first non-ID numeric column.
  3. A horizontal bar chart of the first low-cardinality text/boolean column (`2..20` distinct values).
- ID-like columns (matching `id`, `code`, `zip`, `phone`, `sku`, `no`, `num`) are excluded from automatic chart selection.
- All charts are standalone SVG with inline styles; no JavaScript or CDN assets.

## Output schema (`summary.json`)

```
{
  "generated_at": "...",
  "source": {"file", "format", "sheet", "encoding", "delimiter"},
  "cleaning": {"original_rows", "blank_rows_removed", "duplicate_rows_removed",
               "headers_normalized", "cells_trimmed", "missing_tokens_normalized",
               "missing_values_filled", "final_rows", "final_columns",
               "missing_cells_remaining"},
  "columns": [{"name", "type", "non_empty", "missing", "distinct", ...numeric or top_values}],
  "group_summary": {"columns": [...], "rows": [{...}]} | null,
  "charts": [{"file", "title"}]
}
```

## Exit codes

- `0`: analysis completed.
- `2`: input error, unsupported format, missing sheet/column, or invalid XML.

## Limits

The whole input is loaded into memory; for very large files (hundreds of MB) split the source first. XML parts larger than 25 MB are rejected by design.
