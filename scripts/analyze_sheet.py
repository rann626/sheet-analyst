#!/usr/bin/env python3
"""Zero-dependency CSV / Excel (.xlsx) cleaning, profiling and charting CLI.

Only the Python standard library is used. Reads CSV, TSV and .xlsx files,
cleans and profiles the data, optionally computes grouped aggregates, and
writes cleaned CSV, JSON/Markdown summaries, standalone SVG charts and a
self-contained HTML report.

Example:
    python scripts/analyze_sheet.py examples/sales.csv \
        --outdir output/demo --group region --value amount --agg sum
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import math
import re
import statistics
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable
from xml.sax.saxutils import escape

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

MISSING_TOKENS = {"", "na", "n/a", "null", "none", "nan", "-", "--", "#n/a"}
ENCODINGS = ("utf-8-sig", "utf-8", "gb18030", "cp1252", "latin-1")
DATE_FORMATS = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%Y.%m.%d",
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y/%m/%d %H:%M",
    "%m/%d/%Y",
)
NUMBER_RE = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$")
CURRENCY_CHARS = "$€£¥ "
BOOL_TRUE = {"true", "yes", "y"}
BOOL_FALSE = {"false", "no", "n"}
EXCEL_DATE_FMT_IDS = set(range(14, 23)) | {45, 46, 47}
EXCEL_EPOCH = dt.date(1899, 12, 30)
MAX_XML_BYTES = 25 * 1024 * 1024
NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
NS_PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
ID_HINT_RE = re.compile(r"(^|_)(id|code|zip|phone|sku|no|num)(\_|$)", re.I)


class SheetAnalysisError(Exception):
    """Raised when the input cannot be read or parameters are invalid."""


@dataclass
class Table:
    headers: list[str]
    rows: list[list[str]]
    source_format: str
    sheet_name: str | None = None
    encoding: str | None = None
    delimiter: str | None = None


@dataclass
class CleanResult:
    headers: list[str]
    rows: list[list[Any]]
    column_types: dict[str, str]
    log: dict[str, Any] = field(default_factory=dict)


# ---------------------------------------------------------------------------
# Reading: delimited text and XLSX
# ---------------------------------------------------------------------------


def detect_encoding(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ENCODINGS:
        try:
            raw.decode(enc)
            return enc
        except UnicodeDecodeError:
            continue
    raise SheetAnalysisError(f"Unable to decode {path.name} with supported encodings")


def detect_delimiter(sample: str) -> str:
    candidates = [",", "\t", ";", "|"]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters="".join(candidates))
        if dialect.delimiter in candidates:
            return dialect.delimiter
    except csv.Error:
        pass
    first_line = sample.splitlines()[0] if sample.splitlines() else ""
    return max(candidates, key=lambda d: first_line.count(d))


def read_delimited(path: Path, encoding: str | None, delimiter: str | None) -> Table:
    enc = encoding or detect_encoding(path)
    text = path.read_text(encoding=enc)
    if not text.strip():
        raise SheetAnalysisError(f"{path.name} is empty")
    delim = delimiter or detect_delimiter(text[:8192])
    rows = [row for row in csv.reader(io.StringIO(text), delimiter=delim)]
    if not rows:
        raise SheetAnalysisError(f"{path.name} contains no rows")
    return Table(
        headers=rows[0],
        rows=rows[1:],
        source_format="tsv" if delim == "\t" else "csv",
        encoding=enc,
        delimiter=delim,
    )


def _parse_xml(data: bytes, label: str) -> ET.Element:
    if len(data) > MAX_XML_BYTES:
        raise SheetAnalysisError(f"{label} in workbook exceeds size limit")
    try:
        return ET.fromstring(data)
    except ET.ParseError as exc:
        raise SheetAnalysisError(f"Malformed XML in {label}: {exc}") from exc


def _col_index(ref: str) -> int:
    """Convert an Excel cell reference like 'AB12' to a 1-based column index."""
    idx = 0
    for ch in ref:
        if ch.isalpha():
            idx = idx * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return idx


def _date_style_indices(styles_root: ET.Element | None) -> set[int]:
    if styles_root is None:
        return set()
    custom_date_fmts: set[str] = set()
    num_fmts = styles_root.find(f"{NS_MAIN}numFmts")
    if num_fmts is not None:
        for nf in num_fmts.findall(f"{NS_MAIN}numFmt"):
            code = re.sub(r"\[[^\]]*\]", "", nf.get("formatCode", "").lower())
            code = re.sub(r'"[^"]*"', "", code)
            if any(tok in code for tok in ("yy", "mm", "dd")):
                custom_date_fmts.add(nf.get("numFmtId", ""))
    date_styles: set[int] = set()
    cell_xfs = styles_root.find(f"{NS_MAIN}cellXfs")
    if cell_xfs is not None:
        for idx, xf in enumerate(cell_xfs.findall(f"{NS_MAIN}xf")):
            fmt_id = xf.get("numFmtId", "0")
            if fmt_id.isdigit() and int(fmt_id) in EXCEL_DATE_FMT_IDS:
                date_styles.add(idx)
            elif fmt_id in custom_date_fmts:
                date_styles.add(idx)
    return date_styles


def _shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = _parse_xml(zf.read("xl/sharedStrings.xml"), "sharedStrings.xml")
    strings: list[str] = []
    for si in root.findall(f"{NS_MAIN}si"):
        parts = [t.text or "" for t in si.iter(f"{NS_MAIN}t")]
        strings.append("".join(parts))
    return strings


def _sheet_targets(zf: zipfile.ZipFile, wanted: str | None) -> list[tuple[str, str]]:
    names = set(zf.namelist())
    if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
        raise SheetAnalysisError("Invalid .xlsx: missing workbook.xml or relationships")
    wb = _parse_xml(zf.read("xl/workbook.xml"), "workbook.xml")
    rels = _parse_xml(zf.read("xl/_rels/workbook.xml.rels"), "workbook.xml.rels")
    targets = {
        rel.get("Id"): rel.get("Target", "").lstrip("/")
        for rel in rels.findall(f"{NS_PKG_REL}Relationship")
    }
    result: list[tuple[str, str]] = []
    for sheet in wb.findall(f"{NS_MAIN}sheets/{NS_MAIN}sheet"):
        name = sheet.get("name", "Sheet")
        rel_id = sheet.get(f"{NS_REL}id", "")
        target = targets.get(rel_id, "")
        if not target:
            continue
        path = target if target.startswith("xl/") else f"xl/{target}"
        if path in names:
            result.append((name, path))
    if not result:
        raise SheetAnalysisError("No readable worksheets found in .xlsx")
    if wanted is None:
        return result[:1]
    for name, path in result:
        if name.lower() == wanted.lower():
            return [(name, path)]
    available = ", ".join(name for name, _ in result)
    raise SheetAnalysisError(f"Sheet '{wanted}' not found. Available: {available}")


def read_xlsx(path: Path, sheet: str | None) -> Table:
    try:
        with zipfile.ZipFile(path) as zf:
            shared = _shared_strings(zf)
            styles_root = (
                _parse_xml(zf.read("xl/styles.xml"), "styles.xml")
                if "xl/styles.xml" in zf.namelist()
                else None
            )
            date_styles = _date_style_indices(styles_root)
            sheet_name, sheet_path = _sheet_targets(zf, sheet)[0]
            root = _parse_xml(zf.read(sheet_path), sheet_path)
            raw_rows: list[list[str]] = []
            for row in root.findall(f"{NS_MAIN}sheetData/{NS_MAIN}row"):
                cells: dict[int, str] = {}
                for cell in row.findall(f"{NS_MAIN}c"):
                    ref = cell.get("r", "")
                    if not ref:
                        continue
                    col = _col_index(ref)
                    ctype = cell.get("t", "n")
                    style = cell.get("s")
                    value = ""
                    if ctype == "inlineStr":
                        value = "".join(
                            t.text or "" for t in cell.iter(f"{NS_MAIN}t")
                        )
                    else:
                        v = cell.find(f"{NS_MAIN}v")
                        raw = v.text if v is not None and v.text is not None else ""
                        if ctype == "s":
                            try:
                                value = shared[int(raw)]
                            except (ValueError, IndexError):
                                value = raw
                        elif ctype == "b":
                            value = "TRUE" if raw == "1" else "FALSE"
                        elif ctype in {"str", "e"}:
                            value = raw
                        elif raw and style is not None and style.isdigit() and int(style) in date_styles:
                            try:
                                serial = int(float(raw))
                                value = (EXCEL_EPOCH + dt.timedelta(days=serial)).isoformat()
                            except (ValueError, OverflowError):
                                value = raw
                        else:
                            value = raw
                    cells[col] = value
                if cells:
                    width = max(cells)
                    raw_rows.append([cells.get(i, "") for i in range(1, width + 1)])
    except zipfile.BadZipFile as exc:
        raise SheetAnalysisError(f"{path.name} is not a valid .xlsx file") from exc
    if not raw_rows:
        raise SheetAnalysisError(f"Worksheet '{sheet_name}' is empty")
    return Table(headers=raw_rows[0], rows=raw_rows[1:], source_format="xlsx", sheet_name=sheet_name)


def load_table(
    path: Path,
    encoding: str | None = None,
    delimiter: str | None = None,
    sheet: str | None = None,
) -> Table:
    if not path.is_file():
        raise SheetAnalysisError(f"Input file not found: {path}")
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        if sheet is not None:
            pass
        return read_xlsx(path, sheet)
    if suffix in {".csv", ".tsv", ".txt"}:
        return read_delimited(path, encoding, delimiter)
    raise SheetAnalysisError(f"Unsupported file type '{suffix}'. Use .csv, .tsv or .xlsx")


# ---------------------------------------------------------------------------
# Cleaning and type inference
# ---------------------------------------------------------------------------


def normalize_headers(headers: list[str]) -> tuple[list[str], int]:
    seen: Counter[str] = Counter()
    normalized: list[str] = []
    trimmed = 0
    for idx, raw in enumerate(headers):
        name = re.sub(r"\s+", " ", str(raw).strip().lstrip("\ufeff"))
        if name != str(raw):
            trimmed += 1
        if not name:
            name = f"column_{idx + 1}"
        seen[name] += 1
        if seen[name] > 1:
            name = f"{name}_{seen[name]}"
        normalized.append(name)
    return normalized, trimmed


def parse_number(text: str) -> int | float | None:
    value = text.strip().strip(CURRENCY_CHARS)
    negative = False
    if value.startswith("(") and value.endswith(")"):
        negative = True
        value = value[1:-1].strip()
    if not NUMBER_RE.match(value):
        return None
    num = float(value.replace(",", ""))
    if negative:
        num = -num
    return int(num) if num.is_integer() and "." not in value else num


def parse_date(text: str) -> str | None:
    value = text.strip()
    for fmt in DATE_FORMATS:
        try:
            return dt.datetime.strptime(value, fmt).date().isoformat()
        except ValueError:
            continue
    return None


def is_missing(text: str) -> bool:
    return text.strip().lower() in MISSING_TOKENS


def infer_type(non_empty: list[str]) -> str:
    if not non_empty:
        return "empty"
    sample = non_empty[:500]
    n = len(sample)
    if all(v.strip().lower() in BOOL_TRUE | BOOL_FALSE for v in sample):
        return "boolean"
    if sum(parse_number(v) is not None for v in sample) / n >= 0.9:
        ints = sum(
            isinstance(parse_number(v), int)
            for v in sample
            if parse_number(v) is not None
        )
        return "integer" if ints / n >= 0.95 else "float"
    if sum(parse_date(v) is not None for v in sample) / n >= 0.9:
        return "date"
    return "text"


def coerce_value(text: str, ctype: str) -> Any:
    if ctype in {"integer", "float"}:
        return parse_number(text)
    if ctype == "date":
        return parse_date(text) or text.strip()
    if ctype == "boolean":
        return text.strip().lower() in BOOL_TRUE
    return text.strip()


def fill_missing(rows: list[list[Any]], types: dict[str, str], strategy: str) -> int:
    if strategy == "none":
        return 0
    filled = 0
    for col_idx, (name, ctype) in enumerate(types.items()):
        if ctype not in {"integer", "float"}:
            continue
        values = [r[col_idx] for r in rows if r[col_idx] is not None]
        if not values:
            continue
        if strategy == "zero":
            replacement: Any = 0
        elif strategy == "mean":
            replacement = round(statistics.mean(values), 4)
        elif strategy == "median":
            replacement = statistics.median(values)
        elif strategy == "mode":
            replacement = Counter(values).most_common(1)[0][0]
        else:
            raise SheetAnalysisError(f"Unknown fill strategy: {strategy}")
        for row in rows:
            if row[col_idx] is None:
                row[col_idx] = replacement
                filled += 1
    return filled


def clean_table(table: Table, dedupe: bool = True, fill: str = "none") -> CleanResult:
    headers, header_trimmed = normalize_headers(table.headers)
    width = len(headers)
    raw_count = len(table.rows)
    blank_rows = 0
    trimmed_cells = 0
    missing_cells = 0
    staged: list[list[str]] = []
    for raw in table.rows:
        aligned = (raw + [""] * width)[:width]
        cleaned = [str(v).strip() for v in aligned]
        if cleaned != [str(v) for v in aligned]:
            trimmed_cells += 1
        if all(is_missing(v) for v in cleaned):
            blank_rows += 1
            continue
        staged.append(cleaned)

    staged_missing = sum(is_missing(v) for row in staged for v in row)
    types = {
        name: infer_type([row[i] for row in staged if not is_missing(row[i])])
        for i, name in enumerate(headers)
    }
    rows: list[list[Any]] = []
    for row in staged:
        converted = [
            None if is_missing(v) else coerce_value(v, types[headers[i]])
            for i, v in enumerate(row)
        ]
        missing_cells += sum(v is None for v in converted)
        rows.append(converted)

    duplicates_removed = 0
    if dedupe:
        seen: set[tuple[Any, ...]] = set()
        unique_rows: list[list[Any]] = []
        for row in rows:
            key = tuple(row)
            if key in seen:
                duplicates_removed += 1
                continue
            seen.add(key)
            unique_rows.append(row)
        rows = unique_rows
        missing_cells = sum(v is None for row in rows for v in row)

    filled_cells = fill_missing(rows, types, fill)
    if filled_cells:
        missing_cells -= filled_cells

    log = {
        "original_rows": raw_count,
        "blank_rows_removed": blank_rows,
        "duplicate_rows_removed": duplicates_removed,
        "headers_normalized": header_trimmed,
        "cells_trimmed": trimmed_cells,
        "missing_tokens_normalized": staged_missing,
        "missing_values_filled": filled_cells,
        "final_rows": len(rows),
        "final_columns": width,
        "missing_cells_remaining": missing_cells,
    }
    return CleanResult(headers, rows, types, log)


# ---------------------------------------------------------------------------
# Profiling and aggregation
# ---------------------------------------------------------------------------


def profile_column(header: str, values: list[Any], ctype: str, top_n: int = 5) -> dict[str, Any]:
    non_null = [v for v in values if v is not None]
    info: dict[str, Any] = {
        "name": header,
        "type": ctype,
        "non_empty": len(non_null),
        "missing": len(values) - len(non_null),
        "distinct": len(set(non_null)),
    }
    if ctype in {"integer", "float"} and non_null:
        nums = [float(v) for v in non_null]
        info.update(
            {
                "min": min(nums),
                "max": max(nums),
                "sum": round(sum(nums), 4),
                "mean": round(statistics.mean(nums), 4),
                "median": round(statistics.median(nums), 4),
                "stdev": round(statistics.stdev(nums), 4) if len(nums) > 1 else 0.0,
            }
        )
    elif non_null:
        counts = Counter(str(v) for v in non_null)
        info["top_values"] = [
            {"value": value, "count": count}
            for value, count in counts.most_common(top_n)
        ]
    return info


def group_aggregate(
    headers: list[str],
    rows: list[list[Any]],
    group_cols: list[str],
    value_col: str | None,
    agg: str,
) -> tuple[list[str], list[dict[str, Any]]]:
    for col in group_cols:
        if col not in headers:
            raise SheetAnalysisError(f"Group column '{col}' not found. Columns: {', '.join(headers)}")
    if value_col is not None and value_col not in headers:
        raise SheetAnalysisError(f"Value column '{value_col}' not found. Columns: {', '.join(headers)}")
    if agg != "count" and value_col is None:
        raise SheetAnalysisError(f"--value is required when --agg is '{agg}'")

    g_idx = [headers.index(c) for c in group_cols]
    v_idx = headers.index(value_col) if value_col else None
    buckets: dict[tuple[Any, ...], list[Any]] = {}
    for row in rows:
        key = tuple(row[i] if row[i] is not None else "(missing)" for i in g_idx)
        val = row[v_idx] if v_idx is not None else 1
        if val is None:
            continue
        buckets.setdefault(key, []).append(val)

    output_cols = group_cols + [f"{agg}_{value_col or 'rows'}"]
    result: list[dict[str, Any]] = []
    for key, values in buckets.items():
        entry = dict(zip(group_cols, key))
        nums = [float(v) for v in values if isinstance(v, (int, float)) and not isinstance(v, bool)]
        if agg == "count":
            total: Any = len(values)
        elif agg == "sum":
            total = round(sum(nums), 4) if nums else 0
        elif agg == "mean":
            total = round(statistics.mean(nums), 4) if nums else 0
        elif agg == "min":
            total = min(nums) if nums else 0
        elif agg == "max":
            total = max(nums) if nums else 0
        else:
            raise SheetAnalysisError(f"Unsupported aggregation: {agg}")
        entry[output_cols[-1]] = total
        result.append(entry)
    result.sort(key=lambda item: item[output_cols[-1]], reverse=True)
    return output_cols, result


def _slug(text: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9_-]+", "_", text).strip("_")
    return slug[:48] or "chart"


# ---------------------------------------------------------------------------
# SVG charts (pure standard library, no external JS or plotting package)
# ---------------------------------------------------------------------------


def _svg_text(value: Any, limit: int = 28) -> str:
    text = str(value)
    if len(text) > limit:
        text = text[: limit - 1] + "…"
    return escape(text, {'"': "&quot;"})


def horizontal_bar_svg(
    labels: list[Any],
    values: list[float],
    title: str,
    subtitle: str = "",
    color: str = "#2563eb",
    width: int = 760,
    row_h: int = 34,
) -> str:
    n = len(labels)
    height = 86 + n * row_h + 38
    left, right_pad = 216, 96
    bar_max = width - left - right_pad
    peak = max(values) if values and max(values) > 0 else 1
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} {height}" '
        f'width="{width}" height="{height}" role="img" aria-label="{_svg_text(title)}">',
        f'<rect width="{width}" height="{height}" fill="#ffffff" rx="10"/>',
        f'<text x="24" y="34" font-family="Segoe UI,Arial,sans-serif" font-size="17" '
        f'font-weight="600" fill="#0f172a">{_svg_text(title, 60)}</text>',
    ]
    if subtitle:
        parts.append(
            f'<text x="24" y="56" font-family="Segoe UI,Arial,sans-serif" font-size="12" '
            f'fill="#64748b">{_svg_text(subtitle, 90)}</text>'
        )
    for i, (label, value) in enumerate(zip(labels, values)):
        y = 76 + i * row_h
        bar_w = max(2.0, (float(value) / peak) * bar_max)
        parts.append(
            f'<text x="{left - 12}" y="{y + 20}" text-anchor="end" '
            f'font-family="Segoe UI,Arial,sans-serif" font-size="12" fill="#334155">'
            f'{_svg_text(label)}</text>'
        )
        parts.append(
            f'<rect x="{left}" y="{y + 6}" width="{bar_max}" height="20" '
            f'fill="#f1f5f9" rx="4"/>'
        )
        parts.append(
            f'<rect x="{left}" y="{y + 6}" width="{bar_w:.1f}" height="20" '
            f'fill="{color}" rx="4"/>'
        )
        parts.append(
            f'<text x="{left + bar_w + 8:.1f}" y="{y + 21}" '
            f'font-family="Segoe UI,Arial,sans-serif" font-size="12" font-weight="600" '
            f'fill="#0f172a">{_svg_text(f"{value:,.2f}".rstrip("0").rstrip(".") if isinstance(value, float) else value, 16)}</text>'
        )
    parts.append(
        f'<text x="24" y="{height - 14}" font-family="Segoe UI,Arial,sans-serif" '
        f'font-size="11" fill="#94a3b8">Generated by sheet-analyst</text></svg>'
    )
    return "\n".join(parts)


def histogram_svg(
    values: list[float],
    title: str,
    bins: int = 8,
    color: str = "#0ea5e9",
    width: int = 760,
    height: int = 360,
) -> str:
    left, bottom, top, right = 64, 62, 76, 28
    plot_w = width - left - right
    plot_h = height - top - bottom
    low, high = min(values), max(values)
    if low == high:
        high = low + 1
    step = (high - low) / bins
    counts = [0] * bins
    for v in values:
        idx = min(bins - 1, int((v - low) / step))
        counts[idx] += 1
    peak = max(counts) or 1
    bar_w = plot_w / bins
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} {height}" '
        f'width="{width}" height="{height}" role="img" aria-label="{_svg_text(title)}">',
        f'<rect width="{width}" height="{height}" fill="#ffffff" rx="10"/>',
        f'<text x="24" y="34" font-family="Segoe UI,Arial,sans-serif" font-size="17" '
        f'font-weight="600" fill="#0f172a">{_svg_text(title, 60)}</text>',
        f'<text x="24" y="56" font-family="Segoe UI,Arial,sans-serif" font-size="12" '
        f'fill="#64748b">n={len(values)} | min={low:,.2f} | max={high:,.2f} | {bins} bins</text>',
    ]
    for tick in range(5):
        y = top + plot_h - (tick / 4) * plot_h
        val = int(round((tick / 4) * peak))
        parts.append(
            f'<line x1="{left}" y1="{y:.1f}" x2="{width - right}" y2="{y:.1f}" '
            f'stroke="#e2e8f0" stroke-width="1"/>'
        )
        parts.append(
            f'<text x="{left - 10}" y="{y + 4:.1f}" text-anchor="end" '
            f'font-family="Segoe UI,Arial,sans-serif" font-size="11" fill="#64748b">{val}</text>'
        )
    for i, count in enumerate(counts):
        x = left + i * bar_w
        bar_h = (count / peak) * plot_h
        y = top + plot_h - bar_h
        parts.append(
            f'<rect x="{x + 3:.1f}" y="{y:.1f}" width="{bar_w - 6:.1f}" '
            f'height="{max(bar_h, 1):.1f}" fill="{color}" rx="3"/>'
        )
        if count:
            parts.append(
                f'<text x="{x + bar_w / 2:.1f}" y="{y - 5:.1f}" text-anchor="middle" '
                f'font-family="Segoe UI,Arial,sans-serif" font-size="11" fill="#334155">{count}</text>'
            )
        edge = low + (i + 1) * step
        if i in (0, bins // 2, bins - 1):
            parts.append(
                f'<text x="{x + bar_w / 2:.1f}" y="{top + plot_h + 20}" text-anchor="middle" '
                f'font-family="Segoe UI,Arial,sans-serif" font-size="11" fill="#64748b">'
                f'{edge:,.2f}</text>'
            )
    parts.append(
        f'<text x="24" y="{height - 14}" font-family="Segoe UI,Arial,sans-serif" '
        f'font-size="11" fill="#94a3b8">Generated by sheet-analyst</text></svg>'
    )
    return "\n".join(parts)


# ---------------------------------------------------------------------------
# Output writers
# ---------------------------------------------------------------------------


def write_clean_csv(path: Path, headers: list[str], rows: list[list[Any]]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        for row in rows:
            writer.writerow(["" if v is None else v for v in row])


def write_group_csv(path: Path, cols: list[str], entries: list[dict[str, Any]]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=cols)
        writer.writeheader()
        writer.writerows(entries)


def build_markdown(summary: dict[str, Any]) -> str:
    clean = summary["cleaning"]
    lines = [
        f"# Sheet Analysis: {summary['source']['file']}",
        "",
        f"Generated: {summary['generated_at']} | Format: {summary['source']['format']}",
        "",
        "## Cleaning Log",
        "",
        "| Metric | Value |",
        "| --- | ---: |",
    ]
    for key, value in clean.items():
        lines.append(f"| {key.replace('_', ' ').title()} | {value} |")
    lines += ["", "## Column Profile", "", "| Column | Type | Non-empty | Missing | Distinct | Summary |", "| --- | --- | ---: | ---: | ---: | --- |"]
    for col in summary["columns"]:
        if col["type"] in {"integer", "float"}:
            detail = f"min {col['min']:,.2f} / mean {col['mean']:,.2f} / max {col['max']:,.2f} / sum {col['sum']:,.2f}"
        elif col.get("top_values"):
            detail = ", ".join(f"{item['value']} ({item['count']})" for item in col["top_values"][:3])
        else:
            detail = "-"
        lines.append(
            f"| {col['name']} | {col['type']} | {col['non_empty']} | {col['missing']} | {col['distinct']} | {detail} |"
        )
    if summary.get("group_summary"):
        gs = summary["group_summary"]
        lines += ["", "## Grouped Summary", "", "| " + " | ".join(gs["columns"]) + " |", "| " + " | ".join(["---"] * len(gs["columns"])) + " |"]
        for entry in gs["rows"]:
            lines.append("| " + " | ".join(str(entry[c]) for c in gs["columns"]) + " |")
    lines += ["", "## Charts", ""]
    for chart in summary.get("charts", []):
        lines.append(f"- `{chart['file']}` - {chart['title']}")
    return "\n".join(lines) + "\n"


def write_html_report(path: Path, summary: dict[str, Any], chart_svgs: list[tuple[str, str]]) -> None:
    clean = summary["cleaning"]
    cards = "".join(
        f'<div class="card"><span class="k">{k.replace("_", " ").title()}</span><strong>{v}</strong></div>'
        for k, v in clean.items()
    )
    col_rows = "".join(
        "<tr><td>{}</td><td><code>{}</code></td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>".format(
            escape(str(c["name"])),
            escape(c["type"]),
            c["non_empty"],
            c["missing"],
            c["distinct"],
            escape(
                f"min {c['min']:,.2f} / mean {c['mean']:,.2f} / max {c['max']:,.2f}"
                if c["type"] in {"integer", "float"}
                else ", ".join(f"{x['value']} ({x['count']})" for x in c.get("top_values", [])[:3])
            ),
        )
        for c in summary["columns"]
    )
    charts_html = "".join(
        f'<section class="chart"><h3>{escape(title)}</h3>{svg}</section>'
        for title, svg in chart_svgs
    )
    group_html = ""
    if summary.get("group_summary"):
        gs = summary["group_summary"]
        head = "".join(f"<th>{escape(c)}</th>" for c in gs["columns"])
        body = "".join(
            "<tr>" + "".join(f"<td>{escape(str(row[c]))}</td>" for c in gs["columns"]) + "</tr>"
            for row in gs["rows"]
        )
        group_html = (
            "<h2>Grouped Summary</h2><div class='table-wrap'><table><thead><tr>"
            + head
            + "</tr></thead><tbody>"
            + body
            + "</tbody></table></div>"
        )
    html = f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Sheet Analysis - {escape(summary['source']['file'])}</title>
<style>
body{{font-family:Segoe UI,Arial,sans-serif;background:#f8fafc;color:#0f172a;margin:0;padding:32px}}
main{{max-width:1120px;margin:0 auto}}
h1{{margin:0 0 6px;font-size:26px}} h2{{font-size:18px;margin:32px 0 12px}}
.meta{{color:#64748b;font-size:13px;margin-bottom:24px}}
.grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px}}
.card{{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:14px;display:flex;flex-direction:column;gap:6px}}
.card .k{{font-size:11px;text-transform:uppercase;letter-spacing:.04em;color:#64748b}}
.card strong{{font-size:20px}}
.table-wrap{{overflow:auto;background:#fff;border:1px solid #e2e8f0;border-radius:10px}}
table{{border-collapse:collapse;width:100%;font-size:13px}}
th,td{{padding:10px 12px;text-align:left;border-bottom:1px solid #f1f5f9}}
th{{background:#f8fafc;color:#475569;font-weight:600}}
code{{background:#f1f5f9;padding:2px 6px;border-radius:4px}}
.charts{{display:grid;grid-template-columns:repeat(auto-fit,minmax(520px,1fr));gap:18px}}
.chart{{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:12px}}
.chart h3{{font-size:14px;margin:4px 8px 8px;color:#334155}}
.chart svg{{max-width:100%;height:auto;display:block}}
</style></head><body><main>
<h1>Sheet Analysis: {escape(summary['source']['file'])}</h1>
<div class="meta">Generated {escape(summary['generated_at'])} &middot; Format {escape(summary['source']['format'])} &middot; Zero-dependency Python stdlib</div>
<h2>Cleaning Log</h2><div class="grid">{cards}</div>
<h2>Column Profile</h2><div class="table-wrap"><table><thead><tr>
<th>Column</th><th>Type</th><th>Non-empty</th><th>Missing</th><th>Distinct</th><th>Summary</th>
</tr></thead><tbody>{col_rows}</tbody></table></div>
{group_html}
<h2>Charts</h2><div class="charts">{charts_html}</div>
</main></body></html>
"""
    path.write_text(html, encoding="utf-8")


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Clean, profile and chart a CSV/TSV/XLSX file using only the Python standard library."
    )
    p.add_argument("input", type=Path, help="Path to .csv, .tsv or .xlsx file")
    p.add_argument("--outdir", type=Path, default=None, help="Output directory (default: <input>_analysis)")
    p.add_argument("--sheet", default=None, help="Worksheet name for .xlsx (default: first sheet)")
    p.add_argument("--encoding", default=None, help="Force text encoding (e.g. utf-8, gb18030)")
    p.add_argument("--delimiter", default=None, help="Force CSV delimiter (e.g. ',', '\\t', ';')")
    p.add_argument("--group", default=None, help="Group-by column(s), comma-separated")
    p.add_argument("--value", default=None, help="Numeric column to aggregate")
    p.add_argument("--agg", default="sum", choices=["sum", "mean", "count", "min", "max"], help="Aggregation function (default: sum)")
    p.add_argument("--top", type=int, default=8, help="Top N categories in bar charts (default: 8)")
    p.add_argument("--bins", type=int, default=8, help="Number of histogram bins (default: 8)")
    p.add_argument("--no-dedupe", action="store_true", help="Keep duplicate rows")
    p.add_argument("--fill-missing", default="none", choices=["none", "zero", "mean", "median", "mode"], help="Fill missing numeric values")
    p.add_argument("--chart", default="auto", choices=["auto", "bar", "hist", "none"], help="Chart mode (default: auto)")
    p.add_argument("--no-report", action="store_true", help="Skip the self-contained HTML report")
    return p


def run(args: argparse.Namespace) -> dict[str, Any]:
    table = load_table(args.input, args.encoding, args.delimiter, args.sheet)
    result = clean_table(table, dedupe=not args.no_dedupe, fill=args.fill_missing)
    outdir = args.outdir or Path(f"{args.input.stem}_analysis")
    charts_dir = outdir / "charts"
    outdir.mkdir(parents=True, exist_ok=True)
    charts_dir.mkdir(parents=True, exist_ok=True)

    write_clean_csv(outdir / "cleaned.csv", result.headers, result.rows)

    profiles = [
        profile_column(name, [row[i] for row in result.rows], result.column_types[name])
        for i, name in enumerate(result.headers)
    ]

    group_cols = [c.strip() for c in args.group.split(",") if c.strip()] if args.group else []
    group_summary = None
    if group_cols:
        cols, entries = group_aggregate(
            result.headers, result.rows, group_cols, args.value, args.agg
        )
        write_group_csv(outdir / "group_summary.csv", cols, entries)
        group_summary = {"columns": cols, "rows": entries}

    chart_specs: list[tuple[str, str]] = []
    chart_meta: list[dict[str, str]] = []
    palettes = ["#2563eb", "#0ea5e9", "#7c3aed", "#059669", "#d97706"]

    def add_chart(filename: str, title: str, svg: str) -> None:
        (charts_dir / filename).write_text(svg, encoding="utf-8")
        chart_specs.append((title, svg))
        chart_meta.append({"file": f"charts/{filename}", "title": title})

    if group_summary and args.chart in {"auto", "bar"}:
        labels = [" / ".join(str(r[c]) for c in group_cols) for r in group_summary["rows"]][: args.top]
        vals = [float(r[group_summary["columns"][-1]]) for r in group_summary["rows"]][: args.top]
        if labels:
            add_chart(
                f"{_slug('_'.join(group_cols))}_{args.agg}.svg",
                f"{args.agg.title()} by {', '.join(group_cols)}",
                horizontal_bar_svg(
                    labels,
                    vals,
                    f"{args.agg.title()} by {', '.join(group_cols)}",
                    f"Source: {args.input.name} | top {len(labels)} groups",
                    palettes[0],
                ),
            )

    numeric_cols = [
        c["name"]
        for c in profiles
        if c["type"] in {"integer", "float"} and not ID_HINT_RE.search(c["name"])
    ]
    if args.chart in {"auto", "hist"} and numeric_cols:
        col = numeric_cols[0]
        vals = [float(row[result.headers.index(col)]) for row in result.rows if row[result.headers.index(col)] is not None]
        if len(vals) >= 2:
            add_chart(
                f"histogram_{_slug(col)}.svg",
                f"Distribution of {col}",
                histogram_svg(vals, f"Distribution of {col}", args.bins, palettes[1]),
            )

    if args.chart in {"auto", "bar"}:
        for col in profiles:
            if col["type"] not in {"text", "boolean"} or ID_HINT_RE.search(col["name"]):
                continue
            if 1 < col["distinct"] <= 20:
                idx = result.headers.index(col["name"])
                counts = Counter(str(row[idx]) for row in result.rows if row[idx] is not None)
                if counts:
                    labels = [k for k, _ in counts.most_common(args.top)]
                    vals = [v for _, v in counts.most_common(args.top)]
                    add_chart(
                        f"top_{_slug(col['name'])}.svg",
                        f"Top categories: {col['name']}",
                        horizontal_bar_svg(
                            labels,
                            vals,
                            f"Top categories: {col['name']}",
                            f"Source: {args.input.name} | row counts",
                            palettes[2],
                        ),
                    )
                    break

    summary = {
        "generated_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
        "source": {
            "file": args.input.name,
            "format": table.source_format,
            "sheet": table.sheet_name,
            "encoding": table.encoding,
            "delimiter": table.delimiter,
        },
        "cleaning": result.log,
        "columns": profiles,
        "group_summary": group_summary,
        "charts": chart_meta,
    }
    (outdir / "summary.json").write_text(
        json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    (outdir / "summary.md").write_text(build_markdown(summary), encoding="utf-8")
    if not args.no_report:
        write_html_report(outdir / "report.html", summary, chart_specs)
    return summary


def main(argv: Iterable[str] | None = None) -> int:
    args = build_parser().parse_args(list(argv) if argv is not None else None)
    try:
        summary = run(args)
    except SheetAnalysisError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2
    log = summary["cleaning"]
    print(f"Source : {summary['source']['file']} ({summary['source']['format']})")
    print(
        f"Rows   : {log['original_rows']} -> {log['final_rows']} "
        f"({log['blank_rows_removed']} blank, {log['duplicate_rows_removed']} duplicates removed)"
    )
    print(f"Columns: {log['final_columns']} | Missing cells: {log['missing_cells_remaining']}")
    print(f"Charts : {len(summary['charts'])}")
    outdir = args.outdir or Path(f"{args.input.stem}_analysis")
    print(f"Output : {outdir.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
