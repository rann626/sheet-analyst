#!/usr/bin/env python3
"""Standard-library unit tests for analyze_sheet.py."""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import analyze_sheet as a  # noqa: E402


class SheetAnalystTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.outdir = Path(self.tmp.name) / "out"
        self.csv = ROOT / "examples" / "sales.csv"
        self.xlsx = ROOT / "examples" / "sales.xlsx"

    def args(self, input_path: Path, **kwargs):
        defaults = {
            "input": input_path,
            "outdir": self.outdir,
            "sheet": None,
            "encoding": None,
            "delimiter": None,
            "group": None,
            "value": None,
            "agg": "sum",
            "top": 8,
            "bins": 8,
            "no_dedupe": False,
            "fill_missing": "none",
            "chart": "auto",
            "no_report": False,
        }
        defaults.update(kwargs)
        return a.argparse.Namespace(**defaults)

    def test_csv_cleaning_and_types(self) -> None:
        table = a.load_table(self.csv)
        result = a.clean_table(table)
        self.assertEqual(result.headers[0], "order_id")
        self.assertEqual(result.log["original_rows"], 24)
        self.assertEqual(result.log["blank_rows_removed"], 1)
        self.assertEqual(result.log["duplicate_rows_removed"], 1)
        self.assertEqual(result.log["final_rows"], 22)
        self.assertEqual(result.log["missing_cells_remaining"], 3)
        self.assertEqual(result.column_types["date"], "date")
        self.assertEqual(result.column_types["units"], "integer")
        self.assertEqual(result.column_types["amount"], "float")
        self.assertEqual(result.column_types["region"], "text")

    def test_group_aggregation(self) -> None:
        result = a.clean_table(a.load_table(self.csv))
        cols, rows = a.group_aggregate(
            result.headers, result.rows, ["region"], "amount", "sum"
        )
        self.assertEqual(cols, ["region", "sum_amount"])
        totals = {r["region"]: r["sum_amount"] for r in rows}
        self.assertEqual(round(totals["East"], 2), 2596.9)
        self.assertEqual(round(totals["West"], 2), 2503.0)
        self.assertEqual(round(totals["North"], 2), 2257.5)
        self.assertEqual(round(totals["South"], 2), 1112.5)

    def test_xlsx_matches_csv(self) -> None:
        csv_res = a.clean_table(a.load_table(self.csv))
        xlsx_res = a.clean_table(a.load_table(self.xlsx))
        self.assertEqual(csv_res.headers, xlsx_res.headers)
        self.assertEqual(csv_res.column_types, xlsx_res.column_types)
        self.assertEqual(csv_res.log["final_rows"], xlsx_res.log["final_rows"])
        self.assertEqual(csv_res.log["missing_cells_remaining"], xlsx_res.log["missing_cells_remaining"])
        _, csv_groups = a.group_aggregate(csv_res.headers, csv_res.rows, ["region"], "amount", "sum")
        _, xlsx_groups = a.group_aggregate(xlsx_res.headers, xlsx_res.rows, ["region"], "amount", "sum")
        self.assertEqual(csv_groups, xlsx_groups)

    def test_full_cli_outputs(self) -> None:
        summary = a.run(self.args(self.csv, group="region", value="amount", agg="sum"))
        for name in ("cleaned.csv", "summary.json", "summary.md", "report.html", "group_summary.csv"):
            self.assertTrue((self.outdir / name).is_file(), name)
        payload = json.loads((self.outdir / "summary.json").read_text(encoding="utf-8"))
        self.assertEqual(payload["cleaning"]["final_rows"], 22)
        self.assertGreaterEqual(len(payload["charts"]), 2)
        for chart in payload["charts"]:
            svg = (self.outdir / chart["file"]).read_text(encoding="utf-8")
            self.assertIn("<svg", svg)
            self.assertIn("</svg>", svg)
        html = (self.outdir / "report.html").read_text(encoding="utf-8")
        self.assertIn("Cleaning Log", html)
        self.assertIn("Grouped Summary", html)

    def test_fill_missing_numeric(self) -> None:
        summary = a.run(self.args(self.csv, fill_missing="mean"))
        self.assertEqual(summary["cleaning"]["missing_values_filled"], 1)
        self.assertEqual(summary["cleaning"]["missing_cells_remaining"], 2)

    def test_gb18030_and_semicolon(self) -> None:
        p = Path(self.tmp.name) / "cn.csv"
        p.write_bytes("城市;销售额\n北京;120\n上海;80\n北京;30\n".encode("gb18030"))
        table = a.load_table(p)
        self.assertEqual(table.source_format, "csv")
        self.assertEqual(table.delimiter, ";")
        self.assertEqual(table.encoding, "gb18030")
        result = a.clean_table(table)
        self.assertEqual(result.column_types["销售额"], "integer")
        _, rows = a.group_aggregate(result.headers, result.rows, ["城市"], "销售额", "sum")
        self.assertEqual(rows[0]["sum_销售额"], 150)

    def test_errors(self) -> None:
        with self.assertRaises(a.SheetAnalysisError):
            a.load_table(Path(self.tmp.name) / "missing.csv")
        bad = Path(self.tmp.name) / "data.xls"
        bad.write_text("x", encoding="utf-8")
        with self.assertRaises(a.SheetAnalysisError):
            a.load_table(bad)
        result = a.clean_table(a.load_table(self.csv))
        with self.assertRaises(a.SheetAnalysisError):
            a.group_aggregate(result.headers, result.rows, ["no_such_col"], "amount", "sum")


if __name__ == "__main__":
    unittest.main()
