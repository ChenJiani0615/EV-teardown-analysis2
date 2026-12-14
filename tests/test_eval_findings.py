#!/usr/bin/env python3
"""tools/eval_findings.py：走真实 CLI 入口。"""

from __future__ import annotations

import csv
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TOOL = ROOT / "tools" / "eval_findings.py"


def write(path, header, rows):
    with path.open("w", encoding="utf-8", newline="") as h:
        w = csv.writer(h)
        w.writerow(header)
        w.writerows(rows)


class EvalTests(unittest.TestCase):
    def run_tool(self, ref_rows, finding_rows):
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            write(d / "ref.csv", ["Ref ID", "Record IDs", "Keywords", "Title"], ref_rows)
            write(d / "f.csv", ["Finding ID", "Status", "Record IDs", "Observation", "Interface"], finding_rows)
            out = subprocess.run([sys.executable, str(TOOL), "--reference", str(d / "ref.csv"),
                                  "--findings", str(d / "f.csv"), "--json"],
                                 capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(out.returncode, 0, out.stderr)
            return json.loads(out.stdout)

    def test_recall_precision_and_lists(self):
        r = self.run_tool(
            [["R1", "A1", "", "ref one"], ["R2", "", "rib", "ref two"], ["R3", "B9", "locator", "ref three"]],
            [["F001", "finding", "A1,A2", "x", "y"],
             ["F002", "candidate", "C1", "raised rib on face", ""],
             ["F003", "candidate", "Z1", "unrelated", ""],
             ["F004", "no-finding", "A1", "", ""],
             ["F005", "finding", "B9", "plain", "no keyword here"]])
        self.assertEqual(r["reference_hit"], 2)
        self.assertAlmostEqual(r["recall"], 2 / 3)
        self.assertEqual([m["id"] for m in r["missed"]], ["R3"])
        self.assertEqual(r["ledger_total"], 4)
        self.assertEqual(r["unexplained_ledger_rows"], ["F003", "F005"])
        self.assertAlmostEqual(r["precision_lower_bound"], 0.5)

    def test_both_columns_must_hit(self):
        r = self.run_tool([["R1", "A1", "rib", "t"]],
                          [["F001", "finding", "A1", "no match", ""],
                           ["F002", "finding", "A2", "rib", ""]])
        self.assertEqual(r["reference_hit"], 0)

    def test_reference_row_without_keys_is_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            write(d / "ref.csv", ["Ref ID", "Record IDs", "Keywords", "Title"], [["R1", "", "", "t"]])
            write(d / "f.csv", ["Finding ID", "Status", "Record IDs"], [])
            out = subprocess.run([sys.executable, str(TOOL), "--reference", str(d / "ref.csv"),
                                  "--findings", str(d / "f.csv")], capture_output=True, text=True, encoding="utf-8")
            self.assertNotEqual(out.returncode, 0)


if __name__ == "__main__":
    unittest.main(verbosity=1)
