#!/usr/bin/env python3
"""part_table_check 候选种子：用合成清单走 read_rows -> analyze -> render 真实调用链。"""

from __future__ import annotations

import csv
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / ".github" / "skills" / "ev-teardown-benchmark" / "scripts"))
import part_table_check as ptc  # noqa: E402

HEADER = ["CS Part", "Name", "Quantity", "Total Weight (kg)", "Material Group", "Material Species", "Thickness (T)"]


def rows_to_result(rows):
    with tempfile.TemporaryDirectory() as d:
        p = Path(d) / "parts.csv"
        with p.open("w", encoding="utf-8", newline="") as h:
            w = csv.writer(h)
            w.writerow(HEADER)
            w.writerows(rows)
        return ptc.analyze(ptc.read_rows(p))


def kinds(result):
    return {s["kind"] for s in result["candidate_seeds"]}


class SeedTests(unittest.TestCase):
    def test_fixture_to_device_ratio_not_integer(self):
        r = rows_to_result([
            ["L1", "Locator, Unit Cooling Plate", "16", "0.032", "Metal", "Steel Unknown", ""],
            ["M1", "MOSFET, Unit Power Module", "12", "0.720", "Mixed Material", "Copper Unknown", ""],
        ])
        self.assertIn("数量比非整数", kinds(r))
        r = rows_to_result([
            ["L1", "Locator, Unit Cooling Plate", "24", "0.048", "Metal", "Steel Unknown", ""],
            ["M1", "MOSFET, Unit Power Module", "12", "0.720", "Mixed Material", "Copper Unknown", ""],
        ])
        self.assertNotIn("数量比非整数", kinds(r))

    def test_near_duplicate_part_numbers_and_thickness(self):
        r = rows_to_result([
            ["B1", "Bracket, Unit Busbar", "1", "0.050", "Plastic", "PBT-GF30", "2.0"],
            ["B2", "Bracket 2, Unit Busbar", "1", "0.052", "Plastic", "PBT-GF30", "3.0"],
        ])
        self.assertIn("近似异号件", kinds(r))
        self.assertIn("多种厚度", kinds(r))

    def test_plate_count_vs_ports(self):
        plates = [[f"P{i}", f"Plate {i}, Unit Cooling", "1", "0.2", "Metal", "Copper Unknown", ""] for i in range(1, 4)]
        r = rows_to_result(plates + [["A1", "Adapter, Unit Coolant Inlet", "1", "0.02", "Plastic", "PA66", ""]])
        self.assertIn("板数与接口数", kinds(r))

    def test_conductive_fixture_and_clean_list(self):
        r = rows_to_result([["H1", "Holder, Unit Plate", "4", "0.008", "Metal", "Copper Unknown", ""]])
        self.assertIn("定位件用导电金属", kinds(r))
        r = rows_to_result([["C1", "Cover, Unit", "1", "0.5", "Metal", "Aluminium Unknown", ""]])
        self.assertEqual(r["candidate_seeds"], [])
        self.assertIn("清单算术未触发种子", ptc.render(r))

    def test_seeds_rendered_with_obligation(self):
        r = rows_to_result([["H1", "Holder, Unit Plate", "4", "0.008", "Metal", "Copper Unknown", ""]])
        text = ptc.render(r)
        self.assertIn("Finding 候选种子", text)
        self.assertIn("不得沉默跳过", text)


if __name__ == "__main__":
    unittest.main(verbosity=1)
