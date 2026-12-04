#!/usr/bin/env python3
"""回归：全件出价、父子计入、预留抵扣、VA 和四表门禁。"""
from __future__ import annotations

import csv
import importlib.util
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]


def module(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    obj = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(obj)
    return obj


cost = module("cost_revised", ROOT / "tools/build_should_cost_workbook_v1x.py")
catalog_mod = module("catalog_revised", ROOT / "tools/catalog_v1x.py")
gate = module("gate_revised", ROOT / ".github/skills/ev-teardown-benchmark/scripts/benchmark_basis_check.py")


def main():
    catalog = catalog_mod.load_catalog(ROOT / "data/benchmark/benchmark-price-catalog-v1x.csv")
    set_row = catalog["by_key"]["dclink_set_LCV"]
    assert catalog_mod._convert(set_row, {})[:2] == (set_row["low"], set_row["high"])

    with tempfile.TemporaryDirectory() as td:
        work = Path(td)
        bom = work / "bom.csv"
        with bom.open("w", encoding="utf-8-sig", newline="") as fh:
            fields = ["CS Part", "Name", "Quantity", "Part Weight", "Material Group",
                      "Material Species", "Parent Part No", "Quantity Basis"]
            writer = csv.DictWriter(fh, fieldnames=fields)
            writer.writeheader()
            writer.writerows([
                {"CS Part": "P", "Name": "Connector Assembly", "Quantity": "2",
                 "Material Group": "EE Components", "Material Species": "Connector"},
                {"CS Part": "C", "Name": "Connector Insert", "Quantity": "2",
                 "Material Group": "EE Components", "Material Species": "Connector",
                 "Parent Part No": "P", "Quantity Basis": "per parent"},
                {"CS Part": "F", "Name": "Screw M4", "Quantity": "3",
                 "Material Group": "Metal", "Material Species": "Steel"},
                {"CS Part": "A", "Name": "Adhesive", "Quantity": "1",
                 "Material Group": "Chem", "Material Species": "Sealants"},
                {"CS Part": "U", "Name": "Unknown electronic assembly", "Quantity": "",
                 "Material Group": "EE Components", "Material Species": "EE Components"},
            ])
        leaves = cost.load_leaves(bom)
        assert leaves[-1]["qty"] == 1 and leaves[-1]["qty_assumed"]
        assert leaves[1]["qty"] == 4 and "每台" in leaves[1]["qty_basis"]
        anonymous = work / "anonymous.csv"
        anonymous.write_text("CS Part,Quantity,Material Group\n,0,EE Components\n", encoding="utf-8")
        anon = cost.load_leaves(anonymous)[0]
        assert anon["part"].startswith("UNIDENTIFIED-ROW-") and anon["id_assumed"]
        evidence = {key: {"low": lo, "high": hi, "basis": "测试报价",
                          "purch_qty": "1000"}
                    for key, lo, hi in (("P", 100, 120), ("C", 40, 50),
                                        ("F", 1, 2), ("A", 3, 4))}
        out = work / "test.xlsx"
        result = cost.build(leaves, out, catalog=catalog, prices=evidence)
        assert result["priced"] == 5 and result["unpriced"] == 0
        wb = load_workbook(out)
        assert wb.calculation.fullCalcOnLoad and wb.calculation.forceFullCalc
        bom_ws = wb["2-BOM"]
        head = {bom_ws.cell(4, col).value: col for col in range(1, 29)}
        rows = {bom_ws.cell(row, head["Part No"]).value: row for row in range(5, 12)}
        val = lambda part, column: bom_ws.cell(rows[part], head[column]).value
        assert val("P", "Counted In Total") == "Y"
        assert val("C", "Counted In Total") == "N"
        assert val("C", "Level") == "P/C"
        assert val("C", "Qty per Unit") == 4
        assert val("C", "Unit Price (= Base)") > 0
        assert any(bom_ws.cell(row, 1).value == "P" and
                   bom_ws.cell(row, 7).data_type == "f"
                   for row in range(12, bom_ws.max_row + 1))
        assert val("U", "Price Method") == "M5"
        assert val("U", "Price Low") > 0 and val("U", "Price High") > val("U", "Price Low")
        assert "规划暂估" in val("U", "Unit Price Basis")
        assert "暂定 1" in val("U", "Quantity Basis")
        assert "暂估" in val("U", "Counted Note")
        chem = val("RESERVE-CHEM", "Unit Price (= Base)")
        fast = val("RESERVE-FAST", "Unit Price (= Base)")
        assert f"$Y${rows['A']}" in chem and f"$Y${rows['F']}" in fast
        assert f"$Y${rows['C']}" not in chem + fast
        va = wb["3-ProcessCost"]
        labels = {va.cell(row, 1).value: row for row in range(1, va.max_row + 1)}
        total_formula = va.cell(labels["VA 合计"], 4).value
        assert f"D{labels['MOH（VA 内部拆分，不叠加）']}" not in total_formula
        assert total_formula.endswith(f":D{labels['MOH（VA 内部拆分，不叠加）'] - 1})")
        summary = wb["4-Summary"]
        exports = {summary.cell(row, 1).value: summary.cell(row, 2).value
                   for row in range(1, summary.max_row + 1)}
        assert exports["qty_assumed_n"] == 1 and exports["id_assumed_n"] == 0
        sensitivity = wb["6-Sensitivity"]
        qty_row = next(row for row in range(5, sensitivity.max_row + 1)
                       if sensitivity.cell(row, 1).value == "暂估数量各 +1（增量）")
        assert f"$M${rows['U']}" in sensitivity.cell(qty_row, 5).value
        wb.close()

        # 三种真实表名均能识别；空表不能通过。
        for names in (gate.BENCH_SHEETS, gate.BENCH_SHEETS_PREFIXED,
                      gate.BENCH_SHEETS_CHINESE):
            book = Workbook()
            book.active.title = names[0]
            book.create_sheet(names[1])
            book.create_sheet(names[2])
            assert gate.find_bench_sheets(book) == names
        issues, stats = [], {"blank": 0, "not_3part": 0, "vague_route": 0,
                             "bad_source": 0, "ref_in_bench": 0}
        gate.check_cell("路线｜｜〔出处：〕", "A", 5, None, issues, stats)
        assert stats["not_3part"] == 1 and stats["bad_source"] == 1

        gate_file = ROOT / ".github/skills/ev-teardown-benchmark/scripts/benchmark_basis_check.py"
        check_book = Workbook()
        check_book.active.title = "A. 机械结构分析表"
        check_book.create_sheet("B. 材料应用分析表")
        check_book.create_sheet("C. 成本构成分析表")
        check_path = work / "bench.xlsx"
        check_book.save(check_path)
        result = subprocess.run([sys.executable, str(gate_file), str(check_path)],
                                capture_output=True, text=True, encoding="utf-8", errors="replace")
        assert result.returncode == 1 and "没有可检查" in result.stdout
        for sheet, topic in zip(check_book.worksheets, ("M01 机械", "MAT01 材料", "C01 成本")):
            sheet.append([topic, "明确路线｜同等功能范围｜〔模型先验，未核验〕", "优点", "缺点"])
        check_book.create_sheet("D. 总装工艺流程表").append(
            ["D01", "总成", "安装", "前置：无（起始步骤）；候选路线"])
        check_book.create_sheet("结论").append(["本次基准主要来自模型先验，未经外部核验"])
        check_book.save(check_path)
        result = subprocess.run([sys.executable, str(gate_file), str(check_path)],
                                capture_output=True, text=True, encoding="utf-8", errors="replace")
        assert result.returncode == 0, result.stdout + result.stderr
        d = check_book["D. 总装工艺流程表"]
        d.append(["D02", "内部件", "安装", "前置：D03；候选路线"])
        d.append(["D03", "外壳", "闭合", "前置：D01；候选路线"])
        check_book.save(check_path)
        result = subprocess.run([sys.executable, str(gate_file), str(check_path)],
                                capture_output=True, text=True, encoding="utf-8", errors="replace")
        assert result.returncode == 1 and "顺序矛盾" in result.stdout
    print("revised invariants: PASS")


if __name__ == "__main__":
    main()
