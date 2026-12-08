"""Synthetic presentation regressions: verify value/formula/format invariance."""
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
from openpyxl import load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"tools"))
import export_report
import build_should_cost_workbook_v1x as cost
from test_review_integration import prepare

def snapshot(path):
    w=load_workbook(path,data_only=False)
    try:
        return {ws.title:{c.coordinate:(c.value,c.data_type,c.number_format)
                    for row in ws.iter_rows() for c in row if c.value is not None}
                for ws in w.worksheets}, (w.properties.identifier,w.properties.subject)
    finally:w.close()

class ExcelReadabilityTests(unittest.TestCase):
    def test_benchmark_header_wrap_and_filter(self):
        with tempfile.TemporaryDirectory() as td:
            path=Path(td)/"benchmark.xlsx"
            md="""## A. 机械结构分析表

| 题目 | 基准 | 优点 | 缺点 | 启发 |
|---|---|---|---|---|
| M01 Synthetic feature<br>观察事实 | route | 本品：潜在收益 | 本品：风险 | Validate the candidate against the drawing. |
"""
            export_report.write_xlsx(export_report.parse_blocks(md),path,alias_names=True)
            w=load_workbook(path)
            try:
                ws=w["A-Mech"]
                assert ws["A4"].value=="M01 Synthetic feature\n观察事实",ws["A4"].value
                self.assertEqual(ws.freeze_panes,"B4")
                self.assertEqual(ws.auto_filter.ref,"A3:E4")
                self.assertTrue(ws["A4"].alignment.wrap_text)
                self.assertGreaterEqual(ws["A4"].font.sz,11)
                self.assertGreater(ws.row_dimensions[4].height,25)
                self.assertFalse(ws.sheet_view.showGridLines)
                self.assertEqual(ws["A3"].fill.fgColor.rgb[-6:],"203A58")
            finally:w.close()

    def test_cost_presentation_preserves_every_nonempty_cell(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            # Same generator/inputs, style on versus style no-op. Folder names and
            # workbook filenames are stable across runs; no actual business data.
            prepare(root/"styled","winding")
            with patch.object(cost,"format_should_cost",lambda *a,**k:None):
                prepare(root/"plain","winding")
            for stage in ("before","after"):
                p=root/"styled"/(stage+".xlsx")
                self.assertEqual(snapshot(p),snapshot(root/"plain"/(stage+".xlsx")))
                w=load_workbook(p)
                try:
                    self.assertEqual(w.active.title,"4-Summary")
                    self.assertEqual(w["2-BOM"].freeze_panes,"D5")
                    self.assertTrue(w["2-BOM"].auto_filter.ref.startswith("A4:"))
                    self.assertEqual(w["2-BOM"].column_dimensions["Q"].outlineLevel,1)
                    self.assertFalse(w["2-BOM"].column_dimensions["Q"].hidden)
                    self.assertEqual(w["2-BOM"]["M5"].number_format,'#,##0.00')
                    self.assertGreaterEqual(w["2-BOM"]["C5"].font.sz,11)
                    self.assertFalse(w["4-Summary"].sheet_view.showGridLines)
                finally:w.close()

if __name__=="__main__":unittest.main()
