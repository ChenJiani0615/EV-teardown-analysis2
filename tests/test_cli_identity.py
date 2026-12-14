"""Identity through the two production CLI entry points, without build() shortcuts."""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
import build_benchmark_html as h
ROOT=Path(__file__).resolve().parents[1]

class CliIdentityTests(unittest.TestCase):
    def setUp(self):
        (ROOT/"reports"/"_drafts").mkdir(exist_ok=True)

    def command(self,*args):
        result=subprocess.run([sys.executable,*map(str,args)],cwd=ROOT,capture_output=True)
        self.assertEqual(result.returncode,0,result.stderr.decode(errors='replace'))

    def test_explicit_cli_identity_and_mismatch(self):
        with tempfile.TemporaryDirectory(dir=ROOT/"reports"/"_drafts") as d:
            d=Path(d);md=d/'benchmark.md';bench=d/'benchmark.xlsx';cost=d/'cost.xlsx'
            def benchmark(product='SYN-CLI',scope='whole assembly'):
                md.write_text(f'## 0. 对象、证据范围与关键不确定项\n\nProduct ID: {product}\n\nScope ID: {scope}\n\n## A. 机械结构分析表\n\n| ID | Evidence |\n|---|---|\n| M01 | Synthetic |\n',encoding='utf-8')
                self.command(ROOT/'tools/export_report.py',md,'--xlsx',bench,'--alias-names','--overwrite')
            benchmark()
            self.command(ROOT/'tools/build_should_cost_workbook_v1x.py','--bom',ROOT/'tests/fixtures/system/winding-bom.csv',
                         '--prices',ROOT/'tests/fixtures/system/winding-prices.csv','--out',cost,
                         '--product','Display label','--product-id','SYN-CLI','--scope-id','whole assembly')
            self.assertEqual(h.build_data('Report',bench,cost)['source_check']['status'],'verified')
            benchmark(scope='controller only')
            with self.assertRaisesRegex(ValueError,'scope_id mismatch'):h.build_data('Report',bench,cost)
            benchmark(product='OTHER')
            with self.assertRaisesRegex(ValueError,'product_id mismatch'):h.build_data('Report',bench,cost)

    def test_legacy_cli_leaves_identity_unverified(self):
        with tempfile.TemporaryDirectory(dir=ROOT/"reports"/"_drafts") as d:
            d=Path(d);md=d/'benchmark.md';bench=d/'benchmark.xlsx';cost=d/'cost.xlsx'
            md.write_text('## 0. 对象、证据范围与关键不确定项\n\nProduct ID: SYN-CLI\n\nScope ID: whole assembly\n',encoding='utf-8')
            self.command(ROOT/'tools/export_report.py',md,'--xlsx',bench,'--alias-names','--overwrite')
            self.command(ROOT/'tools/build_should_cost_workbook_v1x.py','--bom',ROOT/'tests/fixtures/system/winding-bom.csv','--out',cost)
            self.assertEqual(h.build_data('Report',bench,cost)['source_check']['status'],'unverified')

if __name__=='__main__':unittest.main()
