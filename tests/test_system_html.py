import sys
import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook,load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
import build_benchmark_html as h

def synthetic_cost(path,base=13,partial=False):
    w=Workbook();w.remove(w.active)
    for n in ['1-Assumptions','2-BOM','3-ProcessCost','4-Summary','5-Opportunities','6-Sensitivity','7-Evidence']:w.create_sheet(n)
    b=w['2-BOM'];b.append(['Part No','Row Type','Qty per Unit','Price Low','Unit Price (= Base)','Price High','Counted In Total','Counted Amount','Price Method'])
    b.append(['SYN','汇总件',2,8,base,20,'Y',base*2,'M5'])
    s=w['4-Summary'];s.append(['PPT_EXPORT']);s.append(['键','值'])
    for k,v in dict(mat_full=base*2,va_base=4,ppc_low=18,ppc_base=base*2+4,ppc_high=46,unpriced_n=1 if partial else 0,full_row_coverage=.5 if partial else 1,completeness='partial' if partial else 'complete').items():s.append([k,v])
    w.save(path)

class HtmlTests(unittest.TestCase):
    def test_sparse_rows_and_streamed_cache_reads(self):
        from unittest.mock import patch
        from openpyxl.worksheet._read_only import ReadOnlyWorksheet
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'sparse.xlsx';w=Workbook();ws=w.active;ws.title='A-Mech'
            ws['B2']='sparse value';ws['D100']='later row';w.save(p)
            with patch.object(ReadOnlyWorksheet,'__getitem__',side_effect=AssertionError('random worksheet access')):
                book=h.read_book(p)
            self.assertEqual([r['row'] for r in book['sheets']['A-Mech']],[2,100])
            self.assertEqual(book['sheets']['A-Mech'][0]['cells'][1]['ref'],'A-Mech!B2')
    def test_two_assemblies_and_full_tables(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'cost.xlsx'
            for base in [13,19]:
                synthetic_cost(p,base)
                data=h.build_data('Synthetic',should_cost=p)
                self.assertTrue(data['cost']['available'])
                self.assertEqual(data['cost']['export']['ppc_base']['value'],base*2+4)
                html=h.render(data)
                self.assertEqual(html.count('<section id='),8)
                self.assertIn('2-BOM!A2',html)
                self.assertNotIn('https://',html)
                self.assertIn('@media print',html);self.assertIn('@media(max-width:',html)
    def test_injection_is_inert(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'benchmark.xlsx';w=Workbook();w.active.title='A-Mech'
            w.active.append(['M01','</script><img src=x onerror=alert(1)>']);w.save(p)
            text=h.render(h.build_data('</script>',benchmark=p))
            self.assertNotIn('<img src=x',text)
            self.assertIn('\\u003c/script\\u003e',text)
            self.assertIn('&lt;img',text)
    def test_missing_cache_not_zero(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'cost.xlsx';synthetic_cost(p)
            w=load_workbook(p);w['4-Summary']['B3']='=1+2';w.save(p)
            data=h.build_data('Synthetic',should_cost=p)
            self.assertFalse(data['cost']['available'])
            self.assertTrue(data['books']['should_cost']['warnings'])
            self.assertIn('Recalculate',h.render(data))
    def test_invalid_interval_and_partial(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'cost.xlsx';synthetic_cost(p,100)
            self.assertFalse(h.build_data('Synthetic',should_cost=p)['cost']['available'])
            synthetic_cost(p,13,True)
            data=h.build_data('Synthetic',should_cost=p)
            self.assertIn('partial',h.render(data))
    def test_image_active_format_rejected(self):
        with self.assertRaises(ValueError):h.embedded_image(Path('malicious.svg'))

if __name__=='__main__':unittest.main()
