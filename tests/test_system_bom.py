import csv
import sys
import tempfile
import unittest
import subprocess
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from build_should_cost_workbook_v1x import load_leaves

class IdentityTests(unittest.TestCase):
    def load(self, rows):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / 'bom.csv'
            with p.open('w', newline='', encoding='utf-8') as f:
                w = csv.DictWriter(f, fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
            return load_leaves(p)

    def test_explicit_row_mass_converted_once(self):
        rows=[{"CS Part":"A","Quantity":"4","Part Weight":"0.4","Part Weight Basis":"row-total","Fastener Weight":"0.02","Fastener Weight Role":"reference","Mass Evidence":"synthetic: separate fastener position confirmed"}, {"CS Part":"S","Quantity":"4","Part Weight":"0.02","Part Weight Basis":"row-total","Fastener Weight":"","Fastener Weight Role":"","Mass Evidence":""}]
        result=self.load(rows)
        self.assertAlmostEqual(result[0]["net_weight"],.1)
        self.assertAlmostEqual(sum(x["net_weight"]*x["qty"] for x in result),.42)
        rows[0]["Mass Evidence"]=""
        self.assertEqual(self.load(rows)[0]["mass_basis"],"unresolved fastener mass")

    def test_normalized_checker_excludes_reference_fastener_weight(self):
        import importlib.util
        root=Path(__file__).resolve().parents[1]
        spec=importlib.util.spec_from_file_location('part_table_check',root/'.github/skills/ev-teardown-benchmark/scripts/part_table_check.py')
        check=importlib.util.module_from_spec(spec);spec.loader.exec_module(check)
        body=dict(cs_part='A',record_id='A1',qty=4,part_weight=.1,total_weight=.4,part_weight_basis='per-unit',fastener_weight=.02,fastener_role='reference',mass_evidence='synthetic matching fastener row',material_group='Metal',material_species='Steel')
        fast=dict(cs_part='S',record_id='S1',qty=4,part_weight=.005,total_weight=.02,part_weight_basis='per-unit',material_group='Metal',material_species='Steel')
        result=check.analyze([body,fast])
        self.assertAlmostEqual(result['total_mass_kg'],.42)
        self.assertTrue(result['mass_basis_verified'])
        self.assertFalse(check.analyze([dict(body,mass_evidence=''),fast])['mass_basis_verified'])

    def test_multilevel_qty_and_unknown_mass(self):
        fields = ['CS Part','Quantity','Quantity Basis','Parent Part No']
        rows = [dict(zip(fields, r)) for r in [('A','2','',''),('B','3','per parent','A'),('C','4','per parent','B')]]
        result = self.load(rows)
        self.assertEqual([r['qty'] for r in result], [2,6,24])
        self.assertIsNone(result[2]['net_weight'])

    def test_duplicate_part_without_identity_rejected(self):
        with self.assertRaisesRegex(ValueError, 'ambiguous'):
            self.load([{'CS Part':'A','Quantity':'1'},{'CS Part':'A','Quantity':'2'}])

    def test_positions_preserved(self):
        result = self.load([{'CS Part':'A','Quantity':'1','Record ID':'P1'}, {'CS Part':'A','Quantity':'2','Record ID':'P2'}])
        self.assertEqual([r['record_id'] for r in result], ['P1','P2'])

    def test_cycle_rejected_even_with_unit_quantities(self):
        with self.assertRaisesRegex(ValueError,'cyclic'):
            self.load([{'CS Part':'A','Quantity':'1','Parent Part No':'B'},
                       {'CS Part':'B','Quantity':'1','Parent Part No':'A'}])

    def test_wide_export_keeps_unweighed_and_unexpanded_leaf(self):
        from openpyxl import Workbook
        from openpyxl.utils import column_index_from_string as col
        import teardown_xlsx as tx
        root=Path(__file__).resolve().parents[1]
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'source.xlsx';out=Path(d)/'leaves.csv'
            w=Workbook();ws=w.active;ws.title=tx.SHEET
            for k,letter in tx.COLS.items():ws.cell(3,col(letter),k)
            for r,part,name,ptype in [(4,'P','Top','Assembly'),(5,'A','Unweighed','Composite'),(6,'B','Module','Assembly')]:
                ws.cell(r,col('G'),'Scope');ws.cell(r,col('H'),'Top')
                if r>4:ws.cell(r,col('I'),name)
                for k,v in dict(cs_part=part,name=name,part_type=ptype,qty=2).items():ws.cell(r,col(tx.COLS[k]),v)
            w.save(p)
            run=subprocess.run([sys.executable,str(root/'tools/build_leaf_list.py'),'--workbook',str(p),'--top','Top','--out',str(out)],capture_output=True)
            self.assertEqual(run.returncode,0,run.stderr)
            with out.open(encoding='utf-8-sig') as f:rows=list(csv.DictReader(f))
            self.assertEqual(len(rows),2)
            self.assertEqual(rows[0]['Total Weight (kg)'],'')
            self.assertEqual(rows[0]['Parent Record ID'],'ROW-4')
            self.assertEqual(rows[1]['Record Role'],'unexpanded assembly')
            self.assertIn(b'input=3',run.stdout)
            from build_should_cost_workbook_v1x import load_attrs,load_prices,build
            from openpyxl import load_workbook
            leaves=load_leaves(out)
            self.assertEqual([r['part'] for r in leaves],['A','B'])
            self.assertEqual([r['record_id'] for r in leaves],['ROW-5','ROW-6'])
            attrs=d if isinstance(d,Path) else Path(d)
            attrfile=attrs/'legacy-attrs.csv';pricefile=attrs/'legacy-prices.csv'
            attrfile.write_text('CS Part,Procurement Object,AL (kg)\nA,自制件,0.1\n',encoding='utf-8')
            pricefile.write_text('CS Part,Price Low (CNY),Price Base (CNY),Price High (CNY),Price Type,Price Basis,Source Date,Delivery Term,Purchase Qty\nB,10,13,20,Quotation,synthetic supplier quotation,2026-12-07,finished piece,1000\n',encoding='utf-8')
            cost=attrs/'cost.xlsx';build(leaves,cost,attrs=load_attrs(attrfile),prices=load_prices(pricefile),catalog=dict(rows=[],by_key={},by_parent={}))
            wb=load_workbook(cost);ws=wb['2-BOM'];headers={c.value:c.column for c in ws[4]}
            self.assertEqual([ws.cell(r,headers['Part No']).value for r in [5,6]],['A','B'])
            self.assertEqual([ws.cell(r,headers['Price Method']).value for r in [5,6]],['M2','M1'])
            self.assertEqual(ws.cell(5,headers['Record ID']).value,'ROW-5')
            self.assertEqual(ws.cell(5,headers['Parent Part No']).value,'P')
            wb.close()

    def test_per_parent_outside_leaf_scope_is_blocked(self):
        with self.assertRaisesRegex(ValueError,'missing parent'):
            self.load([{'CS Part':'A','Record ID':'ROW-5','Quantity':'2','Quantity Basis':'per parent','Parent Part No':'P','Parent Record ID':'ROW-4'}])

    def test_standard_positions_do_not_generate_prices(self):
        root=Path(__file__).resolve().parents[1]
        with tempfile.TemporaryDirectory() as d:
            d=Path(d)
            inputs={'subtree':(['cs_part','part_type','qty'],[['SYN-S','Standard','2'],['SYN-S','Standard','3']]),
                    'leaves':(['CS Part','Name','Quantity'],[]),'attrs':(['CS Part'],[]),'prices':(['CS Part','Price Low (CNY)'],[])}
            command=[sys.executable,str(root/'tools/extend_leaves_with_standard_parts.py')]
            for key,(fields,rows) in inputs.items():
                p=d/(key+'.csv')
                with p.open('w',newline='',encoding='utf-8') as f:
                    w=csv.writer(f);w.writerow(fields);w.writerows(rows)
                command.extend(['--'+key,str(p)])
            command.extend(['--prefix',str(d/'result')])
            run=subprocess.run(command,capture_output=True)
            self.assertEqual(run.returncode,0,run.stderr)
            with (d/'result-leaves-v3.csv').open(encoding='utf-8-sig') as f:rows=list(csv.DictReader(f))
            self.assertEqual([r['Quantity'] for r in rows],['2','3'])
            self.assertEqual(len({r['Record ID'] for r in rows}),2)
            with (d/'result-price-evidence-v7.csv').open(encoding='utf-8-sig') as f:self.assertEqual(list(csv.DictReader(f)),[])

if __name__ == '__main__': unittest.main()
