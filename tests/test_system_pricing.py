import sys
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
import build_should_cost_workbook_v1x as g

class PricingTests(unittest.TestCase):
    def setUp(self):
        self.lf = dict(part='SYN', name='unknown electronic object', species='Copper', group='EE', net_weight=1, length=0,width=0)
        self.ev = dict(low=8,base=13,high=20,price_type='Parametric Estimate',basis='synthetic: material 6 + winding 5 + delivery 2; low 4+3+1; high 9+8+3',deliv='finished piece',date='2026',unit='CNY/piece')
        self.cat = dict(rows=[],by_key={},by_parent={})
    def test_mechanical_head_not_electronics_context(self):
        for context in ('PCB', 'Current Sensor'):
            lf=dict(self.lf, name='Cover, '+context, species='Steel', group='Metal', net_weight=.1)
            result=g.resolve_price(lf,{'object':'自制件','splits':{'STEEL (kg)':.1}},None,self.cat)
            self.assertEqual(result['method'],'M2')
        lf=dict(self.lf,name='PCB, Cover',group='EE',species='FR4')
        self.assertNotEqual(g.resolve_price(lf,{'object':'自制件','splits':{'STEEL (kg)':.1}},None,self.cat)['method'],'M2')

    def test_strict_m5_breakdown_and_cold_plate(self):
        lf=dict(self.lf,name='Cold plate, controller',species='Copper',group='Metal')
        ev=dict(self.ev,strict_m5=True,purch_qty='synthetic 1000 units',m5_model='cold_plate')
        self.assertIsNone(g.resolve_price(lf,{},ev,self.cat)['base'])
        rows=[dict(category=k,name=k,low=a,base=b,high=c,source='synthetic scenario, not quote',calculation='explicit synthetic unit cost')
              for k,a,b,c in [('material',4,6,9),('forming',3,5,8),('inspection',1,2,3)]]
        ev['m5_breakdown']=rows
        self.assertEqual(g.resolve_price(lf,{},ev,self.cat)['base'],13)
        self.assertIsNone(g.resolve_price(lf,{},dict(ev,m5_model='metal'),self.cat)['base'])
        self.assertIsNone(g.resolve_price(lf,{},dict(ev,base=14),self.cat)['base'])
        self.assertIsNone(g.resolve_price(lf,{},dict(ev,m5_breakdown=rows[:2]),self.cat)['base'])

    def test_preserve_model_base(self):
        p=g.resolve_price(self.lf,{},self.ev,self.cat)
        self.assertEqual((p['method'],p['base']),('M5',13))
    def test_invalid_ranges(self):
        for changes in [dict(base=100),dict(low=-1),dict(high=float('nan')),dict(base=float('inf'))]:
            p=g.resolve_price(self.lf,{},dict(self.ev,**changes),self.cat)
            self.assertIsNone(p['base'])
    def test_unknown_evidence_not_quote(self):
        self.assertNotEqual(g.resolve_price(self.lf,{},dict(self.ev,price_type='unknown'),self.cat)['method'],'M1')
    def test_m4_beats_model(self):
        from unittest.mock import patch
        hit=dict(method='M4',low=100,base=100,high=100,complete=True)
        with patch.object(g,'_resolve_default',return_value=hit):
            self.assertEqual(g.resolve_price(self.lf,{},self.ev,self.cat)['base'],100)
    def test_functional_copper_not_mass_price(self):
        self.assertIsNone(g.resolve_price(self.lf,{},None,g.load_catalog())['base'])

    def test_real_catalog_priority_and_constraints(self):
        template=g.load_catalog()['rows'][0]
        row=dict(template,key='synthetic',prefix=['unknown electronic object'],sp_in=[],sp_out=[],
                 use='Fill',basis_unit='CNY/piece',qty_basis='per piece',method='M4',low=100,high=100,
                 req_attr='',subtier_of='',source='synthetic source',src_date='2026-12-07',typical=None,typical_src='',anchor='Benchmarked')
        def catalog(r):return dict(rows=[r],by_key={r['key']:r},by_parent={})
        result=g.resolve_price(self.lf,{},self.ev,catalog(row))
        self.assertEqual((result['method'],result['base']),('M4',100))
        for changes in [dict(use='Calibration'),dict(req_attr='voltage=800'),dict(sp_in=['ceramic']),dict(basis_unit='CNY/set'),dict(high=float('inf'))]:
            result=g.resolve_price(self.lf,{},None,catalog(dict(row,**changes)))
            self.assertIsNone(result['base'],changes)

if __name__=='__main__': unittest.main()
