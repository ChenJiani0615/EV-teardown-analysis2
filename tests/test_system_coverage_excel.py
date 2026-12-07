"""Optional Excel proof of shared coverage predicates, not a formula-string test."""
import argparse
import sys
from pathlib import Path
from openpyxl import load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
import build_should_cost_workbook_v1x as g
import build_benchmark_html as h

def main():
    ap=argparse.ArgumentParser();ap.add_argument('--run',action='store_true');ap.add_argument('--out',type=Path,default=Path('system-validation'));a=ap.parse_args()
    if not a.run:print('SKIP: requires --run and desktop Excel COM');return
    import win32com.client
    a.out.mkdir(parents=True,exist_ok=True)
    def leaf(part,qty,mass,parent=''):
        return dict(part=part,record_id=part,name='Synthetic functional object',qty=qty,net_weight=mass,total_weight=mass*qty,group='EE',species='Copper',length=0,width=0,parent=parent,qty_basis='per unit')
    price=dict(low=8,base=13,high=20,price_type='Parametric Estimate',basis='synthetic material 4/6/9 + supplier winding 3/5/8 + delivery 1/2/3',date='2026-12-07',deliv='finished piece')
    empty=dict(rows=[],by_key={},by_parent={})
    cases=[('mass-half',[leaf('A',10,.1),leaf('B',1,1)],{'A':price},'partial',.5,.5),
           ('mass-full',[leaf('A',10,.1),leaf('B',1,1)],{'A':price,'B':price},'complete',1,1),
           ('parent-priced',[leaf('A',1,1),leaf('B',2,.1,'A')],{'A':price},'complete',.5,None),
           ('parent-missing',[leaf('A',1,1),leaf('B',2,.1,'A')],{'B':price},'partial',.5,None)]
    x=win32com.client.DispatchEx('Excel.Application');x.Visible=False;x.DisplayAlerts=False
    try:
        for name,leaves,prices,status,coverage,mass in cases:
            p=a.out/(name+'.xlsx');g.build(leaves,p,catalog=empty,prices=prices)
            w=x.Workbooks.Open(str(p.resolve()));x.CalculateFullRebuild();w.Save();w.Close()
            book=h.read_book(p);cost=h.parse_cost(book);get=lambda k:cost['export'][k]['value']
            assert not book['warnings'],book['warnings']
            if name=='parent-missing':
                self_check = not cost['available'] and 'Invalid PPC interval' in cost['issues']
                assert self_check,cost
            else:
                assert cost['available'],cost['issues']
            assert get('completeness')==status,(name,get('completeness'))
            assert get('full_row_coverage')==coverage
            assert (get('coverage_by_mass')==mass if mass is not None else get('coverage_by_mass') in (None,'')),(name,get('coverage_by_mass'))
            if name=='mass-half':
                assert get('mat_full')>0
            print(name,'status',status,'row coverage',coverage,'mass coverage',mass)
    finally:x.Quit()

if __name__=='__main__':main()
