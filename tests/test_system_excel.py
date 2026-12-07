"""Optional real Excel numeric regression; only synthetic workbooks are opened."""
import argparse
import sys
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
import build_should_cost_workbook_v1x as g

def main():
    ap=argparse.ArgumentParser();ap.add_argument('--run',action='store_true');ap.add_argument('--out',type=Path,default=Path('system-validation'))
    args=ap.parse_args()
    if not args.run:
        print('SKIP: real Excel COM requires explicit --run and an available desktop Excel');return
    import win32com.client
    args.out.mkdir(parents=True,exist_ok=True)
    cat=dict(rows=[],by_key={},by_parent={})
    files=[]
    def leaf(part,qty):
        return dict(part=part,record_id=part,name='Synthetic bracket '+part,qty=qty,net_weight=.1,total_weight=.1*qty,group='Metal',species='Aluminium',length=0,width=0,parent='',qty_basis='per unit')
    attrs={p:dict(object='自制件',attrs=dict(process_cost_low_factor=.8,process_cost_high_factor=1.3,process_scenario_basis='synthetic rate scenario')) for p in ('SYN-A','SYN-B')}
    def route(name,species):
        cycle=35.2 if name.endswith('A') else 50
        return 'Synthetic route', [('synthetic machining','Cut',cycle,'RATE_CAST',0,0,1)]
    p=args.out/'quantity.xlsx'
    with patch.object(g,'route_for',side_effect=route):g.build([leaf('SYN-A',4),leaf('SYN-B',6)],p,attrs=attrs,catalog=cat)
    files.append((p,[17.632,22.04,28.652]))
    p=args.out/'serial.xlsx'
    with patch.object(g,'route_for',return_value=('Synthetic route',[('first','Cut',40,'RATE_CAST',0,0,.8),('second','Cut',60,'RATE_CAST',0,0,.5)])):
        g.build([leaf('SYN-A',2)],p,attrs={'SYN-A':dict(object='自制件')},catalog=cat)
    files.append((p,[22,22,22]))
    x=win32com.client.DispatchEx('Excel.Application');x.Visible=False;x.DisplayAlerts=False
    try:
        for p,expected in files:
            w=x.Workbooks.Open(str(p.resolve()));x.CalculateFullRebuild();w.Save();w.Close()
            wb=load_workbook(p,data_only=True)
            errors=[(s.title,c.coordinate,c.value) for s in wb for row in s for c in row if c.data_type=='e']
            assert not errors,errors
            ws=wb['3-ProcessCost'];r=next(r for r in range(1,ws.max_row+1) if ws.cell(r,1).value=='PDC（L0 工序合计）')
            actual=[ws.cell(r,c).value for c in (3,4,5)]
            assert all(abs(a-b)<1e-8 for a,b in zip(actual,expected)),(actual,expected)
            print(p.name,'PDC Low/Base/High',actual,'Excel errors',len(errors))
            wb.close()
    finally:x.Quit()

if __name__=='__main__':main()
