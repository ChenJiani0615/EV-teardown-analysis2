"""Selected L0 validity must survive manual workbook edits. Synthetic inputs only."""
import argparse
import sys
import tempfile
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
import build_should_cost_workbook_v1x as g
import build_benchmark_html as h

def run(folder,excel=False):
    folder.mkdir(parents=True,exist_ok=True)
    leaf=dict(part='SYN-MAKE',record_id='POS-M',name='Synthetic bracket',qty=2,net_weight=.1,total_weight=.2,
              group='Metal',species='Aluminium',length=0,width=0,parent='',qty_basis='per unit')
    base=folder/'base.xlsx'
    with patch.object(g,'route_for',return_value=('Synthetic route',[
        ('first','Cut',40,'RATE_CAST',0,0,.8),('second','Cut',60,'RATE_CAST',0,0,.5)])):
        info=g.build([leaf],base,attrs={'SYN-MAKE':dict(object='自制件')},catalog=dict(rows=[],by_key={},by_parent={}))
    cases=['baseline','missing-cycle','missing-rate','forced-downstream','forced-va','invalid-bom','missing-terminal-amount']
    for case in cases:
        w=load_workbook(base);ws=w['3-ProcessCost']
        if case in ('missing-cycle','forced-downstream','forced-va'):ws['G5']=None
        if case=='missing-rate':ws['I5']=None
        if case in ('forced-downstream','forced-va'):ws['N6']=999
        if case=='forced-va':
            for c in (3,4,5):ws.cell(info['va_total_row'],c,22)
        if case=='invalid-bom':w['2-BOM']['M5']=None
        if case=='missing-terminal-amount':
            headers={c.value:c.column for c in ws[4]}
            ws.cell(6,headers['Process Amt Base'],None).value=None
        w.save(folder/(case+'.xlsx'));w.close()
    large=folder/'large.xlsx'
    leaves=[dict(leaf,part=f'SYN-{i}',record_id=f'POS-{i}') for i in range(200)]
    with patch.object(g,'route_for',return_value=('Synthetic route',[('first','Cut',40,'RATE_CAST',0,0,.8)])):
        g.build(leaves,large,attrs={r['part']:dict(object='自制件') for r in leaves},catalog=dict(rows=[],by_key={},by_parent={}))
    wb=load_workbook(large)
    formulas=[c.value for s in wb for row in s for c in row if c.data_type=='f']
    assert max(map(len,formulas))<8192,'Process gating must not overflow Excel formula limits'
    wb.close()
    cases.append('large')
    if not excel:
        print('Generated selected-L0 and 200-route regression cases; Excel SKIP (use --excel)');return
    import win32com.client
    x=win32com.client.DispatchEx('Excel.Application');x.Visible=False;x.DisplayAlerts=False
    try:
        for case in cases:
            p=folder/(case+'.xlsx');w=x.Workbooks.Open(str(p.resolve()));x.CalculateFullRebuild();w.Save();w.Close()
            book=h.read_book(p);cost=h.parse_cost(book);e=cost['export'];get=lambda k:e.get(k,{}).get('value')
            expected='complete' if case in ('baseline','large') else 'partial'
            assert get('completeness')==expected,(case,get('completeness'))
            wb=load_workbook(p,data_only=True);ws=wb['3-ProcessCost']
            headers={c.value:c.column for c in ws[4]}
            if case in ('baseline','large'):
                assert cost['available'],cost['issues']
                assert abs(get('va_base')-(22 if case=='baseline' else 1000))<1e-9
            elif case=='invalid-bom':
                pdc=next(r for r in range(1,ws.max_row+1) if ws.cell(r,1).value=='PDC（L0 工序合计）')
                assert ws.cell(pdc,4).value==0
                assert ws.cell(5,headers['Included In PPC']).value is False
                assert get('unpriced_n')==1
            else:
                assert get('process_status')=='partial'
                assert get('invalid_process_steps')>0
                assert not cost['available'],case
                if case in ('forced-downstream','forced-va'):assert ws['N6'].value==999
                if case!='forced-va':assert ws.cell(info['va_total_row'],4).value in ('',None)
            errors=[(s.title,c.coordinate,c.value) for s in wb for row in s for c in row if c.data_type=='e']
            assert not errors,(case,errors)
            wb.close();print(case,'PPC',get('completeness'),'process',get('process_status'),'VA',get('va_base'))
    finally:x.Quit()

if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('--out',type=Path);ap.add_argument('--excel',action='store_true');a=ap.parse_args()
    if a.out:run(a.out,a.excel)
    else:
        with tempfile.TemporaryDirectory() as d:run(Path(d),a.excel)
