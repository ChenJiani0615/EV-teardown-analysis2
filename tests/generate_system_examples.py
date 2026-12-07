"""Reproduce the two synthetic Agent-session inputs and offline reports."""
import argparse
import sys
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
import build_should_cost_workbook_v1x as g
import build_benchmark_html as h
from export_report import parse_blocks,write_xlsx

def main():
    ap=argparse.ArgumentParser();ap.add_argument('--out',required=True,type=Path);ap.add_argument('--recalculate',action='store_true');a=ap.parse_args()
    a.out.mkdir(parents=True,exist_ok=True)
    fixture=Path(__file__).resolve().parent/'fixtures/system'
    catalog=g.load_catalog(Path(__file__).resolve().parents[1]/'data/benchmark/benchmark-price-catalog-v1x.csv')
    outputs=[]
    for name in ('winding','coolant'):
        leaves=g.load_leaves(fixture/(name+'-bom.csv'))
        prices=g.load_prices(fixture/(name+'-prices.csv'))
        for stage,evidence in [('before',{}),('after',prices)]:
            p=a.out/(name+'-'+stage+'.xlsx')
            result=g.build(leaves,p,prices=evidence,catalog=catalog,product='Synthetic '+name,opps=g.load_opps(fixture/(name+'-opps.csv')))
            assert result['priced']==(0 if stage=='before' else 1),result
            print(name,stage,'priced',result['priced'],'of',result['rows'])
            outputs.append(p)
        write_xlsx(parse_blocks((fixture/(name+'-benchmark.md')).read_text(encoding='utf-8')),a.out/(name+'-benchmark.xlsx'),alias_names=True)
    if a.recalculate:
        import win32com.client
        x=win32com.client.DispatchEx('Excel.Application');x.Visible=False;x.DisplayAlerts=False
        try:
            for p in outputs:
                w=x.Workbooks.Open(str(p.resolve()));x.CalculateFullRebuild();w.Save();w.Close()
        finally:x.Quit()
    for name in ('winding','coolant'):
        data=h.build_data('Synthetic '+name,a.out/(name+'-benchmark.xlsx'),a.out/(name+'-after.xlsx'))
        (a.out/(name+'.html')).write_text(h.render(data),encoding='utf-8')
        if a.recalculate:
            assert data['cost']['available'],data['cost']['issues']
            assert data['cost']['status']=='complete'
            assert data['cost']['export']['full_row_coverage']['value']==1
            print(name,'validated cached PPC',data['cost']['export']['ppc_base']['value'])

if __name__=='__main__':main()
