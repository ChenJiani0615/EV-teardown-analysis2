"""Multi-part synthetic assemblies; optional actual Excel end-to-end validation."""
import argparse
import csv
import json
import subprocess
import sys
import tempfile
from pathlib import Path
from openpyxl import load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
import build_should_cost_workbook_v1x as g
import build_benchmark_html as h
from export_report import parse_blocks,write_xlsx

ROOT=Path(__file__).resolve().parents[1]

def write_csv(path,rows):
    fields=list(dict.fromkeys(k for r in rows for k in r))
    with path.open('w',encoding='utf-8',newline='') as f:
        w=csv.DictWriter(f,fieldnames=fields);w.writeheader();w.writerows(rows)

def prepare(folder,kind):
    folder.mkdir(parents=True,exist_ok=True);prefix='SYN-'+kind.upper();scope='whole assembly, selected parent delivery boundary'
    rows=[]
    for i,(key,name,qty,mass,group,species) in enumerate([
        ('P','Synthetic controller module',1,.3,'EE','unknown'),
        ('R','Synthetic reference sensor',2,.02,'EE','unknown'),
        ('M','Bracket, mounting',4,.1,'Metal','Aluminium'),
        ('B','Synthetic signal board',2,.03,'EE','FR4'),
        ('E','Synthetic '+('wound choke' if kind=='winding' else 'coolant valve'),3,.05,'EE','unknown'),
        ('F','Synthetic screw',6,None,'Metal','Steel')],2):
        rows.append({'CS Part':prefix+'-'+key,'Record ID':'POS-'+key,'Name':name,'Quantity':qty,'Part Weight':mass,
                     'Material Group':group,'Material Species':species,'Quantity Basis':'per unit','Source Row':i,
                     'Parent Part No':prefix+'-P' if key=='R' else '', 'Parent Record ID':'POS-P' if key=='R' else '',
                     'Mass Accounting':'included in parent' if key=='R' else 'independent'})
    write_csv(folder/'bom.csv',rows)
    attrs=[{'CS Part':prefix+'-M','Procurement Object':'自制件','AL (kg)':.1},
           {'CS Part':prefix+'-B','voltage':12}]
    write_csv(folder/'attrs.csv',attrs)
    prices=[]
    for key,lo,base,hi,method,basis in [
        ('P',10,13,20,'Quotation','synthetic supplier quotation fixture, not a real market offer'),
        ('F',.1,.15,.2,'Quotation','synthetic fastener quotation fixture, not a real market offer'),
        ('R',3,5,8,'Parametric Estimate','synthetic sensing element 1/2/3 + encapsulation and testing 2/3/5'),
        ('E',8 if kind=='winding' else 12,13 if kind=='winding' else 19,20 if kind=='winding' else 31,'Parametric Estimate',
         'synthetic core/copper 4/6/9 + winding/test 3/5/8 + delivery 1/2/3' if kind=='winding' else 'synthetic housing 3/5/8 + actuator 6/9/15 + assembly/test 3/5/8')]:
        prices.append({'CS Part':prefix+'-'+key,'Price Low (CNY)':lo,'Price Base (CNY)':base,'Price High (CNY)':hi,
                       'Price Type':method,'Price Basis':basis,'Source Date':'2026-12-07','Purchase Qty':'1000 synthetic assumption',
                       'Delivery Term':'finished piece including supplier operations'})
    write_csv(folder/'before-prices.csv',prices[:2]);write_csv(folder/'after-prices.csv',prices)
    # A task-only, openly fictional catalog tests the real catalog matching path.
    fields=dict(row=2,category='Synthetic signal board',notes='',rationale='Fictional validation only',
                tooling='N',price_year='2026',scope='synthetic 12 V signal board')
    parent=dict(fields,key='synthetic_board',prefix=['synthetic signal board'],sp_in=['fr4'],sp_out=[],use='Fill',
                basis_unit='CNY/piece',qty_basis='per piece',low=8,high=30,method='M5',req_attr='',subtier_of='',
                source='Synthetic validation fixture only',src_date='2026-12-07',typical=None,typical_src='',anchor='Envelope')
    child=dict(parent,key='synthetic_board_12V',low=12,high=22,method='M4',typical=16,typical_src='Synthetic fixture baseline',
               req_attr='voltage=12',subtier_of=parent['key'],anchor='Benchmarked')
    catalog=dict(rows=[parent,child],by_key={r['key']:r for r in [parent,child]},by_parent={parent['key']:[child]})
    choice=('The separate bobbin locates the winding without relying on potting shrinkage.' if kind=='winding'
            else 'The keyed actuator seat can prevent a reversed installation before fastening.')
    validation=('Measure insulation clearance after thermal cycling; retain the separate part unless the drawing limit is met.' if kind=='winding'
                else 'Attempt both orientations during a pilot build; reject any key that allows the reversed actuator to latch.')
    md=f'''## 0. 对象、证据范围与关键不确定项

Product ID: {prefix}

Scope ID: {scope}

Fictional assembly: six positions, one purchased parent and one reference child. No real vehicle or quotation.

## A. 机械结构分析表

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| M01 {prefix}-E / POS-E: locating interface〔推断：synthetic input〕 | separate versus integrated locator｜直接可比：同功能定位机制；寿命与节拍未知｜〔模型先验，未核验〕 | {choice} | A separate part adds handling and tooling; integration may reduce service access. | {choice} An alternative explanation is tooling convenience. Transfer remains a candidate until the target clearance or orientation requirement is documented. {validation} |

## B. 材料应用分析表

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| MAT01 {prefix}-M / POS-M: material grade unknown〔推断：synthetic〕 | polymer versus metal locator｜不可比：材料牌号与老化条件未知，仅路线参考｜〔模型先验，未核验〕 | Function: maintain position; objective: reduce mass. | Constraints: temperature, creep and insulation; free variables: section and material. | Screen a replacement only after service temperature and aged deflection limits are defined. Measure aged displacement and reject any material that exceeds the drawing tolerance. No material ranking is supported yet. |

## C. 成本构成分析表

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| C01 {prefix}-E / POS-E and O-REVIEW-01〔推断：synthetic〕 | separate versus integrated locator｜条件可比：调整=ΔMAT+ΔVA+工装摊销；假设=同功能同产量｜〔模型先验，未核验〕 | One insertion action may be removed, but its duration is not measured. | Tool complexity, scrap and service replacement cost may rise. | Reuse O-REVIEW-01 in the same Should-Cost workbook. Supplier delivery is already in MAT; do not add its operations to internal VA. Estimate a saving only after a timed pilot and changed geometry inputs exist; released capacity is not automatically cash savings. |

## D. 总装工艺流程表

| 步骤 | 对象／部件 | 工艺或操作 | 先决条件及顺序依据 | 关键控制点 | 潜在缺陷及检查方式 | 证据状态 |
|---|---|---|---|---|---|---|
| D01 | {prefix}-M / POS-M | Candidate: locate bracket | 前置：无；候选路线 | Check handling, orientation and access | Misalignment → gauge check | 〔推断：synthetic〕 |
| D02 | {prefix}-P / POS-P | Candidate: seat delivered module | 前置：D01；候选路线 | Preserve insulation and rework access | Reverse seating → poka-yoke trial | 〔推断：synthetic〕 |
| D03 | {prefix}-F / POS-F | Candidate: fasten and inspect | 前置：D02；候选路线 | Verify actual fastener count and tool reach | Loose joint → torque validation | 〔推断：synthetic〕 |

## 结论

主要来自模型先验，未经核验。These are engineering candidates, not proven production improvements.
'''
    (folder/'benchmark.md').write_text(md,encoding='utf-8')
    write_xlsx(parse_blocks(md),folder/'benchmark.xlsx',alias_names=True)
    write_csv(folder/'opps.csv',[dict(id='O-REVIEW-01',title='Locator integration candidate',now=prefix+'-E',alt='Integrated locator',
        mech=validation,mat_imp='MAT',va_imp='VA',tool_imp='Tooling',dedup='LOCATOR',hg='HG0')])
    gate=ROOT/'.github/skills/ev-teardown-benchmark/scripts/benchmark_basis_check.py'
    subprocess.run([sys.executable,str(gate),str(folder/'benchmark.xlsx'),'--engineering-contract'],check=True,capture_output=True)
    for stage in ('before','after'):
        result=g.build(g.load_leaves(folder/'bom.csv'),folder/(stage+'.xlsx'),attrs=g.load_attrs(folder/'attrs.csv'),
                       prices=g.load_prices(folder/(stage+'-prices.csv')),catalog=catalog,product=prefix,
                       src_names=dict(product_id=prefix,scope_id=scope),opps=g.load_opps(folder/'opps.csv'))
        assert result['rows']==6 and result['priced']==(4 if stage=='before' else 6),result
    w=load_workbook(folder/'after.xlsx');ws=w['2-BOM'];cols={c.value:c.column for c in ws[4]}
    methods=[ws.cell(r,cols['Price Method']).value for r in range(5,11)]
    assert methods==['M1','M5','M2','M4','M5','M1'],methods
    assert ws.cell(6,cols['Row Type']).value=='参考件'
    assert ws.cell(5,cols['Part No']).value==prefix+'-P' and ws.cell(5,cols['Record ID']).value=='POS-P'
    process_ids={r[1].value for r in w['3-ProcessCost'] if isinstance(r[0].value,(int,float))}
    assert process_ids=={prefix+'-M'},process_ids
    w.close();return prefix

def run(out,excel=False):
    for kind in ('winding','coolant'):prepare(out/kind,kind)
    if not excel:
        print('PASS: two six-position assemblies, identity, M1/M2/M4/M5, four-table DAG; Excel SKIP (use --excel)');return
    import win32com.client
    x=win32com.client.DispatchEx('Excel.Application');x.Visible=False;x.DisplayAlerts=False
    try:
        for kind in ('winding','coolant'):
            folder=out/kind
            for stage in ('before','after'):
                p=folder/(stage+'.xlsx');w=x.Workbooks.Open(str(p.resolve()));x.CalculateFullRebuild();w.Save();w.Close()
                data=h.build_data('Synthetic '+kind,folder/'benchmark.xlsx',p)
                assert data['source_check']['status']=='verified'
                assert data['cost']['available'],data['cost']['issues']
                e=data['cost']['export'];expected=4/6 if stage=='before' else 1
                assert abs(e['full_row_coverage']['value']-expected)<1e-9
                assert data['cost']['status']==('partial' if stage=='before' else 'complete')
                if stage=='after':
                    # Independent hand arithmetic, excluding the reference child.
                    listed=94.46 if kind=='winding' else 112.46
                    actual=sum(r['Counted Amount'] or 0 for r in data['cost']['bom'] if r['Row Type']!='预留')
                    assert abs(actual-listed)<1e-8,(kind,actual,listed)
                    assert abs(e['mat_full']['value']-(listed/.949-.9))<1e-8
                (folder/(stage+'.html')).write_text(h.render(data),encoding='utf-8')
                (folder/(stage+'.json')).write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
                print(kind,stage,'coverage',e['full_row_coverage']['value'],'PPC',e['ppc_base']['value'],data['cost']['status'])
    finally:x.Quit()

if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('--out',type=Path);ap.add_argument('--excel',action='store_true');a=ap.parse_args()
    if a.out:run(a.out,a.excel)
    else:
        with tempfile.TemporaryDirectory() as d:run(Path(d),a.excel)
