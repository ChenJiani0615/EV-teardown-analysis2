#!/usr/bin/env python3
"""Validated Excel -> shared presentation JSON -> fixed offline HTML. No recalculation."""
from __future__ import annotations
import argparse
import base64
import hashlib
import html
import io
import json
import math
import re
from pathlib import Path
from itertools import zip_longest
from openpyxl import load_workbook
from report_paths import report_path

SECTIONS = ['Summary', 'Vehicle & Product Introduction', 'Exploded View',
            'Cost Breakdown', 'Cost Breakdown Insights',
            'Mechanical Comparison & Insights', 'Material Comparison & Insights',
            'Assembly Process Sequence & Insights']
TABLE_NAMES = {'A': ('A-Mech','A. 机械结构分析表'), 'B': ('B-Material','B. 材料应用分析表'),
               'C': ('C-Cost','C. 成本构成分析表'), 'D': ('D-Process','D. 总装工艺流程表')}

def number(v):
    return isinstance(v,(float,int)) and not isinstance(v,bool) and math.isfinite(v)

def interval(lo,base,hi):
    return all(number(v) and v > 0 for v in (lo,base,hi)) and lo <= base <= hi

def read_book(path):
    formula = load_workbook(path, data_only=False, read_only=True, keep_links=False)
    cached = load_workbook(path, data_only=True, read_only=True, keep_links=False)
    sheets, warnings = {}, []
    identity=dict(product_id=formula.properties.identifier,scope_id=formula.properties.subject)
    try:
        for ws in formula:
            rows=[]
            for row_number, (row, cached_row) in enumerate(zip_longest(ws.iter_rows(), cached[ws.title].iter_rows(), fillvalue=()),1):
                cells=[]
                for c, cached_cell in zip_longest(row, cached_row, fillvalue=None):
                    if c is None or c.value is None:
                        cells.append(None); continue
                    v=cached_cell.value if cached_cell is not None else None
                    if c.data_type == 'f' and v is None and getattr(cached_cell,'data_type',None) == 'str':
                        v=''  # Excel recalculated an intentional empty-string result.
                    ref=f'{ws.title}!{c.coordinate}'
                    if c.data_type == 'f' and v is None:
                        warnings.append(f'{ref}: missing formula cache; recalculate and save in local Excel')
                    if getattr(cached_cell,'data_type',None) == 'e':
                        warnings.append(f'{ref}: Excel error {v}'); v=None
                    if isinstance(v,float) and not math.isfinite(v):
                        warnings.append(f'{ref}: nonfinite value'); v=None
                    if v is not None and not isinstance(v,(str,int,float,bool)):
                        v=str(v)
                    cells.append(dict(value=v,ref=ref,formula=c.data_type=='f'))
                while cells and cells[-1] is None: cells.pop()
                if cells: rows.append(dict(row=row_number,cells=cells))
            sheets[ws.title]=rows
    finally:
        formula.close(); cached.close()
    for name,rows in sheets.items():
        if name not in ('0-Scope','8-Bench-0-Scope'):continue
        for row in rows:
            v=values(row)
            for label,key in [('Product ID','product_id'),('Scope ID','scope_id')]:
                if v and str(v[0]).strip()==label and len(v)>1 and v[1]:identity[key]=str(v[1])
                for cell in v:
                    match=re.fullmatch(re.escape(label)+r'\s*[:：]\s*(.+)',str(cell or '').strip(),re.I)
                    if match:identity[key]=match[1]
    return dict(identity=identity,file=path.name,sha256=hashlib.sha256(path.read_bytes()).hexdigest(),sheets=sheets,warnings=warnings)

def values(row):
    return [c['value'] if c else None for c in row['cells']]

def parse_cost(book):
    export={};active=False
    for row in book['sheets'].get('4-Summary',[]):
        v=values(row)
        if str(v[0]).startswith('PPT_EXPORT'):active=True;continue
        if active and len(v)>1 and isinstance(v[0],str) and re.fullmatch('[a-z0-9_]+',v[0]):
            export[v[0]]=row['cells'][1]
    get=lambda k:export.get(k,{}).get('value')
    issues=[]
    def check_equal(actual,expected,label):
        if not number(actual) or not math.isclose(actual,expected,rel_tol=1e-9,abs_tol=1e-6):
            issues.append(label+' differs from source rows or is unavailable')
    for k in ('mat_full','va_base','ppc_low','ppc_base','ppc_high','unpriced_n','full_row_coverage'):
        if not number(get(k)):issues.append(k+': critical cache unavailable; recalculate and save in Excel')
    rows=book['sheets'].get('2-BOM',[])
    header=next((r for r in rows if 'Qty per Unit' in values(r)),None)
    records=[];bom_by_row={};physical=[];missing=0;ref_missing=0;amounts={k:[] for k in ('low','base','high')}
    if header:
        headers=values(header)
        required={'Part No','Row Type','Qty per Unit','Price Low','Unit Price (= Base)','Price High','Counted In Total','Counted Amount','Amt Low','Amt High'}
        if not required.issubset(set(headers)):issues.append('BOM required headers unavailable')
        for row in rows:
            if row['row']<=header['row']:continue
            v=values(row);r={k:v[i] if i<len(v) else None for i,k in enumerate(headers) if k}
            role=r.get('Row Type')
            if role not in ('汇总件','参考件','预留'):continue
            qty=r.get('Qty per Unit');lo=r.get('Price Low');base=r.get('Unit Price (= Base)');hi=r.get('Price High')
            valid_qty=number(qty) and qty>0
            valid=valid_qty and interval(lo,base,hi)
            if role=='预留':
                valid=valid_qty and all(number(x) and x>=0 for x in (lo,base,hi)) and lo<=base<=hi
                if not valid:issues.append(f'BOM row {row["row"]}: invalid reserve interval/quantity')
            else:
                physical.append(valid)
                if not valid:
                    if role=='汇总件':missing+=1
                    else:ref_missing+=1
            expected_counted='Y' if role=='预留' or (role=='汇总件' and valid) else 'N'
            if r.get('Counted In Total')!=expected_counted:issues.append(f'BOM row {row["row"]}: contribution flag conflicts with boundary/validity')
            for scenario,price,col in [('low',lo,'Amt Low'),('base',base,'Counted Amount'),('high',hi,'Amt High')]:
                amount=r.get(col)
                if expected_counted=='Y' and valid:
                    check_equal(amount,price*qty,f'BOM row {row["row"]} {col}')
                    if number(amount):amounts[scenario].append(amount)
                elif amount not in (None,''):
                    issues.append(f'BOM row {row["row"]}: excluded {col} must be blank')
            records.append(r);bom_by_row[row["row"]]=r
    else:issues.append('BOM header unavailable')
    if not physical:issues.append('No physical BOM records to validate coverage')
    else:check_equal(get('full_row_coverage'),sum(physical)/len(physical),'Full physical-row coverage')
    check_equal(get('unpriced_n'),missing,'Required unpriced count')
    if ref_missing or 'ref_unpriced_n' in export:check_equal(get('ref_unpriced_n'),ref_missing,'Reference unpriced count')
    required_count=sum(r.get('Row Type')=='汇总件' for r in records)
    if 'unpriced_share' in export and required_count:check_equal(get('unpriced_share'),missing/required_count,'Required unpriced share')
    check_equal(get('mat_full'),sum(amounts['base']),'MAT counted amount')
    process_issues=[];previous={}
    process_rows=book['sheets'].get('3-ProcessCost',[])
    process_header=next((r for r in process_rows if 'Step Direct (CNY)' in values(r)),None)
    if process_header:
        ph=values(process_header)
        params={values(r)[0]:values(r)[2] for r in book['sheets'].get('1-Assumptions',[]) if len(values(r))>2}
        for row in process_rows:
            v=values(row)
            if row['row']<=process_header['row'] or not v or not number(v[0]):continue
            step={k:v[i] if i<len(v) else None for i,k in enumerate(ph) if k}
            source=bom_by_row.get(step.get('Source BOM Row'))
            if source is None:
                matches=[r for r in records if r.get('Part No')==step.get('Part No') and r.get('Row Type')!='预留']
                source=matches[0] if len(matches)==1 else None
            if source is None or source.get('Part No')!=step.get('Part No'):
                process_issues.append('Process source BOM identity is missing or ambiguous');continue
            active=source.get('Counted In Total')=='Y' and source.get('Row Type')=='汇总件' and interval(source.get('Price Low'),source.get('Unit Price (= Base)'),source.get('Price High'))
            if 'Included In PPC' in ph and step.get('Included In PPC') is not active:
                process_issues.append('Process contribution differs from live BOM validity')
            if not active:continue
            y=step.get('Step Yield');direct=step.get('Step Direct (CNY)');cumul=step.get('Cumulative Cost (CNY)')
            valid_y=number(y) and 0<y<=1
            if step.get('Site')=='subcontract':
                rate=params.get('PLATE_PRICE');mass=source.get('Net Weight (kg)')
                valid_inputs=all(number(x) and x>0 for x in (rate,mass)) and valid_y
                raw=rate*mass if valid_inputs else None
            else:
                cycle=step.get('Cycle (s)');rate=step.get('Machine Rate');cons=step.get('Consumable')
                valid_inputs=all(number(x) and x>0 for x in (cycle,rate)) and number(cons) and cons>=0 and valid_y
                pieces=step.get('Pieces per Cycle',1)
                valid_inputs=valid_inputs and number(pieces) and pieces>=1 and int(pieces)==pieces
                raw=(cycle/3600*rate+cons)/pieces if valid_inputs else None
            key=step.get('Source BOM Row') or step.get('Part No')
            prev=previous.get(key)
            valid=valid_inputs and number(direct) and direct>=0 and number(cumul) and cumul>=0
            if valid:
                valid=math.isclose(direct,raw/y,rel_tol=1e-9,abs_tol=1e-6)
                if step['Step']==1:expected=direct
                elif prev and prev[0]==step['Step']-1 and prev[2]:expected=direct+prev[1]/y
                else:valid=False;expected=None
                if valid:valid=math.isclose(cumul,expected,rel_tol=1e-9,abs_tol=1e-6)
            if any(label in ph and step.get(label) is not True for label in ('Step Inputs Valid','Route Valid','Required Step Valid')):valid=False
            if step.get('Is Last Step (Y/N)')=='Y' and 'Process Amt Base' in ph:
                scene=[step.get('Process Amt '+k) for k in ('Low','Base','High')]
                valid=valid and all(number(x) and x>=0 for x in scene) and scene[0]<=scene[1]<=scene[2]
                valid=valid and number(source.get('Qty per Unit'))
                tool=step.get('Separate Tooling per Good Unit',0)
                valid=valid and number(tool) and tool>=0
                if valid:valid=math.isclose(scene[1],(cumul+tool)*source['Qty per Unit'],rel_tol=1e-9,abs_tol=1e-6)
            previous[key]=(step['Step'],cumul,valid)
            if not valid:process_issues.append(f'Process row {row["row"]}: selected L0 incomplete; repair inputs, no implicit L2 fallback')
    process_valid=not process_issues
    issues.extend(process_issues)
    if 'process_status' in export and get('process_status')!=('complete' if process_valid else 'partial'):
        issues.append('Process status conflicts with selected L0 validity')
    va_rows=[values(r) for r in book['sheets'].get('3-ProcessCost',[]) if values(r)[0]=='VA 合计']
    va=va_rows[0][2:5] if len(va_rows)==1 else []
    va_valid=len(va)==3 and all(number(x) and x>=0 for x in va) and va[0]<=va[1]<=va[2]
    if not va_valid:issues.append('Necessary VA scenario cache unavailable or invalid')
    else:
        check_equal(get('va_base'),va[1],'VA Base')
        for i,key in enumerate(('ppc_low','ppc_base','ppc_high')):
            check_equal(get(key),sum(amounts[('low','base','high')[i]])+va[i],key)
    if all(number(get(k)) for k in ('ppc_low','ppc_base','ppc_high')) and not interval(get('ppc_low'),get('ppc_base'),get('ppc_high')):
        issues.append('Invalid PPC interval')
    expected_status='complete' if missing==0 and va_valid and process_valid else 'partial'
    if get('completeness')!=expected_status:issues.append('Completeness conflicts with required BOM/VA boundary')
    available=not issues
    return dict(export=export,available=available,status=expected_status if available else 'unavailable',
                reported_status=get('completeness'),issues=issues,bom=records)


def embedded_image(path):
    if path is None: return None
    # Decode and re-encode validated local raster pixels; never embed SVG or active content.
    from PIL import Image
    if path.suffix.lower() not in ('.png','.jpg','.jpeg','.webp'): raise ValueError('Only local PNG/JPEG/WebP images supported')
    with Image.open(path) as im:
        if im.format not in ('PNG','JPEG','WEBP'): raise ValueError('Image format mismatch')
        im.load()
        if im.width*im.height>40_000_000: raise ValueError('Image too large')
        output=io.BytesIO(); im.convert('RGB').save(output,format='PNG')
    return 'data:image/png;base64,'+base64.b64encode(output.getvalue()).decode('ascii')

def build_data(product,benchmark=None,should_cost=None,insights=None):
    books={k:read_book(p) for k,p in [('benchmark',benchmark),('should_cost',should_cost)] if p}
    if not books: raise ValueError('Provide --benchmark or --should-cost')
    source_check=dict(status='not applicable',warnings=[])
    if len(books)==2:
        source_check['status']='verified'
        for key in ('product_id','scope_id'):
            left=books['benchmark']['identity'].get(key);right=books['should_cost']['identity'].get(key)
            if left and right:
                if str(left).strip().casefold()!=str(right).strip().casefold():
                    raise ValueError(f'Workbook {key} mismatch: {left!r} versus {right!r}')
            else:
                source_check['status']='unverified'
                source_check['warnings'].append('Workbook product/scope could not be verified: missing '+key)
    tables={}
    if 'benchmark' in books:
        for key,aliases in TABLE_NAMES.items():
            for name,rows in books['benchmark']['sheets'].items():
                if any(name==a or name=='8-Bench-'+a for a in aliases): tables[key]=dict(sheet=name,rows=rows)
    valid_refs={f'{kind}:{cell["ref"]}' for kind,b in books.items() for rows in b['sheets'].values() for r in rows for cell in r['cells'] if cell}
    edited=[]
    if insights:
        for item in json.loads(insights.read_text(encoding='utf-8')):
            if not isinstance(item.get('text'),str) or not item.get('refs') or any(r not in valid_refs for r in item['refs']):
                raise ValueError('Insight requires text and verified workbook cell references')
            edited.append(dict(text=item['text'],refs=item['refs']))
    return dict(schema='benchmark-presentation/v1',product=product,sections=SECTIONS,books=books,tables=tables,
                cost=parse_cost(books['should_cost']) if 'should_cost' in books else None,insights=edited,source_check=source_check,
                cache_limit='Cached values are inspected for errors and consistency. Cache freshness cannot be proven from xlsx; recalculate and save after edits.')

def esc(v): return html.escape(str(v),quote=True)

def table(rows):
    if not rows: return '<p class="missing">Not provided / not analyzed.</p>'
    out=['<div class="table-wrap"><table><tbody>']
    for row in rows:
        out.append('<tr>')
        for cell in row['cells']:
            if cell is None: out.append('<td></td>'); continue
            v=cell['value']; text='Unavailable' if v is None else str(v)
            badge=' class="flag"' if any(x in text for x in ('M5','未定价','Unknown','不可比','待验证','partial')) else ''
            out.append(f'<td{badge}>{esc(text)}<small>{esc(cell["ref"])}</small></td>')
        out.append('</tr>')
    out.append('</tbody></table></div>'); return ''.join(out)

METRICS = {
    'mat_full': ('Material and purchased parts', 'CNY/unit'),
    'va_base': ('Manufacturing value added', 'CNY/unit'),
    'ppc_low': ('PPC · Low', 'CNY/unit'), 'ppc_base': ('PPC · Base', 'CNY/unit'),
    'ppc_high': ('PPC · High', 'CNY/unit'),
    'full_row_coverage': ('Physical rows with valid estimates', '%'),
    'm5_reserve_share': ('M5 estimates / MAT (legacy reserve included)', '%'),
    'm5_share': ('M5 physical estimates / MAT', '%'),
    'coverage_by_mass': ('Known physical mass priced', '%'),
    'unpriced_n': ('Required rows awaiting estimates', 'rows'),
}


def metric_cards(export, keys):
    cards=[]
    for key in keys:
        if key not in export:continue
        label,unit=METRICS[key];cell=export[key];value=cell['value']
        text=('Unknown' if not number(value) else f'{value:.1%}' if unit=='%' else f'{value:,.2f}' if unit=='CNY/unit' else f'{value:g}')
        cards.append('<div><small>'+esc(label)+'</small><strong>'+esc(text)+'</strong><small>'+esc(unit if unit!='%' else 'of the stated denominator')+' · '+esc(cell['ref'])+'</small></div>')
    return '<div class="metrics">'+''.join(cards)+'</div>'


def render(data,explode=None,vehicle=None):
    cost=data['cost']; content=[]
    warnings=[w for b in data['books'].values() for w in b['warnings']]
    content.append('<p class="eyebrow">ENGINEERING BENCHMARK · OFFLINE REPORT</p><h1>'+esc(data['product'])+'</h1>')
    summary='<p>Analysis sources: '+esc(', '.join(b['file'] for b in data['books'].values()))+'</p>'
    summary+=''.join('<p class="flag">'+esc(w)+'</p>' for w in data.get('source_check',{}).get('warnings',[]))
    if cost:
        summary+='<p class="flag">Cost status: '+esc(cost['status'])+' · '+(('Validated partial subtotal' if cost['status']=='partial' else 'Validated cached values') if cost['available'] else 'Cost validation failed or critical caches unavailable; no cost chart displayed')+'</p>'
        summary+=''.join('<p class="flag">'+esc(w)+'</p>' for w in cost['issues'])
    summary+=''.join('<blockquote>'+esc(x['text'])+'<small>'+esc(', '.join(x['refs']))+'</small></blockquote>' for x in data['insights'])
    if cost and cost['available']:
        summary+=metric_cards(cost['export'],('ppc_base','full_row_coverage','m5_share' if 'm5_share' in cost['export'] else 'm5_reserve_share'))
        summary+='<p>Prices are planning estimates; inspect method confidence and unresolved evidence before using a ranking.</p>'
    for key in (() if data['insights'] else ('A','B','C')):
        for row in data['tables'].get(key,{}).get('rows',[]):
            v=values(row)
            if len(v)>4 and re.match(r'^(?:M\d|MAT\d|C\d)',str(v[0])) and v[4]:
                summary+='<blockquote><small>'+esc(key+' · engineering finding')+'</small>'+esc(v[4])+'<small>'+esc(row['cells'][4]['ref'])+'</small></blockquote>'
                break
    summary+='<details><summary>Cache validation and limits</summary><p>'+esc(data['cache_limit'])+'</p>'+''.join('<p>'+esc(w)+'</p>' for w in warnings)+'</details>'
    intro='<p>Product scope: '+esc(data['product'])+'. Only supplied workbooks and current local images are used. Vehicle configuration, unmeasured properties and omitted analysis remain unknown.</p>'
    if vehicle: intro+='<img alt="User supplied vehicle photograph" src="'+vehicle+'">'
    exploded='<img alt="User supplied exploded view" src="'+explode+'">' if explode else '<p class="missing">No exploded-view image supplied for this report.</p>'
    breakdown='<p class="missing">Should-Cost analysis not provided.</p>'
    if cost:
        breakdown='<p class="flag">'+esc(cost['status'])+' · M5 is a planning estimate. Mass coverage is not cost coverage.</p>'
        if cost['available']:
            e=cost['export']; get=lambda k:e[k]['value']
            breakdown+=metric_cards(e,tuple(METRICS))
            total=get('ppc_base'); pct=get('mat_full')/total*100
            breakdown+=f'<div class="bar" aria-label="MAT and VA composition"><span style="width:{pct:.4f}%">MAT</span><span>VA</span></div>'
        else: breakdown+='<p>Recalculate and save the workbook in local Excel to display validated cost metrics.</p>'
        breakdown+='<details><summary>BOM, evidence and intervals</summary>'+table(data['books']['should_cost']['sheets'].get('2-BOM',[]))+'</details>'
        breakdown+='<details><summary>Manufacturing process evidence</summary>'+table(data['books']['should_cost']['sheets'].get('3-ProcessCost',[]))+'</details>'
        breakdown+='<details><summary>Method confidence, coverage and cost export</summary>'+table(data['books']['should_cost']['sheets'].get('4-Summary',[]))+'</details>'
    body=[summary,intro,exploded,breakdown]
    body.extend(table(data['tables'].get(k,{}).get('rows',[])) for k in ('C','A','B','D'))
    for i,(title,text) in enumerate(zip(SECTIONS,body),1): content.append(f'<section id="s{i}"><h2><b>{i:02}</b> {esc(title)}</h2>{text}</section>')
    payload=json.dumps(data,ensure_ascii=False,allow_nan=False).replace('<','\\u003c').replace('>','\\u003e').replace('&','\\u0026')
    template=Path(__file__).with_name('templates').joinpath('benchmark.html').read_text(encoding='utf-8')
    return template.replace('<!--TITLE-->',esc(data['product'])).replace('<!--NAV-->',''.join(f'<a href="#s{i}">{i}. {esc(t)}</a>' for i,t in enumerate(SECTIONS,1))).replace('<!--CONTENT-->',''.join(content)).replace('<!--DATA-->',payload)

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--benchmark',type=Path);ap.add_argument('--should-cost',type=Path)
    ap.add_argument('--product',required=True);ap.add_argument('--out',required=True,type=Path)
    ap.add_argument('--explode',type=Path);ap.add_argument('--vehicle-photo',type=Path);ap.add_argument('--insights',type=Path)
    ap.add_argument('--allow-draft',action='store_true',help='diagnostic only; unresolved cache or validation errors must be disclosed')
    args=ap.parse_args()
    args.out=report_path(args.out)
    data=build_data(args.product,args.benchmark,args.should_cost,args.insights)
    cost=data['cost']
    cache_warnings=[w for b in data['books'].values() for w in b['warnings']]
    if (cache_warnings or (cost and not cost['available'])) and not args.allow_draft:
        ap.error('Final HTML blocked: recalculate and save Excel, resolve validation issues. Use --allow-draft only for a clearly labeled diagnostic report.')
    if args.allow_draft and (cache_warnings or (cost and not cost['available'])):
        data['source_check']['warnings'].insert(0,'DRAFT / NOT FOR FINAL DELIVERY — unresolved workbook validation or cache errors')
    result=render(data,embedded_image(args.explode),embedded_image(args.vehicle_photo))
    args.out.parent.mkdir(parents=True,exist_ok=True);args.out.write_text(result,encoding='utf-8')
    args.out.with_suffix('.json').write_text(json.dumps(data,ensure_ascii=False,indent=2,allow_nan=False),encoding='utf-8')
    print(f'Wrote {args.out}; cache warnings={sum(len(b["warnings"]) for b in data["books"].values())}')

if __name__=='__main__': main()
