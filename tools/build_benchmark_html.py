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
    return dict(file=path.name,sha256=hashlib.sha256(path.read_bytes()).hexdigest(),sheets=sheets,warnings=warnings)

def values(row):
    return [c['value'] if c else None for c in row['cells']]

def parse_cost(book):
    rows=book['sheets'].get('4-Summary',[])
    export={}; active=False
    for row in rows:
        v=values(row)
        if str(v[0]).startswith('PPT_EXPORT'): active=True; continue
        if active and len(v)>1 and isinstance(v[0],str) and re.fullmatch('[a-z0-9_]+',v[0]):
            export[v[0]]=row['cells'][1]
    get=lambda k: export.get(k,{}).get('value')
    issues=[]
    required=('mat_full','va_base','ppc_low','ppc_base','ppc_high','unpriced_n','full_row_coverage')
    if any(not number(get(k)) for k in required): issues.append('Critical cost/coverage values unavailable. Recalculate and save in Excel.')
    if not issues:
        if get('mat_full') < 0 or get('va_base') < 0: issues.append('Negative MAT/VA')
        if not interval(get('ppc_low'),get('ppc_base'),get('ppc_high')): issues.append('Invalid PPC interval')
        if abs(get('mat_full')+get('va_base')-get('ppc_base')) > .01: issues.append('MAT + VA differs from PPC')
        if not 0 <= get('full_row_coverage') <= 1: issues.append('Invalid row coverage')
    bom=book['sheets'].get('2-BOM',[])
    header=next((r for r in bom if 'Qty per Unit' in values(r)),None)
    records=[]
    if header:
        headers=values(header)
        for row in bom:
            if row['row']<=header['row']: continue
            v=values(row); record={k:v[i] if i<len(v) else None for i,k in enumerate(headers) if k}
            if record.get('Row Type') not in ('汇总件','参考件','预留'): continue
            valid=interval(record.get('Price Low'),record.get('Unit Price (= Base)'),record.get('Price High'))
            valid=valid and number(record.get('Qty per Unit')) and record['Qty per Unit']>0
            if record['Row Type']=='汇总件' and not valid and get('completeness')=='complete':
                issues.append('Export says complete but a required BOM interval/quantity is invalid')
            if record.get('Counted In Total')=='Y' and record['Row Type']!='预留' and not valid:
                issues.append('Invalid counted BOM row')
            records.append(record)
        amounts=[r.get('Counted Amount') for r in records if r.get('Counted In Total')=='Y']
        if any(not number(v) for v in amounts): issues.append('Counted amount cache unavailable')
        elif number(get('mat_full')) and abs(sum(amounts)-get('mat_full'))>.01: issues.append('BOM counted amounts differ from exported MAT')
    else: issues.append('BOM header unavailable')
    if get('completeness') not in ('complete','partial'): issues.append('Completeness unavailable')
    if get('completeness')=='complete' and number(get('unpriced_n')) and get('unpriced_n')>0:
        issues.append('Completeness conflicts with unpriced count')
    return dict(export=export,available=not issues,status=get('completeness') or 'unavailable',issues=issues,bom=records)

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
                cost=parse_cost(books['should_cost']) if 'should_cost' in books else None,insights=edited,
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

def render(data,explode=None,vehicle=None):
    cost=data['cost']; content=[]
    warnings=[w for b in data['books'].values() for w in b['warnings']]
    content.append('<p class="eyebrow">ENGINEERING BENCHMARK · OFFLINE REPORT</p><h1>'+esc(data['product'])+'</h1>')
    summary='<p>Analysis sources: '+esc(', '.join(b['file'] for b in data['books'].values()))+'</p>'
    if cost:
        summary+='<p class="flag">Cost status: '+esc(cost['status'])+' · '+('Validated cached values' if cost['available'] else 'Critical numbers unavailable')+'</p>'
        summary+=''.join('<p class="flag">'+esc(w)+'</p>' for w in cost['issues'])
    summary+=''.join('<blockquote>'+esc(x['text'])+'<small>'+esc(', '.join(x['refs']))+'</small></blockquote>' for x in data['insights'])
    for key in ('A','B','C'):
        for row in data['tables'].get(key,{}).get('rows',[]):
            v=values(row)
            if len(v)>4 and re.match(r'^(?:M\d|MAT\d|C\d)',str(v[0])) and v[4]:
                summary+='<details><summary>'+esc(key+' · source engineering insight')+'</summary><p>'+esc(v[4])+'</p><small>'+esc(row['cells'][4]['ref'])+'</small></details>'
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
            breakdown+='<div class="metrics">'+''.join('<div><small>'+esc(k)+'</small><strong>'+esc(get(k))+'</strong><small>'+esc(e[k]['ref'])+'</small></div>' for k in ('mat_full','va_base','ppc_low','ppc_base','ppc_high','full_row_coverage'))+'</div>'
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
    args=ap.parse_args()
    data=build_data(args.product,args.benchmark,args.should_cost,args.insights)
    result=render(data,embedded_image(args.explode),embedded_image(args.vehicle_photo))
    args.out.parent.mkdir(parents=True,exist_ok=True);args.out.write_text(result,encoding='utf-8')
    args.out.with_suffix('.json').write_text(json.dumps(data,ensure_ascii=False,indent=2,allow_nan=False),encoding='utf-8')
    print(f'Wrote {args.out}; cache warnings={sum(len(b["warnings"]) for b in data["books"].values())}')

if __name__=='__main__': main()
