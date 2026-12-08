"""Explicit workbook identity shared by Benchmark export and acceptance gate.

Never infer identity from display names or filenames. Keep historical unidentified
workbooks usable for standalone qualitative analysis, but reject conflicts.
"""
import re

FIELDS = (("Product ID","product_id","identifier"), ("Scope ID","scope_id","subject"))
SCOPE_NAMES = ("0-Scope", "8-Bench-0-Scope", "0. 对象、证据范围与关键不确定项")


def _add(sources, key, value):
    if value is None:
        return
    value=str(value).strip()
    if not value or (value.startswith("<") and value.endswith(">")):
        return
    sources[key].add(value)


def collect_identity(rows, existing=None):
    sources={key:set() for _,key,_ in FIELDS}
    for key,value in (existing or {}).items():
        if key in sources:
            _add(sources,key,value)
    for row in rows:
        for i,v in enumerate(row):
            text=str(v or "").strip()
            for label,key,_ in FIELDS:
                # Standalone scope declarations (possibly both in the same MD paragraph).
                for match in re.finditer(r"(?:^|\s)"+label+r"\s*[:：]\s*(.*?)(?=\s+(?:Product ID|Scope ID)\s*[:：]|$)",text,re.I):
                    _add(sources,key,match[1])
                if text.lower()==label.lower() and i+1<len(row):
                    _add(sources,key,row[i+1])
    identity={}
    for key,values in sources.items():
        if len(values)>1:
            raise ValueError("Conflicting workbook identity: "+key)
        if values:
            identity[key]=next(iter(values))
    return identity


def workbook_identity(wb):
    existing={key:getattr(wb.properties,prop,None) for _,key,prop in FIELDS}
    rows=(row for ws in wb.worksheets
          if ws.title in SCOPE_NAMES or any(re.fullmatch(re.escape(name)+r"-\d+",ws.title) for name in SCOPE_NAMES)
          for row in ws.iter_rows(values_only=True))
    return collect_identity(rows,existing)
