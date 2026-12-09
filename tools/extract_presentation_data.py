#!/usr/bin/env python3
"""Read-only Benchmark/Should-Cost -> machine-owned presentation data + empty plan.

PPT prototype stage. No legacy deck, sample numbers, formula evaluation or price edits.
Reuse the frozen HTML reader's row/cache checks without invoking or modifying its renderer.
Additional PPT-specific gates are deliberately stricter.
"""
from __future__ import annotations
import argparse
from collections import defaultdict
import hashlib
import json
import math
import os
from pathlib import Path
import re
import tempfile

from openpyxl import load_workbook
from build_benchmark_html import read_book, parse_cost, number, interval, values, TABLE_NAMES
from workbook_identity import workbook_identity, SCOPE_NAMES
from report_paths import REPORTS, require_new_output

SCHEMA = "benchmark-ppt-data/v1"
PLAN_SCHEMA = "benchmark-ppt-plan/v1"
ORDER = ["Summary", "Vehicle & Product Introduction", "Exploded View", "Cost Breakdown",
         "Cost Insights", "Mechanical Insights", "Material Insights", "Assembly Process"]
FIELDS = {
    "A": ("topic", "baseline", "benefit", "tradeoff", "insight"),
    "B": ("topic", "baseline", "benefit", "tradeoff", "insight"),
    "C": ("topic", "baseline", "benefit", "tradeoff", "insight"),
    "D": ("step", "object", "action", "prerequisite", "control", "defect_check", "evidence"),
}
ROW_ID = re.compile(r"^\s*(MAT\d+|M\d+|C\d+|D\d+)\b")
PREFIX = {"A":"M", "B":"MAT", "C":"C", "D":"D"}
AMOUNT_FIELDS = ("Amt Low", "Counted Amount", "Amt High")
SCENARIOS = ("Low", "Base", "High")
REQUIRED_METRICS = ("mat_full", "mat_anchored", "va_base", "ppc_low", "ppc_base", "ppc_high",
                    "unpriced_n", "ref_unpriced_n", "full_row_coverage", "m5_share", "m5_reserve_share",
                    "qty_assumed_n", "required_qty_assumed_n", "quantity_status", "completeness",
                    "process_status", "invalid_process_steps")
CACHE_LIMIT = ("Source formula caches and arithmetic are inspected; no formula recalculation is performed. "
               "Recalculate and save in Excel after edits. A valid cache is not proof of price or engineering accuracy.")
IMAGE_SLOTS = ("vehicle_photo_1", "vehicle_photo_2", "exploded_photo")


def digest(path):
    h=hashlib.sha256()
    with Path(path).open("rb") as f:
        for block in iter(lambda:f.read(1024*1024),b""):h.update(block)
    return h.hexdigest()


def canonical_hash(data):
    return hashlib.sha256(json.dumps(data, sort_keys=True, ensure_ascii=False, allow_nan=False,
                                     separators=(",", ":")).encode("utf-8")).hexdigest()


def strict_book(path):
    path = Path(path)
    before = digest(path)
    wb = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        identity = workbook_identity(wb)
    finally:
        wb.close()
    if not all(identity.get(k) for k in ("product_id", "scope_id")):
        raise ValueError(f"{path.name}: explicit Product ID and Scope ID required")
    book = read_book(path)
    if before != book["sha256"] or before != digest(path):
        raise ValueError(f"{path.name}: workbook changed during extraction")
    book["identity"] = identity
    return book


def cell_ref(kind, cell):
    return f"{kind}:{cell['ref']}"


def source_cell(kind, cell):
    return {"value": cell["value"], "ref": cell_ref(kind, cell)} if cell else None


def extract_benchmark(book):
    """Keep every identified four-table row in source order, including evidence and conditions."""
    out = {}
    seen = set()
    for key, aliases in TABLE_NAMES.items():
        names = [name for name in book["sheets"] if name in aliases or name in ["8-Bench-"+x for x in aliases]]
        if len(names) != 1:
            raise ValueError(f"Benchmark {key}: expected one unambiguous sheet, got {names}")
        name = names[0]
        rows = []
        for row in book["sheets"][name]:
            v = values(row)
            match = ROW_ID.match(str(v[0] or ""))
            if not match:
                continue
            rid = match[1]
            if re.fullmatch(PREFIX[key]+r"\d+", rid) is None or rid in seen:
                raise ValueError(f"{name}: wrong or duplicate row ID {rid}")
            fields = FIELDS[key]
            if len(v) < len(fields) or not all(str(x or "").strip() for x in v[:len(fields)]):
                raise ValueError(f"{rid}: incomplete source row")
            seen.add(rid)
            rows.append({"id": rid, "row": row["row"], "sheet": name,
                         "fields": {k:source_cell("benchmark", row["cells"][i]) for i,k in enumerate(fields)}})
        if not rows:
            raise ValueError(f"Benchmark {key}: no analysis rows")
        out[key] = rows
    context = []
    for name, rows in book["sheets"].items():
        if name in SCOPE_NAMES or name in ("0b-Architecture","0c-FastenerRev","E-Conclusion","结论","8-Bench-E-Conclusion","8-Bench-0b-Architecture","8-Bench-0c-FastenerRev"):
            for row in rows:
                for cell in row["cells"]:
                    if cell and cell["value"] not in (None, ""):
                        context.append(source_cell("benchmark", cell))
    return out, context


def unique_row(book, sheet, predicate):
    rows = [r for r in book["sheets"].get(sheet, []) if predicate(values(r))]
    if len(rows) != 1:
        raise ValueError(f"{sheet}: expected one matching row, got {len(rows)}")
    return rows[0]


def records(book, sheet, marker):
    header = unique_row(book, sheet, lambda v: marker in v)
    keys = values(header)
    nonblank = [k for k in keys if k not in (None,"")]
    if len(set(nonblank)) != len(nonblank):
        raise ValueError(f"{sheet}: duplicate headers")
    return [(r["row"], {k:r["cells"][i] for i,k in enumerate(keys) if k and i<len(r["cells"]) and r["cells"][i]})
            for r in book["sheets"][sheet] if r["row"]>header["row"]]


def get(rec, key):
    return rec.get(key, {}).get("value")


def close(actual, expected):
    return number(actual) and number(expected) and math.isclose(actual, expected, rel_tol=1e-9, abs_tol=1e-6)


def validate_cost(book):
    """Reconcile existing cached output; never supply replacement estimates."""
    try:
        parsed = parse_cost(book)
    except (ValueError, IndexError, KeyError, TypeError, ZeroDivisionError) as exc:
        return {"available":False,"status":"unavailable","issues":["Cost source structure: "+str(exc)],"metrics":{},"functional_mat":[],"bom_summary":{}}
    issues = list(parsed["issues"])
    issues += book["warnings"]
    export = parsed["export"]
    ev = lambda key: get(export,key)
    summary = book["sheets"].get("4-Summary", [])
    blocks = [r for r in summary if str(values(r)[0]).startswith("PPT_EXPORT")]
    if len(blocks) != 1:
        issues.append("Exactly one PPT_EXPORT block required")
    elif blocks:
        seen = set()
        for row in summary:
            v = values(row)
            if row["row"]>blocks[0]["row"] and len(v)>1 and isinstance(v[0],str) and re.fullmatch(r"[a-z0-9_]+",v[0]):
                if v[0] in seen: issues.append("Duplicate PPT_EXPORT key: "+v[0])
                seen.add(v[0])
    for k in REQUIRED_METRICS:
        if k not in export or ev(k) in (None,""):
            issues.append("Missing required PPT_EXPORT key/value: "+k)
    def eq(actual, expected, label):
        if not close(actual,expected): issues.append(label+" inconsistent")
    groups = defaultdict(lambda: {"value":0.0,"refs":[]})
    m5 = anchored = 0.0
    assumed = required_assumed = 0
    non_l0 = [0.0]*3
    l0_sum = [0.0]*3
    physical_mass = []
    mass_known = True
    bom_records = {}
    try:
        for row,rec in records(book,"2-BOM","Qty per Unit"):
            role = get(rec,"Row Type")
            if role not in ("汇总件","参考件","预留"):
                continue
            bom_records[row] = rec
            if role == "预留":
                if any(not close(get(rec,k),0) for k in ("Price Low","Unit Price (= Base)","Price High",*AMOUNT_FIELDS)):
                    issues.append(f"BOM row {row}: nonzero or invalid legacy reserve")
                continue
            rid = get(rec,"Record ID")
            if not rid: issues.append(f"BOM row {row}: missing Record ID")
            q = get(rec,"Qty per Unit")
            assumed_qty = any(x in str(get(rec,"Quantity Basis") or "") for x in ("暂定 1","数量暂估"))
            assumed += assumed_qty
            required_assumed += assumed_qty and role=="汇总件"
            boundary = get(rec,"Mass Boundary")
            mass = get(rec,"Physical Mass per Unit (kg)")
            if boundary == "independent":
                weight = get(rec,"Net Weight (kg)")
                if number(weight) and number(q) and weight>=0 and q>0 and close(mass,weight*q):
                    physical_mass.append(source_cell("should_cost",rec["Physical Mass per Unit (kg)"]))
                else: mass_known=False
            elif boundary != "included in parent":
                mass_known=False
            if assumed_qty: mass_known=False
            if get(rec,"Has L0 Route") not in ("Y","N"):
                issues.append(f"BOM row {row}: missing explicit route flag")
            if role != "汇总件" or get(rec,"Counted In Total")!="Y":
                continue
            amount = get(rec,"Counted Amount")
            if not number(amount):
                continue
            method = get(rec,"Price Method")
            if method=="M5":m5+=amount
            elif method in ("M1","M2","M3","M4"):anchored+=amount
            else:issues.append(f"BOM row {row}: invalid price method")
            function = get(rec,"Function")
            if not isinstance(function,str) or not function.strip():
                issues.append(f"BOM row {row}: missing function")
            else:
                g=groups[function];g["value"]+=amount;g["refs"].append(cell_ref("should_cost",rec["Counted Amount"]))
            if get(rec,"Has L0 Route")=="N":
                for i,key in enumerate(AMOUNT_FIELDS):
                    val=get(rec,key)
                    if number(val): non_l0[i]+=val
                    else:issues.append(f"BOM row {row}: missing {key}")
        ids=[get(r,"Record ID") for r in bom_records.values() if get(r,"Row Type")!="预留"]
        if len(set(ids))!=len(ids):issues.append("Duplicate physical Record ID")
        eq(ev("qty_assumed_n"),assumed,"Quantity assumed count")
        eq(ev("required_qty_assumed_n"),required_assumed,"Required quantity assumed count")
        if ev("quantity_status") != ("planning_only" if required_assumed else "no_assumed_required_qty"):
            issues.append("Quantity status conflicts with BOM")
        eq(ev("mat_anchored"),anchored,"Anchored MAT")
        eq(ev("mat_full"),m5+anchored,"Total MAT")
        if number(ev("mat_full")) and ev("mat_full")>0:
            eq(ev("m5_share"),m5/ev("mat_full"),"M5 share")
            eq(ev("m5_reserve_share"),m5/ev("mat_full"),"M5 + zero reserve share")
        else: issues.append("MAT must be positive for cost charts")

        # Existing parser verifies direct/cumulative and base process amounts.
        # Additionally reconcile selected routes, all final-step amounts and VA subtotal.
        by_source=defaultdict(list)
        for row,rec in records(book,"3-ProcessCost","Step Direct (CNY)"):
            step=get(rec,"Step")
            if not number(step): continue
            sid=get(rec,"Source BOM Row")
            if not number(sid) or int(sid)!=sid or sid not in bom_records:
                issues.append(f"Process row {row}: invalid Source BOM Row");continue
            source=bom_records[sid]
            if get(source,"Part No")!=get(rec,"Part No") or get(source,"Has L0 Route")!="Y":
                issues.append(f"Process row {row}: incorrect route/source identity")
            by_source[sid].append((step,rec))
        expected_routes={row for row,r in bom_records.items() if get(r,"Has L0 Route")=="Y"}
        if set(by_source)!=expected_routes:issues.append("L0 route coverage conflicts with BOM route flags")
        for sid,steps in by_source.items():
            steps.sort(key=lambda t:t[0])
            if [s for s,_ in steps]!=list(range(1,len(steps)+1)) or [i for i,(_,r) in enumerate(steps) if get(r,"Is Last Step (Y/N)")=="Y"]!=[len(steps)-1]:
                issues.append(f"BOM row {sid}: incomplete or duplicate L0 route");continue
            for _,rec in steps[:-1]:
                if any(get(rec,"Process Amt "+k) not in (None,"") for k in SCENARIOS):
                    issues.append(f"BOM row {sid}: nonfinal process contribution")
            final=steps[-1][1]
            for i,k in enumerate(SCENARIOS):
                v=get(final,"Process Amt "+k)
                if not number(v) or v<0:issues.append(f"BOM row {sid}: invalid final process amount {k}")
                else:
                    if get(bom_records[sid],"Counted In Total")!="Y" and not close(v,0):
                        issues.append(f"BOM row {sid}: excluded process contribution")
                    l0_sum[i]+=v
        pdc=unique_row(book,"3-ProcessCost",lambda v:str(v[0]).startswith("PDC（"))
        l2=unique_row(book,"3-ProcessCost",lambda v:str(v[0]).startswith("PDC + PDOH + PAC"))
        va=unique_row(book,"3-ProcessCost",lambda v:v[0]=="VA 合计")
        params={values(r)[0]:values(r)[2] for r in book["sheets"].get("1-Assumptions",[]) if len(values(r))>2}
        for i,k in enumerate(SCENARIOS):
            rate=params.get("K_VA_"+k.upper())
            if not number(rate) or rate<0:
                issues.append("Missing or invalid K_VA_"+k.upper());continue
            if expected_routes: eq(values(pdc)[i+2],l0_sum[i],"L0 "+k)
            elif (values(pdc)+[None]*5)[i+2] not in (None,"",0):issues.append("L0 subtotal present without routes")
            expected_l2=non_l0[i]*rate
            eq(values(l2)[i+2],expected_l2,"L2 "+k)
            eq(values(va)[i+2],l0_sum[i]+expected_l2,"VA "+k)
        eq(ev("invalid_process_steps"),0,"Invalid process step count")
    except (ValueError, IndexError, TypeError, KeyError) as exc:
        issues.append("Cost source structure: "+str(exc))
    if issues:
        return {"available":False,"status":"unavailable","issues":list(dict.fromkeys(issues)),
                "metrics":{},"functional_mat":[],"bom_summary":{}}
    metrics={k:source_cell("should_cost",c) for k,c in export.items() if c and c["value"] not in (None,"")}
    # Add explicit units to the machine-owned numerical interface.
    for key,cell in metrics.items():
        if key in ("mat_full","mat_anchored","va_base","ppc_low","ppc_base","ppc_high"):cell["unit"]="CNY/unit"
        elif key in ("m5_share","m5_reserve_share","full_row_coverage","unpriced_share","coverage_by_mass"):cell["unit"]="fraction"
        elif key.endswith("_n") or key=="invalid_process_steps":cell["unit"]="rows"
    # Do not copy old free-text subtotal/caliber/labels into slide text; renderer uses status.
    for k in ("subtotal_label","ppc_label","caliber"):metrics.pop(k,None)
    return {"available":True,"status":parsed["status"],"issues":[],"metrics":metrics,
            "functional_mat":[dict(function=k,**v) for k,v in sorted(groups.items())],
            "bom_summary":{"physical_rows":len(ids),"required_rows":sum(get(r,"Row Type")=="汇总件" for r in bom_records.values()),
                           "physical_mass_kg":sum(c["value"] for c in physical_mass) if mass_known else None,
                           "physical_mass_refs":[c["ref"] for c in physical_mass] if mass_known else [],
                           "mass_status":"known_from_source_boundaries" if mass_known else "unverified"},
            "quantity_status":ev("quantity_status")}


def image_info(path):
    if path is None:
        return {"status":"missing"}
    from PIL import Image
    path=Path(path).resolve()
    before=digest(path)
    if path.suffix.lower() not in (".jpg",".jpeg",".png",".webp"):
        raise ValueError("Images must be approved local JPG/PNG/WebP files")
    with Image.open(path) as im:
        if im.format not in ("JPEG","PNG","WEBP") or im.width*im.height>40_000_000:
            raise ValueError("Invalid image format or dimensions")
        im.load(); size=list(im.size)
    if digest(path)!=before:raise ValueError("Image changed during extraction")
    return {"status":"provided","path":str(path),"sha256":before,"pixels":size}


def extract(benchmark, should_cost, *, display_name, images=None, allow_draft=False):
    if not isinstance(display_name,str) or not display_name.strip():
        raise ValueError("Explicit display name required")
    books={"benchmark":strict_book(benchmark),"should_cost":strict_book(should_cost)}
    b,c=books["benchmark"],books["should_cost"]
    if b["identity"]!=c["identity"]:
        raise ValueError("Benchmark and Should-Cost Product ID/Scope ID mismatch")
    if b["warnings"]:
        raise ValueError("Benchmark source contains invalid/missing cell caches: "+b["warnings"][0])
    tables,context=extract_benchmark(b)
    cost=validate_cost(c)
    if not cost["available"] and not allow_draft:
        raise ValueError("Cost data unavailable; repair and recalculate in Excel:\n"+"\n".join(cost["issues"][:20]))
    return {"schema":SCHEMA,"identity":b["identity"],"display_name":display_name.strip(),"sections":ORDER,
            "sources":{k:{"file":v["file"],"sha256":v["sha256"]} for k,v in books.items()},
            "tables":tables,"context":context,"cost":cost,
            "images":{key:image_info((images or {}).get(key)) for key in IMAGE_SLOTS},
            "cache_limit":CACHE_LIMIT,"review_required":True}


def blank_plan(data):
    # The model fills prose only. Row IDs and machine-owned data remain separate.
    return {"schema":PLAN_SCHEMA,"data_sha256":canonical_hash(data),"identity":data["identity"].copy(),
            "language":"en","system_summary":{"text":"","row_ids":[]},
            "key_findings":[],
            "product_profile":{"text":"","refs":[]},
            "vehicle_profile":{"text":"","refs":[]},
            "rows":{key:[{"id":r["id"],**{f:"" for f in FIELDS[key] if f!="step"}} for r in rows]
                    for key,rows in data["tables"].items()}}


def write_json(path,data):
    fd,tmp=tempfile.mkstemp(prefix=".pending-",suffix=".json",dir=path.parent)
    try:
        with os.fdopen(fd,"w",encoding="utf-8") as f:
            json.dump(data,f,ensure_ascii=False,indent=2,allow_nan=False);f.write("\n")
        os.replace(tmp,path)
    finally:Path(tmp).unlink(missing_ok=True)


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--benchmark",type=Path,required=True)
    ap.add_argument("--should-cost",type=Path,required=True)
    ap.add_argument("--product",required=True,help="explicit current product display name")
    ap.add_argument("--out-dir",type=Path,required=True,help="task directory inside reports/")
    ap.add_argument("--vehicle-photo-1",type=Path)
    ap.add_argument("--vehicle-photo-2",type=Path)
    ap.add_argument("--explode",type=Path)
    ap.add_argument("--allow-draft",action="store_true",help="keep diagnostic data but suppress all unavailable cost metrics")
    ap.add_argument("--overwrite",action="store_true")
    a=ap.parse_args()
    directory=a.out_dir.resolve()
    if not directory.is_relative_to(REPORTS.resolve()) or directory==REPORTS.resolve():
        ap.error("--out-dir must be a specific task folder inside reports/")
    directory.mkdir(parents=True,exist_ok=True)
    paths=[require_new_output(directory/n,a.overwrite) for n in ("presentation-data.json","presentation-plan.json")]
    if any(not p.resolve().is_relative_to(directory) for p in paths):raise ValueError("Output escapes task directory")
    data=extract(a.benchmark,a.should_cost,display_name=a.product,
                 images=dict(vehicle_photo_1=a.vehicle_photo_1,vehicle_photo_2=a.vehicle_photo_2,exploded_photo=a.explode),allow_draft=a.allow_draft)
    write_json(paths[0],data);write_json(paths[1],blank_plan(data))
    print(f"Presentation data: {paths[0]} | Cost: {data['cost']['status']}")
    print(f"Fill prose only: {paths[1]} | rows: "+", ".join(f"{k}={len(v)}" for k,v in data["tables"].items()))

if __name__=="__main__":main()
