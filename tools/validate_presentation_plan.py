#!/usr/bin/env python3
"""Validate the PPT prose plan against the exact current-task workbook extraction."""
from __future__ import annotations
import argparse
import json
from pathlib import Path
import re

from extract_presentation_data import (SCHEMA, PLAN_SCHEMA, FIELDS, canonical_hash, extract, number, IMAGE_SLOTS)

METRIC_TOKEN=re.compile(r"\{\{metric:([a-z0-9_]+)\}\}")

def require_keys(obj,keys,label):
    if not isinstance(obj,dict) or set(obj)!=set(keys):
        raise ValueError(label+": unexpected or missing fields; data overrides forbidden")

def validate(data,plan):
    if data.get("schema")!=SCHEMA:raise ValueError("Unknown data schema")
    require_keys(plan,("schema","data_sha256","identity","language","system_summary","key_findings","product_profile","vehicle_profile","rows"),"Plan")
    if plan["schema"]!=PLAN_SCHEMA or plan["data_sha256"]!=canonical_hash(data) or plan["identity"]!=data["identity"]:
        raise ValueError("Plan is not bound to this product/scope and data snapshot")
    if plan["language"] not in ("en","zh"):raise ValueError("Unsupported language")
    ids={r["id"] for rows in data["tables"].values() for r in rows}
    context={c["ref"] for c in data["context"]}
    metrics=data["cost"]["metrics"]
    def prose(value,label):
        if not isinstance(value,str) or not value.strip():
            raise ValueError(label+": nonempty prose required")
        if len(value)>20000:raise ValueError(label+": oversized prose")
        for m in METRIC_TOKEN.finditer(value):
            if m[1] not in metrics or not number(metrics[m[1]]["value"]):
                raise ValueError(label+": unavailable numeric metric "+m[1])
        if "{{" in METRIC_TOKEN.sub("",value) or "}}" in METRIC_TOKEN.sub("",value):
            raise ValueError(label+": unresolved/unsupported placeholder")
    def claim(obj,label):
        require_keys(obj,("text","row_ids"),label)
        prose(obj["text"],label)
        refs=obj["row_ids"]
        if not isinstance(refs,list) or not refs or any(not isinstance(r,str) or r not in ids for r in refs):
            raise ValueError(label+": use current Benchmark row IDs")
    claim(plan["system_summary"],"System summary")
    if not isinstance(plan["key_findings"],list):raise ValueError("Key findings must be a list")
    for i,item in enumerate(plan["key_findings"]):claim(item,f"Key finding {i+1}")
    for key in ("product_profile","vehicle_profile"):
        obj=plan[key];require_keys(obj,("text","refs"),key)
        if not isinstance(obj["text"],str) or not isinstance(obj["refs"],list):raise ValueError(key+": malformed profile")
        if obj["text"].strip():
            prose(obj["text"],key)
            if not obj["refs"] or any(not isinstance(r,str) or r not in context for r in obj["refs"]):
                raise ValueError(key+": reference current workbook scope/context")
        elif obj["refs"]:raise ValueError(key+": missing profile prose")
        # Empty profile -> missing data in the future renderer, not legacy content.
    require_keys(plan["rows"],FIELDS,"Rows")
    for key,rows in data["tables"].items():
        actual=plan["rows"][key]
        if not isinstance(actual,list) or len(actual)!=len(rows):raise ValueError(key+": preserve all source rows")
        for src,edit in zip(rows,actual):
            fields=[f for f in FIELDS[key] if f!="step"]
            require_keys(edit,["id",*fields],src["id"])
            if edit["id"]!=src["id"]:raise ValueError(key+": source row order/ID mismatch")
            for f in fields:prose(edit[f],src["id"]+" "+f)
    return {"valid":True,"rows":len(ids),"key_findings":len(plan["key_findings"]),
            "cost_status":data["cost"]["status"],
            "limit":"Structural, identity, snapshot and reference checks only; prose truth, numerical claims and evidence interpretation still require engineering review."}

def validate_files(benchmark,should_cost,data,plan):
    # Re-extract to detect a hand-edited machine-owned JSON, stale workbook or changed photo.
    images={k:v["path"] for k,v in data["images"].items() if v["status"]=="provided"}
    fresh=extract(benchmark,should_cost,display_name=data["display_name"],images=images,
                  allow_draft=not data["cost"]["available"])
    if canonical_hash(fresh)!=canonical_hash(data):raise ValueError("Machine-owned data differs from fresh extraction")
    return validate(fresh,plan)

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    for arg in ("benchmark","should-cost","data","plan"):ap.add_argument("--"+arg,type=Path,required=True)
    a=ap.parse_args()
    data=json.loads(a.data.read_text(encoding="utf-8"));plan=json.loads(a.plan.read_text(encoding="utf-8"))
    result=validate_files(a.benchmark,a.should_cost,data,plan)
    print(json.dumps(result,ensure_ascii=False,indent=2))
if __name__=="__main__":main()
