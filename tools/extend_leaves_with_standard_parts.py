#!/usr/bin/env python3
"""Compatibility CLI: preserve standard-part positions; never invent prices or mass containment."""
from __future__ import annotations
import argparse
import csv
from pathlib import Path


def read_csv(path):
    with path.open(encoding="utf-8-sig",newline="") as f:
        r=csv.DictReader(f);return list(r.fieldnames or []),list(r)


def write_csv(path,fields,rows):
    path.parent.mkdir(parents=True,exist_ok=True)
    with path.open("w",encoding="utf-8-sig",newline="") as f:
        w=csv.DictWriter(f,fieldnames=fields,extrasaction="ignore");w.writeheader();w.writerows(rows)


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    for name in ("subtree","leaves","attrs","prices","prefix"):ap.add_argument("--"+name,type=Path,required=True)
    a=ap.parse_args()
    _,sub=read_csv(a.subtree);lf,leaves=read_csv(a.leaves);af,attrs=read_csv(a.attrs);pf,prices=read_csv(a.prices)
    extra=["Record ID","Source Row","Source Path","Parent Part No","Parent Record ID","Quantity Basis","Mass Accounting"]
    lf+= [x for x in extra if x not in lf]
    af+= [x for x in ["Record ID","CS Part","Notes"] if x not in af]
    by_part={}
    for row in leaves:by_part.setdefault(row.get("CS Part",""),[]).append(row)
    seen={r.get("Record ID") for r in leaves if r.get("Record ID")}
    added=0
    for source_row,r in enumerate(sub,2):
        if (r.get("part_type") or r.get("Part Type") or "").lower()!="standard":continue
        part=r.get("cs_part") or r.get("CS Part") or ""
        rid=r.get("Record ID") or "SUBTREE-ROW-"+str(source_row)
        if rid in seen:continue
        if part in by_part:
            raise ValueError("ambiguous existing standard-part position: provide matching Record ID for "+part)
        seen.add(rid)
        # No grouping by part number: preserve each position and its original quantity.
        row={"Record ID":rid,"Source Row":r.get("source_row") or source_row,
             "CS Part":part,"Name":r.get("name") or r.get("Name"),
             "Quantity":r.get("qty") or r.get("Quantity"),"Part Type":"Standard",
             "Part Weight":r.get("part_weight"),"Total Weight (kg)":r.get("total_weight"),
             "Material Group":r.get("material_group"),"Material Species":r.get("material_species")}
        for k in extra:
            if r.get(k):row[k]=r[k]
        row.setdefault("Mass Accounting","unknown");row.setdefault("Quantity Basis","unknown")
        leaves.append(row);attrs.append({"Record ID":rid,"CS Part":part,"Notes":"Position retained; missing price requires Agent estimation; mass boundary unverified"});added+=1
    write_csv(a.prefix.with_name(a.prefix.name+"-leaves-v3.csv"),lf,leaves)
    write_csv(a.prefix.with_name(a.prefix.name+"-purchased-attributes-v3.csv"),af,attrs)
    write_csv(a.prefix.with_name(a.prefix.name+"-price-evidence-v7.csv"),pf,prices)
    print(f"Retained {len(leaves)} rows; added {added} standard positions; prices unchanged. Missing prices require evidence/model input.")
    return 0

if __name__=="__main__":raise SystemExit(main())
