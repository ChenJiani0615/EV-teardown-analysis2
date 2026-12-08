#!/usr/bin/env python3
"""从 Teardown Data 宽表抽出某个总成的叶件清单（CSV），可叠加 Word 记录里的补充字段。

用法:
    python tools/build_leaf_list.py \
        --workbook data/ex90-rear-inverter/VolvoEX90Ultra2025_TeardownData_Overview.xlsx \
        --top OBCM --root "OBCM Assy" \
        --overrides data/ex90-ultra-obcm/derived/obcm-records.csv \
        --out data/ex90-ultra-obcm/derived/obcm-leaves.csv

说明:
    保留全部结构叶节点；未知质量不等于零。输出源行、路径与父件证据，
    不自动推断每父件数量或父件质量包含子件。非叶节点范围在对账中列明。
"""

from __future__ import annotations

import argparse
import csv
import math
import re
from pathlib import Path

import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
from teardown_xlsx import load_rows  # noqa: E402

OUT_FIELDS = [
    "CS Part", "Name", "Quantity", "Part Weight", "Fastener Weight", "Total Weight (kg)",
    "Material Group", "Material Species", "Material Species (Tested)", "Manufacturer",
    "Marking Number", "Length", "Width", "Height", "Thickness (T)", "Part Type",
    "Number of Interface", "Depth", "Record ID", "Source Row", "Source Path",
    "Parent Part No", "Parent Record ID", "Quantity Basis", "Mass Accounting", "Record Role",
    "Part Weight Basis", "Raw Part Weight", "Raw Fastener Weight", "Raw Total Weight",
    "Raw Part Weight Basis", "Fastener Weight Role", "Mass Evidence",
]

NUM_RE = re.compile(r"-?\d+(?:\.\d+)?")


def num(value: object) -> float | None:
    if value is None:
        return None
    m = NUM_RE.search(str(value))
    return float(m.group()) if m else None


def load_overrides(path: Path) -> dict[str, dict[str, str]]:
    out: dict[str, dict[str, str]] = {}
    with path.open(encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            part = (row.get("Record ID") or row.get("CS Part") or "").strip()
            if part:
                if part in out:
                    raise ValueError('ambiguous duplicate override: ' + part)
                out[part] = {k: (v or "").strip() for k, v in row.items() if k}
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description="宽表 → 叶件清单 CSV")
    ap.add_argument("--workbook", type=Path, required=True)
    ap.add_argument("--top", required=True, help="总成名，对应 Level 1")
    ap.add_argument("--root", default=None, help="可再限定在某个子总成（如 'OBCM Assy'）")
    ap.add_argument("--overrides", type=Path, default=None)
    ap.add_argument("--part-weight-basis", choices=("per-unit", "row-total"), help="Verified source Part Weight convention; do not guess")
    ap.add_argument("--fastener-weight-role", choices=("reference", "unresolved"), default="unresolved", help="reference only when independent fastener rows cover this same mass")
    ap.add_argument("--mass-evidence", default="", help="Local evidence for mass convention / reference fasteners")
    ap.add_argument("--out", type=Path, required=True)
    args = ap.parse_args()

    _, rows, _ = load_rows(args.workbook)
    sub = [r for r in rows if str(r["levels"][1] or "") == args.top]
    if args.root:
        sub = [r for r in sub if args.root in [str(x) for x in r["levels"] if x]]
    if not sub:
        raise SystemExit(f"宽表里没有 {args.top} / {args.root}")

    for r in sub:
        r["path"] = tuple(str(x) for x in r["levels"] if x)
    prefix: set[tuple] = set()
    for r in sub:
        p = r["path"]
        for k in range(1, len(p)):
            prefix.add(p[:k])

    # Preserve structural leaves even when mass is unknown. Non-leaf rows remain
    # in the source workbook; reconciliation explicitly reports this scope.
    leaves = [r for r in sub if r["path"] not in prefix]
    from collections import Counter
    counts = Counter(str(r["cs_part"]).strip() for r in leaves)
    overrides = load_overrides(args.overrides) if args.overrides else {}

    args.out.parent.mkdir(parents=True, exist_ok=True)
    hit = 0
    normalized = []
    unresolved_fw = 0
    pending = args.out.with_name(args.out.name + ".pending")
    with pending.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=OUT_FIELDS)
        w.writeheader()
        for r in leaves:
            part = str(r["cs_part"]).strip()
            rid = f"ROW-{r['source_row']}"
            if counts[part] > 1 and part in overrides:
                raise ValueError("ambiguous override for duplicate CS Part: use Record ID for " + part)
            ov = overrides.get(rid, overrides.get(part, {}))
            qty = num(r["qty"])
            pw, fw, tw = (num(r[k]) for k in ("part_weight", "fastener_weight", "total_weight"))
            if any(v is not None and (not math.isfinite(v) or v < 0) for v in (pw, fw, tw)):
                raise ValueError("invalid source mass: " + rid)
            basis = ov.get("Part Weight Basis") or args.part_weight_basis
            evidence = ov.get("Mass Evidence") or args.mass_evidence
            role = ov.get("Fastener Weight Role") or args.fastener_weight_role
            if role not in ("reference", "unresolved"):
                raise ValueError("invalid Fastener Weight Role: " + rid)
            if pw is not None and basis not in ("per-unit", "row-total"):
                if qty == 1:
                    basis = "per-unit"
                else:
                    raise ValueError("ambiguous Part Weight basis: " + rid + "; verify source then set --part-weight-basis or position override")
            if fw and role == "reference" and not evidence.strip():
                raise ValueError("reference fastener mass requires evidence: " + rid)
            if pw is not None and basis == "row-total":
                unit_mass = pw / qty if qty and qty > 0 and math.isfinite(qty) else None
            elif pw is not None:
                unit_mass = pw
            elif tw is not None and not fw and qty and qty > 0 and math.isfinite(qty):
                unit_mass = tw / qty
            else:
                unit_mass = None
            body_total = unit_mass * qty if unit_mass is not None and qty and qty > 0 and math.isfinite(qty) else None
            mass_accounting = ov.get("Mass Accounting", "unknown")
            if fw and role != "reference":
                unresolved_fw += 1
                mass_accounting = "unresolved fastener mass"
            normalized.append(body_total)
            if ov:
                hit += 1
            rec = {
                "CS Part": part,
                "Record ID": f"ROW-{r['source_row']}",
                "Source Row": r["source_row"],
                "Source Path": " / ".join(r["path"]),
                "Parent Part No": "",
                "Parent Record ID": "",
                "Quantity Basis": ov.get("Quantity Basis", "unknown"),
                "Mass Accounting": mass_accounting,
                "Record Role": "unexpanded assembly" if str(r.get("part_type") or "").lower() == "assembly" else "leaf",
                "Name": r["name"],
                "Quantity": r["qty"],
                "Part Weight": unit_mass,
                "Fastener Weight": fw,
                "Total Weight (kg)": body_total,
                "Part Weight Basis": "per-unit",
                "Raw Part Weight": r["part_weight"], "Raw Fastener Weight": r["fastener_weight"],
                "Raw Total Weight": r["total_weight"], "Raw Part Weight Basis": basis or "unknown",
                "Fastener Weight Role": role if fw else "not-applicable", "Mass Evidence": evidence,
                "Material Group": r["material_group"] or "Mixed Material",
                "Material Species": r["material_species"],
                "Material Species (Tested)": r["material_tested"],
                "Manufacturer": ov.get("Manufacturer") or r["manufacturer"],
                "Marking Number": ov.get("Marking Number") or r["marking"],
                "Length": num(ov.get("Length")) if ov.get("Length") else r["length"],
                "Width": num(ov.get("Width")) if ov.get("Width") else r["width"],
                "Height": num(ov.get("Height")) if ov.get("Height") else r["height"],
                "Thickness (T)": num(ov.get("Thickness (T)")) if ov.get("Thickness (T)") else r["thickness"],
                "Part Type": r["part_type"],
                "Number of Interface": r["interfaces"],
                "Depth": r["depth"],
            }
            parents = [x for x in sub if x["path"] == r["path"][:-1]]
            if len(parents) == 1:
                rec["Parent Part No"] = parents[0]["cs_part"]
                rec["Parent Record ID"] = f"ROW-{parents[0]['source_row']}"
            elif len(parents) > 1:
                raise ValueError("ambiguous hierarchy path: " + rec["Source Path"])
            w.writerow(rec)

    pending.replace(args.out)
    print(f"Scope reconciliation: input={len(rows)}, selected={len(sub)}, structural_nonleaf={len(sub)-len(leaves)}, output={len(leaves)}")
    known = [v for v in normalized if v is not None]
    print(f"Body-only mass subtotal={sum(known):.6f} kg; unknown mass rows={len(leaves)-len(known)}; unresolved FW rows={unresolved_fw}")
    print("Do not certify physical mass closure until raw quantities, missing mass and fastener reference mappings are verified.")
    print(f"叠加 Word 记录 {hit} 个 → {args.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
