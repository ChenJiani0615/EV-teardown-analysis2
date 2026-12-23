"""Derive eight-section prose and a non-additive BOM evidence map from checked inputs."""
import re
import extract_presentation_data as source
from validate_presentation_plan import validate


def crosswalk(findings, book, aliases):
    import surface_scan as scan
    bom = {}
    for _, rec in source.records(book, "2-BOM", "Qty per Unit"):
        if source.get(rec, "Row Type") not in ("汇总件", "参考件"):
            continue
        key = str(source.get(rec, "Record ID") or "").strip()
        if not key or key in bom:
            raise ValueError("Missing or duplicate BOM Record ID: " + key)
        bom[key] = dict(counted=source.get(rec, "Counted In Total"),
                        amount=source.get(rec, "Counted Amount"),
                        ref=source.cell_ref("should_cost", rec["Counted Amount"]))
    result = {}
    for row in findings:
        if row["Status"] not in ("finding", "candidate"):
            continue
        fid = row["Finding ID"]
        triage, error = scan._finding_triage(row["Reason"])
        if error:
            raise ValueError(fid + ": " + error)
        rows = scan._ids(row["Report Rows"])
        ids = scan._ids(row["Record IDs"])
        links = {}
        for key in ids:
            target = aliases.get(key, key)
            if key in bom and target != key:
                raise ValueError("Cannot redirect existing Record ID " + key)
            links[key] = dict(target=target, source=bom.get(target))
        if any(r.startswith("C") for r in rows) and (
                not links or any(not v["source"] for v in links.values())):
            raise ValueError(fid + ": unresolved cost Record IDs")
        eligible = (row["Status"] == "finding" and row["Priority"] == "high"
                    and row["Confidence"] in ("high", "medium")
                    and triage["action"] == "入表" and bool(rows) and bool(row["Evidence"].strip()))
        result[fid] = dict(rows=rows, records=links, eligible=eligible,
                           confidence=row["Confidence"], action=triage["action"],
                           observation=row["Observation"], verification=row["Verification"],
                           evidence=row["Evidence"], tradeoff=row["Trade-off"])
    return result


def compose(data, brief, mapping):
    plan = source.blank_plan(data)
    allowed = {"system_summary", "language", "vehicle_profile", "product_profile"}
    if set(brief) - allowed - {"edits", "highlights", "snapshot"}:
        raise ValueError("Unsupported brief fields")
    for key in allowed & brief.keys():
        plan[key] = brief[key]
    edits = dict(brief.get("edits", {}))
    for section, rows in plan["rows"].items():
        for dst, src in zip(rows, data["tables"][section]):
            changes = edits.pop(dst["id"], {})
            if set(changes) - (set(dst) - {"id"}):
                raise ValueError("Unknown field or row override")
            for name in set(dst) - {"id"}:
                dst[name] = changes.get(name, str(src["fields"][name]["value"]))
    if edits:
        raise ValueError("Unknown row edits")
    seen = set()
    for fid, item in brief.get("highlights", {}).items():
        entry = mapping[fid]
        if not entry["eligible"]:
            raise ValueError(fid + ": not eligible for summary")
        labels = ["baseline", "impact", "boundary", "decision", "verification"]
        values = [item[k].strip() for k in labels]
        if set(item) != set(labels) or len(set(values)) != len(labels) or any(
                not v or re.fullmatch(r"(?i)tbd|todo|n/?a|unknown|待定|待补|[-—?]+", v) for v in values):
            raise ValueError(fid + ": incomplete decision rationale")
        if tuple(values) in seen:
            raise ValueError("Repeated decision rationale")
        seen.add(tuple(values))
        text = f"{fid} [{entry['confidence']}] " + " · ".join(values)
        plan["key_findings"].append(dict(text=text, row_ids=entry["rows"]))
    validate(data, plan)
    return plan
