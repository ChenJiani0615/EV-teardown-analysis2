"""Cross-check the assembly, observation and decision records before packaging."""
from decimal import Decimal
import re
import extract_presentation_data as src
import surface_scan as scan

ACTIONS = {"locate", "install", "apply", "connect", "fasten", "inspect", "test", "prepare", "join"}
MULTI = re.compile(r"(安装|装配|插接|紧固|合盖|涂胶|焊接|压装|贴合|锁紧|测试|检测|\b(?:install|connect|fasten|tighten|apply|test|inspect|weld|mount|fit|insert)\b)", re.I)


def require(ok, reason):
    if not ok:
        raise ValueError("Engineering review: " + reason)


def text(v):
    return isinstance(v, str) and v.strip().casefold() not in {"", "-", "unknown", "tbd", "n/a", "待定", "未知"}


def template(data, book, discovery, mapping):
    parts = {}
    for _, rec in src.records(book, "2-BOM", "Qty per Unit"):
        if src.get(rec, "Row Type") not in ("汇总件", "参考件"):
            continue
        key = str(src.get(rec, "Record ID") or "").strip()
        parts[key] = dict(qty=src.get(rec, "Qty per Unit"), allocations={}, exclusion="",
                          interfaces=[], expected_interfaces=None, no_interface_reason="")
    surfaces = scan._csv_read(discovery/"surface-ledger.csv", scan.DISC_SURFACE_FIELDS)
    steps = {r["id"]:dict(operation=r["fields"]["action"]["value"], kind="", location="", records=[])
             for r in data["tables"]["D"]}
    rows = {r["id"]:dict(fact="", basis="", inference="", uncertainty="", quantities={})
            for group in "ABC" for r in data["tables"][group]}
    return dict(binding=src.canonical_hash([data["identity"],data["tables"],mapping,surfaces,parts]),
                parts=parts, steps=steps, rows=rows,
                instances={r["Surface ID"]:dict(location="", records=scan._ids(r["Record IDs"]))
                           for r in surfaces if r["判读结论"] not in ("缺图","不适用")},
                decisions={f:dict(alternative="", boundary="", decision="", falsifier="")
                           for f,v in mapping.items() if v["eligible"]})


def validate(review, model, aliases):
    require(set(review)==set(model) and review["binding"]==model["binding"], "stale evidence or workbook")
    for name in ("parts","steps","rows","instances","decisions"):
        require(set(review[name])==set(model[name]), name+" IDs differ from source")
    parts, steps = review["parts"], review["steps"]
    seen, links = set(), {k:set() for k in parts}
    for sid, item in review["instances"].items():
        records = item["records"]
        require(records==model["instances"][sid]["records"] and records and text(item["location"]), sid+" location/records")
        signature = (tuple(sorted(records)),item["location"].strip().casefold())
        require(signature not in seen, sid+" duplicate instance; specify physical face and position")
        seen.add(signature)
        for key in records:
            target = aliases.get(key,key)
            require(target in parts, sid+" unresolved interface "+key)
            links[target].add(sid)
    for rid, step in steps.items():
        op = step["operation"]
        require(op==model["steps"][rid]["operation"] and step["kind"] in ACTIONS and text(step["location"]), rid+" operation or location")
        require(len(set(MULTI.findall(str(op).casefold())))<=1, rid+" split independent actions")
        keys = step["records"]
        require(isinstance(keys,list) and keys and len(set(keys))==len(keys) and set(keys)<=parts.keys(), rid+" BOM references")
        if step["kind"] in {"install","apply","locate","connect","join","fasten"}:
            require(len(keys)==1, rid+" split distinct part groups")
    for key, part in parts.items():
        allocations = part["allocations"]
        require(part["qty"]==model["parts"][key]["qty"],key+" edited source quantity")
        require(type(part["expected_interfaces"]) is int and part["expected_interfaces"] == len(links[key]),
                key+" expected physical interface count differs from ledger")
        require(set(part["interfaces"])==links[key] and (bool(links[key]) != bool(text(part["no_interface_reason"]))),key+" reconcile interfaces")
        require(bool(allocations)!=bool(text(part["exclusion"])),key+" allocate or justify exclusion")
        if not allocations:
            require(not any(key in x["records"] and x["kind"]=="install" for x in steps.values()),key+" excluded but installed")
            continue
        for rid, step in steps.items():
            if key in step["records"] and step["kind"]=="install":
                require(rid in allocations, rid+" installation has no allocated parts")
        total = Decimal(0)
        for rid, qty in allocations.items():
            require(rid in steps and key in steps[rid]["records"] and steps[rid]["kind"] in {"install","apply","connect","locate","fasten","join"},key+" invalid first use "+rid)
            amount = Decimal(str(qty))
            require(amount.is_finite() and amount>0,key+" invalid quantity")
            counts = re.findall(r"(\d+)\s*(?:件螺钉|颗螺钉|颗螺栓|枚螺钉|screws?\b|bolts?\b)",steps[rid]["operation"],re.I)
            require(all(Decimal(v)==amount for v in counts), rid+" fastener count differs from allocation")
            total += amount
        require(total==Decimal(str(part["qty"])),key+" quantities do not reconcile")
    for rid, row in review["rows"].items():
        require(text(row["fact"]) and text(row["basis"]) and (text(row["inference"]) or text(row["uncertainty"])),rid+" separate observations and assumptions")
        require(row["fact"]!=row["inference"],rid+" repeated claim")
        for key, count in row["quantities"].items():
            require(key in parts and count==parts[key]["qty"],rid+" inconsistent per-unit count "+key)
    for fid, decision in review["decisions"].items():
        require(set(decision)==set(model["decisions"][fid]) and all(map(text,decision.values()))
                and len(set(decision.values()))==4, fid+" needs alternative, applicability, decision and disproof test")
