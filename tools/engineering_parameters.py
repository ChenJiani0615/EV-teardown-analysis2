"""Task-local evidence-backed engineering parameters. No external queries or invented prices."""
from __future__ import annotations
import csv
import json
import math
from pathlib import Path

ALLOWED_IDS={"AL_PRICE","CU_PRICE","ST_PRICE","PLASTIC_PRICE","FERRITE_PRICE","ELASTOMER_PRICE","FOAM_PRICE","ADHESIVE_PRICE","PLATE_PRICE","MAT_PRICE_LOW_RATIO","MAT_PRICE_HIGH_RATIO","K_VA_LOW","K_VA_BASE","K_VA_HIGH","MOH_RATIO"}

def finite(v, low=0, high=math.inf, inclusive=True):
    x=float(v)
    if isinstance(v,bool) or not math.isfinite(x) or x>high or (x<low if inclusive else x<=low):
        raise ValueError("Invalid engineering parameter")
    return x

def parameter_rows(defaults,path=None):
    """Keep original planning defaults; accept sourced local overrides only for known inputs."""
    rows={p[0]:tuple(p) for p in defaults}
    if path:
        seen=set()
        with Path(path).open(encoding="utf-8-sig",newline="") as f:
            reader=csv.DictReader(f)
            required={"Parameter ID","Value","Unit","Source","Date","Scope","Status"}
            if not required.issubset(reader.fieldnames or []):
                raise ValueError("Parameter CSV missing columns: "+", ".join(sorted(required)))
            for r in reader:
                key=(r["Parameter ID"] or "").strip()
                if key in seen or key not in rows or not (key in ALLOWED_IDS or key.startswith("RATE_")):
                    raise ValueError("Duplicate, unknown or protected parameter: "+key)
                seen.add(key)
                old=rows[key]
                if r["Unit"]!=old[3] or not all((r[k] or "").strip() for k in ("Source","Date","Scope")):
                    raise ValueError("Parameter unit/evidence invalid: "+key)
                if r["Status"] not in ("Measured","Quoted","Public evidence","Planning assumption"):
                    raise ValueError("Invalid parameter provenance status: "+key)
                val=finite(r["Value"],0,inclusive=False)
                if key.startswith("K_VA_") or key=="MOH_RATIO":
                    finite(val,0,1)
                rows[key]=(key,old[1],val,old[3],"Estimated",f"{r['Status']}; {r['Source']}; date={r['Date']}; scope={r['Scope']}")
    result=list(rows.values())
    v={p[0]:p[2] for p in result}
    if not 0<v["MAT_PRICE_LOW_RATIO"]<=1<=v["MAT_PRICE_HIGH_RATIO"]:
        raise ValueError("Material scenario ratios must bracket 1")
    if not 0<v["K_VA_LOW"]<=v["K_VA_BASE"]<=v["K_VA_HIGH"]<=1:
        raise ValueError("VA scenario ratios must be ordered")
    return result

def material_adjustment(net_cost, attrs):
    """Gross-to-good-unit utilization includes all material losses/rejects; credit bounded by scrap value."""
    if not any(k in attrs for k in ("material_utilization","scrap_recovery_fraction")):
        return net_cost,"net material only; loss/recovery unknown"
    if not str(attrs.get("material_loss_basis","")).strip():
        raise ValueError("Material utilization/recovery requires source and physical boundary")
    u=finite(attrs.get("material_utilization",1),0,1,False)
    recovery=finite(attrs.get("scrap_recovery_fraction",0),0,1)
    gross=net_cost/u
    credit=(gross-net_cost)*recovery
    return gross-credit,f"gross={gross:.6g}; scrap credit={credit:.6g}; utilization={u}; recovered value fraction={recovery}; {attrs['material_loss_basis']}"

def route_overrides(attrs):
    """Explicit task route; cycle-level rate and consumable, pieces per cycle before step yield."""
    raw=attrs.get("process_plan")
    if not raw:
        return None
    rows=json.loads(raw) if isinstance(raw,str) else raw
    if not isinstance(rows,list) or not rows:
        raise ValueError("process_plan must be a nonempty JSON list")
    result=[]
    for row in rows:
        if not isinstance(row,dict) or not all(str(row.get(k,"")).strip() for k in ("process","source","rate_basis")):
            raise ValueError("Each process step requires name/source/rate inclusions")
        cycle=finite(row["cycle_s"],0,inclusive=False)
        rate=finite(row["rate_cny_h"],0,inclusive=False)
        cons=finite(row.get("consumable_per_cycle",0))
        yld=finite(row["yield"],0,1,False)
        pieces=finite(row["pieces_per_cycle"],1)
        if not pieces.is_integer():
            raise ValueError("pieces_per_cycle must be a positive integer")
        result.append({"process":str(row["process"]),"cycle":cycle,"rate":rate,"cons":cons,"yield":yld,"pieces":int(pieces),"source":str(row["source"])+"; "+str(row["rate_basis"])})
    return result

def tooling_cost(attrs):
    """Only separately evidenced tooling excluded from machine and other rates."""
    keys=("tooling_investment_cny","tool_life_good_units","lifetime_demand_units")
    if not any(k in attrs for k in keys):
        return 0.0,"not separately modeled; no assumed tooling charge"
    if str(attrs.get("tooling_excluded_from_rates","")).lower() not in ("yes","y","true") or not str(attrs.get("tooling_basis","")).strip():
        raise ValueError("Separate tooling requires evidence it is excluded from machine/other rates")
    cost,life,demand=(finite(attrs[k],0,inclusive=False) for k in keys)
    count=math.ceil(demand/life)
    return count*cost/demand,f"{count} tools × {cost:g} / {demand:g} good units; capacity/tool={life:g}; {attrs['tooling_basis']}"

def homogeneous_set_price(ev):
    """Convert explicit task-local homogeneous delivered set evidence only, not catalog sets."""
    unit=str(ev.get("unit","CNY/piece")).lower()
    if unit not in ("cny/set","cny/套"):
        return ev
    n=ev.get("set_qty")
    if not ev.get("set_basis") or not n or str(ev.get("set_homogeneous","")).lower() not in ("yes","y","true"):
        return None
    # M5 breakdown is already required to be per delivered piece; reject set-based M5.
    if str(ev.get("price_type","")).strip().lower() not in ("quotation","quote","supplier quote","采购报价","报价","invoice","contract","comparable market price","comparable market"):
        return None
    try:
        n=finite(n,1)
        if not n.is_integer():return None
        out=dict(ev,unit="CNY/piece")
        for k in ("low","base","high"):
            if out.get(k) is not None:out[k]=float(out[k])/n
        out["basis"]=(out.get("basis") or "")+f"; homogeneous set / {int(n)} identical pieces; {ev['set_basis']}"
        return out
    except (ValueError,TypeError):return None
