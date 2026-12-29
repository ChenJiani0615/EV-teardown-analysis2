"""Approved V3 layout. Only numeric geometry and styles are retained from the review deck."""
import io
import json
import re
from datetime import date
from pathlib import Path
from urllib.parse import urlsplit
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches
from build_blank_ppt_template import rect, rgb
from build_presentation import Layout, choose_fonts
import extract_presentation_data as src
import validate_presentation as qa
from validate_presentation_plan import validate_files
from vision_review import atomic, require

STYLE = Path(__file__).parent/"templates/pptx/v3.json"
LABELS = ["Summary", "Vehicle and product introduction", "Exploded view", "Cost breakdown",
          "Cost insights", "Mechanical insights", "Material insights", "Assembly process"]
TITLES = ["Key findings", "Vehicle and product overview", "Exploded view",
          "Should-Cost Breakdown: MAT & VA", "Cost drivers and savings opportunities",
          "Mechanical design", "Material selection", "Assembly sequence"]
COLORS = ["0F766E","E99310","BB174D","526783","0089A3","7352A1","166534","9B573C","BF560B","FAB928"]


def english(value):
    require(isinstance(value,str) and value.strip() and re.search('[A-Za-z]',value)
            and not re.search(r'[\u3400-\u9fff?]|\{\{|\b(TODO|TBD|placeholder)\b',value,re.I),
            "Supply concise English statements: "+str(value)[:65])
    return value.strip()


def blank(data, vehicle):
    return dict(vehicle=vehicle, search=dict(query="",checked="",sources=[]),
                overview=[dict(heading="",fact="",source=0) for _ in range(4)],
                scope="", summaries=dict.fromkeys("CABD",""),
                cards={r["id"]:dict.fromkeys(["title","action","check"] if g=="D" else
                        ["title","observation","uncertainty","decision"],"")
                       for g,rows in data["tables"].items() for r in rows},
                focus=[], functions={r["function"]:"" for r in data["cost"]["functional_mat"]})


def check(data,plan,brief,vehicle,release=False):
    v=brief["v3"]
    require(plan["language"]=="en" and v["vehicle"]==vehicle, "V3 vehicle or language mismatch")
    for key in ("model","trim","market"):
        english(vehicle[key])
    require(re.fullmatch(r"20\d\d",str(vehicle["year"])), "Model year required")
    search=v["search"]
    for field in ("model","year","market","trim"):
        require(str(vehicle[field]).casefold() in search["query"].casefold(), "Search current vehicle including "+field)
    require(date.fromisoformat(search["checked"])<=date.today() and search["sources"],"Missing current vehicle research")
    if not release:
        require(search["checked"]==date.today().isoformat(), "Repeat vehicle search today before rendering")
    require(any(vehicle["model"].casefold() in item["title"].casefold() for item in search["sources"]),
            "Missing model-specific source title")
    for source in search["sources"]:
        u=urlsplit(source["url"])
        require(u.scheme=="https" and u.hostname and not u.username and not u.password, "Public source URL required")
        english(source["title"])
    require(len(v["overview"])==4,"Supply four sourced vehicle facts")
    for item in v["overview"]:
        english(item["heading"]); english(item["fact"])
        require(type(item["source"]) is int and 1<=item["source"]<=len(search["sources"]), "Source numbers start at 1")
    for key in ("cards","summaries","functions"):
        require(set(v[key])==set(blank(data,vehicle)[key]),"Stale V3 "+key)
    for value in [data["display_name"],v["scope"],*v["summaries"].values(),*v["functions"].values()]:
        english(value)
    for rid, card in v["cards"].items():
        require(set(card)==set(blank(data,vehicle)["cards"][rid]),"Card fields: "+rid)
        for value in card.values():
            english(value)
    require(1<=len(v["focus"])<=3 and len(set(v["focus"]))==len(v["focus"])
            and all(r in v["cards"] and not r.startswith("D") for r in v["focus"]), "Select 1–3 current insight rows")
    for item in plan["key_findings"]:
        require(set(v["focus"]) & set(item["row_ids"]), "Focus must cover selected findings")
    return v


def breakdown(data,book,v):
    metrics=data["cost"]["metrics"]
    mat,va,total=[metrics[k]["value"] for k in ("mat_full","va_base","ppc_base")]
    groups={}
    for row in data["cost"]["functional_mat"]:
        name=v["functions"][row["function"]]
        groups[name]=groups.get(name,0)+row["value"]
    require(1<=len(groups)<=6,"Group functions into at most six English categories")
    added={}
    for row in book["sheets"]["3-ProcessCost"]:
        cells=[c["value"] if c else None for c in row["cells"]]
        if len(cells)<4 or not str(cells[0]).startswith("PDC") or not cells[3]:
            continue
        label="Estimated integration" if "PDOH" in cells[0] else "Costed operations"
        require(label not in added,"Ambiguous VA split")
        added[label]=cells[3]
    require(all(src.number(z) and z>=0 for z in [mat,va,total,*groups.values(),*added.values()])
            and total>0 and src.close(sum(groups.values()),mat) and src.close(sum(added.values()),va)
            and src.close(mat+va,total),"V3 stack totals differ from current workbook")
    return [{"MAT":mat,"VA":va},groups,added]


def chart(slide,stacks):
    cd=CategoryChartData()
    cd.categories=["Total cost","MAT","VA"]
    for i,group in enumerate(stacks):
        for label,amount in group.items():
            cd.add_series(label,[amount if j==i else 0 for j in range(3)])
    obj=slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED_100,Inches(.58),Inches(2.58),
                                Inches(5.65),Inches(2.8),cd).chart
    obj.has_legend=False
    obj.has_title=False
    obj.plots[0].gap_width=40
    obj.plots[0].overlap=100
    obj.value_axis.has_major_gridlines=False
    obj.category_axis.visible=False
    obj.value_axis.visible=False
    colors=COLORS[:2+len(stacks[1])]+COLORS[-2:]
    for series,color in zip(obj.series,colors):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb=rgb(color)


def money(v):
    return f"{v:,.2f}"


def cost_slots(stacks):
    a,b,c=stacks
    out={14:"Cost per unit",15:"Each column shows the split within its own total.",
         26:"Purchased parts (MAT)",27:money(a["MAT"]),40:"Value added (VA)",41:money(a["VA"]),
         50:"Total cost includes purchased parts and value added. Each cost enters the total once."}
    for i,group in enumerate(stacks):
        total=sum(group.values())
        out[17+i*3]=money(total)
        out[18+i*3]=["Total cost","MAT","VA"][i]
        out[19+i*3]="\n".join(f"{name}  {value/total:.1%}" for name,value in group.items()) if total and len(group)<=3 else "See breakdown" if total else "No cost"
    for group,start in [(b,28),(c,42)]:
        for j,(name,amount) in enumerate(group.items()):
            out[start+j*2]=name
            out[start+j*2+1]=money(amount)+(f"   {amount/sum(group.values()):.1%}" if sum(group.values()) else "")
    return out


def pages(data,v,stacks):
    model=v["vehicle"]
    car=f'{model["year"]} {model["model"]} {model["trim"]}'
    cover={9:"AUTOMOTIVE POWER ELECTRONICS",10:data["display_name"],11:"Design comparison, cost breakdown and assembly sequence",12:car}
    overview={2:str(model["year"])+" model year",14:car,17:v["scope"],18:"Vehicle overview"}
    for i,item in enumerate(v["overview"]):
        overview[19+2*i]=item["heading"]
        overview[20+2*i]=item["fact"]
    summary={}
    for i,rid in enumerate(v["focus"]):
        card=v["cards"][rid]
        cover[14+3*i]=summary[13+6*i]=card["title"]
        cover[15+3*i]=summary[14+6*i]=card["observation"]
        summary[16+6*i]="Next check"
        summary[17+6*i]=card["decision"]
    yield 1,0,cover,[],13+3*len(v["focus"])
    yield 2,1,summary,v["focus"],12+6*len(v["focus"])
    yield 3,2,overview,[],99
    yield 4,3,{},[],99
    yield 5,4,{2:"CNY per unit",**cost_slots(stacks)},[],99
    for chapter,g in enumerate("CABD",5):
        process=g=="D"
        count=9 if process else 4
        rows=data["tables"][g]
        for start in range(0,len(rows),count):
            batch=rows[start:start+count]
            body={48 if process else 44:v["summaries"][g]}
            ids=[r["id"] for r in batch]
            if process:
                body[2]=f"Steps {start+1}–{start+len(batch)}"
                body[1]="Proposed assembly sequence"
            for j,key in enumerate(ids):
                card=v["cards"][key]
                if process:
                    a=13+j*4
                    body[a]=f'{start+j+1:02}   '+card["title"]
                    body[a+1]=card["action"]
                    body[a+2]="Check: "+card["check"]
                else:
                    a=13+j*8
                    body.update({a:card["title"],a+1:"What we found",a+2:card["observation"],
                                 a+3:"What remains open",a+4:card["uncertainty"],a+6:card["decision"]})
            yield 9 if process else 6,chapter,body,ids,12+len(ids)*(4 if process else 8)


def draw(data,plan,v,stacks):
    style=json.loads(STYLE.read_text())
    prs=Presentation()
    prs.slide_width=Inches(1280/96)
    prs.slide_height=Inches(7.5)
    props=prs.core_properties
    props.title=data["display_name"]
    props.identifier=data["identity"]["product_id"]
    props.subject=data["identity"]["scope_id"]
    props.author=props.last_modified_by=props.comments=""
    layout=Layout(prs,data,plan)
    layout.family,layout.reg,layout.bold,layout.reg_index,layout.bold_index=choose_fonts("en","")
    specs=list(pages(data,v,stacks))
    manifest=[]
    for number,(kind,chapter,slots,ids,end) in enumerate(specs,1):
        slide=prs.slides.add_slide(prs.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb=rgb("0C4743" if not chapter else "F8FAFC")
        footer=5 if chapter else 1
        if chapter:
            slots={0:f"{chapter:02}   /   "+LABELS[chapter-1].upper(),1:TITLES[chapter-1],**slots}
        slots[footer]=data["display_name"]+"   /   Engineering review"
        slots[footer+1]=f"{number} / {len(specs)}"
        manifest.append(dict(section=src.ORDER[chapter-1] if chapter else "Cover",rows=ids))
        for idx,slot in enumerate(style[str(kind)]):
            if not slot or (idx>=end and idx not in slots):
                continue
            typ=slot[0]
            x,y,width,h=[z/96 for z in slot[1:5]]
            if typ=="b":
                rect(slide,x,y,width,h,*slot[5:])
                continue
            if typ=="p":
                key="exploded_photo" if kind==4 else "vehicle_photo_"+str(idx-14)
                spec=data["images"][key]
                if spec["status"]!="provided":
                    continue
                with Image.open(spec["path"]) as img:
                    pixels=ImageOps.exif_transpose(img).convert("RGB")
                    pixels.info.clear()
                    stream=io.BytesIO()
                    pixels.save(stream,format="PNG")
                    scale=min(width/pixels.width,h/pixels.height)
                    a,b=pixels.width*scale,pixels.height*scale
                    slide.shapes.add_picture(stream,Inches(x+(width-a)/2),Inches(y+(h-b)/2),Inches(a),Inches(b))
                continue
            if idx not in slots:
                continue
            size,bold,color,fill=slot[5:]
            if fill:
                rect(slide,x,y,width,h,fill)
            if kind in (6,9) and idx==0:
                y=1/96
            if idx==1 and chapter:
                width=9.8
            if kind==5 and idx in (19,22,25):
                h=.96
            if idx==2 and chapter:
                y=.16
                h=.33
            if idx in (44,48) and kind in (6,9):
                width=12.4
            if kind==5 and idx in range(28,40,2):
                color=COLORS[2+(idx-28)//2]
            center=kind==5 and (17<=idx<=25 or idx==50)
            right=idx==footer+1 or (chapter and idx==2) or (kind==5 and idx>=27 and idx%2==1)
            align=PP_ALIGN.CENTER if center else PP_ALIGN.RIGHT if right else PP_ALIGN.LEFT
            size=min(36,int(size*2)/2)
            while size>=8:
                lines=layout.lines(slots[idx],width,size,bold)
                height=layout.height(lines,size)
                if height<=h+.001:
                    break
                size-=.5
            else:
                raise ValueError(f"Shorten slide {number} text: {slots[idx][:70]}")
            layout.text(slide,x,y+max(0,(h-height)/2),width,height,slots[idx],size,bold,color,align,
                        name="page_number" if idx==footer+1 else f"slot_{idx}",lines=lines)
        if kind==5:
            chart(slide,stacks)
        if kind==3:
            slide.notes_slide.notes_text_frame.text=json.dumps(v["search"],ensure_ascii=False)+"\n"+json.dumps(v["overview"],ensure_ascii=False)
    out=io.BytesIO()
    prs.save(out)
    return out.getvalue(),layout,manifest


def deliver(b,c,data,plan,brief,vehicle,path,release):
    validate_files(b,c,data,plan)
    v=check(data,plan,brief,vehicle,release)
    stacks=breakdown(data,src.strict_book(c),v)
    payload,layout,pages_out=draw(data,plan,v,stacks)
    manifest=dict(visual_status="UNVERIFIED" if "VISION_UNVERIFIED" in data["display_name"] else "CHECK_APPROVAL",
                  research=v["search"],version="V3",pages=pages_out,identity=data["identity"],stacks=stacks,
                  brief_hash=src.canonical_hash(brief),sources=data["sources"])
    target=path.with_suffix(".manifest.json")
    if not release:
        atomic(path,payload)
        atomic(target,json.dumps(manifest,indent=2,ensure_ascii=False).encode())
    require(json.loads(target.read_text(encoding="utf8"))==manifest,"Stale V3 manifest")
    raw=path.read_bytes()
    deck=Presentation(io.BytesIO(raw))
    f=qa.Findings()
    qa.check_package(raw,payload,f)
    qa.check_geometry(deck,layout,f)
    f.counts["slides"]=len(deck.slides)
    require(len(deck.slides)==len(pages_out) and len(
            [sh for sh in deck.slides[4].shapes if sh.has_chart])==1,"Missing cost chart")
    for group,rows in data["tables"].items():
        actual=[r for page in pages_out if page["section"]==src.ORDER[4+"CABD".index(group)] for r in page["rows"]]
        require(actual==[r["id"] for r in rows],"V3 row coverage")
    f.warn("SOURCE_REVIEW","Agent-reported public sources require human verification against model year, trim and market.")
    for key,spec in data["images"].items():
        if spec["status"]!="provided":
            f.warn("MISSING_IMAGE",key)
    validate_files(b,c,data,plan)
    return qa.result(f,qa.sha_bytes(raw),data,plan)
