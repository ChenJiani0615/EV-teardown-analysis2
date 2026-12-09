#!/usr/bin/env python3
"""Build clean editable Benchmark page prototypes, never open a historical product deck.

Requires python-pptx. No product data, photos, chart caches or arbitrary layout ops.
Outputs a design template and its semantic slot manifest; not an analysis deck.
"""
import argparse
import json
import re
from pathlib import Path
from zipfile import ZipFile
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

W,H=13.333333,7.5
P=dict(teal="0F766E",deep="115E59",dark="134E4A",cover="0C393A",cover_card="16504C",
       slate="0F172A",body="334155",muted="64748B",white="FFFFFF",bg="F8FAFC",
       line="E2E8F0",tint="F0FDFA",mint="CCFBF1",rose="E11D48",green="059669",
       purple="7E22CE",blue="0284C7",amber="92400E")
FONT="Inter"
MANIFEST=[]
CURRENT=None
def rgb(c): return RGBColor.from_string(P.get(c,c))
def inch(v):return Inches(v)
def rect(s,x,y,w,h,fill="white",line=None,r=0,name=None):
    a=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE,inch(x),inch(y),inch(w),inch(h))
    a.fill.solid();a.fill.fore_color.rgb=rgb(fill)
    if line:a.line.color.rgb=rgb(line);a.line.width=Pt(.6)
    else:a.line.fill.background()
    if r:a.adjustments[0]=.075
    if name:a.name=name
    return a
def tx(s,x,y,w,h,text,size=12,bold=False,color="body",align=PP_ALIGN.LEFT,slot=None,kind="text",margin=0):
    a=s.shapes.add_textbox(inch(x),inch(y),inch(w),inch(h))
    a.name=slot or ("label_"+str(a.shape_id))
    tf=a.text_frame;tf.clear();tf.word_wrap=True
    tf.margin_left=tf.margin_right=inch(margin);tf.margin_top=tf.margin_bottom=0
    tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=tf.paragraphs[0];p.alignment=align
    run=p.add_run();run.text="{{"+slot+"}}" if slot else text
    run.font.name=FONT;run.font.size=Pt(size);run.font.bold=bold;run.font.color.rgb=rgb(color)
    if slot:CURRENT["slots"].append(dict(name=slot,kind=kind,x=round(x,3),y=round(y,3),w=round(w,3),h=round(h,3),font_pt=size))
    return a
def label(s,x,y,w,h,text,size=10,color="muted",bold=True):return tx(s,x,y,w,h,text,size,bold,color)
def field(s,x,y,w,h,slot,size=12,bold=False,color="body",align=PP_ALIGN.LEFT,kind="text"):
    return tx(s,x,y,w,h,"",size,bold,color,align,slot,kind)
def frame(s,x,y,w,h,slot,kind="image"):
    rect(s,x,y,w,h,"bg","line",r=1)
    field(s,x+.14,y+.14,w-.28,h-.28,slot,11,False,"muted",PP_ALIGN.CENTER,kind)
def furniture(s,kicker,title,badge):
    label(s,.33,.22,9.7,.18,kicker,9,"teal")
    tx(s,.33,.43,10.3,.39,title,22.5,True,"slate")
    rect(s,10.98,.26,2.02,.27,"deep",r=1)
    tx(s,11.03,.26,1.92,.27,badge,9,True,"white",PP_ALIGN.CENTER)
    rect(s,.33,.88,12.67,.022,"teal")
    label(s,.33,7.21,2.0,.18,"Confidential | Benchmark",8,"muted",False)
    field(s,2.36,7.21,7.3,.18,"project_footer",8,color="muted")
    field(s,11.56,7.21,1.44,.18,"page_number",8,color="muted",align=PP_ALIGN.RIGHT)
    for i,c in enumerate(["teal","blue","purple","green","deep"]):rect(s,i*W/5,7.45,W/5,.04,c)
def slide(prs,layout,section,source,repeat=False):
    global CURRENT
    s=prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid();s.background.fill.fore_color.rgb=rgb("white")
    CURRENT=dict(layout=layout,section=section,reference_page=source,repeatable=repeat,slots=[])
    MANIFEST.append(CURRENT)
    return s
def panel(s,x,y,w,h,head,slot,body_size=12,fill="bg"):
    rect(s,x,y,w,h,fill,"line",r=1)
    label(s,x+.17,y+.11,w-.34,.24,head,11,"deep")
    field(s,x+.17,y+.44,w-.34,h-.57,slot,body_size)
def kpi(s,x,y,w,h,label_text,slot):
    rect(s,x,y,w,h,"tint","line",r=1)
    label(s,x+.14,y+.1,w-.28,.22,label_text,10,"teal")
    field(s,x+.14,y+.36,w-.28,h-.44,slot,21,True,"dark",kind="metric")
def brief(s,slot):
    rect(s,.33,6.63,12.67,.49,"deep",r=1)
    rect(s,.47,6.74,1.25,.26,"mint",r=1)
    tx(s,.51,6.74,1.17,.26,"BRIEF SUMMARY",8.5,True,"dark",PP_ALIGN.CENTER)
    field(s,1.86,6.68,10.94,.37,slot,11,color="white")
def table(s,cols,widths,slotprefix,rows=4,y=1.07,h=5.42):
    # Native, editable table; placeholder cells are only exemplars, never a fixed row limit.
    sh=s.shapes.add_table(rows+1,len(cols),inch(.33),inch(y),inch(sum(widths)),inch(h))
    sh.name=slotprefix+"_table"
    t=sh.table
    for j,w in enumerate(widths):t.columns[j].width=inch(w)
    t.rows[0].height=inch(.44)
    for i in range(1,rows+1):t.rows[i].height=inch((h-.44)/rows)
    for i in range(rows+1):
        for j,c in enumerate(cols):
            cell=t.cell(i,j);cell.fill.solid();cell.fill.fore_color.rgb=rgb("deep" if i==0 else "white" if i%2 else "bg")
            cell.margin_left=cell.margin_right=inch(.1);cell.margin_top=cell.margin_bottom=inch(.05)
            tf=cell.text_frame;tf.clear();tf.word_wrap=True;tf.vertical_anchor=MSO_ANCHOR.MIDDLE
            p=tf.paragraphs[0];r=p.add_run();name=f"{slotprefix}_row{i}_{c[0]}"
            r.text=c[1] if i==0 else "{{"+name+"}}"
            r.font.name=FONT;r.font.size=Pt(10 if i==0 else 11);r.font.bold=(i==0 or j==0);r.font.color.rgb=rgb("white" if i==0 else "body")
    CURRENT["slots"].append(dict(name=slotprefix+"_table",kind="repeatable_table",x=.33,y=y,w=round(sum(widths),3),h=h,columns=[c[0] for c in cols],prototype_rows=rows,header_font_pt=10,body_font_pt=11))
def make(out,manifest):
    MANIFEST.clear()
    prs=Presentation();prs.slide_width=inch(W);prs.slide_height=inch(H)
    props=prs.core_properties;props.title="Benchmark | Clean layout prototypes";props.subject="Reusable presentation template";props.author="";props.last_modified_by="";props.keywords="";props.comments=""
    s=slide(prs,"cover","Cover",1);s.background.fill.fore_color.rgb=rgb("cover")
    rect(s,.48,1.39,7.08,4.45,"white",r=1)
    rect(s,.77,1.74,5.9,.29,"tint",r=1)
    label(s,.89,1.76,5.65,.22,"AUTOMOTIVE POWER ELECTRONICS BENCHMARK",10,"teal")
    field(s,.81,2.16,6.35,1.42,"deck_title",29,True,"slate")
    field(s,.81,3.69,6.35,.67,"deck_subtitle",15,color="body")
    field(s,.81,4.65,6.35,.76,"product_identity",12,color="muted")
    for i,(lab,key) in enumerate([("Product scope","scope_kpi"),("BOM & mass","bom_kpi"),("Should-Cost","ppc_kpi")]):
        y=1.39+i*1.52
        rect(s,7.85,y,4.99,1.36,"cover_card",r=1)
        label(s,8.1,y+.13,4.48,.23,lab,11,"mint")
        field(s,8.1,y+.43,4.48,.72,key,21,True,"white",kind="metric")
    rect(s,0,7.07,W,.43,"white")
    label(s,.48,7.18,7.3,.17,"Power Electronics Benchmark Review",9,"deep")
    field(s,8.0,7.18,4.84,.17,"project_footer",9,color="muted",align=PP_ALIGN.RIGHT)
    for i,c in enumerate(["teal","blue","purple","green","deep"]):rect(s,i*W/5,7.45,W/5,.04,c)
    s=slide(prs,"summary","Summary",2)
    furniture(s,"PRODUCT BENCHMARK","Summary","SUMMARY")
    panel(s,.33,1.06,12.67,1.43,"SYSTEM DESIGN & BOM","system_summary",14)
    rect(s,.33,2.63,12.67,1.64,"white","line",r=1)
    label(s,.53,2.74,12.23,.22,"SHOULD-COST BASELINE",11,"deep")
    for i,(l,k) in enumerate([("PPC","ppc"),("MAT","mat"),("VA","va")]):kpi(s,.53+i*4.18,3.03,4.05,1.04,l,k)
    panel(s,.33,4.42,12.67,2.69,"KEY DTC LEVERS","key_findings",14)
    s=slide(prs,"vehicle_product","Vehicle & Product Introduction",3)
    furniture(s,"VEHICLE & TARGET SYSTEM PROFILE","Vehicle & Product Introduction","PROFILE")
    panel(s,.33,1.06,6.24,2.45,"VEHICLE PLATFORM","vehicle_specs",12)
    frame(s,.49,3.65,2.9,2.05,"vehicle_photo_1")
    frame(s,3.48,3.65,2.9,2.05,"vehicle_photo_2")
    field(s,.49,5.82,5.89,.79,"vehicle_source",10,color="muted",kind="source")
    panel(s,6.73,1.06,6.27,5.45,"PRODUCT PROFILE","product_profile",13)
    brief(s,"profile_takeaway")
    s=slide(prs,"exploded","Exploded View",5)
    furniture(s,"SPATIAL BOM & SUB-ASSEMBLY ARCHITECTURE","Exploded System Dissection","EXPLODED VIEW")
    frame(s,.33,1.10,12.67,5.88,"exploded_photo")
    s=slide(prs,"cost_breakdown","Cost Breakdown",6)
    furniture(s,"SHOULD-COST DISSECTION | CNY / UNIT","Should-Cost Breakdown: MAT vs. VA","COST")
    kpi(s,.33,1.06,4.12,1.03,"PPC","ppc")
    kpi(s,4.60,1.06,4.12,1.03,"MAT","mat")
    kpi(s,8.87,1.06,4.13,1.03,"VA","va")
    frame(s,.33,2.23,5.08,3.92,"mat_va_chart","chart_region")
    frame(s,5.57,2.23,7.43,3.92,"functional_cost_chart","chart_region")
    field(s,.33,6.23,12.67,.32,"coverage_and_method",10,color="muted",kind="source")
    brief(s,"cost_takeaway")
    cols=[("topic","Design / Driver"),("baseline","Comparable Route"),("benefit","Advantage"),("tradeoff","Trade-off"),("insight","Insight")]
    widths=[2.0,2.55,2.35,2.35,3.42]
    s=slide(prs,"cost_insight_table","Cost Insights",7,True)
    furniture(s,"BENCHMARK SHEET C & COST OPPORTUNITIES","Cost Breakdown Insights & DtC Levers","SHEET C")
    table(s,cols,widths,"cost",rows=4);brief(s,"cost_insights_summary")
    s=slide(prs,"mechanical_cards","Mechanical Insights",8,True)
    furniture(s,"BENCHMARK SHEET A | MECHANICAL ANALYSIS","Mechanical Comparison & Insights","SHEET A")
    for i in range(4):
        x=.33+(i%2)*6.41;y=1.06+(i//2)*3.00
        rect(s,x,y,6.26,2.85,"white","line",r=1)
        rect(s,x+.11,y+.12,6.04,.34,"deep",r=1)
        field(s,x+.22,y+.12,5.82,.34,f"finding_{i+1}_title",12,True,"white")
        panel(s,x+.11,y+.58,2.96,1.30,"OBSERVED DESIGN",f"finding_{i+1}_observation",10.5)
        panel(s,x+3.19,y+.58,2.96,1.30,"COMPARABLE ROUTE",f"finding_{i+1}_baseline",10.5)
        rect(s,x+.11,y+1.99,6.04,.70,"tint","line",r=1)
        field(s,x+.24,y+2.02,5.78,.64,f"finding_{i+1}_insight",11,color="dark")
    s=slide(prs,"mechanical_table","Mechanical Insights",9,True)
    furniture(s,"BENCHMARK SHEET A | MECHANICAL ANALYSIS","Mechanical Comparison & Insights","SHEET A")
    table(s,cols,widths,"mechanical",rows=4);brief(s,"mechanical_summary")
    s=slide(prs,"material_table","Material Insights",10,True)
    furniture(s,"BENCHMARK SHEET B | MATERIAL ENGINEERING","Material Application Comparison & Insights","SHEET B")
    table(s,cols,widths,"material",rows=4);brief(s,"material_summary")
    s=slide(prs,"assembly_grid","Assembly Process",11,True)
    furniture(s,"BENCHMARK SHEET D | RECONSTRUCTED ASSEMBLY FLOW","Final Assembly Process Sequence","SHEET D")
    for i in range(9):
        x=.33+(i%3)*4.265;y=1.06+(i//3)*1.82
        rect(s,x,y,4.13,1.70,"white","line",r=1)
        rect(s,x+.13,y+.12,.54,.27,"deep",r=1)
        field(s,x+.16,y+.12,.48,.27,f"d{i+1}_id",9,True,"white",PP_ALIGN.CENTER)
        field(s,x+.79,y+.10,3.19,.34,f"d{i+1}_title",12,True,"slate")
        field(s,x+.13,y+.51,3.87,.56,f"d{i+1}_action",11)
        field(s,x+.13,y+1.16,3.87,.43,f"d{i+1}_control",10,color="teal")
    field(s,.33,6.62,12.67,.39,"process_evidence_boundary",11,color="muted",kind="source")
    out.parent.mkdir(parents=True,exist_ok=True);prs.save(out)
    info={"schema":"benchmark-layout-prototypes/v1","purpose":"layout reference only; not a completed report","canvas_inches":[W,H],"font":FONT,"colors":P,
          "section_order":["Summary","Vehicle & Product Introduction","Exploded View","Cost Breakdown","Cost Insights","Mechanical Insights","Material Insights","Assembly Process"],
          "prototype_pages":MANIFEST,"policy":{"reference_product_content":False,"images":"current task only; missing stays explicit","numbers":"read verified source workbook, no sample numbers","repeatable":"renderer must paginate, not assume prototype capacity is item limit","mechanical_table":"alternative or continuation within the same section","template_status":"review candidate; no default production renderer yet"}}
    manifest.write_text(json.dumps(info,indent=2),encoding="utf-8")
    # Structural clean-room check: only generic fixed labels and named placeholders,
    # no historical media/embedded chart caches/notes or original file relationships.
    with ZipFile(out) as z:
        bad=[n for n in z.namelist() if n.startswith(("ppt/media/","ppt/charts/","ppt/embeddings/","ppt/notesSlides/"))]
        assert not bad,bad
        for n in z.namelist():
            if n.endswith((".xml",".rels")):
                xml=z.read(n).decode("utf-8")
                assert not re.search(r"Volvo|EX90|A282280|Class C\+D|Class E Share",xml,re.I),n
        assert len(prs.slides)==10
    print(f"Clean template: {len(prs.slides)} layout prototypes, {sum(len(x['slots']) for x in MANIFEST)} semantic slots/groups; {out.stat().st_size} bytes")
if __name__=="__main__":
    ap=argparse.ArgumentParser();ap.add_argument("--out",type=Path,required=True);ap.add_argument("--manifest",type=Path,required=True);a=ap.parse_args();make(a.out,a.manifest)
