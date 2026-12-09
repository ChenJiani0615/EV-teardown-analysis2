#!/usr/bin/env python3
"""Independent acceptance checks on the saved native PPTX and current Excel inputs.

The deterministic replay check proves conformance to the validated prose plan,
not semantic truth. The separate geometry, chart, image and package checks read
the actual saved deck. A structural pass always requires PowerPoint/engineering
review before release.
"""
from __future__ import annotations

import argparse
from collections import Counter
import hashlib
import io
import itertools
import json
import math
from pathlib import Path
import re
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR
from pptx.util import Inches

from extract_presentation_data import ORDER, canonical_hash, digest, number, write_json
from validate_presentation_plan import validate_files
from build_presentation import Layout, W, H
from report_paths import REPORTS, require_new_output

EMU = 914400
PT_EMU = 12700
NS = {"p":"http://schemas.openxmlformats.org/presentationml/2006/main",
      "a":"http://schemas.openxmlformats.org/drawingml/2006/main"}
SECTION = dict(zip("CABD", ORDER[4:]))
GEOMETRY_EPS = .015   # inches, rounding tolerance only, not an allowed visible overlap
REVIEW = [
    "Recalculate/save the source cost workbook in Excel; cache inspection cannot prove freshness.",
    "Open the same PPTX in the target PowerPoint installation, inspect every slide including charts and fonts.",
    "Verify paraphrased claims, source applicability, trade-offs and every numeric statement against engineering evidence.",
    "This is a structural/estimated-layout gate, not approval of the engineering report.",
]


def sha_bytes(b):
    return hashlib.sha256(b).hexdigest()


def canon_xml(raw):
    return etree.tostring(etree.fromstring(raw), method="c14n", exclusive=True, with_comments=False)


def close_list(actual,expected):
    return len(actual)==len(expected) and all(number(a) and number(b) and math.isclose(a,b,rel_tol=1e-9,abs_tol=1e-6) for a,b in zip(actual,expected))


def text_of(slide):
    out=[]
    for sh in slide.shapes:
        if sh.has_text_frame:out.append(sh.text)
        elif sh.has_table:out.extend(c.text for row in sh.table.rows for c in row.cells)
    return "\n".join(out)


def geometry(sh):
    return tuple(float(getattr(sh,k))/EMU for k in ("left","top","width","height"))


def rect_overlap(a,b):
    x,y,w,h=a;u,v,p,q=b
    return min(x+w,u+p)-max(x,u),min(y+h,v+q)-max(y,v)


class Findings:
    def __init__(self):self.errors=[];self.warnings=[];self.counts=Counter()
    def fail(self,code,message,page=None,shape=None):
        self.errors.append(dict(code=code,message=message,**({"page":page} if page is not None else {}),**({"shape":shape} if shape else {})))
    def warn(self,code,message,page=None):
        self.warnings.append(dict(code=code,message=message,**({"page":page} if page is not None else {})))


def replay(data,plan):
    """In-memory reference layout for exact plan realization; never overwrite the deck."""
    expected=Presentation();expected.slide_width=Inches(W);expected.slide_height=Inches(H)
    props=expected.core_properties;props.title=data["display_name"]+" | Benchmark";props.subject=data["identity"]["scope_id"];props.identifier=data["identity"]["product_id"];props.author="";props.comments="";props.last_modified_by=""
    lay=Layout(expected,data,plan)
    lay.cover();lay.summary();lay.vehicle();lay.exploded();lay.cost_pages()
    lay.table_pages("C","Cost Insights");lay.mechanical();lay.table_pages("B","Material Insights");lay.assembly()
    manifest=lay.finalize()
    buf=io.BytesIO();expected.save(buf)
    return expected,manifest,lay,buf.getvalue()


def check_text_frame(tf,w,h,lay,findings,page,name):
    if not tf.text.strip():return
    findings.counts["text_regions"]+=1
    aw=w-(tf.margin_left+tf.margin_right)/EMU
    ah=h-(tf.margin_top+tf.margin_bottom)/EMU
    if aw<=0 or ah<=0:
        findings.fail("TEXT_OVERFLOW","No usable text area",page,name);return
    if tf.auto_size!=MSO_AUTO_SIZE.NONE or tf.word_wrap is not False or tf.vertical_anchor!=MSO_ANCHOR.TOP:
        findings.fail("TEXT_LAYOUT","Unexpected automatic fitting, wrapping or anchor",page,name)
    height=0.0
    for p in tf.paragraphs:
        total=0.0;max_size=0.0
        for run in p.runs:
            font=run.font
            if font.name!=lay.family or font.size is None:
                findings.fail("FONT","Unexpected or unspecified font",page,name);continue
            size=font.size.pt
            if size<8 or size>36:
                findings.fail("FONT_SIZE",f"Unexpected font size {size:g} pt",page,name)
            if "\n" in run.text or "\v" in run.text:
                findings.fail("TEXT_LAYOUT","Unmeasured inline line break",page,name)
            f=lay.font(size,bool(font.bold))
            total+=f.getlength(run.text)/144
            max_size=max(max_size,size)
        if total>aw+GEOMETRY_EPS:
            findings.fail("TEXT_OVERFLOW",f"Measured line {total:.3f} in exceeds available width {aw:.3f} in",page,name)
        spacing=p.line_spacing
        if spacing is None or isinstance(spacing,float):
            # Official renderer emits absolute line spacing.
            findings.fail("TEXT_LAYOUT","Unspecified or relative line spacing",page,name)
            line_height=max_size*1.3/72
        else:
            line_height=spacing/EMU
            if line_height+GEOMETRY_EPS<max_size/72:
                findings.fail("TEXT_OVERFLOW","Line spacing is smaller than the font em",page,name)
        height+=line_height+((p.space_before or 0)+(p.space_after or 0))/EMU
    if height>ah+GEOMETRY_EPS:
        findings.fail("TEXT_OVERFLOW",f"Measured line height {height:.3f} in exceeds available height {ah:.3f} in",page,name)


def check_geometry(prs,lay,findings):
    for i,slide in enumerate(prs.slides,1):
        if slide._element.get("show") in ("0","false"):
            findings.fail("HIDDEN_SLIDE","Slide is hidden",i)
        foreground=[]
        for sh in slide.shapes:
            box=geometry(sh);x,y,w,h=box
            findings.counts["shapes"]+=1
            if x<0 or y<0 or w<=0 or h<=0 or x+w>prs.slide_width/EMU+GEOMETRY_EPS or y+h>prs.slide_height/EMU+GEOMETRY_EPS:
                findings.fail("BOUNDS","Shape outside slide canvas or zero-size",i,sh.name)
            if sh.rotation%360!=0:findings.fail("GEOMETRY","Unexpected rotated shape",i,sh.name)
            if sh.is_placeholder or sh.shape_type not in (MSO_SHAPE_TYPE.AUTO_SHAPE,MSO_SHAPE_TYPE.TEXT_BOX,MSO_SHAPE_TYPE.PICTURE,MSO_SHAPE_TYPE.CHART,MSO_SHAPE_TYPE.TABLE):
                findings.fail("OBJECT_TYPE","Unexpected object type/placeholder",i,sh.name)
            if sh.has_text_frame and sh.text.strip():
                check_text_frame(sh.text_frame,w,h,lay,findings,i,sh.name)
                foreground.append((sh.name,box))
            elif sh.has_table:
                findings.counts["tables"]+=1
                t=sh.table
                if abs(sum(c.width for c in t.columns)/EMU-w)>GEOMETRY_EPS or abs(sum(r.height for r in t.rows)/EMU-h)>GEOMETRY_EPS:
                    findings.fail("TABLE_GEOMETRY","Table size differs from row/column dimensions",i,sh.name)
                for r,row in enumerate(t.rows,1):
                    for c,cell in enumerate(row.cells,1):
                        if cell.is_merge_origin or cell.is_spanned:
                            findings.fail("TABLE_GEOMETRY","Unexpected merged table cell",i,sh.name)
                        check_text_frame(cell.text_frame,t.columns[c-1].width/EMU,row.height/EMU,lay,findings,i,f"{sh.name}[{r},{c}]")
                foreground.append((sh.name,box))
            elif sh.has_chart or sh.shape_type==MSO_SHAPE_TYPE.PICTURE:
                foreground.append((sh.name,box))
            # Empty coloured furniture and card rectangles intentionally enclose foreground.
            # Their exact geometry/style is checked by the plan replay, not as foreground.
        for (a,boxa),(b,boxb) in itertools.combinations(foreground,2):
            dx,dy=rect_overlap(boxa,boxb)
            if dx>GEOMETRY_EPS and dy>GEOMETRY_EPS:
                findings.fail("OVERLAP",f"Foreground rectangles intersect by {dx:.3f} x {dy:.3f} in: {a} / {b}",i)
        expected=f"{i} / {len(prs.slides)}"
        page=[s.text for s in slide.shapes if s.name=="page_number" and s.has_text_frame]
        if page!=[expected]:findings.fail("PAGE_NUMBER","Missing or incorrect page number",i)


def check_chart_workbook(chart,categories,series,findings,page,name):
    try:
        raw=chart.part.chart_workbook.xlsx_part.blob
        wb=load_workbook(io.BytesIO(raw),read_only=True,data_only=False,keep_links=False)
        try:
            if len(wb.sheetnames)!=1:raise ValueError("Unexpected embedded workbook sheets")
            ws=wb.active
            rows=list(ws.iter_rows(values_only=True))
            expected=[(None,*[label for label,_ in series])]
            expected.extend((cat,*[vals[i] for _,vals in series]) for i,cat in enumerate(categories))
            if len(rows)!=len(expected):raise ValueError("Unexpected embedded workbook rows")
            for a,b in zip(rows,expected):
                if len(a)!=len(b) or any(not (close_list([x],[y]) if number(y) else x==y) for x,y in zip(a,b)):
                    raise ValueError("Embedded chart data differs from chart cache")
        finally:wb.close()
    except Exception as exc:
        findings.fail("CHART_WORKBOOK",str(exc),page,name)


def check_charts(prs,data,plan,findings):
    cost=data["cost"];metrics=cost["metrics"];domains=cost["functional_mat"]
    seen_base=0;seen_groups=0
    for i,s in enumerate(prs.slides,1):
        for sh in s.shapes:
            if not sh.has_chart:continue
            findings.counts["charts"]+=1
            if not cost["available"]:
                findings.fail("CHART_UNAVAILABLE","Chart generated from unavailable cost data",i,sh.name);continue
            try:
                chart=sh.chart
                categories=[c.label for c in chart.plots[0].categories]
                series=[(x.name,list(x.values)) for x in chart.series]
                if sh.name=="mat_va_base":
                    seen_base+=1
                    expected=[("MAT",[metrics["mat_full"]["value"]]),("VA",[metrics["va_base"]["value"]])]
                    if categories!=["基准" if plan["language"]=="zh" else "Base"]:
                        findings.fail("CHART_CATEGORY","Wrong Base composition category",i,sh.name)
                elif sh.name=="functional_mat":
                    n=len(categories)
                    if not 1<=n<=7 or seen_groups+n>len(domains):
                        findings.fail("CHART_CATEGORY","Wrong domain count",i,sh.name);continue
                    expected_categories=[f"F{j+1:02d}" for j in range(seen_groups,seen_groups+n)]
                    if categories!=expected_categories:findings.fail("CHART_CATEGORY","Domain codes out of source order",i,sh.name)
                    expected=[("MAT",[g["value"] for g in domains[seen_groups:seen_groups+n]])]
                    seen_groups+=n
                else:
                    findings.fail("CHART_TYPE","Unexpected chart",i,sh.name);continue
                if len(series)!=len(expected) or any(a[0]!=b[0] or not close_list(a[1],b[1]) for a,b in zip(series,expected)):
                    findings.fail("CHART_VALUES","Native chart values differ from validated source metrics",i,sh.name)
                check_chart_workbook(chart,categories,series,findings,i,sh.name)
            except Exception as exc:
                findings.fail("CHART_READ",str(exc),i,sh.name)
    if cost["available"] and (seen_base!=1 or seen_groups!=len(domains)):
        findings.fail("CHART_COVERAGE","Missing or duplicated composition/domain charts")


def image_pixels(blob):
    with Image.open(io.BytesIO(blob)) as im:
        im=ImageOps.exif_transpose(im).convert("RGB")
        return im.size,sha_bytes(im.tobytes())


def check_images(prs,data,findings):
    seen=Counter()
    for i,s in enumerate(prs.slides,1):
        for sh in s.shapes:
            if sh.shape_type!=MSO_SHAPE_TYPE.PICTURE:continue
            seen[sh.name]+=1;findings.counts["images"]+=1
            spec=data["images"].get(sh.name)
            if not spec or spec["status"]!="provided":
                findings.fail("IMAGE_SOURCE","Picture is not a supplied current-task image",i,sh.name);continue
            try:
                raw=Path(spec["path"]).read_bytes()
                if sha_bytes(raw)!=spec["sha256"]:raise ValueError("Source photo changed")
                size,pixels=image_pixels(raw)
                if image_pixels(sh.image.blob)!=(size,pixels):raise ValueError("Picture pixels differ from approved source")
                if any(abs(getattr(sh,"crop_"+k))>1e-6 for k in ("left","right","top","bottom")):
                    raise ValueError("Unexpected crop")
                if not math.isclose(sh.width/sh.height,size[0]/size[1],rel_tol=1e-5):
                    raise ValueError("Image aspect ratio changed")
            except Exception as exc:findings.fail("IMAGE_SOURCE",str(exc),i,sh.name)
    for key,spec in data["images"].items():
        if seen[key]!=(1 if spec["status"]=="provided" else 0):
            findings.fail("IMAGE_COVERAGE","Missing/duplicate image slot: "+key)


def strip_times(raw):
    root=etree.fromstring(raw)
    for x in root:
        if x.tag.split("}")[-1] in ("created","modified"):x.text=""
    return etree.tostring(root,method="c14n",exclusive=True)


def check_package(actual_bytes,expected_bytes,findings):
    """Reject extra/orphaned parts and mismatched slide/master/layout/relationship XML.

    Embedded chart XLSX ZIP timestamps are not compared byte-for-byte; values are
    independently read. Media bytes need not have the same PNG metadata; pixels
    are checked separately. No hidden legacy payload is allowed in those parts.
    """
    with ZipFile(io.BytesIO(actual_bytes)) as actual, ZipFile(io.BytesIO(expected_bytes)) as expected:
        names=actual.namelist();want=set(expected.namelist())
        if len(names)!=len(set(names)):findings.fail("PACKAGE","Duplicate package entries")
        extra=set(names)-want;missing=want-set(names)
        if extra or missing:
            findings.fail("PACKAGE_PARTS",f"Unexpected parts: {sorted(extra)}; missing parts: {sorted(missing)}")
        for name in sorted(set(names)&want):
            if name.endswith((".xml",".rels")):
                normalize=strip_times if name=="docProps/core.xml" else canon_xml
                if normalize(actual.read(name))!=normalize(expected.read(name)):
                    page=re.fullmatch(r"ppt/slides/slide(\d+)\.xml",name)
                    findings.fail("PLAN_REPLAY","Saved XML differs from deterministic current-plan layout: "+name,int(page[1]) if page else None)
            if not name.endswith((".xml",".rels")) and not name.startswith(("ppt/media/","ppt/embeddings/")):
                if actual.read(name)!=expected.read(name):findings.fail("PACKAGE_CONTENT","Unexpected binary part content: "+name)
            if name.startswith("ppt/media/"):
                # Renderer always re-encodes to PNG without source metadata.
                # Exact comparison also rules out appended or ancillary payload.
                if actual.read(name)!=expected.read(name):findings.fail("MEDIA_PACKAGE","Media package differs from canonical current-task image: "+name)
            if name.endswith(".rels"):
                root=etree.fromstring(actual.read(name))
                for rel in root:
                    if rel.get("TargetMode")=="External":findings.fail("EXTERNAL_LINK","External relationship: "+name)
        # Validate every embedded workbook package without treating its timestamp
        # or compressed representation as a change. Reject extras/changed XML.
        for name in sorted(set(names)&want):
            if not name.startswith("ppt/embeddings/"):continue
            try:
                with ZipFile(io.BytesIO(actual.read(name))) as a,ZipFile(io.BytesIO(expected.read(name))) as e:
                    an=a.namelist();en=e.namelist()
                    if len(an)!=len(set(an)) or set(an)!=set(en):
                        findings.fail("CHART_PACKAGE","Unexpected embedded workbook parts: "+name);continue
                    for k in an:
                        # xlsxwriter document timestamps differ. Only these metadata
                        # timestamps may vary; all other content is checked.
                        ar,er=a.read(k),e.read(k)
                        if k=="docProps/core.xml":
                            equal=strip_times(ar)==strip_times(er)
                        else:equal=canon_xml(ar)==canon_xml(er) if k.endswith((".xml",".rels")) else ar==er
                        if not equal:findings.fail("CHART_PACKAGE","Embedded workbook differs from current data: "+name+" / "+k)
            except Exception as exc:findings.fail("CHART_PACKAGE",str(exc))


def check_manifest(prs,manifest,expected,data,deck_sha,findings):
    if manifest.get("pptx_sha256")!=deck_sha:
        findings.fail("PPTX_HASH","Deck differs from the generated manifest")
    without_hash={k:v for k,v in manifest.items() if k!="pptx_sha256"}
    if without_hash!=expected:
        findings.fail("MANIFEST","Manifest differs from current-plan reconstruction")
    pages=manifest.get("pages",[])
    if len(pages)!=len(prs.slides):findings.fail("PAGE_COUNT","Manifest/deck page count mismatch");return
    sections=[p.get("section") for p in pages]
    if list(dict.fromkeys(sections))!=["Cover",*ORDER]:findings.fail("SECTION_ORDER","Missing or reordered sections")
    for key,sec in SECTION.items():
        want=[r["id"] for r in data["tables"][key]]
        actual=list(dict.fromkeys(r for p in pages if p.get("section")==sec for r in p.get("rows",[])))
        if actual!=want:findings.fail("ROW_COVERAGE","Missing/reordered source rows in "+sec)
        for rid in want:
            # This separate check ensures at least one visible ID in its own
            # section; exact content/continuations are checked in the XML replay.
            if not any(re.search(r"(?<![A-Za-z0-9])"+re.escape(rid)+r"(?![A-Za-z0-9])",text_of(s))
                       for p,s in zip(pages,prs.slides) if p.get("section")==sec):
                findings.fail("VISIBLE_ROW_ID","Source ID absent from section: "+rid)
    for i,(p,s) in enumerate(zip(pages,prs.slides),1):
        if p.get("page")!=i:findings.fail("MANIFEST_PAGE","Incorrect manifest page",i)
        if "{{" in text_of(s) or "}}" in text_of(s):findings.fail("PLACEHOLDER","Unresolved placeholder",i)


def validate(benchmark,should_cost,data,plan,pptx,manifest):
    f=Findings()
    deck_sha=None
    try:
        validate_files(benchmark,should_cost,data,plan)
        f.counts["source_rows"]=sum(len(v) for v in data["tables"].values())
    except Exception as exc:
        f.fail("SOURCE_OR_PLAN",str(exc))
        return result(f,deck_sha,data,plan)
    try:
        raw=Path(pptx).read_bytes();deck_sha=sha_bytes(raw)
        prs=Presentation(io.BytesIO(raw))
        f.counts["slides"]=len(prs.slides)
        if prs.core_properties.identifier!=data["identity"]["product_id"] or prs.core_properties.subject!=data["identity"]["scope_id"]:
            f.fail("PPTX_IDENTITY","Deck Product ID/Scope ID differs from approved workbooks")
        if prs.core_properties.title!=data["display_name"]+" | Benchmark":
            f.fail("PPTX_IDENTITY","Unexpected deck title")
        if abs(prs.slide_width/EMU-W)>GEOMETRY_EPS or abs(prs.slide_height/EMU-H)>GEOMETRY_EPS:
            f.fail("CANVAS","Incorrect slide size")
        _,expected,lay,package=replay(data,plan)
        if manifest.get("font")!=lay.family:
            f.fail("FONT_ENVIRONMENT","Generation and validation font differ; validate on the generating workstation or regenerate")
        check_manifest(prs,manifest,expected,data,deck_sha,f)
        check_geometry(prs,lay,f)
        check_charts(prs,data,plan,f)
        check_images(prs,data,f)
        check_package(raw,package,f)
        if digest(pptx)!=deck_sha:f.fail("PPTX_CHANGED","Deck changed while checking")
        for key,path in (("benchmark",benchmark),("should_cost",should_cost)):
            if digest(path)!=data["sources"][key]["sha256"]:f.fail("SOURCE_CHANGED","Source workbook changed while checking: "+key)
        for key,spec in data["images"].items():
            if spec["status"]=="provided" and digest(spec["path"])!=spec["sha256"]:
                f.fail("SOURCE_CHANGED","Source image changed while checking: "+key)
    except Exception as exc:f.fail("VALIDATION_ERROR",f"{type(exc).__name__}: {exc}")
    if data["cost"]["status"]!="complete":
        f.warn("COST_BOUNDARY","Cost is "+data["cost"]["status"]+"; not an approved complete PPC")
    if data["cost"].get("quantity_status")=="planning_only":
        f.warn("QUANTITY","Quantity assumptions: planning only")
    for k,v in data["images"].items():
        if v["status"]=="missing":f.warn("MISSING_IMAGE","Source not supplied: "+k)
    return result(f,deck_sha,data,plan)


def result(f,deck_sha,data,plan=None):
    return dict(schema="benchmark-ppt-quality/v1",status="FAIL" if f.errors else "STRUCTURAL_PASS_REVIEW_REQUIRED",
                release_approved=False,pptx_sha256=deck_sha,data_sha256=canonical_hash(data),plan_sha256=canonical_hash(plan) if plan is not None else None,
                cost_status=data.get("cost",{}).get("status"),quantity_status=data.get("cost",{}).get("quantity_status"),
                counts=dict(f.counts),errors=f.errors,warnings=f.warnings,manual_review=REVIEW)


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    for key in ("benchmark","should-cost","data","plan","pptx","manifest","out"):
        ap.add_argument("--"+key,type=Path,required=True)
    ap.add_argument("--overwrite",action="store_true");a=ap.parse_args()
    target=a.out.resolve()
    if not target.is_relative_to(REPORTS.resolve()) or target.parent==REPORTS.resolve() or target.suffix.lower()!=".json":
        ap.error("--out must be a .json file inside a task folder under reports/")
    if target in [p.resolve() for p in (a.benchmark,a.should_cost,a.data,a.plan,a.pptx,a.manifest)]:
        ap.error("Quality report cannot replace an input")
    require_new_output(target,a.overwrite);target.parent.mkdir(parents=True,exist_ok=True)
    try:
        data=json.loads(a.data.read_text(encoding="utf-8"));plan=json.loads(a.plan.read_text(encoding="utf-8"));manifest=json.loads(a.manifest.read_text(encoding="utf-8"))
        audit=validate(a.benchmark,a.should_cost,data,plan,a.pptx,manifest)
    except Exception as exc:
        f=Findings();f.fail("INPUT",str(exc));audit=result(f,None,{})
    write_json(target,audit)
    print(f"{audit['status']} | {len(audit['errors'])} errors | {len(audit['warnings'])} warnings | {target}")
    for error in audit["errors"][:15]:print(error["code"],error.get("page",""),error["message"])
    raise SystemExit(1 if audit["errors"] else 0)

if __name__=="__main__":main()
