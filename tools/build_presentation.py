#!/usr/bin/env python3
"""Current-task validated workbook data + edited prose -> native editable PPTX.

Opt-in renderer. A clean PowerPoint package is composed from the semantic
layout definitions and shared design palette. No historical deck is opened.
"""
from __future__ import annotations

import argparse
from functools import lru_cache
import io
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from zipfile import ZipFile

from PIL import Image, ImageFont, ImageOps
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from build_blank_ppt_template import W, H, P, rgb, rect
from extract_presentation_data import ORDER, FIELDS, canonical_hash, digest, number
from validate_presentation_plan import validate_files, METRIC_TOKEN
from report_paths import REPORTS, require_new_output

LAYOUT = Path(__file__).resolve().parent / "templates/pptx/layout_config.json"
TITLE_PT = 22.5
BODY_PT = 13
TABLE_PT = 12
MARGIN = .33
CONTENT_W = 12.67
TOP, BOTTOM = 1.06, 6.93
LINE_FACTOR = 1.30

ZH = {
    "Summary":"总结", "Vehicle & Product Introduction":"车型与产品介绍",
    "Exploded View":"爆炸图", "Cost Breakdown":"成本拆分",
    "Cost Insights":"成本启示", "Mechanical Insights":"机械结构对比与启示",
    "Material Insights":"材料应用对比与启示", "Assembly Process":"总装工艺流程",
    "Cover":"封面", "System design & BOM":"系统设计与BOM", "Key findings":"核心发现",
    "Should-Cost baseline":"成本基准", "Product profile":"产品画像", "Vehicle profile":"车型画像",
    "Vehicle photo A":"车型照片 A", "Vehicle photo B":"车型照片 B", "Current exploded view":"本次爆炸图",
    "Image not provided":"未提供图片", "Not provided in the current source":"本次源资料未提供",
    "Cost unavailable — repair/recalculate source":"成本不可用，需修复并重算源表",
    "Partial priced subtotal":"有价件成本小计", "Estimated PPC":"估算PPC",
    "Planning only — quantity assumptions":"仅供规划：存在数量暂估",
    "BOM physical rows":"BOM实物行", "Physical mass":"实物质量", "Unverified":"未核验",
    "Cost coverage & uncertainty":"成本覆盖及不确定性", "M5 share of MAT":"M5占MAT比例",
    "Full physical-row price coverage":"全实物行有价覆盖率", "Unpriced required rows":"应计入缺价行",
    "Required rows with assumed quantity":"应计入数量暂估行", "Required rows":"应计入行",
    "Reference rows unpriced":"参考件缺价行", "No cost chart — unavailable":"成本不可用，无法生成图表",
    "Functional-domain MAT":"功能域MAT", "Domain":"功能域", "Code":"编号", "Source row":"源行",
    "Design / driver":"设计／驱动因素", "Comparable route":"对比路线", "Advantage":"优点",
    "Trade-off":"代价", "Insight":"启示", "Observed design":"本品设计", "Comparison":"对比",
    "Object":"对象", "Action":"操作", "Prerequisite":"前置条件", "Control":"控制点",
    "Defect / check":"缺陷／检查", "Evidence":"证据", "Assembly sequence is reconstructed; verify against production documentation.":"装配顺序为重建推断，需用生产文件验证。",
    "Source":"来源", "Continued":"续", "Review draft":"待审稿", "Confidential | Benchmark":"保密｜竞品分析",
    "Cost scenarios":"成本区间", "Low":"低", "Base":"基准", "High":"高",
    "Estimates are not quotations. Verify cost and evidence before release.":"估算不等于报价，发布前核实成本和证据。",
    "No key findings selected; review source tables.":"未选择核心发现，请查阅源四表。",
    "Vehicle & product benchmark":"车型及产品对标", "Engineering cost & teardown intelligence":"工程成本与拆解分析",
}

def tr(text,lang):
    return ZH.get(text,text) if lang=="zh" else text

def choose_fonts(lang, corpus):
    """Choose one installed family and matching regular/bold files, including CJK."""
    cjk=lang=="zh" or bool(re.search(r"[\u3400-\u9fff]",corpus))
    candidates=[]
    if os.name=="nt":
        root=Path(os.environ.get("WINDIR",r"C:\Windows"))/"Fonts"
        names=[("Microsoft YaHei","msyh.ttc","msyhbd.ttc"),("SimHei","simhei.ttf","simhei.ttf")] if cjk else [
            ("Inter","Inter-Regular.ttf","Inter-Bold.ttf"),("Segoe UI","segoeui.ttf","segoeuib.ttf"),("Arial","arial.ttf","arialbd.ttf")]
        for family,reg,bold in names:
            if (root/reg).is_file() and (root/bold).is_file():candidates.append((family,str(root/reg),str(root/bold),0,0))
    if shutil.which("fc-match"):
        names=["Noto Sans CJK SC","Microsoft YaHei"] if cjk else ["Inter","Liberation Sans","DejaVu Sans"]
        for family in names:
            def match(style):
                res=subprocess.run(["fc-match","-f","%{family}|%{file}|%{index}",f"{family}:style={style}"],capture_output=True,text=True,check=True).stdout
                fam,path,index=res.split("|")
                return fam.split(",")[0],path,int(index or 0)
            reg,bd=match("Regular"),match("Bold")
            if reg[0].casefold()==family.casefold() and bd[0].casefold()==family.casefold() and Path(reg[1]).is_file() and Path(bd[1]).is_file():
                candidates.append((family,reg[1],bd[1],reg[2],bd[2]))
    if not candidates:
        raise ValueError("No suitable installed font for measured layout. Install Inter/Arial or a supported CJK font.")
    return candidates[0]

class Layout:
    def __init__(self,prs,data,plan):
        self.prs,self.data,self.plan=prs,data,plan
        self.lang=plan["language"]
        self.manifest=json.loads(LAYOUT.read_text(encoding="utf-8"))
        if self.manifest["section_order"]!=ORDER:raise ValueError("Template section order mismatch")
        self.family,self.reg,self.bold,self.reg_index,self.bold_index=choose_fonts(self.lang,json.dumps(plan,ensure_ascii=False)+json.dumps(data["identity"],ensure_ascii=False)+data["display_name"]+json.dumps(data["cost"]["functional_mat"],ensure_ascii=False)+json.dumps(data["tables"],ensure_ascii=False))
        self.pages=[];self.footers=[]
        self.cost=data["cost"];self.metrics=self.cost["metrics"]
        self.rows={r["id"]:r for rows in data["tables"].values() for r in rows}
        self.active=None
    def t(self,text):return tr(text,self.lang)
    @lru_cache(maxsize=80)
    def font(self,size,bold=False):
        return ImageFont.truetype(self.bold if bold else self.reg,round(size*2),index=self.bold_index if bold else self.reg_index)
    def lines(self,text,w,size,bold=False):
        """Measured line wrapping with conservative width allowance. Never shorten."""
        if not isinstance(text,str):text=str(text)
        limit=w*144*.90
        f=self.font(size,bold)
        if limit<=0:raise ValueError("Invalid text width")
        out=[]
        # Preserve paragraphs. CJK breaks between characters, Latin at word boundaries;
        # oversized tokens are split at code points without removing content.
        for paragraph in text.replace("\r\n","\n").replace("\r","\n").split("\n"):
            tokens=re.findall(r"[\u3400-\u9fff]|[^\s\u3400-\u9fff]+|\s+",paragraph)
            line=""
            for tok in tokens:
                if tok.isspace():
                    if line and not line.endswith(" "):line+=" "
                    continue
                if f.getlength(line+tok)<=limit:
                    line+=tok;continue
                if line.strip():out.append(line.rstrip());line=""
                if f.getlength(tok)<=limit:
                    line=tok;continue
                for ch in tok:
                    if line and f.getlength(line+ch)>limit:
                        out.append(line);line=""
                    line+=ch
            out.append(line.rstrip())
        return out or [""]
    def lh(self,size):return size*LINE_FACTOR/72
    def height(self,lines,size):return len(lines)*self.lh(size)+.025
    def set_tf(self,tf,lines,size,bold=False,color="body",align=PP_ALIGN.LEFT):
        tf.clear();tf.word_wrap=False;tf.auto_size=MSO_AUTO_SIZE.NONE
        tf.vertical_anchor=MSO_ANCHOR.TOP
        for i,line in enumerate(lines):
            p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
            p.alignment=align;p.space_before=p.space_after=Pt(0);p.line_spacing=Pt(size*LINE_FACTOR)
            r=p.add_run();r.text=line
            r.font.name=self.family;r.font.size=Pt(size);r.font.bold=bold;r.font.color.rgb=rgb(color)
            rpr=r._r.get_or_add_rPr()
            ea=OxmlElement("a:ea");ea.set("typeface",self.family);rpr.append(ea)
    def text(self,s,x,y,w,h,text,size=BODY_PT,bold=False,color="body",align=PP_ALIGN.LEFT,name=None,lines=None):
        ls=self.lines(text,w,size,bold) if lines is None else lines
        if self.height(ls,size)>h+.005:
            raise ValueError(f"Text region too small: {name or str(text)[:65]} ({len(ls)} lines, {h:.2f} in)")
        a=s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
        if name:a.name=name
        tf=a.text_frame;tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
        self.set_tf(tf,ls,size,bold,color,align)
        return a
    def line_text(self,s,x,y,w,ls,size=BODY_PT,bold=False,color="body",name=None):
        h=self.height(ls,size)
        self.text(s,x,y,w,h,"",size,bold,color,name=name,lines=ls)
        return h
    def new(self,section,subtitle=None,badge=None):
        s=self.prs.slides.add_slide(self.prs.slide_layouts[6])
        s.background.fill.solid();s.background.fill.fore_color.rgb=rgb("white")
        self.active={"section":section,"page":len(self.prs.slides),"rows":[],"refs":[],"metrics":[],"images":[]}
        self.pages.append(self.active)
        if section=="Cover":return s
        title=self.t(section)
        kicker=subtitle or "AUTOMOTIVE POWER ELECTRONICS BENCHMARK"
        if self.lang=="zh" and not subtitle:kicker="汽车电控竞品分析"
        self.text(s,.33,.18,10.3,.24,kicker,9,True,"teal")
        self.text(s,.33,.43,10.3,.43,title,TITLE_PT,True,"slate")
        rect(s,10.98,.23,2.02,.30,"deep",r=1)
        self.text(s,11.03,.27,1.92,.22,badge or self.t("Review draft"),9,True,"white",PP_ALIGN.CENTER)
        rect(s,.33,.88,12.67,.022,"teal")
        self.footer(s)
        return s
    def footer(self,s,cover=False):
        if cover:rect(s,0,7.07,W,.43,"white")
        self.text(s,.33,7.16,3.15,.24,self.t("Confidential | Benchmark"),8,color="muted")
        self.text(s,3.55,7.16,7.35,.24,self.t("Review draft")+" | "+self.data["identity"]["product_id"],8,color="muted",name="footer_identity")
        a=self.text(s,11.35,7.16,1.65,.24,"00 / 00",8,color="muted",align=PP_ALIGN.RIGHT,name="page_number")
        self.footers.append(a)
        for i,c in enumerate(["teal","blue","purple","green","deep"]):rect(s,i*W/5,7.45,W/5,.04,c)
    def finalize(self):
        total=len(self.prs.slides)
        for i,a in enumerate(self.footers,1):
            a.text_frame.paragraphs[0].runs[0].text=f"{i} / {total}"
        return dict(schema="benchmark-ppt-render-manifest/v1",identity=self.data["identity"],data_sha256=canonical_hash(self.data),font=self.family,pages=self.pages,
                    warning="Prototype: measured pagination and structural checks do not replace PowerPoint visual review or engineering approval.")
    def remember_rows(self,ids):
        for rid in ids:
            if rid not in self.active["rows"]:self.active["rows"].append(rid)
            for cell in self.rows[rid]["fields"].values():
                if cell["ref"] not in self.active["refs"]:self.active["refs"].append(cell["ref"])
    def metric(self,key,unit=True):
        m=self.metrics.get(key)
        if not m or not number(m["value"]):return self.t("Unverified")
        if key not in self.active["metrics"]:self.active["metrics"].append(key)
        if m["ref"] not in self.active["refs"]:self.active["refs"].append(m["ref"])
        n=m["value"];u=m.get("unit")
        if u=="fraction":return f"{n:.1%}"
        if u=="CNY/unit":return f"{n:,.2f}"+(" CNY/unit" if unit else "")
        if u=="rows":return f"{n:,.0f}"
        return f"{n:g}"
    def resolve(self,text):
        return METRIC_TOKEN.sub(lambda m:self.metric(m[1]),text)
    def status(self):
        label=self.t("Cost unavailable — repair/recalculate source") if not self.cost["available"] else self.t("Partial priced subtotal") if self.cost["status"]=="partial" else self.t("Estimated PPC")
        if self.cost.get("quantity_status")=="planning_only":label+=" | "+self.t("Planning only — quantity assumptions")
        for key in ("completeness","quantity_status"):
            if key in self.metrics:
                ref=self.metrics[key]["ref"]
                if ref not in self.active["refs"]:self.active["refs"].append(ref)
        return label
    def cost_banner(self,s,y=6.60):
        rect(s,.33,y,12.67,.36,"tint","line",r=1)
        self.text(s,.47,y+.045,12.39,.27,self.status(),10,True,"dark",name="cost_boundary")
    def kpi(self,s,x,y,w,label,key):
        rect(s,x,y,w,1.03,"tint","line",r=1)
        self.text(s,x+.14,y+.09,w-.28,.23,label,10,True,"teal")
        self.text(s,x+.14,y+.34,w-.28,.60,self.metric(key),19,True,"dark",name="metric_"+key)
    def pic(self,s,x,y,w,h,key,caption):
        rect(s,x,y,w,h,"bg","line",r=1)
        self.text(s,x+.12,y+.06,w-.24,.26,caption,10,True,"muted")
        spec=self.data["images"][key]
        if spec["status"]!="provided":
            self.text(s,x+.13,y+h/2-.14,w-.26,.32,self.t("Image not provided"),12,color="muted",align=PP_ALIGN.CENTER)
            self.active["images"].append({"slot":key,"status":"missing"})
            return
        path=Path(spec["path"])
        raw=path.read_bytes()
        import hashlib
        if hashlib.sha256(raw).hexdigest()!=spec["sha256"]:raise ValueError("Image changed: "+key)
        with Image.open(io.BytesIO(raw)) as img:
            im=ImageOps.exif_transpose(img).convert("RGB");iw,ih=im.size
            # Retain visual pixels, drop metadata and embedded profiles.
            buff=io.BytesIO();im.save(buff,format="PNG");buff.seek(0)
        avail_w,avail_h=w-.22,h-.43
        scale=min(avail_w/iw,avail_h/ih);pw,ph=iw*scale,ih*scale
        shape=s.shapes.add_picture(buff,Inches(x+(w-pw)/2),Inches(y+.36+(avail_h-ph)/2),Inches(pw),Inches(ph))
        shape.name=key
        self.active["images"].append({"slot":key,"status":"provided","sha256":spec["sha256"],"display_pixels":[iw,ih]})
    def panel(self,s,x,y,w,head,lines,size=BODY_PT,color="bg"):
        h=.48+self.height(lines,size)+.12
        rect(s,x,y,w,h,color,"line",r=1)
        self.text(s,x+.16,y+.09,w-.32,.24,head,10,True,"deep")
        self.line_text(s,x+.16,y+.41,w-.32,lines,size)
        return h

    def cover(self):
        s=self.new("Cover")
        s.background.fill.fore_color.rgb=rgb("cover")
        rect(s,.48,1.20,7.08,4.70,"white",r=1)
        self.text(s,.80,1.47,6.38,.34,self.t("Vehicle & product benchmark"),12,True,"teal")
        title=self.data["display_name"]
        self.text(s,.80,1.92,6.42,2.14,title,29,True,"slate",name="product_title")
        self.text(s,.80,4.19,6.42,.66,self.t("Engineering cost & teardown intelligence"),15,color="body")
        self.text(s,.80,5.02,6.42,.59,self.data["identity"]["product_id"]+" | "+self.data["identity"]["scope_id"],11,color="muted")
        bs=self.cost["bom_summary"];mass=bs.get("physical_mass_kg")
        blocks=[(self.t("BOM physical rows"),str(bs.get("physical_rows",self.t("Unverified")))),
                (self.t("Physical mass"),f"{mass:,.3f} kg" if number(mass) else self.t("Unverified")),
                (self.status(),self.metric("ppc_base"))]
        if mass is not None:self.active["refs"].extend(bs.get("physical_mass_refs",[]))
        for i,(head,value) in enumerate(blocks):
            y=1.20+i*1.59
            rect(s,7.85,y,4.99,1.46,"cover_card",r=1)
            self.text(s,8.08,y+.13,4.53,.53,head,11,True,"mint")
            self.text(s,8.08,y+.75,4.53,.60,value,22,True,"white")
        self.footer(s,cover=True)

    def summary(self):
        section="Summary";s=self.new(section,badge="SUMMARY")
        for i,(label,key) in enumerate((("PPC","ppc_base"),("MAT","mat_full"),("VA","va_base"))):
            self.kpi(s,.33+i*4.265,1.06,4.13,label,key)
        self.cost_banner(s)
        items=[(self.t("System design & BOM"),self.plan["system_summary"])]
        items += [(self.t("Key findings"),it) for it in self.plan["key_findings"]]
        if not self.plan["key_findings"]:items.append((self.t("Key findings"),{"text":self.t("No key findings selected; review source tables."),"row_ids":[]}))
        y=2.25
        for head,item in items:
            # Resolve metrics on each actual page via metric references for that page.
            text=self.resolve(item["text"])
            refs=item["row_ids"]
            if refs:text+="\n"+self.t("Source")+": "+", ".join(refs)
            ls=self.lines(text,12.35,BODY_PT)
            part=0
            while ls:
                n=math.floor((6.51-y-.67)/self.lh(BODY_PT))
                if n<1:
                    s=self.new(section,subtitle=self.t("Continued"),badge="SUMMARY");self.cost_banner(s);y=TOP;continue
                chunk,ls=ls[:n],ls[n:]
                self.remember_rows(refs)
                # Record metric references again for continuation pages.
                self.resolve(item["text"])
                y+=self.panel(s,.33,y,12.67,head+(" | "+self.t("Continued") if part else ""),chunk)+.12
                part+=1
    def vehicle(self):
        section="Vehicle & Product Introduction";s=self.new(section,badge="PROFILE")
        self.pic(s,.33,1.06,6.22,3.02,"vehicle_photo_1",self.t("Vehicle photo A"))
        self.pic(s,6.78,1.06,6.22,3.02,"vehicle_photo_2",self.t("Vehicle photo B"))
        y=4.24
        for head,key in [("Vehicle profile","vehicle_profile"),("Product profile","product_profile")]:
            obj=self.plan[key]
            text=self.resolve(obj["text"]) if obj["text"].strip() else self.t("Not provided in the current source")
            if obj["refs"]:text+="\n"+self.t("Source")+": "+", ".join(obj["refs"])
            ls=self.lines(text,12.35,BODY_PT);part=0
            while ls:
                n=math.floor((BOTTOM-y-.67)/self.lh(BODY_PT))
                if n<1:s=self.new(section,subtitle=self.t("Continued"),badge="PROFILE");y=TOP;continue
                chunk,ls=ls[:n],ls[n:]
                self.active["refs"].extend(r for r in obj["refs"] if r not in self.active["refs"])
                if obj["text"].strip():self.resolve(obj["text"])
                y+=self.panel(s,.33,y,12.67,self.t(head)+(" | "+self.t("Continued") if part else ""),chunk)+.12
                part+=1
    def exploded(self):
        s=self.new("Exploded View",badge="EXPLODED")
        self.pic(s,.33,1.06,12.67,5.91,"exploded_photo",self.t("Current exploded view"))

    def chart(self,s,x,y,w,h,categories,series,name,stacked=False):
        chart_data=CategoryChartData();chart_data.categories=categories
        for label,vals in series:chart_data.add_series(label,vals)
        sh=s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED if stacked else XL_CHART_TYPE.BAR_CLUSTERED,
                              Inches(x),Inches(y),Inches(w),Inches(h),chart_data)
        sh.name=name;c=sh.chart;c.has_legend=stacked
        c.font.name=self.family;c.font.size=Pt(11)
        if stacked:
            c.legend.position=XL_LEGEND_POSITION.BOTTOM;c.legend.include_in_layout=False;c.legend.font.size=Pt(11)
        c.category_axis.reverse_order=True
        c.category_axis.tick_labels.font.name=self.family;c.category_axis.tick_labels.font.size=Pt(11)
        c.value_axis.minimum_scale=0;c.value_axis.has_major_gridlines=True
        c.value_axis.tick_labels.font.name=self.family;c.value_axis.tick_labels.font.size=Pt(10)
        c.value_axis.tick_labels.number_format="0.00"
        c.value_axis.has_title=True;c.value_axis.axis_title.text_frame.text="CNY/unit"
        c.value_axis.axis_title.text_frame.paragraphs[0].font.name=self.family
        c.value_axis.axis_title.text_frame.paragraphs[0].font.size=Pt(10)
        for i,ser in enumerate(c.series):
            ser.format.fill.solid();ser.format.fill.fore_color.rgb=rgb("teal" if i==0 else "blue")
        c.plots[0].gap_width=65 if stacked else 45
        return sh

    def cost_pages(self):
        sec="Cost Breakdown";s=self.new(sec,badge="COST")
        self.cost_banner(s)
        if not self.cost["available"]:
            self.text(s,.5,1.34,12.1,1.1,self.t("No cost chart — unavailable"),19,True,"slate")
            self.text(s,.5,2.70,12.1,1.12,self.t("Cost unavailable — repair/recalculate source"),15,color="body")
            return
        for i,(label,key) in enumerate((("PPC","ppc_base"),("MAT","mat_full"),("VA","va_base"))):
            self.kpi(s,.33+i*4.265,1.06,4.13,label,key)
        self.text(s,.49,2.30,6.1,.33,self.t("Cost scenarios")+" · CNY/unit",12,True,"deep")
        chart_values=[(self.t("Low"),"ppc_low"),(self.t("Base"),"ppc_base"),(self.t("High"),"ppc_high")]
        # Actual scenario values are displayed directly. Base composition is a native stacked chart.
        for i,(lab,key) in enumerate(chart_values):
            yy=2.74+i*.37
            self.text(s,.49,yy,1.70,.31,lab,12,color="body")
            self.text(s,2.20,yy,4.0,.31,self.metric(key),12,True,"slate")
        self.chart(s,.43,3.97,6.11,2.48,[self.t("Base")],[("MAT",[self.metrics["mat_full"]["value"]]),("VA",[self.metrics["va_base"]["value"]])],"mat_va_base",stacked=True)
        rect(s,6.77,2.24,6.23,4.20,"bg","line",r=1)
        self.text(s,6.95,2.40,5.87,.33,self.t("Cost coverage & uncertainty"),13,True,"deep")
        for i,(lab,key) in enumerate([("M5 share of MAT","m5_share"),("Full physical-row price coverage","full_row_coverage"),
                                     ("Unpriced required rows","unpriced_n"),("Reference rows unpriced","ref_unpriced_n"),
                                     ("Required rows with assumed quantity","required_qty_assumed_n")]):
            yy=2.93+i*.57
            self.text(s,6.95,yy,4.11,.48,self.t(lab),11,color="body")
            self.text(s,11.17,yy,1.63,.48,self.metric(key),13,True,"dark",PP_ALIGN.RIGHT)
        self.text(s,6.95,5.95,5.87,.39,self.t("Estimates are not quotations. Verify cost and evidence before release."),10,color="muted")
        # Stable source order, no unsupported ranking. Every domain is included.
        groups=self.cost["functional_mat"]
        pos=0
        while pos<len(groups):
            s=self.new(sec,subtitle=self.t("Functional-domain MAT")+" | CNY/unit",badge="COST")
            self.cost_banner(s)
            batch=[];y=1.33
            while pos<len(groups) and len(batch)<7:
                g=groups[pos];lines=self.lines(g["function"],3.62,12)
                rh=max(.61,self.height(lines,12)+.20)
                if y+rh>6.48 and batch:break
                if rh>5.12:raise ValueError("Function label too long for one chart row; use a concise source-domain name")
                code=f"F{pos+1:02d}";batch.append((g,code,lines,rh));pos+=1;y+=rh
            if not batch:raise ValueError("Functional domain pagination stalled")
            self.chart(s,.33,1.31,6.18,5.10,[b[1] for b in batch],[("MAT",[b[0]["value"] for b in batch])],"functional_mat")
            y=1.33
            self.text(s,6.75,1.04,4.1,.25,self.t("Domain"),10,True,"teal")
            for g,code,ls,rh in batch:
                rect(s,6.73,y,6.27,rh-.06,"bg","line",r=1)
                self.text(s,6.84,y+.08,.62,rh-.17,code,10,True,"teal")
                self.text(s,7.52,y+.08,3.62,rh-.17,"",12,lines=self.lines(g["function"],3.62,12))
                self.text(s,11.23,y+.08,1.63,rh-.17,f"{g['value']:,.2f}",12,True,"slate",PP_ALIGN.RIGHT)
                self.active["refs"].extend(r for r in g["refs"] if r not in self.active["refs"])
                y+=rh

    def source_line(self,rid):
        r=self.rows[rid]
        return f"{r['sheet']}!{r['row']}"
    def row_fields(self,edit,key):
        # Use original evidence row reference on every rendered row. Keep D evidence
        # original as well as its edited interpretation, to preserve inferred status.
        if key=="D":
            vals=[self.resolve(edit[k]) for k in FIELDS[key] if k!="step"]
            original=self.rows[edit["id"]]["fields"]["evidence"]["value"]
            if str(original).strip() not in vals[-1]:vals[-1]+="\n"+self.t("Source")+": "+str(original)
            return vals
        vals=[self.resolve(edit[k]) for k in FIELDS[key]]
        if not re.match(r"^"+re.escape(edit["id"])+r"\b",vals[0]):vals[0]=edit["id"]+" | "+vals[0]
        vals[0]+="\n"+self.t("Source")+": "+self.source_line(edit["id"])
        # Preserve original evidence labels and comparison status even if shortened in prose.
        raw=" ".join(str(c["value"]) for c in self.rows[edit["id"]]["fields"].values())
        markers=list(dict.fromkeys(re.findall(r"〔[^〕]+〕",raw)))
        if markers:
            vals[1]+="\n"+" ".join(markers)
        for marker in ("不可比","条件可比","直接可比","成本口径：定性","成本口径：估算","成本口径：取证"):
            if marker in raw and marker not in " ".join(vals):vals[1]+="\n"+marker
        return vals
    def native_table(self,s,heads,widths,segments,y=TOP):
        header_h=.51
        total=header_h+sum(h for _,_,h in segments)
        sh=s.shapes.add_table(len(segments)+1,len(heads),Inches(.33),Inches(y),Inches(sum(widths)),Inches(total))
        sh.name="analysis_table"
        t=sh.table
        for j,w in enumerate(widths):t.columns[j].width=Inches(w)
        t.rows[0].height=Inches(header_h)
        def cell_text(c,ls,size,bold,color,fill):
            c.fill.solid();c.fill.fore_color.rgb=rgb(fill)
            c.margin_left=c.margin_right=Inches(.09);c.margin_top=c.margin_bottom=Inches(.05)
            self.set_tf(c.text_frame,ls,size,bold,color)
        for j,head in enumerate(heads):
            ls=self.lines(head,widths[j]-.18,10,True)
            if self.height(ls,10)>.41:raise ValueError("Table header does not fit: "+head)
            cell_text(t.cell(0,j),ls,10,True,"white","deep")
        for i,(rid,lines,h) in enumerate(segments,1):
            t.rows[i].height=Inches(h)
            for j,ls in enumerate(lines):
                cell_text(t.cell(i,j),ls,TABLE_PT,j==0,"body","white" if i%2 else "bg")
            self.remember_rows([rid])
    def detail_pages(self,key,section,edit,values,heads):
        """Wide detail pages for a row too tall for a table.

        Repeated heading and source ID keep every field traceable. All prose
        remains editable; no narrow-column continuation pages for giant cells.
        """
        s=None;y=TOP
        limit=6.48 if key=="C" else BOTTOM
        title=edit["id"]+" | "+self.source_line(edit["id"])
        for head,value in zip(heads,values):
            ls=self.lines(value,12.35,BODY_PT)
            part=0
            while ls:
                if s is None or math.floor((limit-y-.67)/self.lh(BODY_PT))<1:
                    s=self.new(section,subtitle=title,badge="SHEET "+key)
                    if key=="C":self.cost_banner(s)
                    y=TOP
                n=math.floor((limit-y-.67)/self.lh(BODY_PT))
                chunk,ls=ls[:n],ls[n:]
                y+=self.panel(s,.33,y,12.67,head+(" | "+self.t("Continued") if part else ""),chunk)+.12
                self.remember_rows([edit["id"]]);self.row_fields(edit,key)
                part+=1

    def table_pages(self,key,section):
        widths=[2.10,2.54,2.12,2.12,3.79]
        heads=[self.t(x) for x in ("Design / driver","Comparable route","Advantage","Trade-off","Insight")]
        limit=6.47 if key=="C" else BOTTOM
        usable=limit-TOP-.51
        s=None;segments=[];used=0
        def flush():
            nonlocal s,segments,used
            if not segments:return
            self.native_table(s,heads,widths,segments)
            if key=="C":self.cost_banner(s)
            segments=[];used=0;s=None
        for edit in self.plan["rows"][key]:
            # Measure without allocating an unused slide or attaching refs to
            # another page. Use a full-width detail layout for oversized rows.
            old=self.active;self.active={"refs":[],"metrics":[],"rows":[]}
            vals=self.row_fields(edit,key)
            self.active=old
            wrapped=[self.lines(t,w-.18,TABLE_PT,j==0) for j,(t,w) in enumerate(zip(vals,widths))]
            h=max(.56,max(self.height(ls,TABLE_PT) for ls in wrapped)+.13)
            if h>usable+.005:
                flush();self.detail_pages(key,section,edit,vals,heads);continue
            if used+h>usable+.005:flush()
            if s is None:s=self.new(section,badge="SHEET "+key)
            self.row_fields(edit,key)
            segments.append((edit["id"],wrapped,h));used+=h
        flush()

    def mechanical(self):
        # Use card layout only when every finding genuinely fits; otherwise the
        # same section uses repeatable native tables, never drops a field.
        rows=self.plan["rows"]["A"]
        # Fit check without mutating the actual manifest.
        scratch={"section":"scratch","refs":[],"metrics":[],"rows":[]}
        old=self.active;self.active=scratch
        prepared=[]
        for e in rows:
            vals=self.row_fields(e,"A")
            title=self.resolve(e["topic"])
            if not re.match(r"^"+re.escape(e["id"])+r"\b",title):title=e["id"]+" | "+title
            fields=[(self.t("Observed design"),self.resolve(e["topic"])),
                    (self.t("Comparison"),vals[1]),(self.t("Advantage"),vals[2]),
                    (self.t("Trade-off"),vals[3]),(self.t("Insight"),vals[4]+"\n"+self.t("Source")+": "+self.source_line(e["id"]))]
            prepared.append((e,title,fields))
        self.active=old
        # Card layout is 2 columns x 2 rows. It is intentionally only used for
        # concise items; dense findings switch to the readable five-column table.
        def fit_card(e,title,fields):
            ts=self.lines(title,5.88,13,True)
            ls=[self.lines(h+": "+t,5.88,11) for h,t in fields[1:]]
            return len(ts)<=2 and .11+self.height(ts,13)+.04+sum(self.height(v,11)+.02 for v in ls)<=2.75
        if not all(fit_card(*p) for p in prepared):
            self.table_pages("A","Mechanical Insights");return
        for start in range(0,len(prepared),4):
            s=self.new("Mechanical Insights",badge="SHEET A",subtitle=self.t("Continued") if start else None)
            for i,(e,title,fields) in enumerate(prepared[start:start+4]):
                x=.33+(i%2)*6.41;y=1.06+(i//2)*2.94
                rect(s,x,y,6.26,2.81,"white","line",r=1)
                title_lines=self.lines(title,5.88,13,True)
                yy=y+.11
                yy+=self.line_text(s,x+.18,yy,5.88,title_lines,13,True,"deep")+.04
                for h,t in fields[1:]:
                    ls=self.lines(h+": "+t,5.88,11)
                    yy+=self.line_text(s,x+.18,yy,5.88,ls,11,color="body")+.02
                if yy>y+2.77:raise ValueError("Card layout overflow")
                self.remember_rows([e["id"]]);self.row_fields(e,"A")
    def assembly(self):
        # Up to nine concise steps per page; dense steps get a full-width card,
        # split across continuation pages by measured lines.
        sec="Assembly Process"
        rows=self.plan["rows"]["D"]
        scratch={"refs":[],"metrics":[],"rows":[]};old=self.active;self.active=scratch
        prepared=[(e,self.row_fields(e,"D")) for e in rows];self.active=old
        labels=[self.t(x) for x in ("Object","Action","Prerequisite","Control","Defect / check","Evidence")]
        def line_groups(vals,w,size):
            return [self.lines(l+": "+v,w,size) for l,v in zip(labels,vals)]
        compact=all(sum(len(ls) for ls in line_groups(v,3.79,10))<=6 for _,v in prepared)
        def disclaimer(s):
            self.text(s,.33,6.62,12.67,.36,self.t("Assembly sequence is reconstructed; verify against production documentation."),10,color="muted",name="assembly_evidence_boundary")
        if compact:
            for start in range(0,len(prepared),9):
                s=self.new(sec,badge="SHEET D",subtitle=self.t("Continued") if start else None)
                for i,(e,vals) in enumerate(prepared[start:start+9]):
                    x=.33+(i%3)*4.265;y=1.06+(i//3)*1.82
                    rect(s,x,y,4.13,1.70,"white","line",r=1)
                    self.text(s,x+.13,y+.08,3.87,.28,e["id"]+" | "+self.source_line(e["id"]),12,True,"deep")
                    ls=[line for group in line_groups(vals,3.79,10) for line in group]
                    self.text(s,x+.17,y+.40,3.79,1.25,"",10,lines=ls)
                    self.remember_rows([e["id"]]);self.row_fields(e,"D")
                disclaimer(s)
            return
        s=None;y=TOP
        for e,vals in prepared:
            ls=[line for group in line_groups(vals,12.35,BODY_PT) for line in group]
            part=0
            while ls:
                if s is None or math.floor((6.51-y-.67)/self.lh(BODY_PT))<1:
                    s=self.new(sec,badge="SHEET D",subtitle=self.t("Continued") if part else None);disclaimer(s);y=TOP
                n=math.floor((6.51-y-.67)/self.lh(BODY_PT))
                chunk,ls=ls[:n],ls[n:]
                y+=self.panel(s,.33,y,12.67,e["id"]+" | "+self.source_line(e["id"])+(" | "+self.t("Continued") if part else ""),chunk)+.12
                self.remember_rows([e["id"]]);self.row_fields(e,"D");part+=1


def build(benchmark,should_cost,data,plan,out,*,allow_draft=False,overwrite=False):
    # Revalidation is mandatory: no rendering entry point accepts unchecked JSON.
    validate_files(benchmark,should_cost,data,plan)
    if not data["cost"]["available"] and not allow_draft:
        raise ValueError("Cost unavailable; use --allow-draft for an explicitly marked review deck")
    out=Path(out)
    if out.suffix.lower()!=".pptx":raise ValueError("Expected .pptx output")
    out.parent.mkdir(parents=True,exist_ok=True)
    manifest=out.with_suffix(".manifest.json")
    require_new_output(out,overwrite);require_new_output(manifest,overwrite)
    prs=Presentation();prs.slide_width=Inches(W);prs.slide_height=Inches(H)
    p=prs.core_properties;p.title=data["display_name"]+" | Benchmark";p.subject=data["identity"]["scope_id"];p.identifier=data["identity"]["product_id"];p.author="";p.comments="";p.last_modified_by=""
    lay=Layout(prs,data,plan)
    lay.cover();lay.summary();lay.vehicle();lay.exploded();lay.cost_pages()
    lay.table_pages("C","Cost Insights");lay.mechanical();lay.table_pages("B","Material Insights");lay.assembly()
    audit=lay.finalize()
    expected=["Cover",*ORDER]
    actual=list(dict.fromkeys(p["section"] for p in audit["pages"]))
    if actual!=expected:raise ValueError("Section order mismatch")
    all_ids={r["id"] for rows in data["tables"].values() for r in rows}
    section_ids={rid for p in audit["pages"] if p["section"] in ORDER[4:] for rid in p["rows"]}
    if all_ids!=section_ids:raise ValueError("Source row coverage mismatch")
    # Bounds are checked after composing; this is not a generic collision detector.
    for i,s in enumerate(prs.slides,1):
        for sh in s.shapes:
            if sh.left<0 or sh.top<0 or sh.left+sh.width>prs.slide_width+10 or sh.top+sh.height>prs.slide_height+10:
                raise ValueError(f"Slide {i}: out-of-bounds shape {sh.name}")
    fd,temp=tempfile.mkstemp(prefix=".pending-",suffix=".pptx",dir=out.parent);os.close(fd)
    fd,mtemp=tempfile.mkstemp(prefix=".pending-",suffix=".json",dir=out.parent)
    try:
        os.close(fd);prs.save(temp)
        readback=Presentation(temp)
        if len(readback.slides)!=len(audit["pages"]):raise ValueError("PPTX readback page count mismatch")
        with ZipFile(temp) as z:
            if any(n.startswith("ppt/notesSlides/") for n in z.namelist()):raise ValueError("Unexpected notes")
            for n in z.namelist():
                if n.startswith("ppt/slides/") and n.endswith(".xml"):
                    if re.search(rb"\{\{[^}]+\}\}",z.read(n)):raise ValueError("Unresolved placeholder: "+n)
        audit["pptx_sha256"]=digest(temp)
        Path(mtemp).write_text(json.dumps(audit,ensure_ascii=False,indent=2)+"\n",encoding="utf-8")
        os.replace(temp,out);os.replace(mtemp,manifest)
    finally:
        Path(temp).unlink(missing_ok=True);Path(mtemp).unlink(missing_ok=True)
    return audit

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    for key in ("benchmark","should-cost","data","plan","out"):ap.add_argument("--"+key,type=Path,required=True)
    ap.add_argument("--allow-draft",action="store_true");ap.add_argument("--overwrite",action="store_true")
    a=ap.parse_args();target=a.out.resolve()
    if not target.is_relative_to(REPORTS.resolve()/"_drafts") or target.parent==REPORTS.resolve()/"_drafts":ap.error("Standalone PPT preview requires reports/_drafts/<task>/")
    if not target.with_suffix(".manifest.json").resolve().is_relative_to(target.parent):ap.error("Manifest path escapes task folder")
    audit=build(a.benchmark,a.should_cost,json.loads(a.data.read_text(encoding="utf-8")),
                json.loads(a.plan.read_text(encoding="utf-8")),target,allow_draft=a.allow_draft,overwrite=a.overwrite)
    print(f"Review PPTX: {target} | {len(audit['pages'])} pages | font: {audit['font']}")
if __name__=="__main__":main()
