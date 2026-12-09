"""Synthetic end-to-end render regression. No internal source data or actual Excel recalculation."""
from __future__ import annotations
import argparse
from copy import deepcopy
import json
from pathlib import Path
import re
import sys
import tempfile
import unittest
from zipfile import ZipFile
import xml.etree.ElementTree as ET

from PIL import Image,ImageDraw
from openpyxl import load_workbook
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"tools"))
from test_presentation_interface import benchmark,cost,complete_plan,BOM_SPEC
import extract_presentation_data as e
import build_presentation as p

def texts(s):
    out=[]
    for sh in s.shapes:
        if sh.has_text_frame:out.append(sh.text)
        elif sh.has_table:
            out.extend(c.text for row in sh.table.rows for c in row.cells)
    return "\n".join(out)

def enlarge_benchmark(path):
    w=load_workbook(path)
    for sheet,prefix,count in [("A-Mech","M",13),("B-Material","MAT",12),("C-Cost","C",11),("D-Process","D",14)]:
        ws=w[sheet]
        for i in range(2,count+1):
            rid=f"{prefix}{i:02d}"
            if prefix=="D":
                ws.append([rid,"Synthetic subassembly",f"Seat fixture {i}",f"Previous step D{i-1:02d}","Verify seating","Visual inspection","Candidate sequence; inferred"])
            else:
                ws.append([rid+" Synthetic feature","Alternative route; equal scope","Potential manufacturing benefit","Requires test","Verify before transfer"])
    w.save(path);w.close()

def multi_domain_cost(path):
    # Synthetic values with independent expected closure; first priced row has no L0.
    w=load_workbook(path);b=w["2-BOM"];cols=[r[1] for r in BOM_SPEC]
    # existing row totals: 16 / 26 / 40, plus one missing row and zero reserve
    for i in range(1,10):
        rec={"Part No":f"SYN-{i}","Record ID":f"POS-{i}","Function":f"SYN Domain {i:02d}",
             "Row Type":"汇总件","Qty per Unit":1,"Net Weight (kg)":.05,
             "Quantity Basis":"per unit","Price Low":i,"Unit Price (= Base)":i+1,
             "Price High":i+2,"Counted In Total":"Y","Price Method":"M5",
             "Amt Low":i,"Counted Amount":i+1,"Amt High":i+2,"Has L0 Route":"N",
             "Mass Boundary":"independent","Physical Mass per Unit (kg)":.05}
        b.append([rec.get(k) for k in cols])
    totals=[16+45,26+54,40+63]
    va=[totals[0]*.08,totals[1]*.1,totals[2]*.12]
    for row in w["3-ProcessCost"].iter_rows():
        if str(row[0].value).startswith("PDC + PDOH + PAC") or row[0].value=="VA 合计":
            for i,x in enumerate(va):row[i+2].value=x
    exp={"mat_full":totals[1],"va_base":va[1],"ppc_low":totals[0]+va[0],"ppc_base":totals[1]+va[1],
         "ppc_high":totals[2]+va[2],"full_row_coverage":10/11}
    for row in w["4-Summary"].iter_rows():
        if row[0].value in exp:row[1].value=exp[row[0].value]
    w.save(path);w.close()

def fixture(d,large=False,zh=False,invalid=False):
    d=Path(d);d.mkdir(parents=True,exist_ok=True)
    b,c=d/"Benchmark.xlsx",d/"Should-Cost.xlsx"
    ident="SYN-LARGE" if large else "SYN-COMPACT"
    benchmark(b,product=ident);cost(c,product=ident,base=13,partial=large,assumed=large,route=not large)
    images={}
    if large:
        enlarge_benchmark(b);multi_domain_cost(c)
        # Abstract, synthetic diagram only, not a reference product photo.
        im=Image.new("RGB",(720,430),"white");dr=ImageDraw.Draw(im)
        for i in range(3):
            y=42+i*115;dr.rounded_rectangle((135+i*15,y,580-i*15,y+70),radius=8,outline="#0F766E",width=4,fill="#E2E8F0")
        for x in [180,540]:dr.line((x,112,x,272),fill="#64748B",width=3)
        im.save(d/"synthetic-stack.png")
        images={"exploded_photo":d/"synthetic-stack.png"}
    if invalid:
        w=load_workbook(c)
        for r in w["4-Summary"]:
            if r[0].value=="ppc_base":r[1].value="=1+2"
        w.save(c);w.close()
    data=e.extract(b,c,display_name="Synthetic modular assembly B" if large else "Synthetic compact controller A",images=images,allow_draft=invalid)
    plan=complete_plan(data)
    if zh:
        plan["language"]="zh"
        plan["system_summary"]["text"]="合成样例：该总成具有定位结构，需通过装配试验验证。"
        plan["key_findings"][0]["text"]="验证定位功能与装配可靠性。"
    # A concrete narrative, not placeholder prose. Keep every original row.
    for key,rows in plan["rows"].items():
        for row in rows:
            if key=="D":
                row.update(object="Fixture and locating insert",action="Orient and seat the insert.",prerequisite="Confirm the previous operation.",
                           control="Check insertion depth.",defect_check="Inspect for reverse seating.",evidence="Inferred sequence; verify on a production line.")
            elif key=="A":
                row.update(topic="Locating insert",baseline="Separate locating bracket.",benefit="May prevent reverse seating.",
                           tradeoff="Adds an insertion operation.",insight="Test orientation control and assess integration.")
            elif key=="B":
                row.update(topic="Locator material",baseline="Metal and polymer routes; grade unknown.",benefit="A lighter material may reduce mass.",
                           tradeoff="Creep and stiffness require verification.",insight="Compare aged deflection at the target temperature.")
            else:
                row.update(topic="Separate locating feature",baseline="Integrated locator under the same function.",
                           benefit="May eliminate an insertion operation.",tradeoff="Tooling and yield costs may rise.",
                           insight="Evaluate MAT and VA after function and production volume are confirmed.")
            if zh:
                for k in list(row):
                    if k!="id":row[k]="合成测试：需保留工程条件，验证定位结构与制造可靠性。"
    if large:
        # One field cannot fit on a slide. Every unique marker must survive pagination.
        plan["rows"]["A"][1]["insight"]=" ".join(f"Test-{i:03d}: Verify the insertion load and aged deflection under the stated conditions." for i in range(75))
        plan["rows"]["D"][2]["control"]=" ".join(f"Check-{i:03d}: Inspect the interface after the previous operation." for i in range(50))
        plan["system_summary"]["text"]=" ".join(f"Observation-{i:02d}: Compare the physical interfaces before drawing any design conclusion." for i in range(27))
    plan["product_profile"]={"text":"The synthetic test assembly is used only to verify the renderer.","refs":[data["context"][0]["ref"]]}
    e.write_json(d/"presentation-data.json",data);e.write_json(d/"presentation-plan.json",plan)
    return b,c,data,plan

def assert_output(test,d,large=False,zh=False,invalid=False):
    b,c,data,plan=fixture(d,large,zh,invalid)
    out=d/"Benchmark.pptx";a=p.build(b,c,data,plan,out,allow_draft=invalid,overwrite=True)
    prs=Presentation(out);alltext="\n".join(texts(s) for s in prs.slides)
    test.assertEqual(len(prs.slides),len(a["pages"]))
    test.assertEqual(list(dict.fromkeys(x["section"] for x in a["pages"])),["Cover",*e.ORDER])
    test.assertNotRegex(alltext,r"Volvo|EX90|A282280|Class C\+D|\{\{")
    test.assertIn(data["display_name"],alltext.replace("\n"," "))
    for i,s in enumerate(prs.slides,1):
        test.assertIn(f"{i} / {len(prs.slides)}",texts(s))
        for sh in s.shapes:
            test.assertGreaterEqual(sh.left,0);test.assertGreaterEqual(sh.top,0)
            test.assertLessEqual(sh.left+sh.width,prs.slide_width+10)
            test.assertLessEqual(sh.top+sh.height,prs.slide_height+10)
    for key,sec in [("A","Mechanical Insights"),("B","Material Insights"),("C","Cost Insights"),("D","Assembly Process")]:
        ids={rid for page in a["pages"] if page["section"]==sec for rid in page["rows"]}
        test.assertEqual(ids,{r["id"] for r in data["tables"][key]})
    charts=[sh for s in prs.slides for sh in s.shapes if sh.has_chart]
    pictures=[sh for s in prs.slides for sh in s.shapes if sh.shape_type==MSO_SHAPE_TYPE.PICTURE]
    tables=[sh for s in prs.slides for sh in s.shapes if sh.has_table]
    test.assertTrue(tables)
    if invalid:test.assertFalse(charts);test.assertIn("Cost unavailable",alltext)
    else:
        comp=next(sh.chart for sh in charts if sh.name=="mat_va_base")
        test.assertEqual([s.values[0] for s in comp.series],[data["cost"]["metrics"]["mat_full"]["value"],data["cost"]["metrics"]["va_base"]["value"]])
        domains=[n for sh in charts if sh.name=="functional_mat" for n in sh.chart.series[0].values]
        test.assertEqual(domains,[g["value"] for g in data["cost"]["functional_mat"]])
        test.assertIn(f'{data["cost"]["metrics"]["ppc_base"]["value"]:,.2f}',alltext)
    test.assertEqual(len(pictures),1 if large else 0)
    if large:
        test.assertGreater(len(prs.slides),15);test.assertGreaterEqual(sum(x["section"]=="Mechanical Insights" for x in a["pages"]),3)
        test.assertIn("Partial priced subtotal",alltext);test.assertIn("Planning only",alltext)
        for i in range(75):test.assertIn(f"Test-{i:03d}:",alltext)
        for i in range(50):test.assertIn(f"Check-{i:03d}:",alltext)
        for i in range(27):test.assertIn(f"Observation-{i:02d}:",alltext)
        test.assertEqual(len([sh for sh in charts if sh.name=="functional_mat"]),2)
    if zh:test.assertIn("机械结构对比与启示",alltext)
    test.assertEqual(a["pptx_sha256"],e.digest(out))
    test.assertEqual(a["data_sha256"],e.canonical_hash(data))
    return a

class RendererTests(unittest.TestCase):
    def test_compact_and_dense(self):
        with tempfile.TemporaryDirectory() as d:
            for large in (False,True):
                assert_output(self,Path(d)/str(large),large)
    def test_repeatable_card_and_grid_layouts(self):
        with tempfile.TemporaryDirectory() as td:
            d=Path(td);b,c,data,plan=fixture(d)
            w=load_workbook(b)
            for i in range(2,6):
                w["A-Mech"].append([f"M{i:02d} Locator","Baseline","Benefit","Trade-off","Test"])
            for i in range(2,12):
                w["D-Process"].append([f"D{i:02d}","Insert","Seat","Prior step","Check depth","Visual check","Candidate route"])
            w.save(b);w.close()
            data=e.extract(b,c,display_name="Synthetic repeated cards")
            plan=complete_plan(data)
            for r in plan["rows"]["A"]:
                r.update(topic="Locator",baseline="Separate part.",benefit="Controls orientation.",tradeoff="Extra operation.",insight="Test fit.")
            for r in plan["rows"]["D"]:
                r.update(object="Insert",action="Seat",prerequisite="Prior step",control="Check depth",defect_check="Visual check",evidence="Candidate route")
            out=d/"cards.pptx";audit=p.build(b,c,data,plan,out)
            pages=audit["pages"];prs=Presentation(out)
            mech=[x for x in pages if x["section"]=="Mechanical Insights"]
            assy=[x for x in pages if x["section"]=="Assembly Process"]
            self.assertEqual([len(x["rows"]) for x in mech],[4,1])
            self.assertEqual([len(x["rows"]) for x in assy],[9,2])
            self.assertTrue(all(not any(sh.has_table for sh in prs.slides[x["page"]-1].shapes) for x in mech))
            self.assertIn("D11",texts(prs.slides[assy[-1]["page"]-1]))
    def test_zh(self):
        with tempfile.TemporaryDirectory() as d:assert_output(self,Path(d),zh=True)
    def test_unavailable_draft(self):
        with tempfile.TemporaryDirectory() as d:
            assert_output(self,Path(d),invalid=True)
            b,c,data,plan=fixture(Path(d)/"reject",invalid=True)
            with self.assertRaisesRegex(ValueError,"Cost unavailable"):p.build(b,c,data,plan,Path(d)/"reject.pptx")
    def test_stale_and_overwrite(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d);b,c,data,plan=fixture(d)
            out=d/"review.pptx";p.build(b,c,data,plan,out)
            with self.assertRaises(FileExistsError):p.build(b,c,data,plan,out)
            bad=deepcopy(data);bad["cost"]["metrics"]["ppc_base"]["value"]=999
            with self.assertRaisesRegex(ValueError,"fresh extraction"):p.build(b,c,bad,plan,d/"bad.pptx")
            self.assertFalse((d/"bad.pptx").exists())

if __name__=="__main__":
    if len(sys.argv)==3 and sys.argv[1]=="--demo-dir":
        root=Path(sys.argv[2]);t=unittest.TestCase()
        for name,large in [("synthetic-compact",False),("synthetic-dense",True)]:
            a=assert_output(t,root/name,large);print(name,len(a["pages"]),"slides;",a["font"])
    else:unittest.main()
