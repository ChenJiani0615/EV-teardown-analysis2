"""Read-back gate regression with deliberate saved-deck corruptions.

Re-sign the modified manifest's deck hash in tampering cases so the test
proves actual content/geometry/source checks work, not just hash rejection.
"""
from copy import deepcopy
from pathlib import Path
import io
import json
import sys
import tempfile
import unittest
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook
from PIL import Image
from pptx import Presentation
from pptx.util import Inches,Pt

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"tools"))
from test_presentation_renderer import fixture
import build_presentation as renderer
import extract_presentation_data as extraction
import validate_presentation as gate

class QualityTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.d=Path(self.tmp.name)
        self.b,self.c,self.data,self.plan=fixture(self.d)
        self.out=self.d/"Benchmark.pptx"
        self.manifest=renderer.build(self.b,self.c,self.data,self.plan,self.out)
        self.clean=self.out.read_bytes()
    def tearDown(self):self.tmp.cleanup()
    def audit(self,manifest=None):
        return gate.validate(self.b,self.c,self.data,self.plan,self.out,manifest if manifest is not None else self.manifest)
    def rehash(self):
        m=deepcopy(self.manifest);m["pptx_sha256"]=extraction.digest(self.out);return m
    def mutate(self,fn):
        prs=Presentation(io.BytesIO(self.clean));fn(prs);prs.save(self.out)
    def codes(self,expected,manifest=None):
        r=self.audit(manifest)
        self.assertEqual(r["status"],"FAIL",r)
        self.assertFalse(r["release_approved"])
        self.assertIn(expected,{x["code"] for x in r["errors"]},r["errors"])
        return r
    def test_valid_compact_dense_chinese_and_draft(self):
        self.assertEqual(self.audit()["status"],"STRUCTURAL_PASS_REVIEW_REQUIRED")
        for name,large,zh,invalid in (("dense",True,False,False),("zh",False,True,False),("draft",False,False,True)):
            d=self.d/name
            b,c,data,plan=fixture(d,large,zh,invalid)
            out=d/"Benchmark.pptx";m=renderer.build(b,c,data,plan,out,allow_draft=invalid)
            r=gate.validate(b,c,data,plan,out,m)
            self.assertEqual(r["status"],"STRUCTURAL_PASS_REVIEW_REQUIRED",r["errors"])
            self.assertFalse(r["release_approved"])
            if large:self.assertIn("QUANTITY",{w["code"] for w in r["warnings"]})
            if invalid:self.assertEqual(r["counts"].get("charts",0),0);self.assertEqual(r["cost_status"],"unavailable")
    def test_hash_stale_source_and_plan(self):
        self.mutate(lambda p:setattr(p.core_properties,"comments","test change"))
        self.codes("PPTX_HASH")
        self.out.write_bytes(self.clean)
        bad=deepcopy(self.plan);bad["system_summary"]["text"]="New plan."
        r=gate.validate(self.b,self.c,self.data,bad,self.out,self.manifest)
        self.assertEqual(r["status"],"FAIL")
        self.assertIn("PLAN_REPLAY",{x["code"] for x in r["errors"]})
        w=load_workbook(self.b);w["0-Scope"]["A3"]="Changed source";w.save(self.b);w.close()
        self.codes("SOURCE_OR_PLAN")
    def test_old_text_and_identity(self):
        def tamper(p):
            next(s for s in p.slides[0].shapes if s.name=="product_title").text_frame.paragraphs[0].runs[0].text="OLD REPORT TEXT"
            p.core_properties.identifier="WRONG-SCOPE"
        self.mutate(tamper)
        r=self.codes("PLAN_REPLAY",self.rehash())
        self.assertIn("PPTX_IDENTITY",{x["code"] for x in r["errors"]})
    def test_missing_row_even_with_resigned_manifest(self):
        def tamper(p):
            s=next(s for s in p.slides if any(sh.has_table and "C01" in sh.table.cell(1,0).text for sh in s.shapes))
            sh=next(sh for sh in s.shapes if sh.has_table)
            el=sh._element;el.getparent().remove(el)
        self.mutate(tamper)
        self.codes("VISIBLE_ROW_ID",self.rehash())
    def test_overflow_and_overlap(self):
        def tamper(p):
            sh=next(sh for sh in p.slides[0].shapes if sh.name=="product_title")
            sh.width=Inches(.3);sh.height=Inches(.1)
        self.mutate(tamper);self.codes("TEXT_OVERFLOW",self.rehash())
        def tamper(p):
            sh=next(sh for sh in p.slides[0].shapes if sh.name=="product_title")
            title=next(sh for sh in p.slides[0].shapes if sh.name=="footer_identity")
            sh.left=title.left;sh.top=title.top
            # keep the title box on canvas, overlapping other foreground
            sh.height=Inches(.25);sh.width=Inches(2)
        self.mutate(tamper);self.codes("OVERLAP",self.rehash())
    def test_bounds_font_and_hidden_slide(self):
        def tamper(p):
            sh=next(sh for sh in p.slides[0].shapes if sh.name=="product_title")
            sh.left=Inches(20)
            sh.text_frame.paragraphs[0].runs[0].font.size=Pt(3)
            p.slides[1]._element.set("show","0")
        self.mutate(tamper)
        r=self.codes("BOUNDS",self.rehash())
        self.assertTrue({"FONT_SIZE","HIDDEN_SLIDE"}.issubset({x["code"] for x in r["errors"]}))
    def test_chart_cache_and_embedded_workbook(self):
        def tamper(p):
            chart=next(sh.chart for s in p.slides for sh in s.shapes if sh.has_chart)
            node=chart._chartSpace.xpath(".//c:numCache/c:pt/c:v")[0];node.text="999"
        self.mutate(tamper);self.codes("CHART_VALUES",self.rehash())
        def tamper(p):
            chart=next(sh.chart for s in p.slides for sh in s.shapes if sh.has_chart)
            part=chart.part.chart_workbook.xlsx_part
            w=load_workbook(io.BytesIO(part.blob));w.active["B2"]=999
            stream=io.BytesIO();w.save(stream);w.close();part._blob=stream.getvalue()
        self.mutate(tamper);self.codes("CHART_WORKBOOK",self.rehash())
    def test_wrong_picture_and_hidden_package_content(self):
        img=self.d/"extra.png";Image.new("RGB",(40,20),"red").save(img)
        self.mutate(lambda p:p.slides[3].shapes.add_picture(str(img),Inches(.5),Inches(2),Inches(1),Inches(.5)))
        self.codes("IMAGE_SOURCE",self.rehash())
        self.out.write_bytes(self.clean)
        with ZipFile(self.out,"a") as z:z.writestr("ppt/notesSlides/notesSlide999.xml","<hidden>OLD</hidden>")
        self.codes("PACKAGE_PARTS",self.rehash())
    def test_forged_manifest_and_wrong_page(self):
        m=deepcopy(self.manifest);m["pages"][0]["section"]="Other"
        self.codes("MANIFEST",m)
        self.mutate(lambda p:setattr(next(sh for sh in p.slides[0].shapes if sh.name=="page_number").text_frame.paragraphs[0].runs[0],"text","99 / 99"))
        self.codes("PAGE_NUMBER",self.rehash())

if __name__=="__main__":unittest.main()
