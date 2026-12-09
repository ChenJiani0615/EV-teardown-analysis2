"""Synthetic, literal cached-contract data; no actual product or Excel recalculation claim."""
from copy import deepcopy
import sys
import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook, load_workbook
from PIL import Image

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"tools"))
import extract_presentation_data as e
import validate_presentation_plan as v
from build_should_cost_workbook_v1x import BOM_SPEC,PROC_SPEC

def benchmark(path,product="SYN-P",scope="whole"):
    w=Workbook();w.active.title="0-Scope"
    w.properties.identifier=product;w.properties.subject=scope
    w.active.append(["Product ID",product]);w.active.append(["Scope ID",scope])
    w.active.append(["Synthetic scope: an assembly with a locating feature."])
    for s,rid in [("A-Mech","M01"),("B-Material","MAT01"),("C-Cost","C01"),("D-Process","D01")]:
        ws=w.create_sheet(s)
        if s=="D-Process":
            ws.append(["步骤","对象","动作","前置","控制","检查","证据"])
            ws.append([rid,"synthetic insert","Orient and seat","前置：无；依据：fixture","Check orientation","Check seating","Candidate route"])
        else:
            ws.append(["题目","比较","优点","缺点","启发"])
            ws.append([rid+" synthetic feature","Alternative route | same scope","Potential benefit","Trade-off","Verify before transfer"])
    w.create_sheet("E-Conclusion").append(["Synthetic candidate only"])
    w.save(path);w.close()

def cost(path,product="SYN-P",scope="whole",base=13,partial=False,assumed=False,route=False):
    w=Workbook();w.remove(w.active);w.properties.identifier=product;w.properties.subject=scope
    for n in ("1-Assumptions","2-BOM","3-ProcessCost","4-Summary","5-Opportunities","6-Sensitivity","7-Evidence"):
        w.create_sheet(n)
    b=w["2-BOM"];bh=[r[1] for r in BOM_SPEC];b.append(bh)
    def append(ws,keys,rec):ws.append([rec.get(k) for k in keys])
    append(b,bh,{"Part No":"SYN-A","Row Type":"汇总件","Record ID":"POS-A","Function":"SYN/Mechanical",
                 "Qty per Unit":2,"Net Weight (kg)":.1,"Quantity Basis":"父级数量暂估（每父件换算）" if assumed else "per unit",
                 "Price Low":8,"Unit Price (= Base)":base,"Price High":20,"Counted In Total":"Y","Price Method":"M2" if route else "M5",
                 "Amt Low":16,"Counted Amount":base*2,"Amt High":40,"Has L0 Route":"Y" if route else "N",
                 "Mass Boundary":"independent","Physical Mass per Unit (kg)":.2})
    if partial:append(b,bh,{"Part No":"SYN-M","Record ID":"POS-M","Row Type":"汇总件","Qty per Unit":1,
                           "Counted In Total":"N","Price Method":"未定价","Has L0 Route":"N","Quantity Basis":"per unit","Mass Boundary":"unknown"})
    append(b,bh,{"Part No":"RESERVE-CHEM","Row Type":"预留","Qty per Unit":1,"Price Low":0,"Unit Price (= Base)":0,"Price High":0,
                 "Counted In Total":"Y","Amt Low":0,"Counted Amount":0,"Amt High":0,"Price Method":"M5"})
    a=w["1-Assumptions"]
    for k,x in [("K_VA_LOW",.08),("K_VA_BASE",.1),("K_VA_HIGH",.12)]:a.append([k,"fixture",x])
    p=w["3-ProcessCost"];ph=[r[1] for r in PROC_SPEC];p.append(ph)
    if route:
        append(p,ph,{"Step":1,"Part No":"SYN-A","Process":"Synthetic process","Site":"in-house","Cycle (s)":60,"Machine Rate":120,
                     "Consumable":0,"Step Yield":.5,"Pieces per Cycle":2,"Step Direct (CNY)":2,"Cumulative Cost (CNY)":2,
                     "Is Last Step (Y/N)":"Y","Step Inputs Valid":True,"Route Valid":True,"Included In PPC":True,"Required Step Valid":True,
                     "Source BOM Row":2,"Process Amt Low":4,"Process Amt Base":4,"Process Amt High":4,"Separate Tooling per Good Unit":0})
        p.append(["PDC（L0 工序合计）","PDC",4,4,4]);l2=[0,0,0];va=[4,4,4]
    else:
        p.append(["PDC（无 L0 工序输入）","PDC",None,None,None]);l2=[16*.08,base*2*.1,40*.12];va=l2
    p.append(["PDC + PDOH + PAC（L2 比例，只覆盖无 L0 工序的 MAT）","L2",*l2])
    p.append(["MOH（VA 内部拆分，不叠加）","MOH",0,0,0]);p.append(["VA 合计","合计",*va])
    s=w["4-Summary"];s.append(["PPT_EXPORT"]);s.append(["键","值","说明"])
    data={"mat_full":base*2,"mat_anchored":base*2 if route else 0,"va_base":va[1],
          "ppc_low":16+va[0],"ppc_base":base*2+va[1],"ppc_high":40+va[2],
          "unpriced_n":1 if partial else 0,"ref_unpriced_n":0,"full_row_coverage":.5 if partial else 1,
          "m5_share":0 if route else 1,"m5_reserve_share":0 if route else 1,
          "qty_assumed_n":int(assumed),"required_qty_assumed_n":int(assumed),
          "quantity_status":"planning_only" if assumed else "no_assumed_required_qty",
          "completeness":"partial" if partial else "complete","process_status":"complete","invalid_process_steps":0}
    for k,x in data.items():s.append([k,x])
    w.save(path);w.close()

def complete_plan(data):
    plan=e.blank_plan(data)
    plan["system_summary"]={"text":"The assembly has a locating feature.","row_ids":["M01"]}
    plan["key_findings"]=[{"text":"Check seating before transfer.","row_ids":["M01","D01"]}]
    for key,rows in plan["rows"].items():
        for row in rows:
            for f in row:
                if f!="id":row[f]="Synthetic candidate; validate before use."
    return plan

class PresentationInterface(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.d=Path(self.tmp.name)
        self.b=self.d/"Benchmark.xlsx";self.c=self.d/"Should-Cost.xlsx"
        benchmark(self.b);cost(self.c)
    def tearDown(self):self.tmp.cleanup()
    def extract(self,**kwargs):
        return e.extract(self.b,self.c,display_name="Synthetic fixture",**kwargs)
    def mutate(self,path,sheet,fn):
        w=load_workbook(path);fn(w[sheet]);w.save(path);w.close()
    def metric(self,k,x):
        self.mutate(self.c,"4-Summary",lambda s:next(r[1] for r in s.iter_rows() if r[0].value==k).__setattr__("value",x))
    def test_two_products_and_current_sources(self):
        for base,route,expected in [(13,False,28.6),(17,True,38)]:
            product=f"SYN-P-{base}"
            benchmark(self.b,product=product);cost(self.c,product=product,base=base,route=route)
            data=self.extract()
            self.assertAlmostEqual(data["cost"]["metrics"]["ppc_base"]["value"],expected)
            self.assertEqual(data["cost"]["metrics"]["ppc_base"]["unit"],"CNY/unit")
            self.assertEqual(data["cost"]["functional_mat"][0]["value"],base*2)
            self.assertEqual(len(data["tables"]["A"]),1)
            self.assertIn("benchmark:A-Mech!",data["tables"]["A"][0]["fields"]["topic"]["ref"])
            self.assertEqual(data["cost"]["bom_summary"]["physical_mass_kg"],.2)
            plan=complete_plan(data)
            self.assertTrue(v.validate_files(self.b,self.c,data,plan)["valid"])
    def test_partial_and_quantity(self):
        cost(self.c,partial=True,assumed=True)
        d=self.extract()
        self.assertEqual(d["cost"]["status"],"partial")
        self.assertEqual(d["cost"]["quantity_status"],"planning_only")
        self.assertIsNone(d["cost"]["bom_summary"]["physical_mass_kg"])
    def test_conflicting_and_missing_identity(self):
        benchmark(self.b,product="SYN-OTHER")
        with self.assertRaisesRegex(ValueError,"mismatch"):self.extract()
        benchmark(self.b)
        self.mutate(self.b,"0-Scope",lambda s:s.cell(1,2,"CONFLICT"))
        with self.assertRaisesRegex(ValueError,"Conflicting workbook identity"):self.extract()
        benchmark(self.b,product="")
        with self.assertRaisesRegex(ValueError,"explicit Product ID"):self.extract()
    def test_bad_cost_cache_m5_and_va(self):
        for k,x in [("m5_share",.01),("ppc_base","=1+2"),("required_qty_assumed_n",1)]:
            cost(self.c);self.metric(k,x)
            with self.assertRaisesRegex(ValueError,"Cost data unavailable"):self.extract()
            d=self.extract(allow_draft=True)
            self.assertEqual(d["cost"]["metrics"],{})
        cost(self.c)
        # Corrupt VA + PPC in lockstep: the independent L0/L2 checks must reject.
        self.mutate(self.c,"3-ProcessCost",lambda s:next(r[3] for r in s.iter_rows() if r[0].value=="VA 合计").__setattr__("value",4))
        self.metric("va_base",4);self.metric("ppc_base",30)
        with self.assertRaisesRegex(ValueError,"VA Base"):self.extract()
    def test_reserve_and_route(self):
        bcols={r[1]:i+1 for i,r in enumerate(BOM_SPEC)}
        self.mutate(self.c,"2-BOM",lambda s:s.cell(3,bcols["Counted Amount"],1))
        with self.assertRaisesRegex(ValueError,"reserve"):self.extract()
        cost(self.c,route=True)
        self.mutate(self.c,"3-ProcessCost",lambda s:s.delete_rows(2))
        with self.assertRaisesRegex(ValueError,"route coverage"):self.extract()
    def test_plan_overrides_missing_rows_and_stale(self):
        data=self.extract();plan=complete_plan(data)
        for bad in [dict(plan,ppc_base=123),dict(plan,data_sha256="old")]:
            with self.assertRaises(ValueError):v.validate(data,bad)
        bad=deepcopy(plan);bad["rows"]["A"].clear()
        with self.assertRaisesRegex(ValueError,"preserve all"):v.validate(data,bad)
        bad=deepcopy(plan);bad["key_findings"][0]["row_ids"]=["M99"]
        with self.assertRaisesRegex(ValueError,"current Benchmark"):v.validate(data,bad)
        bad=deepcopy(plan);bad["rows"]["A"][0]["insight"]="{{metric:wrong}}"
        with self.assertRaisesRegex(ValueError,"unavailable numeric"):v.validate(data,bad)
        tampered=deepcopy(data);tampered["cost"]["metrics"]["ppc_base"]["value"]=999
        with self.assertRaisesRegex(ValueError,"fresh extraction"):v.validate_files(self.b,self.c,tampered,complete_plan(tampered))
        cost(self.c,base=17)
        with self.assertRaisesRegex(ValueError,"fresh extraction"):v.validate_files(self.b,self.c,data,plan)
    def test_images_are_current_and_not_reused(self):
        photo=self.d/"photo.png";Image.new("RGB",(16,10),"white").save(photo)
        data=self.extract(images={"vehicle_photo_1":photo})
        self.assertEqual(data["images"]["vehicle_photo_1"]["pixels"],[16,10])
        self.assertEqual(data["images"]["vehicle_photo_2"]["status"],"missing")
        plan=complete_plan(data)
        Image.new("RGB",(16,10),"black").save(photo)
        with self.assertRaisesRegex(ValueError,"fresh extraction"):v.validate_files(self.b,self.c,data,plan)

if __name__=="__main__":unittest.main()
