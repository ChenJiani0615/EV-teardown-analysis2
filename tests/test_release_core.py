"""Current Excel/Markdown release: independent synthetic positive/negative cases."""
import csv
import json
import math
import sys
import tempfile
import subprocess
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"tools"))
import build_should_cost_workbook_v1x as g
import engineering_parameters as ep
import report_paths
import export_report as exp
from workbook_identity import workbook_identity
CAT=dict(rows=[],by_key={},by_parent={})


def write_csv(path, rows):
    with path.open("w",newline="",encoding="utf-8") as f:
        writer=csv.DictWriter(f,fieldnames=list(dict.fromkeys(k for r in rows for k in r)))
        writer.writeheader();writer.writerows(rows)


class ReleaseCore(unittest.TestCase):
    def test_material_validity(self):
        for splits in ({"AL (kg)":.2,"STEEL (kg)":-.1},{"AL (kg)":float("nan")},{"AL (kg)":.2}):
            value,reason=g.material_cost(splits,.1,"Metal","Aluminium")
            self.assertIsNone(value,reason)
        self.assertAlmostEqual(g.material_cost({"AL (kg)":.1},.1)[0],.1*g.PV["AL_PRICE"])
        self.assertIn("未核验",g.material_cost({"AL (kg)":.1},None)[1])
        with tempfile.TemporaryDirectory() as td:
            p=Path(td)/"attrs.csv"
            for v in ("-0.1","NaN","not a weight"):
                write_csv(p,[{"Record ID":"P1","AL (kg)":v}])
                with self.assertRaisesRegex(ValueError,"invalid material split"):
                    g.load_attrs(p)
            write_csv(p,[{"Record ID":"P1","AL (kg)":""}])
            self.assertEqual(g.load_attrs(p)["P1"]["splits"]["AL (kg)"],0)

    def test_strict_model_and_unknown_type(self):
        lf=dict(part="SYN",name="Connector",group="EE",species="Copper",net_weight=.1,length=0,width=0)
        rows=[dict(category="materials",name="synthetic terminals and housing",low=1,base=2,high=3,source="synthetic",calculation="fixture")]
        ev=dict(low=1,base=2,high=3,price_type="Parametric Estimate",basis="synthetic",deliv="finished",date="2026-12-08",unit="CNY/piece",purch_qty="1000",strict_m5=True,m5_model="plastic",m5_breakdown=rows)
        self.assertIsNone(g.evidence_candidate(ev,{},lf))
        self.assertEqual(g.evidence_candidate(dict(ev,m5_model="connector"),{},lf)["method"],"M5")
        self.assertIsNone(g.expected_m5_model("Cover, Connector"))
        fit={"fit_check":"pass",**{k:"synthetic" for k in ("fit_function","fit_spec","fit_volume","fit_year","fit_scope","fit_evidence")}}
        self.assertIsNone(g.evidence_candidate(dict(ev,price_type="unknown",m5_model="connector"),{"attrs":fit},lf))

    def test_manufacturing_parameters_and_formulas(self):
        with tempfile.TemporaryDirectory() as td:
            d=Path(td)
            write_csv(d/"bom.csv",[{"CS Part":"SYN-A","Record ID":"POS-A","Name":"Bracket, mounting","Quantity":4,"Part Weight":.1,"Material Group":"Metal","Material Species":"Aluminium"}])
            steps=[dict(process="forming",cycle_s=60,rate_cny_h=120,consumable_per_cycle=.2,**{"yield":.9},pieces_per_cycle=2,source="synthetic",rate_basis="excludes tooling"),
                   dict(process="finish",cycle_s=30,rate_cny_h=120,consumable_per_cycle=0,**{"yield":.8},pieces_per_cycle=1,source="synthetic",rate_basis="excludes tooling")]
            write_csv(d/"attrs.csv",[{"Record ID":"POS-A","Procurement Object":"自制件","AL (kg)":.1,"material_utilization":.8,"scrap_recovery_fraction":.5,"material_loss_basis":"synthetic gross to good","process_plan":json.dumps(steps),"tooling_investment_cny":1000,"tool_life_good_units":600,"lifetime_demand_units":1000,"tooling_excluded_from_rates":"yes","tooling_basis":"synthetic","process_cost_low_factor":.8,"process_cost_high_factor":1.2,"process_scenario_basis":"synthetic"}])
            write_csv(d/"params.csv",[{"Parameter ID":"AL_PRICE","Value":20,"Unit":"CNY/kg","Source":"synthetic","Date":"2026-12-08","Scope":"fixture","Status":"Planning assumption"}])
            result=g.build(g.load_leaves(d/"bom.csv"),d/"cost.xlsx",attrs=g.load_attrs(d/"attrs.csv"),catalog=CAT,parameters=d/"params.csv")
            w=load_workbook(d/"cost.xlsx")
            try:
                b=w["2-BOM"];p=w["3-ProcessCost"]
                bc={c.value:c.column for c in b[4]};pc={c.value:c.column for c in p[4]}
                self.assertAlmostEqual(b.cell(5,bc["Unit Price (= Base)"]).value,2.25)
                self.assertEqual(result["pdc_parts"],1)
                self.assertEqual(p.cell(5,pc["Pieces per Cycle"]).value,2)
                self.assertEqual(p.cell(6,pc["Separate Tooling per Good Unit"]).value,2)
                # Independent manual serial-yield result; inspect formula references.
                raw=(2.2/2/.9+1)/.8
                self.assertAlmostEqual((raw+2)*4,19.11111111111111)
                self.assertAlmostEqual(g.process_total([([2.2/2,1],[.9,.8],4)])+8,19.11111111111111)
                from openpyxl.utils import get_column_letter as col
                self.assertIn("/$"+col(pc["Pieces per Cycle"])+"5",p.cell(5,pc["Step Direct (CNY)"]).value)
                self.assertIn("+$"+col(pc["Separate Tooling per Good Unit"])+"6",p.cell(6,pc["Process Amt Base"]).value)
            finally:w.close()
        self.assertRaises(ValueError,ep.material_adjustment,2,{"material_utilization":0})
        self.assertRaises(ValueError,ep.tooling_cost,{"tooling_investment_cny":1000})

    def test_set_conversion_and_quantity_status(self):
        ev=dict(low=20,base=30,high=40,price_type="Quotation",basis="synthetic quote",deliv="finished",date="2026-12-08",unit="CNY/set",purch_qty="1000 sets",set_qty=2,set_homogeneous="yes",set_basis="two identical pieces")
        self.assertEqual(ep.homogeneous_set_price(ev)["base"],15)
        self.assertIsNone(ep.homogeneous_set_price(dict(ev,set_homogeneous="no")))
        with tempfile.TemporaryDirectory() as td:
            d=Path(td);bom=d/"bom.csv"
            write_csv(bom,[{"CS Part":"P","Name":"Synthetic controller","Quantity":"","Part Weight":.1},
                           {"CS Part":"C","Name":"Synthetic insert","Quantity":2,"Quantity Basis":"per parent","Parent Part No":"P","Part Weight":.01}])
            leaves=g.load_leaves(bom)
            self.assertTrue(leaves[1]["qty_context_assumed"])
            p=dict(ev,unit="CNY/piece")
            g.build(leaves,d/"cost.xlsx",prices={"P":p,"C":p},catalog=CAT)
            w=load_workbook(d/"cost.xlsx")
            try:
                kv={r[0]:r[1] for r in w["4-Summary"].iter_rows(values_only=True) if len(r)>=2}
                self.assertEqual(kv["quantity_status"],"planning_only")
                self.assertEqual(kv["required_qty_assumed_n"],1)
                self.assertIn("仅供规划",w["4-Summary"]["A1"].value)
            finally:w.close()
            write_csv(bom,[{"CS Part":"P","Quantity":1,"Part Weight":"NaN"}])
            with self.assertRaisesRegex(ValueError,"invalid BOM mass"):
                g.load_leaves(bom)

    def test_identity_conflicts_and_report_collision(self):
        w=Workbook();w.active.title="0-Scope"
        w.active.append(["Product ID","A"]);w.active.append(["Scope ID: whole"])
        w.properties.identifier="B"
        with self.assertRaisesRegex(ValueError,"Conflicting workbook identity"):
            workbook_identity(w)
        w.properties.identifier="A"
        self.assertEqual(workbook_identity(w),{"product_id":"A","scope_id":"whole"})
        w.close()
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)/"reports";src=Path(td)/"Benchmark.md"
            src.write_text("## 0. 对象、证据范围与关键不确定项\n\nProduct ID: A\n\nScope ID: whole\n",encoding="utf-8")
            with patch.object(report_paths,"REPORTS",root):
                dest=report_paths.report_path(root/"task"/"Benchmark.xlsx")
                copy=report_paths.preserve_report_source(src,target=dest.with_suffix(".md"))
                self.assertEqual(copy.parent,dest.parent)
                exp.write_xlsx(exp.parse_blocks(src.read_text()),dest,alias_names=True)
                saved=dest.read_bytes()
                with self.assertRaises(FileExistsError):report_paths.require_new_output(dest)
                self.assertEqual(report_paths.require_new_output(dest,True),dest)
                with self.assertRaises(ValueError):
                    exp.write_xlsx(exp.parse_blocks(src.read_text().replace("Product ID: A","Product ID: B")),dest,append_to=dest)
                self.assertEqual(dest.read_bytes(),saved)
                self.assertFalse(list(dest.parent.glob(".pending-*")))
                orphan=dest.parent/"cost.xlsx"
                cost=Workbook();cost.active.title="2-BOM";cost.save(orphan);cost.close()
                old=orphan.read_bytes()
                with self.assertRaisesRegex(ValueError,"requires explicit Product ID"):
                    exp.write_xlsx(exp.parse_blocks(src.read_text()),orphan,append_to=orphan)
                self.assertEqual(orphan.read_bytes(),old)

if __name__=="__main__":unittest.main()
