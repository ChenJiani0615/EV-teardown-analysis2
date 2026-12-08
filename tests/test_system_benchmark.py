import importlib.util
import unittest
import tempfile
from openpyxl import Workbook
from pathlib import Path
p=Path(__file__).resolve().parents[1]/'.github/skills/ev-teardown-benchmark/scripts/benchmark_basis_check.py'
spec=importlib.util.spec_from_file_location('gate',p);g=importlib.util.module_from_spec(spec);spec.loader.exec_module(g)

class BenchmarkTests(unittest.TestCase):
    def test_conditional_needs_adjustment(self):
        errors=[];g.check_engineering_row(['M01','条件可比','','','候选 目标 验证 判定'],'A',1,errors)
        self.assertTrue(errors)
    def test_incomparable_not_ranked(self):
        errors=[];g.check_engineering_row(['M01','不可比','行业最佳','','候选 目标 验证 判定'],'A',1,errors)
        self.assertTrue(errors)
    def test_missing_insight(self):
        errors=[];g.check_engineering_row(['M01','直接可比','','',''],'A',1,errors)
        self.assertTrue(errors)

    def test_english_insight_does_not_need_fixed_keywords(self):
        errors=[];g.check_engineering_row(['M01','直接可比','','','Keep the locator separate until aged clearance measurements satisfy the drawing limit.'],'A',1,errors)
        self.assertFalse(errors)

class FourTableContractTests(unittest.TestCase):
    def setUp(self):
        self.wb=Workbook()
        self.scope=self.wb.active; self.scope.title="0-Scope"
        self.scope.append(["Product ID: SYNTHETIC"])
        self.scope.append(["Scope ID: scope-1"])
        for rid in ("M01","MAT01","C01"):
            self.scope.append([rid+" 检索：fictional fixture; test only; no market evidence"])
        for name,rid in (("A-Mech","M01"),("B-Material","MAT01"),("C-Cost","C01")):
            self.wb.create_sheet(name).append([rid+" observed feature",
                "separate support｜指标：stiffness；本品：drawing；基准：unknown；边界：route reference；可比性：不可比｜〔模型先验，未核验〕",
                "本品：geometry may provide support","本品：access could be restricted",
                "Check target clearance against the drawing before adoption."+
                ("；成本口径：定性；缺口：alternative cost" if rid=="C01" else "")])
        self.wb.create_sheet("D-Process").append(["D01","POS-A","seat；首次安装：FIX-1","前置：无；依据：fixture supports part","check clearance","misalignment；检查：gauge","〔工程推断：synthetic〕"])
        self.wb.create_sheet("E-Conclusion").append(["主要来自模型先验，未经核验"])
        self.addCleanup(self.wb.close)
        self.tmp=tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def check(self,cost=None):
        issues=[]
        g.check_analysis_contract(self.wb,issues,cost)
        return issues

    def test_valid_and_role(self):
        self.assertEqual(self.check(),[])
        self.wb["A-Mech"]["C1"]="The reference is lighter."
        self.assertTrue(any("evaluate 本品" in e for e in self.check()))

    def test_missing_comparability_or_retrieval(self):
        self.wb["B-Material"]["B1"]="route｜条件可比｜〔模型先验，未核验〕"
        self.scope["A4"]="No search record"
        issues=self.check()
        self.assertTrue(any("comparison needs" in e for e in issues))
        self.assertTrue(any("retrieval record" in e for e in issues))

    def test_cost_identity_and_reference(self):
        cost=Workbook(); ws=cost.active;ws.title="2-BOM";ws["Y5"]=12.0
        cost.properties.identifier="SYNTHETIC";cost.properties.subject="scope-1"
        path=Path(self.tmp.name)/"cost.xlsx";cost.save(path)
        cell=self.wb["C-Cost"]["E1"]
        cell.value="Current cost estimate is 12 CNY.；成本口径：估算；成本引用：2-BOM!Y5；计算：counted amount from actual source"
        self.assertEqual(self.check(path),[])
        cell.value=cell.value.replace("Y5","Y9")
        self.assertTrue(any("finite cached number" in e for e in self.check(path)))
        cell.value=cell.value.replace("Y9","Y5")
        cost.properties.subject="different";cost.save(path);cost.close()
        self.assertTrue(any("must match" in e for e in self.check(path)))

    def test_qualitative_does_not_invent_price(self):
        self.wb["C-Cost"]["E1"]="节省 20 元；成本口径：定性；缺口：quote"
        self.assertTrue(any("numerical cost claim" in e for e in self.check()))

    def test_readability_advisory_does_not_change_analysis(self):
        self.assertEqual(g.readability_warnings(self.wb),[])
        self.wb["A-Mech"]["C1"]="本品：TIM + PCB + DBC + AMB + IPM / w/ clamp"
        self.assertTrue(g.readability_warnings(self.wb))
        self.assertEqual(self.check(),[])
        self.wb["A-Mech"]["C1"]="本品：The bracket may improve stiffness at the specified load."
        self.assertEqual(g.readability_warnings(self.wb),[])

    def test_duplicate_first_installation(self):
        self.wb["D-Process"].append(["D02","POS-A","close；首次安装：FIX-1","前置：D01；依据：seat first","check access","loose；检查：gauge","〔工程推断：synthetic〕"])
        self.assertTrue(any("already assigned" in e for e in self.check()))
        self.wb["D-Process"]["C2"]="Final tighten; no repeated installation."
        self.assertEqual(self.check(),[])

if __name__=='__main__': unittest.main()
