"""Synthetic only. Real Excel and corporate model integration are not simulated as acceptance."""
from pathlib import Path
import sys
import unittest
from unittest.mock import patch
import base64
import subprocess
import test_finding_discovery as discovery
from test_presentation_interface import cost
import vision_fixture
import run_benchmark as app
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey


class Delivery(unittest.TestCase):
    def setUp(self):
        case = discovery.DiscoveryTests()
        case.setUp()
        self.addCleanup(case.doCleanups)
        self.case = case
        self.root = case.root
        self.out = self.root/"draft"
        self.out.mkdir()
        self.md = self.root/"fixture.md"
        cost(self.root/"cost.xlsx", "SYN","fixture")
        self.cfg = dict(vehicle=dict(model="Fixture",year=2025,trim="Standard",market="UK"),discovery=str(case.disc), photos=str(case.photos), mode="trusted",
                        display_name="Synthetic", markdown=str(self.md), cost=str(self.root/"cost.xlsx"),
                        record_map={"POS-1":"POS-A"}, rebuild=False)

    def markdown(self):
        sections=["## 0. 对象、证据范围与关键不确定项","Product ID: SYN","Scope ID: fixture",
                  "Finding Discovery: COMPLETED; 13 indexed, 13 detail reviews"]
        for rid in ("M01","MAT01","C01"):
            sections.append(rid+" 检索：synthetic fixture; test only; no real source")
        for name,rid in [("A. 机械结构分析表","M01 F003"),("B. 材料应用分析表","MAT01"),("C. 成本构成分析表","C01")]:
            insight="Validate stiffness at specified load."
            if rid=="C01": insight+="；成本口径：定性；缺口：fixture rate and alternative cost"
            sections.extend(["## "+name,"| 题目 | 可比方案 | 优点 | 缺点 | 启发 |\n|---|---|---|---|---|\n"
                f"| {rid} | separate rib｜指标：stiffness；本品：fixture；基准：unknown；边界：route only；可比性：不可比｜〔模型先验，未核验〕 | 本品：potential | 本品：trade-off | {insight} |"])
        sections.extend(["## D. 总装工艺流程表","| 步骤 | 对象 | 操作 | 前置 | 控制 | 缺陷 | 证据 |\n|---|---|---|---|---|---|---|\n"
            "| D01 | fixture | seat | 前置：无；依据：fixture geometry | check | misalignment；检查：gauge | 〔工程推断：synthetic〕 |",
            "## 结论","主要来自模型先验，未经核验"])
        source="\n\n".join(sections)
        self.md.write_text(source,encoding="utf8")

    def execute(self, sig=None):
        def isolated(cmd, **kwargs):
            result = vision_fixture.cli(self.case, list(map(str,cmd)))
            if result.returncode:
                raise ValueError(result.stdout+result.stderr)
        real = subprocess.run
        def check(cmd, **kwargs):
            if cmd[0] != sys.executable: return real(cmd, **kwargs)
            with patch.object(subprocess, "run", real):
                isolated(cmd)
        with patch.object(app.subprocess, "run", check), patch.object(app,"REPORTS",self.root):
            return app.run(self.cfg,self.out,"fixture",True,sig)

    def test_no_review(self):
        self.case.valid(signed=False)
        self.assertEqual(self.execute()["stage"],"VISION_UNVERIFIED")
        self.assertFalse((self.out/"Benchmark.xlsx").exists())

    def fill_review(self):
        self.assertEqual(self.execute()["stage"], "ENGINEERING_INPUT_REQUIRED")
        path = self.out/"engineering.json"
        x = app.load(path)
        sid = next(iter(x["instances"]))
        x["instances"][sid]["location"]="Fixture top face"
        x["parts"]["POS-A"].update(expected_interfaces=1, interfaces=[sid], allocations={"D01":2})
        x["steps"]["D01"].update(records=["POS-A"],location="fixture",kind="install")
        for r in x["rows"].values():
            r.update(fact="Fixture rib",basis="P0001",inference="Possible stiffener")
        x["decisions"]["F003"].update(alternative="separate support",boundary="fixture only",
            decision="compare ribs",falsifier="no deflection improvement")
        app.save(path,x)

    def test_engineering_mismatches(self):
        self.markdown()
        self.case.valid()
        self.fill_review()
        path = self.out/"engineering.json"
        for change in (dict(expected_interfaces=2), dict(allocations={"D01":152}),dict(allocations={})):
            import copy
            original = app.load(path)
            review = copy.deepcopy(original)
            review["parts"]["POS-A"].update(change)
            with self.assertRaisesRegex(ValueError, "Engineering review"):
                app.engineering_review.validate(review, original, self.cfg["record_map"])

    def fill_v3(self,brief):
        v=brief["v3"]
        v.update(scope="Rear drive",focus=["M01"],summaries=dict.fromkeys("CABD","Review fixture load paths."))
        v["search"]=dict(query="2025 Fixture Standard UK",checked=app.v3_deck.date.today().isoformat(),
                         sources=[dict(title="Fixture specification",url="https://example.org/fixture")])
        for i,item in enumerate(v["overview"]):
            item.update(heading="Fixture group "+str(i),fact="Test fixture.",source=1)
        for card in v["cards"].values():
            for k in card:
                card[k]="Fixture "+k
        for k in v["functions"]:
            v["functions"][k]="Fixture hardware"

    def test_signed_delivery(self):
        self.case.valid()
        self.cfg["palette"] = {"teal":"005080"}
        self.markdown()
        self.fill_review()
        self.assertEqual(self.execute()["stage"], "REVIEW_BRIEF")
        path = self.out/"brief.json"
        brief = app.load(path)
        brief["system_summary"] = dict(text="Fixture load path",row_ids=["M01"])
        brief["highlights"] = {"F003":dict(baseline="Separate support",impact="Potential stiffness",
            boundary="At fixture load",decision="Compare ribs",verification="Deflection test")}
        self.fill_v3(brief)
        app.save(path,brief)
        self.assertEqual(self.execute()["stage"],"ENGINEER_REVIEW_REQUIRED")
        mapping = app.load(self.out/"finding-map.json")
        self.assertEqual(mapping["F003"]["records"]["POS-1"]["source"]["amount"],26)
        data = app.load(self.out/"data.json")
        self.assertEqual(len(data["sections"]),8)
        mapping["F003"]["eligible"] = False
        with self.assertRaises(ValueError):
            app.delivery_plan.compose(data, brief, mapping)
        key = Ed25519PrivateKey.generate()
        (self.root/"engineer.pub").write_bytes(base64.b64encode(key.public_key().public_bytes_raw()))
        sig = self.root/"approval.sig"
        payload = app.DOMAIN + app.vr.encode(app.load(self.out/"approval.json"))
        sig.write_bytes(base64.b64encode(key.sign(payload)))
        from cryptography.exceptions import InvalidSignature
        wrong = self.root/"wrong.sig"
        wrong.write_bytes(base64.b64encode(self.case.key.sign(payload)))
        with self.assertRaises(InvalidSignature):
            self.execute(wrong)
        self.assertEqual(self.execute(sig)["stage"],"EngineeringReview")
        self.md.write_text("stale",encoding="utf8")
        with self.assertRaisesRegex(ValueError,"Stale|stale"):
            self.execute(sig)

    def test_native_review_only(self):
        self.case.valid(signed=False)
        d = self.case.disc
        app.scan.main(["crop","--discovery",str(d),"--photo-root",str(self.case.photos),
                       "--photo-id","P0001","--box","1,2,30,40"])
        self.cfg.update(mode="native",session="test",model="mock")
        index = d/"photo-index.csv"
        before = index.read_bytes()
        self.markdown()
        self.md.write_text(self.md.read_text(encoding="utf8").replace("COMPLETED","LIMITED; VISION_UNVERIFIED"),encoding="utf8")
        for n in range(20):
            queue = app.visual(self.cfg,d,self.case.photos)
            if queue is None:
                break
            item = queue["next_batch"][0]
            observation = app.vr.answer(Path(item["path"])) if n==0 else "mock local shape "+str(n)
            app.native_review.step(app.argparse.Namespace(action="record",discovery=d,photo_root=self.case.photos,
                session="test",model="mock",restart_session=False,retry=None,limit=3,target=item["target"],
                input="pixels",observation=observation,tool_ref=None))
        self.fill_review()
        self.assertEqual(self.execute()["stage"], "REVIEW_BRIEF")
        path = self.out/"brief.json"
        brief = app.load(path)
        brief["system_summary"] = dict(text="Local fixture support",row_ids=["M01"])
        self.fill_v3(brief)
        app.save(path,brief)
        result = self.execute()
        self.assertEqual((result["proposed_tier"],result["vision"]), ("EngineeringReview","VISION_UNVERIFIED"))
        self.assertEqual(before,index.read_bytes())
        self.assertTrue(app.scan.validate_discovery(d,self.case.photos)[0])

    def test_missing_cache(self):
        from openpyxl import Workbook
        path = self.root/"missing.xlsx"
        wb = Workbook()
        wb.active["A1"] = "=1+1"
        wb.save(path)
        with self.assertRaisesRegex(ValueError,"cache"):
            app.excel_delivery.check(path)

    def test_v3_rejects_wrong_vehicle_and_missing_source(self):
        import copy
        data = dict(display_name="Demo motor", tables={"A":[{"id":"M01"}]},
                    cost={"functional_mat":[{"function":"motor"}]})
        brief = {"v3":app.v3_deck.blank(data,self.cfg["vehicle"])}
        self.fill_v3(brief)
        plan = dict(language="en",key_findings=[])
        app.v3_deck.check(data,plan,brief,self.cfg["vehicle"])
        for change in [{"sources":[]},{"query":"Previous product"},{"checked":"2000-01-01"}]:
            stale = copy.deepcopy(brief)
            stale["v3"]["search"].update(change)
            with self.assertRaises(ValueError):
                app.v3_deck.check(data,plan,stale,self.cfg["vehicle"])
        with self.assertRaises(ValueError):
            app.v3_deck.check(data,plan,brief,dict(self.cfg["vehicle"],model="Another car"))

    def test_v3_workbook_split_and_pagination(self):
        deck = app.v3_deck
        data = dict(display_name="Drive unit",tables={g:[{"id":g+str(i)} for i in range(19 if g=="D" else 5)]
                    for g in "CABD"},cost=dict(metrics={k:dict(value=v) for k,v in
                    zip(["mat_full","va_base","ppc_base"],[100,10,110])},
                    functional_mat=[dict(function="drive",value=80),dict(function="box",value=20)]))
        v = deck.blank(data,self.cfg["vehicle"])
        v.update(functions={"drive":"Motor","box":"Housing"},focus=["A0"])
        book={"sheets":{"3-ProcessCost":[{"cells":[{"value":key},None,None,{"value":val}]} for
                         key,val in [("PDC",4),("PDC + PDOH",6),("MOH",3)]]}}
        stacks=deck.breakdown(data,book,v)
        self.assertEqual(stacks,[{"MAT":100,"VA":10},{"Motor":80,"Housing":20},
                               {"Costed operations":4,"Estimated integration":6}])
        self.assertIn("80.0%",deck.cost_slots(stacks)[22])
        pages=list(deck.pages(data,v,stacks))
        self.assertEqual([len(page[3]) for page in pages if page[1]==8],[9,9,1])
