#!/usr/bin/env python3
"""Finding Discovery contract tests: synthetic fixtures only, no product-specific findings."""
import sys
import subprocess
import tempfile
import unittest
from pathlib import Path
from PIL import Image
from openpyxl import Workbook
ROOT=Path(__file__).resolve().parents[1]
SCRIPTS=ROOT/".github/skills/ev-teardown-benchmark/scripts"
sys.path.insert(0,str(SCRIPTS))
import surface_scan as scan
import vision_fixture as fixture

class DiscoveryTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name)
        fixture.setup(self)
        self.photos=self.root/"photos"
        self.photos.mkdir()
        for i in range(13):
            Image.new("RGB",(120+i,90),"white").save(self.photos/f"synthetic-{i:02d}.png")
        self.disc=self.root/"discovery"
        self.assertEqual(scan.main(["index","--photos",str(self.photos),"--out-dir",str(self.disc),"--product-id","SYN","--scope-id","fixture"]),0)
        self.assertEqual(len(list(self.disc.glob("overview-*.jpg"))),2)
        self.assertEqual(len(self.read("photo-index.csv",scan.PHOTO_FIELDS)),13)

    def read(self,name,fields):
        return scan._csv_read(self.disc/name,fields)

    def write(self,name,fields,rows):
        scan._csv_write(self.disc/name,fields,rows)

    def valid(self, signed=True):
        rows=self.read("photo-index.csv",scan.PHOTO_FIELDS)
        for i,r in enumerate(rows):
            r.update({"Status":"detail-reviewed" if i==0 else "overview-reviewed","Record IDs":"POS-1","View":"synthetic fixture view"})
        self.write("photo-index.csv",scan.PHOTO_FIELDS,rows)
        ss=self.read("surface-ledger.csv",scan.DISC_SURFACE_FIELDS)
        for r in ss:
            r.update({"判读结论":"不适用","备注":"synthetic fixture has no such interface"})
        ss[7].update({"判读结论":"有特征","备注":"synthetic observation for gate testing","Photo ID":"P0001","照片文件":rows[0]["Path"],"Record IDs":"POS-1","裁切框_原生像素":"1,2,30,40","特征形态":"raised rib","功能假设":"stiffness candidate","区分依据_缺什么":"compare section and load test"})
        self.write("surface-ledger.csv",scan.DISC_SURFACE_FIELDS,ss)
        ps=self.read("paths.csv",scan.PATH_FIELDS)
        for r in ps:
            r.update({"Status":"not-applicable","Missing or validation":"not applicable in synthetic fixture"})
        ps[2].update({"Status":"observed","Nodes and interfaces":"fixture to support through contact face","Evidence":"synthetic drawing","Alternative":"separate support","Missing or validation":"load test","Photo IDs":"P0001"})
        self.write("paths.csv",scan.PATH_FIELDS,ps)
        fs=self.read("findings.csv",scan.FINDING_FIELDS)
        for r in fs:
            r.update({"Status":"no-finding","Reason":"no separate innovation in synthetic fixture","Evidence":"synthetic drawing"})
        fs[2].update({"Status":"finding","Priority":"high","Confidence":"medium","Record IDs":"POS-1","Observation":"raised rib","Interface":"support face","Photo IDs":"P0001","Surface IDs":ss[7]["Surface ID"],"Path IDs":"H003","Evidence":"synthetic crop","Problem":"deflection","Mechanism":"candidate section stiffness","Alternative":"manufacturing feature","Benefit":"potential stiffness","Trade-off":"extra material","Verification":"load test","Report Rows":"M01","Reason":"价值维度：性能、制造；影响链：凸筋截面可能影响支撑刚度和加工成本；处置：入表；复核：机械/制造"})
        self.write("findings.csv",scan.FINDING_FIELDS,fs)

        if signed:
            scan.main(["crop","--discovery",str(self.disc),"--photo-root",str(self.photos),
                       "--photo-id","P0001","--box","1,2,30,40"])
            fixture.finish(self)

    def check(self,report_rows=None):
        return scan.validate_discovery(self.disc,self.photos,report_rows)[0]

    def test_inventory_crop_and_valid(self):
        self.assertTrue(self.check())
        self.valid()
        self.assertEqual(self.check({"M01":"M01 F003 fixture"}),[])
        self.assertEqual(scan.main(["crop","--discovery",str(self.disc),"--photo-root",str(self.photos),"--photo-id","P0001","--box","1,2,30,40"]),0)
        with Image.open(next((self.disc/"crops").glob("*.png"))) as im:
            self.assertEqual(im.size,(29,38))
        self.assertTrue(self.check({"M01":"M01 no explicit link"}))
        self.assertTrue(self.check({"M02":"M02 F003"}))

    def test_missing_photo_and_changed_photo(self):
        self.valid()
        rows=self.read("photo-index.csv",scan.PHOTO_FIELDS)
        self.write("photo-index.csv",scan.PHOTO_FIELDS,rows[:-1])
        self.assertTrue(any("inventory" in e for e in self.check()))
        self.write("photo-index.csv",scan.PHOTO_FIELDS,rows)
        Image.new("RGB",(120,90),"black").save(self.photos/"synthetic-00.png")
        self.assertTrue(any("hash changed" in e for e in self.check()))

    def test_surface_omission_and_unmapped_feature(self):
        self.valid()
        rows=self.read("surface-ledger.csv",scan.DISC_SURFACE_FIELDS)
        self.write("surface-ledger.csv",scan.DISC_SURFACE_FIELDS,rows[:-1])
        self.assertTrue(any("interface classes" in e for e in self.check()))
        self.write("surface-ledger.csv",scan.DISC_SURFACE_FIELDS,rows)
        fs=self.read("findings.csv",scan.FINDING_FIELDS)
        fs[2]["Surface IDs"]=""
        self.write("findings.csv",scan.FINDING_FIELDS,fs)
        self.assertTrue(any("not assessed" in e for e in self.check()))

    def test_finding_value_confidence_and_backlog(self):
        self.valid()
        fs=self.read("findings.csv",scan.FINDING_FIELDS)
        # A tiny feature on a potential high-risk interface must not be dropped
        # merely because the physical purpose is still unverified.
        fs[2].update({"Status":"candidate","Priority":"high","Confidence":"low",
                      "Report Rows":"",
                      "Mechanism":"unverified surface interaction",
                      "Benefit":"potential reliability risk control",
                      "Trade-off":"unknown cost until manufacturing is checked",
                      "Verification":"inspect matching surface and test cyclic contact",
                      "Reason":"价值维度：可靠性、制造；影响链：局部接触形状可能改变受载界面和热循环磨损；处置：优先补证；复核：热管理/制造（待核验）"})
        self.write("findings.csv",scan.FINDING_FIELDS,fs)
        self.assertEqual(self.check({}),[])
        issues,stats=scan.validate_discovery(self.disc,self.photos,{})
        self.assertEqual(issues,[])
        self.assertEqual(stats["candidate_records"],1)
        self.assertEqual(stats["high_pending_count"],1)
        self.assertEqual(stats["high_pending_ids"],["F003"])
        self.assertEqual(stats["triage_counts"]["优先补证"],1)
        self.assertEqual(stats["value_axis_counts"]["可靠性"],1)
        self.assertTrue(stats["limitations"])
        # Do not require the agent to assert an unsupported four-table insight.
        fs[2]["Report Rows"]="M01"
        self.write("findings.csv",scan.FINDING_FIELDS,fs)
        self.assertTrue(any("cannot claim formal report row" in e for e in self.check({"M01":"M01 F003 candidate"})))
        fs[2]["Report Rows"]=""
        fs[2]["Reason"]="价值维度：可靠性；影响链：局部接触可能改变载荷分布；处置：保留观察"
        self.write("findings.csv",scan.FINDING_FIELDS,fs)
        self.assertTrue(any("high priority cannot be deferred" in e for e in self.check()))
        fs[2]["Priority"]="normal"
        self.write("findings.csv",scan.FINDING_FIELDS,fs)
        self.assertEqual(self.check(),[])

    def test_triage_reason_contract(self):
        self.valid()
        fs=self.read("findings.csv",scan.FINDING_FIELDS)
        for reason,phrase in (
            ("","missing or repeated 价值维度"),
            ("价值维度：未知；影响链：局部接触可能改变压紧力分布；处置：入表","invalid engineering value axes"),
            ("价值维度：可靠性；影响链：未知；处置：入表","Impact Chain"),
            ("价值维度：可靠性；影响链：局部接触可能改变压紧力分布；处置：自动评分","invalid triage action"),
            ("价值维度：可靠性；影响链：局部接触可能改变压紧力分布；处置：入表；价值维度：制造","missing or repeated 价值维度"),
        ):
            fs[2]["Reason"]=reason
            self.write("findings.csv",scan.FINDING_FIELDS,fs)
            self.assertTrue(any(phrase in x for x in self.check()),reason)
        fs[2]["Reason"]="价值维度：可靠性；影响链：局部接触可能改变压紧力分布；处置：入表"
        fs[2]["Report Rows"]=""
        self.write("findings.csv",scan.FINDING_FIELDS,fs)
        self.assertTrue(any("triage=入表 requires mapped report row" in x for x in self.check()))

    def test_pending_original_photo_blocks_complete_discovery(self):
        self.valid()
        photos=self.read("photo-index.csv",scan.PHOTO_FIELDS)
        saved = [r["Reason"] for r in photos]
        photos[1]["Reason"]="DETAIL-PENDING: verify flange interface on original photo"
        self.write("photo-index.csv",scan.PHOTO_FIELDS,photos)
        self.assertTrue(any("unresolved DETAIL-PENDING" in x for x in self.check()))
        photos[1]["Reason"]=""
        photos[0]["Reason"]="DETAIL-PENDING: marker not cleared despite detail status"
        self.write("photo-index.csv",scan.PHOTO_FIELDS,photos)
        self.assertTrue(any("unresolved DETAIL-PENDING" in x for x in self.check()))
        photos[0]["Reason"],photos[1]["Reason"]=saved[:2]
        self.write("photo-index.csv",scan.PHOTO_FIELDS,photos)
        self.assertEqual(self.check(),[])

    def test_ordinary_high_confidence_finding_may_be_normal_priority(self):
        self.valid()
        fs=self.read("findings.csv",scan.FINDING_FIELDS)
        fs[2]["Priority"]="normal"
        fs[2]["Confidence"]="high"
        fs[2]["Report Rows"]=""
        fs[2]["Reason"]="价值维度：成本；影响链：普通装饰凸筋对可测试的工序成本影响较小；处置：保留观察"
        self.write("findings.csv",scan.FINDING_FIELDS,fs)
        self.assertEqual(self.check(),[])
        fs[2]["Reason"]="价值维度：成本；影响链：普通装饰凸筋对可测试的工序成本影响较小；处置：入表"
        self.write("findings.csv",scan.FINDING_FIELDS,fs)
        self.assertTrue(any("requires mapped report row" in x for x in self.check()))

    def test_full_frame_crop_is_not_visual_review(self):
        self.valid()
        rows=self.read("photo-index.csv",scan.PHOTO_FIELDS)
        w,h=rows[0]["Width"],rows[0]["Height"]
        ss=self.read("surface-ledger.csv",scan.DISC_SURFACE_FIELDS)
        self.assertEqual(self.check(),[])
        ss[7]["裁切框_原生像素"]=f"0,0,{w},{h}"
        self.write("surface-ledger.csv",scan.DISC_SURFACE_FIELDS,ss)
        self.assertTrue(any("full-frame crop" in x for x in self.check()))
        ss[7]["判读结论"]="无特征"
        ss[7]["特征形态"]=ss[7]["功能假设"]=ss[7]["区分依据_缺什么"]=""
        self.write("surface-ledger.csv",scan.DISC_SURFACE_FIELDS,ss)
        self.assertFalse(any("full-frame crop" in x for x in self.check()))

    def test_repeated_overview_reason_is_rejected(self):
        from unittest import mock
        self.valid(signed=False)
        rows=self.read("photo-index.csv",scan.PHOTO_FIELDS)
        for i,r in enumerate(rows):
            if r["Status"]=="overview-reviewed":
                r["Reason"]=f"overview of the part {i}, nothing notable"
        self.write("photo-index.csv",scan.PHOTO_FIELDS,rows)
        with mock.patch.object(scan,"OVERVIEW_PAGE_SIZE",5):
            self.assertTrue(any("templated Reason" in x for x in self.check()))
            for i,r in enumerate(rows):
                if r["Status"]=="overview-reviewed":
                    r["Reason"]=f"photo {i} shows a different face: {'abcdefghijklmnop'[i]}-side"
            self.write("photo-index.csv",scan.PHOTO_FIELDS,rows)
            self.assertFalse(any("templated Reason" in x for x in self.check()))

    def test_skill_commit_recorded_in_discovery_json(self):
        import json
        self.valid()
        meta_path=self.disc/"discovery.json"
        meta=json.loads(meta_path.read_text(encoding="utf-8"))
        self.assertIn("skill_commit",meta)
        def put(**kw):
            m=dict(meta); m.pop("skill_commit",None); m.update(kw)
            meta_path.write_text(json.dumps(m),encoding="utf-8")
        put()
        self.assertTrue(any("no skill_commit" in x for x in self.check()))
        put(skill_commit="not-a-sha")
        self.assertTrue(any("40-hex" in x for x in self.check()))
        put(skill_commit="a"*40)
        self.assertTrue(any("receipt" in x or "visual evidence" in x for x in self.check()))
        put(skill_commit=None)
        issues,stats=scan.validate_discovery(self.disc,self.photos,None)
        self.assertTrue(issues)
        self.assertTrue(any("Skill commit not recorded" in x for x in stats["limitations"]))

    def test_workbook_final_gate(self):
        self.valid()
        wb=Workbook(); ws=wb.active;ws.title="0-Scope"
        ws.append(["Product ID: SYN"]);ws.append(["Scope ID: fixture"]);ws.append(["Finding Discovery: COMPLETED; 13 indexed, 13 detail reviews"])
        for name,rid in [("A-Mech","M01 F003"),("B-Material","MAT01"),("C-Cost","C01")]:
            ws.append([rid.split()[0]+" 检索：synthetic fixture; test only; no real source"])
            insight="Validate stiffness at specified load."
            if rid=="C01": insight+="；成本口径：定性；缺口：fixture rate and alternative cost"
            wb.create_sheet(name).append([rid,"separate rib｜指标：stiffness；本品：fixture；基准：unknown；边界：route only；可比性：不可比｜〔模型先验，未核验〕","本品：potential","本品：trade-off",insight])
        wb.create_sheet("D-Process").append(["D01","fixture","seat","前置：无；依据：fixture geometry","check","misalignment；检查：gauge","〔工程推断：synthetic〕"])
        wb.create_sheet("E-Conclusion").append(["主要来自模型先验，未经核验"])
        p=self.root/"bench.xlsx";wb.save(p)
        cmd=[sys.executable,str(SCRIPTS/"benchmark_basis_check.py"),str(p),"--engineering-contract","--finding-contract","--discovery",str(self.disc),"--photo-root",str(self.photos),"--json"]
        r=fixture.cli(self,cmd)
        self.assertEqual(r.returncode,0,r.stdout+r.stderr)
        ledger=next((self.root/"records").iterdir())
        ledger.rename(self.root/"offline")
        r=fixture.cli(self,cmd)
        self.assertNotEqual(r.returncode,0)
        self.assertIn("Vision gate blocked",r.stdout)
        (self.root/"offline").rename(ledger)
        ws["A3"]="Finding Discovery: COMPLETED; 13 indexed, 1 detail review"
        wb.save(p)
        r=fixture.cli(self,cmd)
        self.assertNotEqual(r.returncode,0)
        self.assertIn("exact coverage",r.stdout)
        ws["A3"]="Finding Discovery: COMPLETED; 13 indexed, 13 detail reviews"
        ws["A2"]="Scope ID: different";wb.save(p);wb.close()
        r=fixture.cli(self,cmd)
        self.assertNotEqual(r.returncode,0)
        self.assertIn("scope_id mismatch",r.stdout)
        r=subprocess.run(cmd[:5],capture_output=True,text=True,encoding="utf-8")
        self.assertNotEqual(r.returncode,0)

    def test_high_priority_backlog_disclosed_in_scope(self):
        self.valid()
        fs=self.read("findings.csv",scan.FINDING_FIELDS)
        fs[2].update({
            "Status":"candidate","Priority":"high","Confidence":"low",
            "Report Rows":"","Mechanism":"unverified geometry-to-load link",
            "Verification":"reinspect contact and test loading",
            "Reason":"价值维度：可靠性、制造；影响链：局部形貌可能改变受力接触以及装配顺序；处置：优先补证；复核：机械/制造待验证"
        })
        self.write("findings.csv",scan.FINDING_FIELDS,fs)
        wb=Workbook();ws=wb.active;ws.title="0-Scope"
        ws.append(["Product ID: SYN"]);ws.append(["Scope ID: fixture"])
        ws.append(["Finding Discovery: LIMITED; 13 indexed, 13 detail reviews; synthetic candidate unverified"])
        for name,rid in [("A-Mech","M01"),("B-Material","MAT01"),("C-Cost","C01")]:
            ws.append([rid+" 检索：synthetic fixture; test only; baseline not verified"])
            insight="Review engineering applicability."
            if rid=="C01":insight+="；成本口径：定性；缺口：test fixture lacks alternative cost"
            wb.create_sheet(name).append([rid+" synthetic", "alternative fixture｜指标：load；本品：synthetic；基准：unknown；边界：unknown；可比性：不可比｜〔模型先验，未核验〕", "本品：candidate benefit", "本品：possible extra cost", insight])
        wb.create_sheet("D-Process").append(["D01","fixture","locate","前置：无；依据：synthetic drawing","depth check","misalignment；检查：gauge","〔工程推断〕"])
        wb.create_sheet("E-Conclusion").append(["主要来自模型先验，未经核验"])
        path=self.root/"pending.xlsx";wb.save(path)
        cmd=[sys.executable,str(SCRIPTS/"benchmark_basis_check.py"),str(path),
             "--engineering-contract","--finding-contract","--discovery",str(self.disc),
             "--photo-root",str(self.photos),"--json"]
        r=fixture.cli(self,cmd)
        self.assertNotEqual(r.returncode,0)
        self.assertIn("Finding Backlog",r.stdout)
        ws.append(["Finding Backlog: high-pending=1; next: reinspect the contact face"])
        wb.save(path)
        r=fixture.cli(self,cmd)
        self.assertEqual(r.returncode,0,r.stdout+r.stderr)
        ws["A4"]="Finding Backlog: high-pending=2; next: mismatched count"
        wb.save(path)
        r=fixture.cli(self,cmd)
        self.assertNotEqual(r.returncode,0)
        self.assertIn("Finding Backlog: high-pending=1",r.stdout)
        wb.close()

    def test_signed_export_then_reject_stale_link(self):
        import tempfile
        from unittest.mock import patch
        sys.path.insert(0,str(ROOT/"tools"))
        import export_report
        self.valid()
        with tempfile.TemporaryDirectory(dir=ROOT/"reports") as out:
            path=Path(out)/"verified.xlsx"
            md=self.root/"fixture.md"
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
            md.write_text(source,encoding="utf-8")
            cmd=["export_report.py",str(md),"--xlsx",str(path),"--alias-names","--overwrite",
                 "--discovery",str(self.disc),"--photo-root",str(self.photos),"--active-skill",str(SCRIPTS.parent/"SKILL.md")]
            checks=[]
            def isolated(call):
                checks.append(Path(call[1]).name)
                if checks[-1]=="verify_skill_version.py":
                    return 0 # Offline test only. Live-version logic tested against a temporary git remote.
                r=fixture.cli(self,call)
                if r.returncode:
                    print(r.stdout,r.stderr)
                return r.returncode
            with patch.object(sys,"argv",cmd),patch.object(subprocess,"call",isolated):
                self.assertEqual(export_report.main(),0)
                self.assertEqual(checks,["verify_skill_version.py","surface_scan.py","benchmark_basis_check.py"])
                original=path.read_bytes()
                md.write_text(source.replace("M01 F003","M01 F003 F999"),encoding="utf-8")
                with self.assertRaisesRegex(SystemExit,"Workbook gate blocked"):
                    export_report.main()
                self.assertEqual(original,path.read_bytes())
                self.assertEqual((Path(out)/md.name).read_text(encoding="utf8"),source)

    def test_no_photo_path(self):
        directory=self.root/"without-photos"
        self.assertEqual(scan.main(["index","--no-photo","--reason","synthetic BOM only","--out-dir",str(directory)]),0)
        self.assertTrue(scan.validate_discovery(directory)[0])
        paths=scan._csv_read(directory/"paths.csv",scan.PATH_FIELDS)
        for r in paths:r.update({"Status":"not-applicable","Missing or validation":"not assessable in synthetic BOM"})
        scan._csv_write(directory/"paths.csv",scan.PATH_FIELDS,paths)
        findings=scan._csv_read(directory/"findings.csv",scan.FINDING_FIELDS)
        for r in findings:r.update({"Status":"not-applicable","Reason":"no relevant evidence in synthetic BOM"})
        scan._csv_write(directory/"findings.csv",scan.FINDING_FIELDS,findings)
        issues,stats=scan.validate_discovery(directory)
        self.assertEqual(issues,[])
        self.assertIn("No photo evidence",stats["limitations"])

if __name__=="__main__":
    unittest.main()
