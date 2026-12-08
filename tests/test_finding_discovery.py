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

class DiscoveryTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name)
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

    def valid(self):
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
        fs[2].update({"Status":"finding","Priority":"high","Confidence":"medium","Record IDs":"POS-1","Observation":"raised rib","Interface":"support face","Photo IDs":"P0001","Surface IDs":ss[7]["Surface ID"],"Path IDs":"H003","Evidence":"synthetic crop","Problem":"deflection","Mechanism":"candidate section stiffness","Alternative":"manufacturing feature","Benefit":"potential stiffness","Trade-off":"extra material","Verification":"load test","Report Rows":"M01","Reason":""})
        self.write("findings.csv",scan.FINDING_FIELDS,fs)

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

    def test_workbook_final_gate(self):
        self.valid()
        wb=Workbook(); ws=wb.active;ws.title="0-Scope"
        ws.append(["Product ID: SYN"]);ws.append(["Scope ID: fixture"]);ws.append(["Finding Discovery: COMPLETED; 13 indexed, 1 detail review"])
        for name,rid in [("A-Mech","M01 F003"),("B-Material","MAT01"),("C-Cost","C01")]:
            ws.append([rid.split()[0]+" 检索：synthetic fixture; test only; no real source"])
            insight="Validate stiffness at specified load."
            if rid=="C01": insight+="；成本口径：定性；缺口：fixture rate and alternative cost"
            wb.create_sheet(name).append([rid,"separate rib｜指标：stiffness；本品：fixture；基准：unknown；边界：route only；可比性：不可比｜〔模型先验，未核验〕","本品：potential","本品：trade-off",insight])
        wb.create_sheet("D-Process").append(["D01","fixture","seat","前置：无；依据：fixture geometry","check","misalignment；检查：gauge","〔工程推断：synthetic〕"])
        wb.create_sheet("E-Conclusion").append(["主要来自模型先验，未经核验"])
        p=self.root/"bench.xlsx";wb.save(p)
        cmd=[sys.executable,str(SCRIPTS/"benchmark_basis_check.py"),str(p),"--engineering-contract","--finding-contract","--discovery",str(self.disc),"--photo-root",str(self.photos),"--json"]
        r=subprocess.run(cmd,capture_output=True,text=True,encoding="utf-8")
        self.assertEqual(r.returncode,0,r.stdout+r.stderr)
        ws["A2"]="Scope ID: different";wb.save(p);wb.close()
        r=subprocess.run(cmd,capture_output=True,text=True,encoding="utf-8")
        self.assertNotEqual(r.returncode,0)
        self.assertIn("scope_id mismatch",r.stdout)
        r=subprocess.run(cmd[:5],capture_output=True,text=True,encoding="utf-8")
        self.assertNotEqual(r.returncode,0)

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
