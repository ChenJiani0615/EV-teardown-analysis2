"""Local synthetic control-flow tests only. Simulated observations are not model calls."""
import contextlib
import io
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / ".github/skills/ev-teardown-benchmark/scripts"
sys.path.insert(0, str(SCRIPTS))
import surface_scan as scan
import verify_skill_version as version
import vision_review as vr


class NativeTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.photos = self.root / "photos"
        self.photos.mkdir()
        self.d = self.root / "discovery"
        self.model, self.session = "mock", "one"
        patch = mock.patch.object(vr, "TRUST", self.root/"not-installed.pub")
        patch.start()
        self.addCleanup(patch.stop)

    def index(self, n=3, duplicate=False):
        for i in range(n):
            Image.new("RGB", (60,40), (0 if duplicate else i,10,30)).save(self.photos/f"{i:03d}.png")
        self.assertEqual(scan.main(["index","--photos",str(self.photos),"--out-dir",str(self.d),
                                    "--product-id","SYN","--scope-id","test"]),0)
        self.common = ["--discovery",str(self.d),"--photo-root",str(self.photos)]

    def call(self, action="next-batch", *args, code=0):
        with contextlib.redirect_stdout(io.StringIO()) as out:
            rc = vr.main([action,"--mode","native","--session",self.session,
                          "--model",self.model,*self.common,*args])
        data = json.loads(out.getvalue())
        self.assertEqual(rc,code,data)
        self.assertFalse(data["formal_accepted"])
        self.assertEqual(data["status"],"VISION_UNVERIFIED")
        return data

    def record(self, k, text="", kind="pixels", code=0):
        return self.call("record","--target",k,"--input",kind,"--observation",text,code=code)

    def pilot(self, *args):
        first = self.call("next-batch",*args)
        self.assertEqual(first["phase"],"PREFLIGHT")
        # Simulated response in memory; no nonce/answer file. Only tests state transitions.
        return self.record("preflight",vr.answer(Path(first["next_batch"][0]["path"])))

    def test_114_resume_legacy_and_forged_flags(self):
        self.index(114)
        meta = self.d/"discovery.json"
        value = json.loads(meta.read_bytes())
        value.pop("run_id")
        meta.write_bytes(vr.encode(value))
        path = self.d/"photo-index.csv"
        rows = scan._csv_read(path,scan.PHOTO_FIELDS)
        for row in rows:
            row.update(Status="detail-reviewed",Reason="already done")
        scan._csv_write(path,scan.PHOTO_FIELDS,rows)
        before = {f:f.read_bytes() for f in self.d.iterdir() if f.is_file()}
        state = self.pilot()
        self.assertEqual(state["pending_originals"],114)
        for i in range(1,11):
            state = self.record(f"overview-{i:03d}",f"mock page {i}")
        seen = []
        while state["pending_originals"]:
            batch = state["next_batch"]
            self.assertTrue(1 <= len(batch) <= 5)
            for item in batch:
                k = item["target"]
                seen.append(k)
                state = self.record(k,"test observation "+str(len(seen)))
            if len(seen)==10:
                self.session="two"
                state = self.pilot()
                self.assertEqual(state["pending_originals"],104)
            if len(seen)==15:
                self.model="other"
                state = self.pilot()
                self.assertEqual(state["next_batch"][0]["target"],"P0016")
        self.assertEqual(len(set(seen)),114)
        self.assertEqual(state["phase"],"AUXILIARY_ONLY")
        self.call("review-check",code=2)
        self.assertTrue(all(path.read_bytes()==raw for path,raw in before.items()))

    def test_placeholder_retry_interrupt_and_resume(self):
        self.index()
        self.pilot()
        self.record("overview-001","three tiles")
        a = self.record("P0001","vscode-chat-response-resource://123",code=2)
        self.assertEqual(len(a["next_batch"]),1)
        b = self.record("P0002","Image was previously shown to you",code=2)
        self.assertEqual((b["phase"],b["pending_originals"]),("PAUSED",3))
        self.assertEqual(self.call(code=2)["phase"],"PAUSED")
        self.session="new"
        self.pilot()
        self.record("P0003","mock view")
        self.record("P0001","",code=2)
        state = self.record("P0002","",kind="uri",code=2)
        self.assertEqual(set(state["paused_ids"]),{"P0001","P0002"})
        self.pilot("--restart-session","--retry","P0001")
        self.assertEqual(self.call()["next_batch"][0]["target"],"P0001")

    def test_missing_tool_and_bad_probe(self):
        self.index()
        self.call()
        self.assertEqual(self.record("preflight",kind="no-tool",code=2)["phase"],"PAUSED")
        self.assertEqual(self.call("next-batch","--restart-session")["phase"],"PREFLIGHT")
        self.record("preflight","NOTVALID",code=2)
        self.assertEqual(self.call()["pending_originals"],3)
        self.call("sync",code=2)

    def test_duplicate_content_and_hash(self):
        self.index(2,duplicate=True)
        self.pilot()
        state = self.record("overview-001","two tiles")
        self.assertEqual(state["duplicate_content_ids"],["P0001","P0002"])
        self.record("P0001","P0001 blue face")
        self.assertEqual(self.record("P0002","P0002 Blue face.",code=2)["pending_originals"],1)
        Image.new("RGB",(60,40),"red").save(self.photos/"001.png")
        self.assertEqual(self.call(code=2)["phase"],"BLOCKED")

    def test_native_claim_and_local_journal_cannot_authorize(self):
        self.index(1)
        self.pilot()
        self.record("overview-001","one photo")
        state = self.record("P0001","Invented claim, no call occurred")
        self.assertEqual(state["phase"],"AUXILIARY_ONLY")
        progress=Path(state["journal"])
        progress.write_text('{"status":"VISION_VERIFIED","formal_accepted":true}')
        self.assertTrue(any("Vision gate blocked" in e for e in scan.validate_discovery(self.d,self.photos)[0]))
        with self.assertRaisesRegex(ValueError,"public key missing"):
            vr.replay(self.d,self.photos,finalize=True)
        self.assertEqual(vr.main(["review-check",*self.common]),2)
        self.assertEqual(vr.main(["next-batch",*self.common]),2)

    def test_roi_sequence_and_crop_integrity(self):
        self.index(1)
        self.pilot()
        self.record("overview-001","one photo")
        path = self.d/"surface-ledger.csv"
        rows = scan._csv_read(path,scan.DISC_SURFACE_FIELDS)
        rows[0].update({"Photo ID":"P0001","判读结论":"有特征","裁切框_原生像素":"1,2,20,20"})
        scan._csv_write(path,scan.DISC_SURFACE_FIELDS,rows)
        k="P0001-1-2-20-20"
        self.record(k,"too early",code=2)
        self.assertFalse(self.record("P0001","mock original")["next_batch"][0]["ready"])
        scan.main(["crop",*self.common,"--photo-id","P0001","--box","1,2,20,20"])
        self.assertEqual(self.record(k,"mock region")["phase"],"AUXILIARY_ONLY")
        Image.new("RGB",(19,18),"red").save(self.d/"crops"/(k+".png"))
        self.call(code=2)

    def test_existing_formal_export_blocks_even_after_native_queue_finishes(self):
        self.index(1)
        self.pilot()
        self.record("overview-001","tile")
        self.record("P0001","a plausible claim")
        sys.path.insert(0, str(ROOT/"tools"))
        import export_report
        with tempfile.TemporaryDirectory(dir=ROOT/"reports") as out:
            src = self.root/"test.md"
            src.write_text("## Sample\n\nSynthetic", encoding="utf8")
            target = Path(out)/"result.xlsx"
            calls = []
            def run(cmd):
                calls.append(Path(cmd[1]).name)
                if calls[-1] == "verify_skill_version.py":
                    return 0  # Isolate the next gate from network/version checks.
                r = subprocess.run(cmd, capture_output=True)
                self.assertIn(b"Vision gate blocked", r.stdout)
                return r.returncode
            cmd = ["export_report.py", str(src), "--xlsx", str(target),
                   "--active-skill", str(SCRIPTS.parent/"SKILL.md"), *self.common]
            with mock.patch.object(sys,"argv",cmd), mock.patch.object(subprocess,"call",run):
                with self.assertRaisesRegex(SystemExit,"Pre-export gate blocked"):
                    export_report.main()
            self.assertEqual(calls,["verify_skill_version.py","surface_scan.py"])
            self.assertFalse(target.exists())
            self.assertFalse((target.parent/src.name).exists())

    def test_trial_version_is_separate(self):
        for flag,branch,status in [([], "dev/benchmark-html","VERIFIED_LATEST"),
                                   (["--native-trial"],"fix/native-vision-review","VERIFIED_NATIVE_TRIAL")]:
            with mock.patch.object(version,"check",return_value={"status":"VERIFIED_LATEST"}) as check:
                with contextlib.redirect_stdout(io.StringIO()) as out:
                    rc=version.main(["--repo-root",".","--active-skill","SKILL.md","--json",*flag])
                self.assertEqual(rc,0)
                self.assertEqual(json.loads(out.getvalue())["status"],status)
                self.assertEqual(check.call_args.kwargs["branch"],branch)


if __name__=="__main__":
    unittest.main()
