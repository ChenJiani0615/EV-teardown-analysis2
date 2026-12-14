"""Synthetic integration tests. No real model calls or production trust files."""
from pathlib import Path
import io
import json
import subprocess
import sys
import tempfile
import unittest
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / ".github/skills/ev-teardown-benchmark/scripts"
sys.path.insert(0, str(SCRIPTS))
import surface_scan as scan
import vision_review as vr
import vision_fixture as fx
import vision_recorder as host


class VisionTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.photos = self.root / "photos"
        self.photos.mkdir()
        self.disc = self.root / "discovery"
        fx.setup(self)

    def index(self, count=3):
        for i in range(count):
            Image.new("RGB", (100+i,80), "white").save(self.photos/f"{i:03}.png")
        scan.main(["index","--photos",str(self.photos),"--out-dir",str(self.disc),
                   "--product-id","SYN","--scope-id","only"])

    def replay(self, **kw):
        return vr.replay(self.disc,self.photos,**kw)[0]

    def test_115_self_claims_or_ten_receipts_never_count_as_full(self):
        self.index(115)
        path = self.disc/"photo-index.csv"
        rows = scan._csv_read(path,scan.PHOTO_FIELDS)
        for r in rows:
            r.update({"Record IDs":"A","View":"front","Status":"detail-reviewed","Reason":"claimed"})
        scan._csv_write(path,scan.PHOTO_FIELDS,rows)
        self.assertEqual(self.replay()["phase"],"PREFLIGHT")
        with self.assertRaisesRegex(ValueError,"incomplete"):
            self.replay(finalize=True)
        for _ in range(11):
            fx.send(self)
        self.assertEqual(self.replay()["phase"],"ORIGINAL")
        def synthetic(data,prompt):
            width = str(Image.open(io.BytesIO(data)).width)
            return width, width, "width "+width
        events = host.run_batch(self.key,self.disc,self.photos,"mock-session","mock-model",synthetic,10)
        self.assertEqual(len(events),10)
        self.assertEqual(self.replay()["pending_originals"],105)
        issues,_=scan.validate_discovery(self.disc,self.photos)
        self.assertTrue(any("visual evidence incomplete" in e for e in issues))

    def test_uri_failure_restart_and_resume(self):
        self.index()
        fx.send(self)
        fx.send(self)
        fx.send(self)
        fx.send(self, lambda *_: ("a","b","[Image was previously shown to you.]"))
        state=self.replay()
        self.assertEqual(state["phase"],"PREFLIGHT")
        self.assertEqual(state["pending_originals"],2)
        fx.send(self)
        self.assertEqual(self.replay()["next_batch"][0]["target"],"P0003")
        fx.finish(self)
        self.assertEqual(self.replay(finalize=True)["pending_originals"],0)
        fx.send(self,restart=True)
        self.assertEqual(self.replay(finalize=True)["phase"],"REVIEW")

    def test_bad_preflight_timeout_and_retry_cap(self):
        self.index()
        self.assertEqual(fx.send(self,lambda *_: ("req","res","XXXXXX"))["status"],"VISION_UNVERIFIED")
        def timeout(*_):
            raise TimeoutError()
        fx.send(self,timeout)
        self.assertEqual(self.replay()["status"],"VISION_INTERRUPTED")
        self.assertEqual(self.replay()["phase"],"PAUSED")
        fx.send(self,retry="preflight")
        self.assertEqual(self.replay()["phase"],"OVERVIEW")

    def test_repeated_response_stops_batch_without_losing_first_photo(self):
        self.index()
        fx.send(self)
        fx.send(self)
        def repeat(data, prompt):
            ident=str(len(data))
            return ident, ident, "one repeated answer"
        events=host.run_batch(self.key,self.disc,self.photos,"mock-session","mock-model",repeat)
        self.assertEqual([e["status"] for e in events],["ok","VISION_UNVERIFIED"])
        self.assertEqual(self.replay()["pending_originals"],2)

    def test_no_trusted_runner_or_permission(self):
        self.index()
        vr.TRUST.unlink()
        with self.assertRaisesRegex(ValueError,"public key missing"):
            self.replay(finalize=True)
        def denied(*_):
            raise PermissionError()
        self.assertEqual(fx.send(self,denied)["status"],"VISION_UNAVAILABLE")

    def test_tampered_receipt_and_csv(self):
        self.index()
        fx.finish(self)
        state=self.replay(finalize=True)
        path=self.disc/"photo-index.csv"
        rows=scan._csv_read(path,scan.PHOTO_FIELDS)
        rows[0]["Reason"]="invented"
        scan._csv_write(path,scan.PHOTO_FIELDS,rows)
        with self.assertRaisesRegex(ValueError,"mismatch"):
            self.replay(finalize=True)
        log=self.root/"records"/state["run"]/"000003.json"
        receipt=json.loads(log.read_bytes())
        receipt["event"]["observation"]="invented"
        log.write_bytes(vr.encode(receipt))
        with self.assertRaisesRegex(ValueError,"untrusted"):
            self.replay()

    def test_legacy_preserves_rows(self):
        self.index()
        path=self.disc/"discovery.json"
        meta=json.loads(path.read_bytes())
        meta.pop("run_id")
        path.write_bytes(vr.encode(meta))
        before=(self.disc/"photo-index.csv").read_bytes()
        with self.assertRaisesRegex(ValueError,"legacy"):
            self.replay()
        self.assertEqual(vr.main(["migrate","--discovery",str(self.disc),"--photo-root",str(self.photos)]),2)
        self.assertEqual(before,(self.disc/"photo-index.csv").read_bytes())
        self.assertEqual(self.replay()["pending_originals"],3)

    def test_ungated_export_rejected_without_overwriting(self):
        with tempfile.TemporaryDirectory(dir=ROOT/"reports") as t:
            dest=Path(t)/"existing.xlsx"
            dest.write_bytes(b"unchanged")
            md=Path(t)/"test.md"
            md.write_text("## Test\n\nhello",encoding="utf8")
            result=subprocess.run([sys.executable,str(ROOT/"tools/export_report.py"),str(md),
                                   "--append-to",str(dest)],capture_output=True)
            self.assertNotEqual(result.returncode,0)
            self.assertIn(b"Formal export requires",result.stderr)
            self.assertEqual(dest.read_bytes(),b"unchanged")


if __name__ == "__main__":
    unittest.main()
