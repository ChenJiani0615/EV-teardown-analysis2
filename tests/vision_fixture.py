"""Synthetic transport and temporary trust root. Never installs a production key."""
import base64
from io import BytesIO
import secrets
from unittest import mock
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
import vision_review as vr
from vision_recorder import record


def setup(test):
    key = Ed25519PrivateKey.generate()
    pin = test.root/"runner.pub"
    pin.write_bytes(base64.b64encode(key.public_key().public_bytes_raw()))
    patch = mock.patch.object(vr,"TRUST",pin)
    patch.start()
    test.addCleanup(patch.stop)
    test.key = key


def send(test, handler=None, **kwargs):
    state, _ = vr.replay(test.disc,test.photos,**kwargs)
    k = state["next_batch"][0]["target"]
    def fake(data, prompt):
        answer = vr.answer(BytesIO(data)) if k == "preflight" else "synthetic view " + k
        return secrets.token_hex(12), secrets.token_hex(12), answer
    return record(test.key,state,k,"mock-session","mock-model",handler or fake)


def finish(test):
    for _ in range(25):
        state, _ = vr.replay(test.disc,test.photos)
        if state["phase"] == "REVIEW":
            break
        send(test)
    test.assertEqual(state["phase"],"REVIEW")
    test.assertEqual(vr.main(["sync","--discovery",str(test.disc),"--photo-root",str(test.photos)]),0)


def cli(test,cmd):
    import subprocess
    loader = ("import sys,runpy,pathlib;sys.argv=sys.argv[1:];"
              "sys.path.insert(0,str(pathlib.Path(sys.argv[0]).parent));import vision_review;"
              f"vision_review.TRUST=pathlib.Path({str(test.root/'runner.pub')!r});"
              "runpy.run_path(sys.argv[0],run_name='__main__')")
    return subprocess.run([cmd[0],"-c",loader,*cmd[1:]],capture_output=True,text=True,encoding="utf-8")
