"""Run only on the independent engineer's machine; never put signing keys in the agent environment."""
import argparse
import base64
import hashlib
import json
from pathlib import Path
from getpass import getpass
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("key", type=Path)
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--init", action="store_true")
    group.add_argument("--approve", type=Path, help="approval.json with reviewed files alongside")
    args = parser.parse_args()
    password = getpass("Offline key password: ").encode()
    if args.init:
        if not password or password != getpass("Repeat password: ").encode():
            raise ValueError("Password mismatch")
        key = Ed25519PrivateKey.generate()
        with args.key.open("xb") as f:
            f.write(key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                      serialization.BestAvailableEncryption(password)))
        with args.key.with_name("engineer.pub").open("xb") as f:
            f.write(base64.b64encode(key.public_key().public_bytes_raw()))
        return
    request = json.loads(args.approve.read_text(encoding="utf8"))
    for name, expected in request["files"].items():
        path = args.approve.parent/name
        if path.resolve().parent != args.approve.parent.resolve() or hashlib.sha256(path.read_bytes()).hexdigest() != expected:
            raise ValueError("Changed or unsafe artifact: " + name)
    print(request["identity"], request["vision"], request["tier"], list(request["files"]))
    if input("Checked original evidence, Excel values, findings and every PowerPoint page? Type APPROVE: ") != "APPROVE":
        raise SystemExit(2)
    key = serialization.load_pem_private_key(args.key.read_bytes(), password)
    payload = json.dumps(request, sort_keys=True, ensure_ascii=False, allow_nan=False, separators=(",", ":")).encode()
    with args.approve.with_suffix(".sig").open("xb") as f:
        f.write(base64.b64encode(key.sign(b"EVBenchmark/engineering-release/v1\0"+payload)))


if __name__ == "__main__":
    main()
