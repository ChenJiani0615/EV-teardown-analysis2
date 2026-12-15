"""Offline visual review queue. Only a trusted runner can attest to model input.
No network, API credentials, private key or model invocation in this process.
"""
import argparse
import base64
import hashlib
import json
import os
from pathlib import Path
import re
import secrets
import sys
import tempfile

# Provision outside the workspace. Never load a key from the discovery folder,
# a CLI flag or an agent-controlled environment variable.
TRUST = Path("C:/ProgramData/EVBenchmark/runner.pub" if os.name == "nt"
             else "/etc/ev-benchmark/runner.pub")
DOMAIN = b"ev-benchmark/vision/1\x00"
FAILURES = {"VISION_UNAVAILABLE", "VISION_INTERRUPTED", "VISION_UNVERIFIED"}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def encode(obj):
    return json.dumps(obj, sort_keys=True, ensure_ascii=False,
                      allow_nan=False, separators=(",", ":")).encode("utf-8")


def sha(data):
    return hashlib.sha256(data).hexdigest()


def atomic(path, data):
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as f:
        tmp = Path(f.name)
        try:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        except Exception:
            f.close()
            tmp.unlink(missing_ok=True)
            raise
    try:
        os.replace(tmp, path)
    finally:
        tmp.unlink(missing_ok=True)


def challenge(directory):
    """One synthetic six-cell colour task per run. No answer file."""
    from PIL import Image, ImageDraw
    im = Image.new("RGB", (480, 80), "white")
    draw = ImageDraw.Draw(im)
    for i in range(6):
        draw.rectangle((80*i+8, 8, 80*i+71, 71),
                       fill=secrets.choice(["#ff0000", "#00ff00", "#0000ff"]))
    im.save(directory / "vision-test.png")


def answer(path):
    from PIL import Image
    colors = {(255, 0, 0): "R", (0, 255, 0): "G", (0, 0, 255): "B"}
    with Image.open(path) as im:
        require(im.size == (480, 80), "invalid challenge dimensions")
        return "".join(colors[im.getpixel((80*i+40, 40))] for i in range(6))


def trust_key():
    require(TRUST.is_file(), "VISION_UNVERIFIED: independent runner public key missing")
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
    return Ed25519PublicKey.from_public_bytes(base64.b64decode(TRUST.read_bytes().strip(), validate=True))


def verify(key, item):
    from cryptography.exceptions import InvalidSignature
    require(isinstance(item, dict) and isinstance(item.get("event"), dict), "invalid receipt")
    event = item["event"]
    try:
        key.verify(base64.b64decode(item["signature"], validate=True), DOMAIN + encode(event))
    except InvalidSignature as exc:
        raise ValueError("untrusted visual receipt") from exc
    return event


def inventory(directory, root, *, native=False, full=True):
    import surface_scan as scan
    meta = json.loads((directory / "discovery.json").read_text(encoding="utf-8"))
    require(meta["schema"] == "finding-discovery/v1", "invalid schema")
    require(not meta["no_photo"], "no-photo mode cannot claim visual coverage")
    # Native trials can read legacy ledgers without migrating or editing them.
    if native and "run_id" not in meta:
        meta["run_id"] = sha(encode(meta))[:32]
    require(re.fullmatch("[0-9a-f]{32}", meta.get("run_id", "")),
            "legacy discovery: use migrate once, preserve ledgers")
    rows = scan._csv_read(directory / "photo-index.csv", scan.PHOTO_FIELDS)
    files = scan._photo_files(root)
    require(files and len(files) == len(rows), "inventory count changed")
    for i, (row, path) in enumerate(zip(rows, files), 1):
        require(row["Photo ID"] == f"P{i:04d}" and row["Path"] == path.relative_to(root).as_posix()
                and ((native and not full) or row["SHA256"] == scan._digest(path)), "inventory changed: " + str(i))
    raw = [[r[k] for k in scan.PHOTO_FIELDS[:5]] for r in rows]
    binding = sha(encode([meta["run_id"], meta["product_id"], meta["scope_id"],
                          meta["skill_commit"], raw]))
    return rows, binding


def targets(directory, rows):
    import surface_scan as scan
    surfaces = scan._csv_read(directory / "surface-ledger.csv", scan.DISC_SURFACE_FIELDS)
    photos = {r["Photo ID"]: r for r in rows}
    crops = {}
    for s in surfaces:
        if s["判读结论"] not in ("有特征", "无法判定"):
            continue
        pid = s["Photo ID"]
        r = photos[pid]
        w, h = int(r["Width"]), int(r["Height"])
        box = scan._box(s["裁切框_原生像素"], w, h)
        require(box != (0, 0, w, h), "full-frame ROI")
        crops[pid + "-" + "-".join(map(str, box))] = (r, box)
    return crops


def check_roi(root, path, row, box):
    from PIL import Image
    with Image.open(root / row["Path"]) as src, Image.open(path) as roi:
        expected = src.crop(box).convert("RGBA")
        require(roi.size == expected.size and roi.convert("RGBA").tobytes() == expected.tobytes(),
                "ROI does not match original: " + path.name)


def valid_observation(text):
    return isinstance(text, str) and text.strip() and not re.search(
        r"previously shown|vscode-chat-response-resource:|^\s*\w+://", text, re.I)


def visual_assets(directory, root, rows):
    """Both modes use the same page, original, native ROI and path rules."""
    from PIL import Image
    test = directory / "vision-test.png"
    pages = {f"overview-{i//12+1:03d}": directory / f"overview-{i//12+1:03d}.jpg"
             for i in range(0, len(rows), 12)}
    originals = {r["Photo ID"]: root / r["Path"] for r in rows if r["Width"] and r["Height"]}
    for r in rows:
        if r["Photo ID"] not in originals:
            require(r["Status"] == "unreadable" and r["Reason"], "missing dimensions")
            try:
                with Image.open(root / r["Path"]) as im:
                    im.load()
            except (OSError, ValueError, Image.DecompressionBombError):
                continue
            raise ValueError("readable original omitted: " + r["Photo ID"])
    require(originals, "no readable originals")
    crops = targets(directory, rows)
    assets = {"preflight": test, **pages, **originals,
              **{k: directory / "crops" / (k + ".png") for k in crops}}
    for k, path in assets.items():
        base = root if k in originals else directory
        require(path.resolve().is_relative_to(base.resolve()), "asset path escaped: " + k)
    return pages, originals, crops, assets


def replay(directory, root, limit=5, *, finalize=False, restart=False, retry=None):
    """Reconstruct progress from a contiguous signed journal, never from reviewed flags."""
    import surface_scan as scan
    from PIL import Image
    rows, binding = inventory(directory, root)
    pages, originals, crops, assets = visual_assets(directory, root, rows)
    test = assets["preflight"]
    log = TRUST.parent / "records" / binding
    entries = sorted(log.glob("*.json"))
    key = trust_key() if entries or finalize else None
    completed, requests, responses = {}, set(), set()
    previous = binding
    session = None
    status = "VISION_UNVERIFIED"
    failures = {}
    for i, path in enumerate(entries, 1):
        require(path.name == f"{i:06d}.json", "receipt gap or duplicate")
        ev = verify(key, json.loads(path.read_text(encoding="utf-8")))
        require(ev["previous"] == previous and ev["run"] == binding, "receipt chain/run mismatch")
        previous = sha(encode(ev))
        for field in ("target", "session", "model", "request_id", "timestamp", "status"):
            require(isinstance(ev[field], str) and ev[field].strip(), "missing " + field)
        target = ev["target"]
        require(ev["request_id"] not in requests, "reused request")
        requests.add(ev["request_id"])
        is_test = target == "preflight"
        require(is_test or session == (ev["session"], ev["model"]), "preflight required")
        if ev["status"] in FAILURES:
            require(ev.get("error"), "missing failure reason")
            status, session = ev["status"], None
            failures[target] = failures.get(target, 0) + 1
            continue
        require(ev["status"] == "ok" and ev["input_type"] == "image", "no actual image input")
        require(isinstance(ev["response_id"], str) and ev["response_id"].strip()
                and ev["response_id"] not in responses, "missing or reused response")
        responses.add(ev["response_id"])
        observation = ev["observation"]
        require(valid_observation(observation), "placeholder response")
        # Old ROI receipts remain in the journal after a surface is corrected.
        if target not in assets and re.fullmatch(r"P\d{4,}(-\d+){4}", target):
            continue
        asset = assets[target]
        require(ev["image_sha256"] == scan._digest(asset), "image input mismatch: " + target)
        with Image.open(asset) as im:
            require(ev["size"] == list(im.size), "wrong input resolution: " + target)
        failures.pop(target, None)
        if is_test:
            require(observation == answer(test), "visual challenge failed")
            session = (ev["session"], ev["model"])
            status = "VISION_VERIFIED"
            continue
        require(target not in completed, "duplicate success: " + target)
        if target in originals:
            require(pages.keys() <= completed.keys(), "original before overview")
        if target in crops:
            require(target.split("-")[0] in completed, "crop before original")
            check_roi(root, asset, *crops[target])
        completed[target] = observation

    pending_pages = [k for k in pages if k not in completed]
    pending = [k for k in originals if k not in completed]
    roi = [k for k in crops if k not in completed]
    phase, queue = ("PREFLIGHT", ["preflight"]) if not session else (
        ("OVERVIEW", pending_pages[:1]) if pending_pages else
        ("ORIGINAL", pending) if pending else ("ROI", roi) if roi else ("REVIEW", []))
    if restart:
        phase, queue = "PREFLIGHT", ["preflight"]
    if phase in ("ORIGINAL", "ROI"):
        queue.sort(key=lambda k: failures.get(k, 0))
    if finalize and phase == "REVIEW":
        observations = [completed[k].strip().casefold() for k in originals]
        require(len(set(observations)) == len(observations), "duplicate original observations: review required")
    todo = []
    if retry and retry in queue and failures.get(retry, 0) >= 2:
        queue = [retry]
    for k in queue[:limit]:
        if failures.get(k, 0) >= 2 and k != retry and not restart:
            if not todo:
                phase = "PAUSED"
            break
        asset = assets[k]
        todo.append({"target": k, "path": str(asset), "attempts_failed": failures.get(k, 0),
                     "ready": asset.is_file(), "sha256": scan._digest(asset) if asset.is_file() else None})
    state = dict(phase=phase, last_failure_counts=failures, session=session, status=status, run=binding, previous=previous,
                 next_sequence=len(entries)+1, next_batch=todo, total=len(rows),
                 pending_pages=len(pending_pages), pending_originals=len(pending),
                 pending_roi=len(roi), unreadable=len(rows)-len(originals),
                 runner_configured=TRUST.is_file())
    if finalize:
        require(phase == "REVIEW", f"visual evidence incomplete: {status} {phase}")
        for row in rows:
            k = row["Photo ID"]
            if k in originals:
                require(row["Status"] == "detail-reviewed" and row["Reason"] == completed[k],
                        k + ": missing detail review or signed observation mismatch")
    return state, completed


def main(argv=None):
    import surface_scan as scan
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("action", choices=["migrate", "next-batch", "sync", "review-check", "record"])
    ap.add_argument("--mode", choices=["trusted", "native"], default="trusted")
    ap.add_argument("--session")
    ap.add_argument("--model")
    ap.add_argument("--target")
    ap.add_argument("--input", choices=["pixels", "uri", "empty", "error", "no-tool"])
    ap.add_argument("--tool-ref", default="")
    ap.add_argument("--observation", default="")
    ap.add_argument("--discovery", type=Path, required=True)
    ap.add_argument("--photo-root", type=Path, required=True)
    ap.add_argument("--limit", type=int, choices=range(1, 11), default=5)
    ap.add_argument("--restart-session", action="store_true", help="request a new preflight")
    ap.add_argument("--retry", help="explicitly retry a paused ID after intervention")
    args = ap.parse_args(argv)
    if args.mode == "native":
        import native_review
        return native_review.main(args)
    if args.action == "record":
        ap.error("self-reported records are native-only")
    d, root = args.discovery.resolve(), args.photo_root.resolve()
    try:
        if args.action == "migrate":
            path = d / "discovery.json"
            meta = json.loads(path.read_text(encoding="utf-8"))
            require(meta["schema"] == "finding-discovery/v1" and not meta["no_photo"]
                    and "run_id" not in meta and not (d / "receipts").exists(),
                    "not a legacy photo ledger")
            meta["run_id"] = secrets.token_hex(16)
            challenge(d)
            atomic(path, encode(meta))
        state, done = replay(d, root, args.limit, finalize=args.action == "review-check",
                             restart=args.restart_session, retry=args.retry)
        if args.action == "sync":
            path = d / "photo-index.csv"
            rows = scan._csv_read(path, scan.PHOTO_FIELDS)
            for r in rows:
                k = r["Photo ID"]
                if k in done and "DETAIL-PENDING" not in r["Reason"].upper():
                    r.update(Status="detail-reviewed", Reason=done[k])
            scan._csv_write(path, scan.PHOTO_FIELDS, rows)
        print(json.dumps(state, ensure_ascii=False, indent=2))
        return 0 if state["status"] == "VISION_VERIFIED" and state["phase"] != "PAUSED" else 2
    except (OSError, ValueError, KeyError, TypeError, ImportError) as exc:
        print(json.dumps({"status": "VISION_UNVERIFIED", "error": str(exc)}, ensure_ascii=False))
        return 2


if __name__ == "__main__":
    sys.exit(main())
