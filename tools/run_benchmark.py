"""Local eight-section delivery. No model/API access or automatic approval."""
import argparse
from contextlib import contextmanager
import base64
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile

TOOLS = Path(__file__).resolve().parent
ROOT = TOOLS.parent
SCRIPTS = ROOT / ".github/skills/ev-teardown-benchmark/scripts"
sys.path.insert(0, str(SCRIPTS))
import verify_skill_version as version
import native_review
import surface_scan as scan
import vision_review as vr
import excel_delivery
import office_preview
import export_report
import extract_presentation_data as source
import delivery_plan
import engineering_review
import v3_deck
import build_presentation
import validate_presentation
from report_paths import REPORTS

TRIAL = "fix/benchmark-v3"
DOMAIN = b"EVBenchmark/engineering-release/v1\0"


def load(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def save(path, value):
    vr.atomic(path, json.dumps(value, ensure_ascii=False, indent=2).encode())


def evidence(d, native, photos):
    paths = [d / f for f in ("discovery.json", "photo-index.csv", "surface-ledger.csv",
                              "paths.csv", "findings.csv")]
    paths += [d / "native-review/progress.json"] if native else []
    hashes = {str(f.relative_to(d)): source.digest(f) for f in paths}
    if not native:
        run_id = load(d/"discovery.json")["run_id"]
        vr.require(re.fullmatch("[0-9a-f]{32}", run_id), "Invalid run ID")
        hashes["chain"] = vr.replay(d, photos, finalize=True)[0]["previous"]
    return hashes


def visual(cfg, d, photos):
    if cfg["mode"] == "trusted":
        state, _ = vr.replay(d, photos, limit=3)
        return state if state["phase"] != "REVIEW" else None
    vr.require(cfg["mode"] == "native", "Expected native or trusted")
    state = native_review.step(argparse.Namespace(action="next-batch", discovery=d, photo_root=photos,
        session=cfg["session"], model=cfg["model"], restart_session=False, retry=None, limit=3))
    return state if state["phase"] != "AUXILIARY_ONLY" else None


def native_checks(d, photos, book):
    # Process check only. Never sync an agent claim into a real ledger or receipt.
    from benchmark_basis_check import discovery_report_context
    from openpyxl import load_workbook
    wb = load_workbook(book, read_only=True, data_only=True)
    try:
        identity, report, duplicates, scope = discovery_report_context(wb)
    finally:
        wb.close()
    vr.require(not duplicates and "VISION_UNVERIFIED" in scope and
               re.search(r"Finding Discovery\s*[:：]\s*LIMITED\b", scope, re.I)
               and not re.search(r"VISION_VERIFIED|Finding Discovery\s*[:：]\s*COMPLETE", scope, re.I),
               "Native 0-Scope requires Finding Discovery: LIMITED; VISION_UNVERIFIED and unique IDs")
    observations = {e["target"]: e["observation"] for e in load(d/"native-review/progress.json")["events"]
                    if e["phase"] == "ORIGINAL" and e["result"] == "observed"}
    rows = scan._csv_read(d/"photo-index.csv", scan.PHOTO_FIELDS)
    for r in rows:
        if r["Width"] and r["Height"]:
            r.update(Status="detail-reviewed", Reason=observations[r["Photo ID"]])
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        for f in ("discovery.json", "paths.csv", "surface-ledger.csv", "findings.csv"):
            shutil.copyfile(d/f, tmp/f)
        scan._csv_write(tmp/"photo-index.csv", scan.PHOTO_FIELDS, rows)
        issues, stats = scan._validate_ledgers(tmp, photos, report, identity)
    vr.require(not issues, " | ".join(issues[:15]))
    pending = stats.get("high_pending_count", 0)
    if pending:
        vr.require(re.search(rf"Finding Backlog\s*[:：]\s*high-pending\s*=\s*{pending}\s*[;；]\s*(next|下一步|补证)\s*[:：]\s*\S", scope, re.I),
                   "Missing high-pending count and verification step")


def approve(request, signature):
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
    pub = vr.TRUST.with_name("engineer.pub")
    key = Ed25519PublicKey.from_public_bytes(base64.b64decode(pub.read_bytes().strip(), validate=True))
    key.verify(base64.b64decode(signature.read_bytes().strip(), validate=True), DOMAIN + vr.encode(request))


def publish(folder, request, signature):
    approve(request, signature)
    dest = REPORTS / request["tier"] / source.canonical_hash(request)
    vr.require(dest.parent.resolve().parent == REPORTS.resolve() and not dest.exists(), "Unsafe or existing bundle")
    dest.parent.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dest.parent) as tmp:
        stage = Path(tmp)/"bundle"
        stage.mkdir()
        for name, sha in request["files"].items():
            shutil.copyfile(folder/name, stage/name)
            vr.require(source.digest(stage/name) == sha, "Changed before publication: " + name)
        save(stage/"approval.json", request)
        shutil.copyfile(signature, stage/"approval.sig")
        approve(request, stage/"approval.sig")
        stage.rename(dest)
    return str(dest)


def cost_book(cfg, folder, release):
    out = folder/"Should-Cost.xlsx"
    if cfg.get("cost"):
        original = Path(cfg["cost"]).resolve()
        vr.require(original != out.resolve() and original.suffix.lower() == ".xlsx", "Use separate cost source")
        if not release:
            shutil.copyfile(original, out)
    elif not release:
        cmd = [sys.executable, TOOLS/"build_should_cost_workbook_v1x.py", "--strict-m5",
               "--bom", cfg["bom"], "--product", cfg["display_name"], "--out", out, "--overwrite",
               "--product-id", cfg["product_id"], "--scope-id", cfg["scope_id"]]
        for name in ("prices", "attrs", "parameters", "opps", "catalog"):
            if cfg.get(name):
                cmd.extend(["--"+name, cfg[name]])
        subprocess.run(cmd, check=True)
    if not release and cfg.get("rebuild", os.name == "nt"):
        excel_delivery.rebuild(out)
    excel_delivery.check(out)
    return out


@contextmanager
def brand(colors):
    # Accept only approved literal colors. Never import customer slides or hidden OOXML.
    allowed = {"teal", "deep", "dark", "cover", "cover_card", "blue", "purple", "green"}
    vr.require(set(colors) <= allowed and all(re.fullmatch("[0-9A-Fa-f]{6}", c) for c in colors.values()),
               "Unsupported brand palette")
    palette = build_presentation.P
    original = palette.copy()
    try:
        palette.update(colors)
        yield
    finally:
        palette.update(original)


def run(cfg, folder, revision, trial, signature=None):
    d, photos = (Path(cfg[k]).resolve() for k in ("discovery", "photos"))
    native = cfg["mode"] == "native"
    if not (d/"discovery.json").is_file():
        return dict(stage="INDEX_REQUIRED", note="Check existing path before indexing. Never reindex on resume.")
    queue = visual(cfg, d, photos)
    if queue:
        return dict(stage="VISION_UNVERIFIED", queue=queue)
    if not signature and not (cfg.get("cost") or cfg.get("bom")):
        return dict(stage="COST_INPUT_REQUIRED")
    vr.require(bool(cfg.get("cost")) != bool(cfg.get("bom")), "Choose cost OR bom")
    def snapshot():
        return dict(config=source.canonical_hash(cfg), revision=revision, discovery=evidence(d, native, photos),
                    inputs={k:source.digest(cfg[k]) for k in
                            ("markdown", "cost", "bom", "attrs", "prices", "parameters", "opps", "catalog", "ref_sample")
                            if cfg.get(k)})
    if not signature and (not cfg.get("markdown") or not Path(cfg["markdown"]).is_file()):
        cost_book(cfg, folder, False)
        return dict(stage="FOUR_TABLE_MARKDOWN_REQUIRED", vision="VISION_UNVERIFIED" if native else "CHECK_ON_EXPORT")
    inputs = snapshot()
    c = cost_book(cfg, folder, signature)
    b = folder/"Benchmark.xlsx"
    if not signature:
        md = Path(cfg["markdown"]).read_text(encoding="utf-8-sig")
        export_report.write_xlsx(export_report.parse_blocks(md), b, alias_names=True)
    excel_delivery.check(b)
    cmd = [sys.executable, SCRIPTS/"benchmark_basis_check.py", b, "--engineering-contract", "--should-cost", c]
    if native:
        native_checks(d, photos, b)
        cmd.append("--analysis-contract")
    else:
        cmd.extend(["--finding-contract", "--discovery", d, "--photo-root", photos])
    if cfg.get("ref_sample"):
        cmd.extend(["--ref-sample", cfg["ref_sample"]])
    subprocess.run(cmd, check=True)
    display = cfg["display_name"] + (" [VISION_UNVERIFIED]" if native else "")
    data = source.extract(b, c, display_name=display, images=cfg.get("images"))
    mapping = delivery_plan.crosswalk(scan._csv_read(d/"findings.csv", scan.FINDING_FIELDS),
                                      source.strict_book(c), cfg.get("record_map", {}))
    model = engineering_review.template(data, source.strict_book(c), d, mapping)
    audit = folder/"engineering.json"
    if not signature and (not audit.exists() or load(audit).get("binding") != model["binding"]):
        target = folder/"engineering.next.json" if audit.exists() else audit
        save(target, model)
        return dict(stage="ENGINEERING_INPUT_REQUIRED", path=str(target))
    engineering_review.validate(load(audit), model, cfg.get("record_map", {}))
    inputs["engineering"] = source.digest(audit)
    # Rebuilt zip timestamps may differ. Bind edits to source content, not zip timestamps.
    token = source.canonical_hash([inputs, mapping, data["tables"], data["cost"], data["images"]])
    vehicle = cfg.get("vehicle", {})
    if not all(vehicle.get(k) for k in ("model","year","market","trim")):
        return dict(stage="VEHICLE_RESEARCH_REQUIRED", fields=["model","year","market","trim"])
    brief = folder/"brief.json"
    if not signature:
        save(folder/"data.json", data)
        save(folder/"finding-map.json", mapping)
        if not brief.exists() or load(brief).get("snapshot") != token:
            target = folder/"brief.next.json" if brief.exists() else brief
            save(target, dict(snapshot=token, language="en", v3=v3_deck.blank(data,vehicle),
                              system_summary=dict(text="", row_ids=[]), highlights={}, edits={}))
            return dict(stage="REVIEW_BRIEF", path=str(target))
    notes = load(brief)
    vr.require(notes["snapshot"] == token, "Stale brief")
    plan = delivery_plan.compose(data, {k:x for k,x in notes.items() if k!="v3"}, mapping)
    ppt = folder/"Benchmark.pptx"
    with brand(cfg.get("palette", {})):
        if not signature:
            save(folder/"plan.json", plan)

        for name, expected in (("plan", plan), ("data", data), ("finding-map", mapping)):
            vr.require(load(folder/(name+".json")) == expected, "Stale " + name)
        quality = v3_deck.deliver(b,c,data,plan,notes,vehicle,ppt,signature)
    save(folder/"quality.json", quality)
    vr.require(not quality["errors"], "Review quality.json")
    vr.require(dict(snapshot(), engineering=source.digest(audit)) == inputs, "Sources changed during review")
    tier = "EngineeringReview" if native or trial else "Trusted"
    files = [audit, b, c, ppt, ppt.with_suffix(".manifest.json"), brief, folder/"finding-map.json",
             folder/"plan.json", folder/"data.json", folder/"quality.json"]
    if cfg.get("palette"):
        if not signature:
            save(folder/"palette.json", cfg["palette"])
        vr.require(load(folder/"palette.json") == cfg["palette"], "Stale palette")
        files.append(folder/"palette.json")
    if cfg.get("render_pages"):
        count = quality["counts"]["slides"]
        if not signature:
            office_preview.render(ppt, count)
        files.extend(folder/f"page-{i:04d}.png" for i in range(1, count+1))
    request = dict(tier=tier, vision="VISION_UNVERIFIED" if native else "VISION_VERIFIED",
                   identity=data["identity"], inputs=inputs, files={p.name:source.digest(p) for p in files})
    if not signature:
        save(folder/"approval.json", request)
        return dict(stage="ENGINEER_REVIEW_REQUIRED", proposed_tier=tier, archived=False, vision=request["vision"])
    vr.require(request == load(folder/"approval.json"), "Prepare again: approval snapshot changed")
    if tier == "Trusted":
        vr.require(all(x["status"]=="provided" for x in data["images"].values()),"Missing V3 artwork")
        vr.require(data["cost"]["status"] == "complete", "Incomplete cost")
    return dict(stage=tier, archived=True, vision=request["vision"], bundle=publish(folder, request, signature))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("config", type=Path)
    parser.add_argument("--active-skill", type=Path, required=True)
    parser.add_argument("--delivery-trial", action="store_true")
    parser.add_argument("--signature", type=Path)
    args = parser.parse_args()
    result = version.check(ROOT, args.active_skill, branch=TRIAL if args.delivery_trial else version.BRANCH)
    vr.require(result["status"] == "VERIFIED_LATEST", str(result))
    cfg = load(args.config)
    vr.require(re.fullmatch("[A-Za-z0-9_-]{1,64}", cfg["task"]), "Invalid task name")
    folder = REPORTS/"_drafts"/cfg["task"]
    vr.require(folder.resolve() == REPORTS.resolve()/"_drafts"/cfg["task"], "Unsafe task folder")
    folder.mkdir(parents=True, exist_ok=True)
    vr.require(not any(p.is_symlink() for p in folder.iterdir()), "Unsafe task file")
    marker = folder/"Validation-Report.json"
    vr.require(marker.exists() or not any(folder.iterdir()), "Use a new task ID for a nonempty directory")
    save(marker, dict(stage="RUNNING"))
    try:
        status = run(cfg, folder, result["remote_commit"], args.delivery_trial, args.signature)
    except Exception as exc:
        status = dict(stage="BLOCKED", error=type(exc).__name__+": "+str(exc))
    save(folder/"Validation-Report.json", status)
    print(json.dumps(status, ensure_ascii=False))
    return 0 if status["stage"] in ("EngineeringReview", "Trusted") else 2


if __name__ == "__main__":
    sys.exit(main())
