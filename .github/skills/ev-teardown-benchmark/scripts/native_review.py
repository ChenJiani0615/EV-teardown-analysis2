"""Agent-assisted view_image queue. Never a source of formal receipts."""
import json
import re
import secrets
from collections import Counter
from datetime import datetime, timezone

import surface_scan as scan
import vision_review as vr


def check_text(text):
    return (vr.valid_observation(text)
            and not re.search(r"(?i)image URI|://|\bplaceholder\b|<image>|占位符|未收到图像|无像素", text))


def normalized(text):
    return re.sub(r"[\W_]+", "", re.sub(r"\bP\d{4,}\b", "", text, flags=re.I)).casefold()


def step(a):
    vr.require(a.action in ("next-batch", "record", "review-check"),
               "native mode cannot sync or migrate formal ledgers")
    vr.require(a.session and a.model, "provide --session and --model")
    vr.require(1 <= a.limit <= 5, "native batch limit is 1..5")
    d, root = a.discovery.resolve(), a.photo_root.resolve()
    folder = d / "native-review"
    vr.require(not folder.is_symlink() and folder.resolve().is_relative_to(d), "unsafe native path")
    path = folder / "progress.json"
    vr.require(not path.is_symlink(), "unsafe journal path")
    state = json.loads(path.read_text(encoding="utf8")) if path.exists() else {}
    vr.require(isinstance(state, dict) and (not path.exists() or state.get("binding")),
               "invalid native journal; preserve it for inspection")
    session = [a.session, a.model]
    start = a.restart_session or session != state.get("session")
    if a.retry:
        vr.require(start and a.action == "next-batch", "manual retry requires new session after intervention")
    if start:
        vr.require(a.action == "next-batch", "start or resume with next-batch; new probe required")
    rows, binding = vr.inventory(d, root, native=True, full=start or a.action != "record")
    vr.require(not state or binding == state["binding"], "inventory identity changed; preserve journal")
    pages, originals, crops, assets = vr.visual_assets(d, root, rows)
    indexed = {r["Photo ID"]: r["SHA256"] for r in rows}
    folder.mkdir(exist_ok=True)
    if start:
        if not state:
            state = dict(binding=binding, events=[], evidence="AGENT_SELF_REPORT")
        state.update(session=session, epoch=secrets.token_hex(12), probe_ok=False)
        probe_dir = folder / state["epoch"]
        probe_dir.mkdir()
        vr.challenge(probe_dir)
    vr.require(re.fullmatch("[0-9a-f]{24}", state["epoch"]), "invalid probe identifier")
    assets["preflight"] = folder / state["epoch"] / "vision-test.png"
    vr.require(assets["preflight"].resolve().is_relative_to(folder), "invalid probe path")
    done, failed, descriptions = {}, Counter(), {}
    streak = 0
    for e in state["events"]:
        k = e["target"]
        if k == "preflight" and e["epoch"] != state["epoch"]:
            continue
        if e["result"] == "manual-retry":
            failed.pop(k, None)
            continue
        if e["epoch"] == state["epoch"]:
            streak = 0 if e["result"] == "observed" else streak + 1
            if e["reported_input"] == "no-tool":
                streak = 2
        if e["result"] == "observed":
            done[k] = e["image_sha256"]
            descriptions.setdefault(e["phase"], set()).add(normalized(e["observation"]))
        elif e["result"] == "failed":
            failed[k] += 1

    if a.retry:
        vr.require(failed[a.retry] >= 2 and a.retry in assets, "retry requires a paused target")
        state["events"].append(dict(epoch=state["epoch"], target=a.retry, result="manual-retry",
                                    timestamp=datetime.now(timezone.utc).isoformat()))
        failed.pop(a.retry)

    def digest(k):
        asset = assets[k]
        value = scan._digest(asset)
        if k in originals:
            vr.require(value == indexed[k], "original changed: " + k)
        if k in crops:
            vr.check_roi(root, asset, *crops[k])
        return value

    def queue():
        if streak >= 2:
            return "PAUSED", []
        for phase, group in (("PREFLIGHT", ["preflight"]), ("OVERVIEW", pages),
                             ("ORIGINAL", originals), ("ROI", crops)):
            if phase == "PREFLIGHT" and state["probe_ok"]:
                continue
            remaining = [k for k in group if k not in done]
            if not remaining:
                continue
            todo = [k for k in remaining if failed[k] < 2]
            todo.sort(key=lambda k: failed[k])
            if not todo:
                return "PAUSED", []
            return phase, todo[:1 if streak or phase != "ORIGINAL" or failed[todo[0]] else a.limit]
        return "AUXILIARY_ONLY", []

    phase, batch = queue()
    result = reason = None
    if a.action == "record":
        k = a.target
        vr.require(k in batch and a.input, "target not queued or missing --input")
        text = a.observation.strip()
        hash_value = digest(k)
        ok = a.input == "pixels" and check_text(text)
        reason = "missing_image_or_placeholder"
        if ok and phase == "PREFLIGHT":
            ok = text.upper() == vr.answer(assets[k])
            state["probe_ok"] = ok
            reason = "probe_mismatch"
        elif ok:
            value = normalized(text)
            ok = bool(value) and value not in descriptions.get(phase, set())
            reason = "empty_or_repeated_observation"
        result = "observed" if ok else "failed"
        state["events"].append(dict(
            timestamp=datetime.now(timezone.utc).isoformat(), epoch=state["epoch"],
            session=a.session, model=a.model, target=k, phase=phase,
            tool="view_image" if a.input != "no-tool" else None,
            tool_ref=a.tool_ref, reported_input=a.input, independent_input_confirmation=False,
            image_sha256=hash_value, observation=text if phase != "PREFLIGHT" and ok else "",
            result=result, failure=None if ok else reason))
        if ok:
            done[k] = hash_value
            streak = 0
        else:
            failed[k] += 1
            streak = 2 if a.input == "no-tool" else streak + 1
        vr.atomic(path, vr.encode(state))
        phase, batch = queue()
    elif start:
        vr.atomic(path, vr.encode(state))
    if phase == "AUXILIARY_ONLY" and a.action == "record":
        vr.inventory(d, root, native=True)
    if phase == "AUXILIARY_ONLY" or a.action != "record":
        for k in done.keys() & assets.keys():
            if k not in originals:
                vr.require(digest(k) == done[k], "reviewed asset changed: " + k)
    todo = []
    for k in batch:
        asset = assets[k]
        ready = asset.is_file()
        todo.append(dict(target=k, path=str(asset), ready=ready,
                         sha256=digest(k) if ready else None, prior_failures=failed[k]))
    duplicates = Counter(indexed.values())
    return dict(phase=phase, result=result, failure=reason if result == "failed" else None,
                next_batch=todo, journal=str(path),
                indexed=len(rows), pending_originals=len(originals.keys()-done.keys()),
                pending_pages=len(pages.keys()-done.keys()), pending_roi=len(crops.keys()-done.keys()),
                unreadable=len(rows)-len(originals),
                duplicate_content_ids=[k for k,h in indexed.items() if duplicates[h] > 1],
                paused_ids=[k for k,n in failed.items() if n >= 2 and k not in done and k in assets])


def main(args):
    output = dict(mode="native", status="VISION_UNVERIFIED", evidence="AGENT_SELF_REPORT",
                  formal_accepted=False)
    try:
        output.update(step(args))
    except (OSError, ValueError, KeyError, TypeError, ImportError) as exc:
        output.update(phase="BLOCKED", error=str(exc))
    print(json.dumps(output, ensure_ascii=True, indent=2))
    # Zero acknowledges a queue operation only. No unsigned review-check can pass.
    return 2 if (args.action == "review-check" or output.get("result") == "failed"
                 or output["phase"] in ("PAUSED", "BLOCKED")) else 0
