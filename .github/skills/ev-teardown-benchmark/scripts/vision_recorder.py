"""Trusted-side adapter for an approved model transport. No signing CLI.

Install separately under runner control. Never import from a writable agent
checkout in the signing service. Transport, key and journal are host-owned.
"""
import base64
from datetime import datetime, timezone
from io import BytesIO
import os
from pathlib import Path
from PIL import Image
import secrets

import vision_review as review


def record(key, state, target, session, model, invoke):
    """Invoke the host transport for ONE queued image and record its receipt.

    invoke(bytes, prompt) must submit those exact encoded bytes as image content,
    return (provider_request_id, provider_response_id, actual_text), and raise
    on missing image acknowledgement. No chat history or agent-provided text.
    """
    asset = next(a for a in state["next_batch"] if a["target"] == target)
    if target != "preflight":
        review.require(tuple(state["session"] or ()) == (session, model), "restart session first")
    run = state["run"]
    review.require(len(run) == 64 and all(c in "0123456789abcdef" for c in run), "bad run")
    log = review.TRUST.parent / "records" / run
    log.mkdir(parents=True, exist_ok=True)
    path = log / f"{int(state['next_sequence']):06d}.json"
    review.require(not path.exists(), "stale queue, refresh before invocation")
    data = Path(asset["path"]).read_bytes()
    review.require(review.sha(data) == asset["sha256"], "image changed")
    with Image.open(BytesIO(data)) as im:
        size = list(im.size)
        im.load()
    challenge = target == "preflight"
    prompt = ("Return only six letters from left to right, red=R green=G blue=B."
              if challenge else
              "Describe visible evidence and location only. Identify views by printed ID "
              "on a contact sheet. Report uncertainty. Do not infer purpose.")
    ev = dict(run=run, previous=state["previous"], target=target, session=session,
              model=model, image_sha256=review.sha(data), size=size,
              timestamp=datetime.now(timezone.utc).isoformat(), request_id=secrets.token_hex(16))
    try:
        req, res, text = invoke(data, prompt)
        review.require(all(isinstance(x, str) and x.strip() for x in (req, res, text)),
                       "missing image acknowledgement")
        text = text.strip()
        review.require(review.valid_observation(text), "placeholder")
        if challenge:
            review.require(text == review.answer(BytesIO(data)), "challenge failed")
        ev.update(status="ok", input_type="image", request_id=req,
                  response_id=res, observation=text)
    except Exception as exc:
        ev.update(status="VISION_UNAVAILABLE" if isinstance(exc, PermissionError)
                  else "VISION_INTERRUPTED" if isinstance(exc, (TimeoutError, ConnectionError))
                  else "VISION_UNVERIFIED", error=type(exc).__name__)
    signature = key.sign(review.DOMAIN + review.encode(ev))
    blob = review.encode(dict(event=ev, signature=base64.b64encode(signature).decode("ascii")))
    # Single writer. Publish without replacing a competing receipt.
    tmp = log / (secrets.token_hex(16) + ".pending")
    try:
        review.atomic(tmp, blob)
        os.link(tmp, path)
    finally:
        tmp.unlink(missing_ok=True)
    return ev


def run_batch(key, directory, root, session, model, invoke, limit=5, retry=None):
    """Host entry point. Use host-approved roots and a fresh session ID on resume."""
    review.require(1 <= limit <= 10, "batch size must be 1..10")
    review.require(key.public_key().public_bytes_raw() == review.trust_key().public_bytes_raw(),
                   "wrong recorder key")
    state, completed = review.replay(directory, root, limit, retry=retry)
    if state["session"] and tuple(state["session"]) != (session, model):
        state, _ = review.replay(directory, root, limit, restart=True)
    events = []
    for asset in state["next_batch"]:
        if not asset["ready"]:
            break
        path = Path(asset["path"])
        base = root if state["phase"] == "ORIGINAL" else directory
        review.require(path.resolve().is_relative_to(base.resolve()), "unapproved path")
        def checked_invoke(data, prompt):
            request_id, response_id, observation = invoke(data, prompt)
            if state["phase"] == "ORIGINAL":
                review.require(all(observation.strip().casefold() != prev.casefold()
                                   for k, prev in completed.items() if k.startswith("P") and "-" not in k),
                               "repeated original description")
            return request_id, response_id, observation
        ev = record(key, state, asset["target"], session, model, checked_invoke)
        events.append(ev)
        if ev["status"] != "ok":
            break
        completed[ev["target"]] = ev["observation"]
        state["next_sequence"] += 1
        state["previous"] = review.sha(review.encode(ev))
    return events
