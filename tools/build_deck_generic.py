"""Generic deck builder - one JSON data file drives every slide of the reference deck.

The reference layout (data/referance/Volvo_EX90_Rear_Inverter_Benchmark_&_Should-Cost_Analysis.pptx)
keeps its geometry. Only the *content* changes, and every piece of content comes from a JSON
data file (see samples/deck-demo.json for the schema). Nothing about any specific vehicle lives
in this module: no car name, no year, no part number, no cost figure.

JSON schema
-----------
identity : dict          car / year / trim / part / assy_pn / bench_ver (may be overridden by CLI)
vehicle  : dict          platform / body / dims / wheelbase / battery / charge (may be overridden)
numbers  : dict[str, number|str]   every raw data point of the analysis
derived  : dict[str, expr]         computed from numbers + identity (eval'd in dependency order)
slides   : dict[page, {"ops": [...]}]
    ops (executed in order on the slide):
      {"op":"text",   "shape":i, "text":"..."}           replace paragraph 0 text
      {"op":"runs",   "shape":i, "runs":["a","b"]}       replace existing runs one-by-one
      {"op":"set_par","shape":i, "idx":k, "text":"..."}  replace paragraph k
      {"op":"set_font","shape":i, "pt":n}                set font size on every run
      {"op":"resize", "shape":i, "x|y|w|h": expr}        numeric expr eval'd against the env
      {"op":"table",  "shape":i, "row_h":f, "rows":[[...]], "frame":{"shape":j,"pad":p}}
      {"op":"d_grid", "cards":[{title,desc,ctrl,badge,stat}, ...]}
      {"op":"m_cards","cards":[{theme,title,subtitle,ex90_label,ex90_desc,
                                bench_label,bench_desc,insight}, ...]}
      {"op":"explode_photo": true}                        (slide 5 photo slot)
    Template syntax in any text:  {{NAME}} or {{NAME:fmt}} (fmt = Python format spec,
    e.g. :,.2f for thousands + 2 decimals).

CLI mirrors the EX90 generators so the call pattern is identical:
    py -3 -X utf8 tools/build_deck_generic.py --data samples/deck-demo.json --out tmp/demo.pptx
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
from pathlib import Path

from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Inches

from deck_images import replace_exploded_photo, replace_vehicle_photos
from deck_pages import (
    dup_shape, rebuild_par, renumber_footers, remove_d_cards, resize,
    set_align, set_cell, set_font, set_par, set_rows_h, set_runs, set_text,
    stripe_rows, sync_table_rows,
)

# ============================================================ layout constants
# These indices come from the reference deck geometry and are vehicle-independent:
# they describe WHERE things sit on the slide, not what the content says.
SLIDE_EXPLODE = 5          # slide 5 = exploded-view photo slot (1-based in JSON ops)
SLIDE_SUMMARY = 2          # summary slide = the two exterior-photo slots

D_CARD_X = (0.333, 4.597, 8.861)
D_CARD_W, D_CARD_H = 4.139, 1.4425
D_ROW_Y = (1.021, 2.5635, 4.106, 5.6485)
D_PAD = 0.157
D_IW = 3.825
D_IDS = {
    "rect":  [2 + i for i in range(9)],
    "badge": [11 + i for i in range(9)],
    "ctrl":  [32 + i for i in range(9)],
    "icon":  [43 + 3 * i for i in range(9)],
    "title": [41 + 3 * i for i in range(9)],
    "desc":  [42 + 3 * i for i in range(9)],
    "btxt":  [68 + 2 * i for i in range(9)],
    "stat":  [69 + 2 * i for i in range(9)],
}

# Slide 8 "M" comparison cards: 4 cards x 8 text slots, indices from the
# reference geometry (vehicle-independent - they say WHERE, not WHAT).
# Each card i (0..3):
#   theme    38+i   "Discrete P0 Switches vs. Integrated Power Modules"
#   title    42+2i  "M01 Power Stage"
#   subtitle 43+2i  "12x A2822800174 (0.087 kg)"
#   ex90_lab 50+4i  "EX90 Design"
#   ex90_desc 51+4i "12x discrete moulded MOSFETs ..."
#   bench_lab 52+4i "Industry Benchmark"
#   bench_desc 53+4i "3x half-bridge DBC/AMB modules ..."
#   insight  34+i   "Insight for Bosch: ..."
M_THEME, M_TITLE, M_SUB = 38, 42, 43
M_LAB, M_DESC = 50, 51
M_INSIGHT = 34

ROOT = Path(__file__).resolve().parents[1]
REF = ROOT / "data" / "referance" / \
    "Volvo_EX90_Rear_Inverter_Benchmark_&_Should-Cost_Analysis.pptx"
DEFAULT_DATA = ROOT / "samples" / "deck-demo.json"


# ============================================================ CLI
def parse_args(argv=None):
    ap = argparse.ArgumentParser(
        description="Build a benchmark deck from a JSON data file + the reference layout.")
    ap.add_argument("--data", type=Path, default=DEFAULT_DATA, help="JSON data file")
    ap.add_argument("--out", type=Path, default=None, help="output .pptx")
    ap.add_argument("--explode", type=Path, default=None,
                    help="exploded-view photo (replaces the reference slide-5 photo)")
    ap.add_argument("--vehicle-photo-1", type=Path, default=None,
                    help="vehicle exterior photo, left slot on the summary slide")
    ap.add_argument("--vehicle-photo-2", type=Path, default=None,
                    help="vehicle exterior photo, right slot (a second angle)")
    # identity text: the deck must describe the object it is actually built for
    ap.add_argument("--car", default=None, help='e.g. "Volvo EX90" (brand included)')
    ap.add_argument("--year", default=None, help="model year, e.g. 2025")
    ap.add_argument("--trim", default=None, help="trim / grade, e.g. Ultra")
    ap.add_argument("--part", default=None, help="component name, e.g. Rear Inverter")
    ap.add_argument("--assy-pn", default=None, help="assembly part number")
    ap.add_argument("--bench-ver", default=None, help='e.g. "Benchmark v3 & Should-Cost v3"')
    ap.add_argument("--foot", default=None, help="footer text override")
    # vehicle spec block (slide 3): public data, or the user tells us
    ap.add_argument("--platform", default=None, help="vehicle platform")
    ap.add_argument("--body", default=None, help="body style / segment line")
    ap.add_argument("--dims", default=None, help="L x W x H mm")
    ap.add_argument("--wheelbase", default=None, help="wheelbase / Cd line")
    ap.add_argument("--battery", default=None, help="battery / range line")
    ap.add_argument("--charge", default=None, help="DC fast-charge line")
    return ap.parse_args(argv)


# ============================================================ env + rendering
_VAR_RE = re.compile(r"\{\{\s*([A-Za-z_][A-Za-z0-9_]*)(?::([^}]*))?\}\}")


def build_env(data: dict, cli_overrides: dict) -> dict:
    """Numbers + identity + vehicle + derived expressions, resolved in dependency order."""
    env: dict = {}
    env.update(data.get("numbers", {}))
    env.update(data.get("identity", {}))
    env.update(data.get("vehicle", {}))
    env.update(cli_overrides)
    # uppercase aliases for identity/vehicle keys, so templates can write
    # {{CAR}} / {{PART}} / {{YEAR}} even though the JSON stores them lower-case
    for src in (data.get("identity", {}), data.get("vehicle", {}), cli_overrides):
        env.update({k.upper(): v for k, v in src.items()})
    # derived expressions may reference numbers, identity, and each other; resolve
    # iteratively until nothing is left (safe because every expr is user-authored data)
    exprs = dict(data.get("derived", {}))
    safe = {"round": round, "abs": abs, "min": min, "max": max, "sum": sum}
    pending = set(exprs)
    rounds = 0
    while pending and rounds <= len(exprs) + 5:
        for key in list(pending):
            try:
                env[key] = eval(exprs[key], {"__builtins__": safe}, dict(env))
                pending.discard(key)
            except (NameError, KeyError, TypeError, ZeroDivisionError):
                pass
        rounds += 1
    if pending:
        raise ValueError(f"derived expressions that never resolved: {sorted(pending)}")
    return env


def render(text: str, env: dict) -> str:
    if "{{" not in text:
        return text
    def sub(m: re.Match) -> str:
        name, fmt = m.group(1), m.group(2)
        if name not in env:
            raise KeyError(f"unknown template var {{{name}}} on slide")
        value = env[name]
        if fmt:
            return format(value, fmt)
        return str(value)
    return _VAR_RE.sub(sub, text)


def render_text(value, env: dict):
    if isinstance(value, list):
        return [render(v, env) for v in value]
    return render(value, env)


def eval_num(expr, env: dict) -> float:
    """Numeric expression (may be a plain number or an arithmetic expr string)."""
    if isinstance(expr, (int, float)):
        return float(expr)
    safe = {"round": round, "abs": abs, "min": min, "max": max, "sum": sum}
    return float(eval(expr, {"__builtins__": safe}, dict(env)))


# ============================================================ op execution
def do_text(prs, page, op, env):
    set_text(_shape(prs, page, op["shape"]), render_text(op["text"], env))


def do_runs(prs, page, op, env):
    set_runs(_shape(prs, page, op["shape"]), [render(v, env) for v in op["runs"]])


def do_set_par(prs, page, op, env):
    set_par(_shape(prs, page, op["shape"]), op["idx"], render_text(op["text"], env))


def do_set_font(prs, page, op, env):
    set_font(_shape(prs, page, op["shape"]), op["pt"])


def do_resize(prs, page, op, env):
    sh = _shape(prs, page, op["shape"])
    kw = {}
    for axis in ("x", "y", "w", "h"):
        if axis in op:
            kw[axis] = eval_num(op[axis], env)
    resize(sh, **kw)


def do_table(prs, page, op, env):
    tbl = _shape(prs, page, op["shape"])
    rows = [[render(cell, env) for cell in row] for row in op["rows"]]
    sync_table_rows(tbl, len(rows))
    if "hdr" in op:  # optional header override (the reference header says 'EX90 ...')
        hdr = [render(cell, env) for cell in op["hdr"]]
        for j, value in enumerate(hdr):
            set_cell(tbl, 0, j, value)
    for i, row in enumerate(rows, start=1):
        for j, value in enumerate(row):
            set_cell(tbl, i, j, value)
    stripe_rows(tbl)
    set_rows_h(tbl, op["row_h"])
    if "frame" in op:
        _sh = _shape(prs, page, op["frame"]["shape"])
        resize(_sh, h=round(float(tbl.height) / 914400 + op["frame"]["pad"], 3))


def do_d_grid(prs, page, op, env):
    """Re-flow the 3x3 reference grid to exactly len(cards) cards (clone or delete)."""
    slide = prs.slides[page - 1]
    cards = [{k: render(v, env) for k, v in card.items()} for card in op["cards"]]
    ids = {k: list(v) for k, v in D_IDS.items()}
    need = len(cards)
    clone_n = max(0, need - 9)
    remove_n = max(0, 9 - need)
    for _ in range(clone_n):
        for key in ("rect", "badge", "btxt", "stat", "title", "desc", "ctrl", "icon"):
            dup_shape(slide, list(slide.shapes)[ids[key][-1]])
            ids[key].append(len(slide.shapes) - 1)
    if remove_n:
        remove_d_cards(slide, ids, remove_n)
    for i, card in enumerate(cards):
        cx, cy = D_CARD_X[i % 3], D_ROW_Y[i // 3]
        shapes = list(slide.shapes)
        resize(shapes[ids["rect"][i]], x=cx, y=cy, w=D_CARD_W, h=D_CARD_H)
        resize(shapes[ids["badge"][i]], x=round(cx + D_PAD, 3), y=round(cy + 0.098, 3),
               w=0.440, h=0.190)
        resize(shapes[ids["btxt"][i]], x=round(cx + 0.240, 3), y=round(cy + 0.114, 3),
               w=0.340, h=0.165)
        resize(shapes[ids["title"][i]], x=round(cx + D_PAD, 3), y=round(cy + 0.290, 3),
               w=D_IW, h=0.148)
        resize(shapes[ids["desc"][i]], x=round(cx + D_PAD, 3), y=round(cy + 0.452, 3),
               w=D_IW, h=0.682)
        resize(shapes[ids["ctrl"][i]], x=round(cx + D_PAD, 3), y=round(cy + 1.158, 3),
               w=D_IW, h=0.145)
        icon = shapes[ids["icon"][i]]
        w0 = float(icon.width) / 914400
        resize(icon, x=round(cx + D_PAD, 3), y=round(cy + 1.180, 3),
               w=round(w0 * 0.913, 3), h=0.095)
        resize(shapes[ids["stat"][i]], x=round(cx + 2.632, 3), y=round(cy + 0.114, 3),
               w=1.350, h=0.165)
        set_text(shapes[ids["title"][i]], card.get("title", ""))
        set_text(shapes[ids["desc"][i]], card.get("desc", ""))
        set_text(shapes[ids["ctrl"][i]], card.get("ctrl", ""))
        set_text(shapes[ids["btxt"][i]], card.get("badge", ""))
        set_text(shapes[ids["stat"][i]], card.get("stat", ""))
        set_font(shapes[ids["btxt"][i]], 7.5, bold=True)
        set_font(shapes[ids["title"][i]], 8.5, bold=True)
        set_font(shapes[ids["desc"][i]], 7.5, bold=False)
        set_font(shapes[ids["ctrl"][i]], 6.5, bold=True)
        set_font(shapes[ids["stat"][i]], 6.8, bold=True)
        set_align(shapes[ids["stat"][i]], PP_ALIGN.RIGHT)


def do_m_cards(prs, page, op, env):
    """Fill the 4x8 'M' comparison-card grid (slide 8 style).

    Each card renders 8 slots: theme, title, subtitle, the two side-by-side
    columns (e.g. 'EX90 Design' vs 'Industry Benchmark') with a label + a
    description each, and a one-line insight.  Any slot omitted from the JSON
    keeps the reference text (so a data file may override only what it owns).
    """
    slide = prs.slides[page - 1]
    shapes = list(slide.shapes)
    cards = op.get("cards", [])
    for i, card in enumerate(cards):
        slots = {
            M_THEME + i:        card.get("theme"),
            M_TITLE + 2 * i:    card.get("title"),
            M_SUB + 2 * i:      card.get("subtitle"),
            M_LAB + 4 * i:      card.get("ex90_label"),
            M_DESC + 4 * i:     card.get("ex90_desc"),
            M_LAB + 4 * i + 2:  card.get("bench_label"),
            M_DESC + 4 * i + 2: card.get("bench_desc"),
            M_INSIGHT + i:      card.get("insight"),
        }
        for idx, value in slots.items():
            if value is not None:
                set_text(shapes[idx], render(value, env))


def _shape(prs, page: int, shape_no: int):
    return list(prs.slides[page - 1].shapes)[shape_no]


def do_photos(prs, args, data):
    """Photo slots: exploded view on slide 5, two exterior shots on the summary slide."""
    slide5 = data["slides"].get("5", {}).get("ops")
    wants_explode = bool(slide5 and any(o.get("explode_photo") for o in slide5))
    if wants_explode and args.explode and Path(args.explode).exists():
        replace_exploded_photo(prs.slides[SLIDE_EXPLODE - 1], Path(args.explode))
    elif wants_explode and args.explode:
        print(f"    WARN exploded photo missing, keeping the reference one: {args.explode}")
    photos = [p for p in (args.vehicle_photo_1, args.vehicle_photo_2) if p]
    if photos:
        replace_vehicle_photos(prs.slides[SLIDE_SUMMARY - 1], [Path(p) for p in photos])
        if len(photos) == 1:
            print("    NOTE only one vehicle photo given - both slots reuse it")


# ============================================================ build
def main(argv=None):
    args = parse_args(argv)
    data = json.loads(args.data.read_text(encoding="utf-8"))

    # CLI identity/vehicle overrides land in the env before derived are resolved,
    # so {{FOOT}} and friends pick up the overridden values automatically.
    overrides = {}
    for key, val in (
        ("car", args.car), ("year", args.year), ("trim", args.trim),
        ("part", args.part), ("assy_pn", args.assy_pn), ("bench_ver", args.bench_ver),
        ("foot", args.foot), ("platform", args.platform), ("body", args.body),
        ("dims", args.dims), ("wheelbase", args.wheelbase), ("battery", args.battery),
        ("charge", args.charge),
    ):
        if val is not None:
            overrides[key] = val
    env = build_env(data, overrides)
    if "foot" in overrides:
        env["FOOT"] = overrides["foot"]

    out = Path(args.out) if args.out else ROOT / "reports" / "generated_deck.pptx"
    out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(REF, out)
    prs = Presentation(str(out))
    missing = []

    def T(page, shape_no, value):
        slide = prs.slides[page - 1]
        shapes = list(slide.shapes)
        if shape_no >= len(shapes):
            missing.append((page, shape_no, "no-shape"))
            return
        sh = shapes[shape_no]
        if not sh.has_text_frame:
            missing.append((page, shape_no, "no-text"))
            return
        set_text(sh, value)

    for page, block in sorted(data.get("slides", {}).items(), key=lambda kv: int(kv[0])):
        for op in block.get("ops", []):
            kind = op["op"]
            if kind == "text":
                do_text(prs, int(page), op, env)
            elif kind == "runs":
                do_runs(prs, int(page), op, env)
            elif kind == "set_par":
                do_set_par(prs, int(page), op, env)
            elif kind == "set_font":
                do_set_font(prs, int(page), op, env)
            elif kind == "resize":
                do_resize(prs, int(page), op, env)
            elif kind == "table":
                do_table(prs, int(page), op, env)
            elif kind == "d_grid":
                do_d_grid(prs, int(page), op, env)
            elif kind == "m_cards":
                do_m_cards(prs, int(page), op, env)
            else:
                raise ValueError(f"unknown op on slide {page}: {kind}")

    do_photos(prs, args, data)
    renumber_footers(prs)
    prs.save(str(out))

    print(f"OK  {out}")
    print(f"    data     = {args.data}")
    print(f"    identity = {env.get('YEAR')} {env.get('CAR')} {env.get('TRIM')} "
          f"/ {env.get('PART')} / {env.get('ASSY_PN')}")
    print(f"    slides   = {len(prs.slides)}")
    print(f"    S1       = {env.get('S1')} | L1 {env.get('L1')} | L2 {env.get('L2')}")
    if missing:
        print("    MISSING:", missing)


if __name__ == "__main__":
    main()
