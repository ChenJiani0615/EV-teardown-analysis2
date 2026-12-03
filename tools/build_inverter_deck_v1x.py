"""EX90 Rear Inverter deck — relabel the reference deck with Should-Cost v1x numbers.

Strategy (user-specified): copy the reference PPTX
(data/referance/Volvo_EX90_Rear_Inverter_Benchmark_&_Should-Cost_Analysis.pptx)
and rewrite its content in place, so every layout, icon, shape-drawn bar chart
and table keeps the exact geometry of the reference file.

The reference deck already describes the EX90 rear inverter (same product), but
carries stale v5/v6 should-cost numbers and a v2.3 benchmark label.  This script:
  1. relabels every cost number to the v1x workbook (PPC = MAT + VA),
  2. bumps the version label to "Benchmark v2.4 & Should-Cost v1x",
  3. expands Sheet C (C01-C07) and Sheet B (MAT01-MAT08) to the full v2.4 item
     count, and
  4. re-flows the VA breakdown and pricing-source split to the v1x structure.

All numbers come from the CONST block, traced to:
  - reports/EX90_RearInverter_ShouldCost_v1x.xlsx  (COM-read computed values)
  - reports/ex90-rear-inverter-benchmark.md  (v2.4)
"""
from __future__ import annotations

import argparse
import shutil
from copy import deepcopy
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from deck_images import replace_exploded_photo, replace_vehicle_photos
from deck_pages import clone_slide, renumber_footers, sync_table_rows

# ============================================================ CONST BLOCK
# --- v1x should-cost core (4-Summary, COM-read) ---
L1, L2, S1 = 1436.66, 238.49, 1675.14
L1_LOW, L1_HIGH = 838.32, 6981.52
L2_LOW, L2_HIGH = 220.93, 267.01
L1_SH = round(L1 / S1 * 100, 1)          # 85.8
L2_SH = round(100 - L1_SH, 1)            # 14.2

# --- VA breakdown (3-ProcessCost) ---
PDC, PDOH_PAC, MOH = 116.80, 105.32, 16.36
VA_CHECK = round(PDC + PDOH_PAC + MOH, 2)   # ≈ 238.48

# --- pricing-source (method) split of L1 ---
M2_AMT, M2_N, M2_SH = 266.29, 30, 18.5
M4_AMT, M4_N, M4_SH = 235.24, 53, 16.4
M5_AMT, M5_N, M5_SH = 861.85, 8, 60.0
RES_AMT, RES_N, RES_SH = 73.27, 2, 5.1
NONANCH = round(M5_AMT + RES_AMT, 2)     # 935.12
NONANCH_SH = round(NONANCH / L1 * 100, 1)  # 65.1
UNPRICED_N = 1

# --- function split of MAT (full = L1) ---
F_PM, F_DCLINK = 536.66, 176.64
F_PCB, F_SENS, F_EPARTS, F_RES = 103.90, 44.50, 42.86, 73.27
F_HOUSE, F_SEAL = 99.18, 160.74
F_HV, F_SIG, F_COOL, F_EMC = 73.84, 73.41, 20.87, 30.78
INV_AMT = round(F_PM + F_DCLINK + F_PCB + F_SENS + F_EPARTS + F_RES, 2)  # 977.83
BOX_AMT = round(F_HOUSE + F_SEAL + F_HV + F_SIG + F_COOL + F_EMC, 2)     # 458.82
INV_SH = round(INV_AMT / L1 * 100, 1)    # 68.1
BOX_SH = round(BOX_AMT / L1 * 100, 1)    # 31.9

# four-row function stack (sums to L1 exactly)
ROW1 = F_PM                                                    # 536.66
ROW2 = round(F_DCLINK + F_PCB + F_SENS + F_EPARTS + F_RES, 2)  # 441.17
ROW3 = round(F_SEAL + F_HOUSE, 2)                              # 259.92
ROW4 = round(F_HV + F_SIG + F_COOL + F_EMC, 2)                 # 198.90
ROW1_SH = round(ROW1 / L1 * 100, 1)
ROW2_SH = round(ROW2 / L1 * 100, 1)
ROW3_SH = round(ROW3 / L1 * 100, 1)
ROW4_SH = round(ROW4 / L1 * 100, 1)

# --- benchmark v2.4 facts (ex90-rear-inverter-benchmark.md) ---
MASS = 9.083
BOM_ROWS, PHYS_PCS = 92, 240
LEAF_N, FAST_SKU, FAST_PCS, FAST_KG = 53, 11, 134, 0.276
MOSFET_N, MOSFET_KG = 12, 0.087
COOLER_KG, TIM_KG, TIM_N, TIM_SKU = 0.764, 0.040, 12, 3
CAP_KG, FERRITE_KG, CU_BEARING_KG = 1.277, 0.888, 3.415
HOUSING_KG, BOTTOM_KG, TOP_KG = 2.463, 1.404, 0.167
ENCLOSURE_KG = round(HOUSING_KG + BOTTOM_KG, 3)   # 3.867
ENCLOSURE_SH = 42.6
CLAMP_N, LOCK_N = 3, 16
PCB_N, TERM_KG = 4, 0.340
TAKT_MIN = 12.2

ASSY_PN = "A2822800026"

# ---- identity: comes from the user's prompt on every run, never hardcoded ----
CAR = "Volvo EX90"              # 车名（含品牌）
YEAR = "2025"                  # 年款
TRIM = "Ultra"                 # 配置
PART = "Rear Inverter"          # 部件名
FOOT = f"Confidential | Automotive Power Electronics Benchmark | {CAR} {PART}"
# vehicle spec block on the vehicle slide (public sources; unverifiable -> ask the user)
PLATFORM = "SPA2"
BODY = "Flagship Full-Electric 6/7-Seat Luxury SUV (SPA2)"
DIMS = "5,037 x 1,964 x 1,747 mm"
WHEELBASE = "Wheelbase: 2,985 mm | 0.29 Cd"
BATTERY = "111 kWh Pack | 730 km CLTC"
CHARGE = "DC Fast Charge 10-80%: ~22 min"


def short_car() -> str:
    """Model name without the brand, for short comparison labels ('EX90 Design')."""
    return CAR.split()[-1] if " " in CAR else CAR


def footer() -> str:
    return (f"Confidential | Automotive Power Electronics Benchmark | "
            f"{CAR} {PART}")

ROOT = Path(__file__).resolve().parents[1]
REF = ROOT / "data" / "referance" / \
    "Volvo_EX90_Rear_Inverter_Benchmark_&_Should-Cost_Analysis.pptx"
OUT = ROOT / "reports" / "EX90_RearInverter_Deck_EN.pptx"

# per-run image inputs - never hardcode a photo for a different car / part
VEHICLE_PHOTOS: list[Path] = []


# ============================================================ CLI
def parse_args(argv=None):
    ap = argparse.ArgumentParser(
        description="Build the rear-inverter deck by relabelling the reference deck.")
    ap.add_argument("--out", type=Path, default=None, help="output .pptx")
    ap.add_argument("--explode", type=Path, default=None,
                    help="exploded-view photo (replaces the reference slide-5 photo)")
    ap.add_argument("--vehicle-photo-1", type=Path, default=None,
                    help="vehicle exterior photo, left slot on the vehicle slide")
    ap.add_argument("--vehicle-photo-2", type=Path, default=None,
                    help="vehicle exterior photo, right slot (a second angle)")
    # identity text: the deck must describe the object it is actually built for
    ap.add_argument("--car", default=None, help='e.g. "Volvo EX90" (brand included)')
    ap.add_argument("--year", default=None, help='model year, e.g. "2025"')
    ap.add_argument("--trim", default=None, help='trim / grade, e.g. "Ultra"')
    ap.add_argument("--part", default=None, help='component name, e.g. "Rear Inverter"')
    ap.add_argument("--assy-pn", default=None, help="assembly part number")
    ap.add_argument("--foot", default=None, help="footer text override")
    # vehicle spec block (slide 3): public data, or the user tells us
    ap.add_argument("--platform", default=None, help="vehicle platform, e.g. SPA2")
    ap.add_argument("--body", default=None, help="body style / segment line")
    ap.add_argument("--dims", default=None, help="L x W x H mm")
    ap.add_argument("--wheelbase", default=None, help="wheelbase / Cd line")
    ap.add_argument("--battery", default=None, help="battery / range line")
    ap.add_argument("--charge", default=None, help="DC fast-charge line")
    return ap.parse_args(argv)


# ============================================================ helpers
def rebuild_par(par, parts):
    """Replace a paragraph's content, keeping the original run formatting."""
    pEl = par._p
    runs = pEl.findall(qn("a:r"))
    rPr = runs[0].find(qn("a:rPr")) if runs else None
    rPr = deepcopy(rPr) if rPr is not None else None
    for child in list(pEl):
        if child.tag in (qn("a:r"), qn("a:br"), qn("a:fld")):
            pEl.remove(child)
    end = pEl.find(qn("a:endParaRPr"))
    for i, s in enumerate(parts):
        new = []
        if i:
            new.append(pEl.makeelement(qn("a:br"), {}))
        r = pEl.makeelement(qn("a:r"), {})
        if rPr is not None:
            r.append(deepcopy(rPr))
        t = r.makeelement(qn("a:t"), {})
        t.text = s
        r.append(t)
        new.append(r)
        for el in new:
            if end is not None:
                end.addprevious(el)
            else:
                pEl.append(el)


def set_text(shape, value):
    tf = shape.text_frame
    parts = value if isinstance(value, list) else [value]
    rebuild_par(tf.paragraphs[0], parts)


def set_par(shape, idx, value):
    tf = shape.text_frame
    parts = value if isinstance(value, list) else [value]
    pars = tf.paragraphs
    if idx < len(pars):
        rebuild_par(pars[idx], parts)


def set_cell(shape, r, c, value):
    cell = shape.table.cell(r, c)
    rebuild_par(cell.text_frame.paragraphs[0], [value])


def set_runs(shape, texts):
    pars = shape.text_frame.paragraphs
    flat = [r for p in pars for r in p.runs]
    if len(flat) == len(texts):
        for r, t in zip(flat, texts):
            r.text = t
        return
    rebuild_par(pars[0], texts)


def resize(shape, x=None, y=None, w=None, h=None):
    if x is not None:
        shape.left = Inches(x)
    if y is not None:
        shape.top = Inches(y)
    if w is not None:
        shape.width = Inches(w)
    if h is not None:
        shape.height = Inches(h)


def add_rows(shape, n):
    tbl = shape.table._tbl
    for _ in range(n):
        trs = tbl.findall(qn("a:tr"))
        trs[-1].addnext(deepcopy(trs[-1]))
    shape.height = Emu(int(sum(r.height for r in shape.table.rows)))


def set_rows_h(shape, h):
    for r in shape.table.rows:
        r.height = Inches(h)
    shape.height = Emu(int(sum(r.height for r in shape.table.rows)))


def stripe_rows(shape):
    for i, row in enumerate(shape.table.rows):
        if i == 0:
            continue
        want = "FFFFFF" if i % 2 else "F8FAFC"
        for cell in row.cells:
            tcPr = cell._tc.find(qn("a:tcPr"))
            sf = tcPr.find(qn("a:solidFill"))
            for old in list(tcPr):
                if old.tag == qn("a:solidFill"):
                    tcPr.remove(old)
            sf = tcPr.makeelement(qn("a:solidFill"), {})
            clr = sf.makeelement(qn("a:srgbClr"), {"val": want})
            sf.append(clr)
            tcPr.append(sf)


def set_font(shape, pt, bold=None, italic=None, color=None):
    for par in shape.text_frame.paragraphs:
        for r in par.runs:
            r.font.size = Pt(pt)
            if bold is not None:
                r.font.bold = bold
            if italic is not None:
                r.font.italic = italic
            if color:
                r.font.color.rgb = RGBColor.from_string(color)


def set_align(shape, algn):
    for par in shape.text_frame.paragraphs:
        par.alignment = algn


# ============================================================ copy + open
_ARGS = parse_args()
if _ARGS.out:
    OUT = _ARGS.out
EXPLODE = _ARGS.explode
VEHICLE_PHOTOS = [p for p in (_ARGS.vehicle_photo_1, _ARGS.vehicle_photo_2) if p]
CAR = _ARGS.car or CAR
YEAR = _ARGS.year or YEAR
TRIM = _ARGS.trim or TRIM
PART = _ARGS.part or PART
ASSY_PN = _ARGS.assy_pn or ASSY_PN
FOOT = _ARGS.foot or footer()
PLATFORM = _ARGS.platform or PLATFORM
BODY = _ARGS.body or BODY
DIMS = _ARGS.dims or DIMS
WHEELBASE = _ARGS.wheelbase or WHEELBASE
BATTERY = _ARGS.battery or BATTERY
CHARGE = _ARGS.charge or CHARGE

# The layout is reusable, but the benchmark prose below is written for this
# rear inverter. Changing identity without rewriting that prose yields a deck
# that is geometrically right and factually wrong.
_IDENTITY_CHANGED = (CAR, PART) != ("Volvo EX90", "Rear Inverter")

OUT.parent.mkdir(parents=True, exist_ok=True)
shutil.copyfile(REF, OUT)
prs = Presentation(str(OUT))
missing = []


def S(i):
    return prs.slides[i]


def T(slide_no, shape_no, value):
    slide = S(slide_no - 1)
    shapes = list(slide.shapes)
    if shape_no >= len(shapes):
        missing.append((slide_no, shape_no, "no-shape"))
        return
    sh = shapes[shape_no]
    if not sh.has_text_frame:
        missing.append((slide_no, shape_no, "no-text"))
        return
    set_text(sh, value)


def TB(slide_no, shape_no):
    shape = list(S(slide_no - 1).shapes)[shape_no]
    return shape


# ============================================================ SLIDE 1 - cover
T(1, 9, FOOT)
T(1, 19, f"Target: {YEAR} {CAR} {TRIM} (Assembly part number {ASSY_PN})")
T(1, 20, "Benchmark v2.4 & Should-Cost v1x")
set_runs(TB(1, 17), [f"{CAR} {PART}", "Product & Should-Cost Benchmark"])
T(1, 18, "This report combines a full teardown dissection, a bottom-up and benchmark "
         "should-cost model that separates material from value-add, and design-to-cost "
         "opportunities across the mechanical, material, and assembly domains.")
T(1, 21, "The power stage is clamped onto four hollow brazed copper cooling plates across "
         "twelve segmented thermal-interface pads in three SKUs, totaling 0.040 kg.")
T(1, 22, f"The build comprises {LEAF_N} metered leaf parts and {FAST_SKU} fastener SKUs "
         f"totaling {FAST_PCS} pieces; their {FAST_KG:.3f} kg is already included in the "
         f"{MASS:.3f} kg total.")
T(1, 23, f"Purchased material (MAT) represents {L1_SH}% of the level-1 total "
         f"({L1:,.2f} CNY), with integration value-add (VA) contributing the remaining "
         f"{L2_SH}% ({L2:,.2f} CNY).")
T(1, 30, "12 Discrete MOSFETs (P0)")
T(1, 33, f"{BOM_ROWS} rows ({PHYS_PCS} pieces) | {MASS:.3f} kg")
T(1, 36, f"{S1:,.2f} CNY / Unit")

# ============================================================ SLIDE 2 - summary
T(2, 11, FOOT)
T(2, 18, f"{CAR.upper()} {PART.upper()} PRODUCT BENCHMARK")
T(2, 20, f"Assembly P/N: {ASSY_PN}")
T(2, 21, f"{MASS:.3f} kg | {BOM_ROWS} BOM rows ({PHYS_PCS} pieces)")
T(2, 29, "Core P0 Discrete Architecture")
T(2, 30, f"The power stage uses {MOSFET_N} discrete moulded MOSFETs, each about 7.25 grams, "
         f"rather than integrated half-bridge modules. They are clamped against four hollow "
         f"brazed copper cooling plates ({COOLER_KG} kg) through {TIM_N} thermal-interface "
         f"pads in {TIM_SKU} SKUs.")
T(2, 31, "Mass & Component Distribution")
T(2, 32, f"The {MASS:.3f} kg total spans {LEAF_N} metered leaf parts plus {FAST_PCS} "
         f"fasteners in {FAST_SKU} SKUs ({FAST_KG:.3f} kg, already included). The "
         f"ENAC43500 aluminium housing and bottom cover together weigh {ENCLOSURE_KG} kg, "
         f"or {ENCLOSURE_SH}% of the unit weight, while the film capacitor accounts for "
         f"{CAP_KG} kg ({round(CAP_KG/MASS*100,1)}%).")
T(2, 34, f"{S1:,.2f} CNY")
T(2, 35, f"S0 (L1): {L1:,.2f} (Low {L1_LOW:,.2f} / High {L1_HIGH:,.2f})")
T(2, 36, f"PURCHASED MAT (L1: {L1_SH}%)")
T(2, 37, f"{L1:,.2f} CNY")
T(2, 38, f"INV: {INV_AMT:,.2f} ({INV_SH}%) + Box: {BOX_AMT:,.2f} ({BOX_SH}%)")
T(2, 39, f"INTEGRATION VA (L2: {L2_SH}%)")
T(2, 40, f"{L2:,.2f} CNY")
T(2, 41, f"PDC {PDC:.2f} + PDOH/PAC {PDOH_PAC:.2f} + MOH {MOH:.2f}")
T(2, 42, "Consolidate hardware by merging the three PPA clamps (183 mm and 191 mm, a 4.4% "
         "size difference) into one shared mold, and by unifying the 6.3 mm and 8.2 mm "
         "copper cooler plates onto a single thickness.")
T(2, 43, "Rationalize materials by moving from four elastomer grades to one (TPV replaced "
         "by EPDM) and from three TIM SKUs to one, and by stamping the bottom cover from "
         "AW5754 sheet to remove roughly 30% of its mass.")
T(2, 44, f"Reduce process and value-add cost by removing {MOSFET_N} discrete placements, "
         f"{LOCK_N} locators and eight clamp actions, and by integrating the LEM "
         f"current-sensor board onto the main PCB.")
T(2, 45, f"Strengthen the model by quoting the eight M5-estimated parts "
         f"({M5_AMT:,.2f} CNY) and resolving the {UNPRICED_N} unpriced part. Non-anchored "
         f"M5 and reserve items currently total {NONANCH:,.2f} CNY ({NONANCH_SH}% of L1).")

# ============================================================ SLIDE 3 - vehicle & product
# (product figures already match v2.4; identity text follows the inputs)
T(3, 16, f"{YEAR} {CAR} {TRIM}")
T(3, 17, FOOT)
T(3, 25, f"Vehicle & Product Introduction: {CAR} {PART}")
T(3, 34, f"Vehicle Platform: {CAR}")
T(3, 35, BODY)
T(3, 37, DIMS)
T(3, 38, WHEELBASE)
T(3, 40, BATTERY)
T(3, 41, CHARGE)
T(3, 43, f"Product Profile: {PART} Assy")
T(3, 44, f"OEM part number {ASSY_PN}, a standalone {PART}")
T(3, 48, "about 385 x 255 x 230 mm (housing with deep cover)")
T(3, 50, "Twelve discrete MOSFETs (P0, four switches per phase)")
T(3, 52, "Four stamped copper plates (0.764 kg) and twelve TIM pads")
T(3, 54, "A 1.277 kg film capacitor and 0.888 kg of ferrite assemblies")
T(3, 56, "Four PCBs (0.461 kg) and a split LEM current sensor")

# ============================================================ SLIDE 4 - spatial BOM
T(4, 28, f"{LEAF_N} Functional SKUs | 127 Interfaces | {FAST_PCS} Fasteners")
T(4, 29, FOOT)
T(4, 37, f"Exploded System Dissection (Assy {ASSY_PN})")
T(4, 41, "Top Closure, HV Busbars and EMC")
T(4, 42, "Four busbar brackets in PBT and steel")
T(4, 43, "Three PUR NVH foam pads")
T(4, 44, "Housing, Dual MOSFET Banks and Coolers")
T(4, 45, "Four PBT spacers and four copper holders")
T(4, 47, "DC-Link Cap, Four PCBs and Bottom Cover")
T(4, 50, "LAYER 1: UPPER AND HV PATH")
T(4, 52, "LAYER 2: CORE POWER AND THERMAL")
T(4, 54, "LAYER 3: BASE, CAP AND CONTROL")
T(4, 56, "Top and Access Covers")
T(4, 57, "A stamped aluminium top cover (0057, 0.167 kg, 13 screws) and an aluminium "
         "access cover (0040, 0.089 kg, 7 dog-point screws) with sealants.")
T(4, 58, "HV Busbar and Ferrite Network")
T(4, 59, "Six copper busbar SKUs (8 pieces, 0.403 kg), an overmolded EMC busbar with "
         "ferrite (0132, 0.529 kg) and a sintered core (0102, 0.264 kg).")
T(4, 60, "HV Terminal and Fuse")
T(4, 63, "An ENAC43500 aluminium housing (0108, 2.463 kg, 385 x 252 x 92 mm) with PA66 "
         "coolant inlet and outlet adapters (0042/0045) and a breather.")
T(4, 65, "Twelve discrete MOSFETs (0174, 0.087 kg total), sixteen steel locators (0264) "
         "and four EPDM power-module gaskets.")
T(4, 66, "Four Copper Coolers and PPA Clamps")
T(4, 67, "Two plate-1 (0176) and two plate-2 (0177) coolers totaling 0.764 kg of copper, "
         "with four TPV gaskets, twelve TIM pads and three PPA-GF35 clamps.")
T(4, 69, "A Samwha capacitor (0152, 1.277 kg, 207 x 142 x 58 mm, PPS-GF40, PP and epoxy) "
         "secured by 16 Torx screws.")
T(4, 70, "Four PCBs and Split Current Sensor")
T(4, 71, "Main control and drive PCBs (0401: 0.235 kg; 1070: 0.194 kg; 0150: 0.027 kg) "
         "with a LEM sensor (0177), an Eolane PCB (0995) and a ferrite (1203).")
T(4, 72, "Shields, Harnesses and Base")
T(4, 73, "Two steel PCB covers (0097/0098), two jumper harnesses, a signal connector "
         "(0197) and a cast bottom cover (0094, 1.404 kg, 14 screws).")

# ============================================================ SLIDE 5 - exploded photo
T(5, 5, f"{LEAF_N} Functional SKUs | 127 Interfaces | {FAST_PCS} Fasteners")
T(5, 7, f"Exploded System Dissection (Assy {ASSY_PN})")
# slot geometry belongs to the reference layout; only the bitmap is replaced
if EXPLODE and EXPLODE.exists():
    replace_exploded_photo(S(4), EXPLODE)
elif EXPLODE:
    print(f"    WARN exploded photo missing, keeping the reference one: {EXPLODE}")

# vehicle exterior photos: two slots, two angles, left then right
if VEHICLE_PHOTOS:
    replace_vehicle_photos(S(2), VEHICLE_PHOTOS)
    if len(VEHICLE_PHOTOS) == 1:
        print("    NOTE only one vehicle photo given - both slots reuse it")

# ============================================================ SLIDE 6 - cost dissection
T(6, 17, f"S1 Base: {S1:,.2f} CNY (L1: {L1:,.2f} + L2: {L2:,.2f})")
T(6, 18, f"Confidential | Level 3 | Completeness: partial | Non-anchored (M5+Reserve): "
         f"{NONANCH_SH}% of L1 ({NONANCH:,.2f} CNY) | Unpriced: {UNPRICED_N} SKU")
# page number on this slide is rewritten by renumber_footers() at save time
T(6, 25, "SHOULD-COST DISSECTION (EXACT 4-SUMMARY VALUES, CNY / UNIT)")
T(6, 26, "Should-Cost Breakdown: MAT vs. VA")
T(6, 29, "PPC & LEVEL-1 STACK VIEWS (CNY)")
T(6, 30, "MAT vs. VA (S1), Function Split (INV vs. Box), and Pricing-Source Split")
set_par(TB(6, 30), 1, f"Level 1 = the sum of delivered prices for every leaf part in the "
                      f"BOM ({L1:,.2f} CNY / {L1_SH}% of S1), i.e. what it costs to buy each "
                      "smallest component before adding our own final-assembly value "
                      "(Level 2) to reach the complete product cost (Level 3).")
T(6, 31, "S1 (MAT + VA)")
T(6, 32, "MAT")
T(6, 33, "VA")
T(6, 34, f"L1 Range: {L1_LOW:,.2f} - {L1_HIGH:,.2f} CNY")
T(6, 35, f"{S1:,.2f}")
T(6, 36, f"{L2:,.2f} (VA)")
T(6, 37, f"{L1:,.2f}")
T(6, 38, f"Level 1 Purchased Components / MAT ({L1:,.2f} CNY | {L1_SH}% of S1)")
T(6, 39, f"{BOM_ROWS} Rows / {PHYS_PCS} Pcs")
T(6, 40, f"Value-Add Dissection: L2 Integration VA ({L2:,.2f} CNY) & L1 Pricing Source")
T(6, 41, f"L2 = {L2_SH}% of S1")
T(6, 42, f"{L1:,.2f}")
T(6, 43, f"L1 MAT ({L1_SH}%)")
T(6, 44, f"{ROW3:,.2f}")
T(6, 45, f"Box ({ROW3_SH}%)")
T(6, 46, f"{ROW1:,.2f}")
T(6, 47, f"INV PM ({ROW1_SH}%)")
T(6, 50, "Scenario value (integrator unconfirmed)")
T(6, 51, "*AC01: Mat split pending; AC02: Bare PCB")
# function stack (4 rows)
T(6, 52, "INV - PM Power Stage (12 MOSFETs, M5 estimated)")
T(6, 53, f"{ROW1:,.2f} CNY ({ROW1_SH}%)")
T(6, 55, f"INV - DC-Link {F_DCLINK:.2f} + PCB {F_PCB:.2f} + Sensor {F_SENS:.2f} + "
         f"E-Parts {F_EPARTS:.2f} + Reserve {F_RES:.2f}")
T(6, 56, f"{ROW2:,.2f} CNY ({ROW2_SH}%)")
T(6, 58, f"Box - Sealing/Other {F_SEAL:.2f} + Housing {F_HOUSE:.2f} "
         f"(incl. {FAST_PCS} fasteners)")
T(6, 59, f"{ROW3:,.2f} CNY ({ROW3_SH}%)")
T(6, 61, f"Box - HV {F_HV:.2f} + Signal {F_SIG:.2f} + Cooling {F_COOL:.2f} + "
         f"EMC {F_EMC:.2f}")
T(6, 62, f"{ROW4:,.2f} CNY ({ROW4_SH}%)")
# bottom-right: L2 VA (left col) + L1 pricing source (right col)
T(6, 64, "Level 2 Integration VA")
T(6, 65, f"{L2:,.2f} CNY")
T(6, 66, f"L1 Pricing-Source Split")
T(6, 67, f"{L1:,.2f} CNY")
T(6, 68, "PDC (L0 process, 30 SKUs):")
T(6, 69, f"{PDC:,.2f} CNY")
T(6, 70, "PDOH+PAC (L2 k-ratio):")
T(6, 71, f"{PDOH_PAC:,.2f} CNY")
T(6, 72, "MOH (VA overhead):")
T(6, 73, f"{MOH:,.2f} CNY")
T(6, 74, "VA Range:")
T(6, 75, f"{L2_LOW:.2f} - {L2_HIGH:.2f}")
T(6, 76, f"M2 Verified ({M2_N} SKUs):")
T(6, 77, f"{M2_AMT:,.2f} CNY")
T(6, 78, f"M4 ({M4_N} SKUs):")
T(6, 79, f"{M4_AMT:,.2f} CNY")
T(6, 80, f"M5 Estimated ({M5_N} SKUs):")
T(6, 81, f"{M5_AMT:,.2f} CNY")
T(6, 82, f"Reserve ({RES_N} SKUs):")
T(6, 83, f"{RES_AMT:,.2f} CNY")
# VA breakdown mini-bar labels (left panel)
T(6, 87, f"{L2:,.2f}")
# MOH slice is only ~6.9% (0.167") tall -> merge value+name into one line, center it
_moh = TB(6, 88)
resize(_moh, x=4.05, y=3.99, w=1.05)
set_font(_moh, 7.5)
T(6, 88, f"MOH {MOH:.2f} ({round(MOH/L2*100,1)}%)")
set_text(TB(6, 89), "")
T(6, 90, f"{PDOH_PAC:,.2f}")
T(6, 91, f"PDOH+PAC ({round(PDOH_PAC/L2*100,1)}%)")
T(6, 92, f"{PDC:,.2f}")
T(6, 93, f"PDC ({round(PDC/L2*100,1)}%)")

# function-stack progress bars (scale: width = amount * 2.57 / 536.66)
for idx, amt in ((54, ROW1), (57, ROW2), (60, ROW3), (63, ROW4)):
    resize(TB(6, idx), w=round(amt * 2.57 / 536.66, 3))

# VA breakdown mini-bar segments (SHP 84 top, 85 mid, 86 bottom)
_tot_va = 2.43
_h_moh = round(_tot_va * MOH / L2, 3)
_h_pdp = round(_tot_va * PDOH_PAC / L2, 3)
_h_pdc = round(_tot_va - _h_moh - _h_pdp, 3)
resize(TB(6, 84), y=3.95, h=_h_moh)
resize(TB(6, 85), y=round(3.95 + _h_moh, 3), h=_h_pdp)
resize(TB(6, 86), y=round(3.95 + _h_moh + _h_pdp, 3), h=_h_pdc)

# ============================================================ SLIDE 7 - C table (expand to C01-C07)
T(7, 6, FOOT)
T(7, 14, "Cost Breakdown Insights & DtC Levers (C01-C07)")
_c = TB(7, 15)
_crows = [
    ("C01", f"High copper-bearing mass (~{CU_BEARING_KG} kg)",
     f"The {COOLER_KG} kg of copper coolers, 0.932 kg of busbar and EMC, and {TERM_KG} kg "
     "of terminals leave the bill of materials exposed to London Metal Exchange copper "
     "pricing. This is copper-bearing mass, not pure copper, as no material breakdown "
     "has been completed yet.",
     "Audit the pure copper mass of each part before quantifying the price swing, and "
     "evaluate an aluminium cooler or partial aluminium busbars."),
    ("C02", "Discrete proliferation multiplier",
     f"The {MOSFET_N} discrete MOSFETs need {TIM_N} TIM pads, {LOCK_N} locators, eight "
     f"spacers and holders, {CLAMP_N} clamps and {FAST_PCS} screws, which multiplies "
     "feeder and screwdriving value-add.",
     f"Integrate the {LOCK_N} locators into a molded carrier, and reduce the screw SKUs "
     "and the twelve discrete placement operations."),
    ("C03", f"Asymmetric PPA clamps ({CLAMP_N} pieces, 4.4% difference)",
     "Two 183 mm brackets and one 191 mm bracket force two separate precision injection "
     "molds and two PPAP qualification loops.",
     "Symmetrize the mounting bosses so all three clamps share one mold, removing one "
     "mold from the tooling bill."),
    ("C04", f"{TIM_SKU} TIM SKUs for only {TIM_KG*1000:.0f} g",
     f"Three distinct pad sizes (141.5 x 22 mm, 10.7 x 10.7 mm and 34.3 x 15 mm, "
     f"totaling {TIM_N} pads) generate die-cut waste, liner handling and vision "
     "inspection cycle time.",
     "Replace the three pre-cut pads with one automated dispensed liquid gap-filler."),
    ("C05", "Four sealing material systems",
     "Concurrent TPV, EPDM and AEM gaskets, plus CIPG sealants, fragment the supplier "
     "base, shelf-life control and incoming quality inspection.",
     "Consolidate the TPV cooler seals into EPDM after verifying 1,000 hours of glycol "
     "aging, and reserve AEM only for the oil-mist zone."),
    ("C06", "Four copper coolers mean four brazing and two flow-tooling setups",
     "The four hollow copper plates (6.3 mm and 8.2 mm thick, with 36.9% and 29.6% fill) "
     "double the tooling and require four brazing and two flow-calibration operations.",
     "Unify to one 8.2 mm thickness in the short term to remove one mold and one "
     "calibration, at a cost of about 0.18 kg more mass."),
    ("C07", "Single-SKU MOSFET procurement",
     f"Using {MOSFET_N} pieces of one part number concentrates buying power but forces "
     "a single rating across all positions.",
     "Benchmark two graded SKUs only if the position stress spread exceeds 20%; "
     "otherwise keep the single SKU."),
]
sync_table_rows(_c, len(_crows))
for i, row in enumerate(_crows, start=1):
    for j, v in enumerate(row):
        set_cell(_c, i, j, v)
stripe_rows(_c)
set_rows_h(_c, 0.4985)
resize(TB(7, 2), h=round(float(_c.height) / 914400 + 0.020, 3))
T(7, 20, f"Purchased parts drive {L1_SH}% of the {S1:,.2f} CNY total ({L1:,.2f} CNY), "
         f"led by inverter electronics at {INV_SH}%. Discrete P0 switches avoid module "
         f"markup but shift {ROW2 + ROW3:,.2f} CNY into auxiliary clamping, locators and "
         f"coolers.")
set_font(TB(7, 20), 8.25)

# ============================================================ SLIDE 8 - M01..M04 (polish only)
T(8, 25, FOOT)
T(8, 33, "Mechanical Comparison & Insights: Power & Thermal (M01-M04)")
T(8, 34, "Insight for Bosch: Flexible die sourcing and zero Tier-1 module markup, but "
         "creates twelve parallel electrical and thermal paths requiring tight Rds(on) "
         "binning.")
T(8, 35, "Insight for Bosch: TIM bulk and contact resistance dominate Rth(j-w); any "
         "bond-line tilt on the 10.7 mm square pads causes localized hot-spot derating.")
T(8, 36, "Insight for Bosch: Copper (400 versus 180 W/m-K) acts as a high-flux lateral "
         "heat spreader to offset P0 and TIM impedance, adding 0.53 kg of mass and four "
         "seal loops.")
T(8, 37, "Insight for Bosch: Sixteen locators versus twelve switches (1.33 to 1) and "
         "eight spacer/holder pairs (0.67 to 1) show shared-bridge clamping; replace "
         "with spring clips for constant force.")
T(8, 40, "Four Hollow Brazed Copper Coolers vs. Cast Aluminium Channel")
T(8, 43, f"{MOSFET_N} A2822800174 ({MOSFET_KG} kg)")
T(8, 45, f"{TIM_SKU} SKUs | {TIM_N} pads ({TIM_KG} kg)")
T(8, 47, f"4 copper plates ({COOLER_KG} kg)")
T(8, 49, f"{LOCK_N + 8 + CLAMP_N} Auxiliary Parts")
T(8, 50, f"{short_car()} Design")
T(8, 51, "Twelve discrete moulded MOSFETs (four per phase, 7.25 g each), indirectly "
         "cooled.")
T(8, 52, "Industry Benchmark")
T(8, 53, "Three half-bridge DBC/AMB modules with a direct copper or aluminium pin-fin "
         "baseplate.")
T(8, 54, f"{short_car()} Design")
T(8, 55, "Twelve pads (2 + 7 + 3) covering 8,570 mm2, about 94% of the 9,120 mm2 device "
         "tab area, with 24 contact faces.")
T(8, 56, "Industry Benchmark")
T(8, 57, "One oversized thermal pad per module, or a single gap filler over the whole "
         "baseplate.")
T(8, 58, f"{short_car()} Design")
T(8, 59, "Two 6.3 mm and two 8.2 mm hollow stamped copper plates (roughly 65-70% void "
         "ratio).")
T(8, 60, "Industry Benchmark")
T(8, 61, "Cast aluminium pin-fin cold plate with a brazed or gasketed lid.")
T(8, 62, f"{short_car()} Design")
T(8, 63, "Sixteen steel locators, four PBT spacers, four copper holders and three "
         "PPA-GF35 bars (12 screws).")
T(8, 64, "Industry Benchmark")
T(8, 65, "A one-piece molded alignment carrier and a stamped spring-steel clip bar.")

# ============================================================ SLIDE 9 - M05..M09 (polish only)
T(9, 9, FOOT)
T(9, 17, "Mechanical Comparison & Insights: EMC, HV & Housing (M05-M09)")
set_runs(TB(9, 19), [f"{ENCLOSURE_SH}%"])
set_runs(TB(9, 20), ["Housing and Bottom Cover Share",
                      f"{ENCLOSURE_KG} kg of {MASS:.3f} kg functional BOM"])
set_runs(TB(9, 21), ["27 pieces"])
set_runs(TB(9, 22), ["Perimeter Closure Fasteners",
                      "14 bottom and 13 top-cover Torx screws"])
set_runs(TB(9, 23), ["-30%"])
set_runs(TB(9, 24), ["Bottom Cover Mass Potential",
                      "Convert die-casting to stamped aluminium sheet"])
_m9 = TB(9, 18)
_m9rows = [
    ("M05 HV EMC Busbar",
     "A 0.529 kg overmolded assembly (0132) of copper, PBT, ferrite and steel "
     "(190 x 170 x 35 mm) with a 0.264 kg sintered core (0102).",
     "A standalone snap/clip ferrite core with separate stamped copper busbars and a "
     "Y-cap PCB.",
     "High vibration durability and one-step station install, but a high insert-molding "
     "scrap risk if the ferrite cracks."),
    ("M06 Current Sensing",
     "A four-SKU split sub-assembly: LEM Hall sensor (0177), a dedicated Eolane PCB "
     "(0995), an overmolded ferrite (1203) and a cover (0996).",
     "Coreless Hall ICs or shunt resistors mounted directly on the main control/drive "
     "PCBA.",
     "It decouples the HV layout from the main PCB, but adds one PCBA, one harness, two "
     "molds and four screws; a strong candidate for integration."),
    ("M07 HV Terminal",
     "A 0.340 kg bolt-on block (0208) of PPS-GF30, copper, aluminium and steel (four "
     "screws) with an AEM gasket and an aluminium access cover (seven screws).",
     "A direct cable-gland pass-through or a housing-integrated HV header (no service "
     "cover).",
     "It enables blind external phase bolting through the service window, at the cost "
     "of extra seal perimeter and copper-to-aluminium galvanic care."),
    ("M08 Multi-Sealing",
     "Four seal families: four TPV (cooler), four EPDM (power module), one AEM "
     "(terminal) and five O-rings, plus CIPG sealants on four covers and housings.",
     "Unified EPDM O-rings for the coolant with a single CIPG/FIPG silicone bead on the "
     "perimeter covers.",
     "Verify 1,000 hours of glycol aging before merging TPV into EPDM; retain AEM only "
     "if gearbox ATF mist contacts the terminal."),
    ("M09 Enclosure Mass",
     "42.6% of the total mass (3.867 kg): a die-cast housing (2.463 kg, 92 mm) and a "
     "deep cast bottom cover (1.404 kg, 138 mm, 14 screws).",
     "A deep structural die-cast housing with a flat 1.5 mm stamped aluminium cover "
     "(like the 0.167 kg top cover).",
     "The 138 mm deep bottom casting encloses the 58 mm tall DC-link capacitor; "
     "shifting the height into the main housing with a stamped cover saves about 30% "
     "of the cover mass."),
]
for i, row in enumerate(_m9rows, start=1):
    for j, v in enumerate(row):
        set_cell(_m9, i, j, v)
T(9, 30, f"{short_car()} achieves strong NVH durability (overmolded EMC busbar) and serviceability "
         "(HV access window), but suffers from heavy structural fragmentation: 27 clamping "
         "parts, four copper coolers, four split PCBs and a 3.87 kg cast enclosure (42.6% "
         "of mass). Stamping the bottom cover and integrating the clamps and sensors are "
         "the top structural upgrades.")

# ============================================================ SLIDE 10 - MAT table (expand to MAT01-MAT08)
T(10, 7, FOOT)
T(10, 15, "Material Application Comparison & Insights (MAT01-MAT08)")
_mat = TB(10, 16)
_matrows = [
    ("MAT01 Cooler", f"Copper, grade unspecified, with sealants ({COOLER_KG} kg, "
     f"{round(COOLER_KG/MASS*100,1)}% of mass)",
     "Brazed aluminium 3003 / 6061 (2.70 g/cm3)",
     "Copper at 400 W/m-K spreads the concentrated P0 heat across thin 1.0 to 1.2 mm "
     "walls; switch to aluminium only if paired with a DBC module."),
    ("MAT02 Castings", f"Aluminium ENAC43500 / AlSi10MnMg ({ENCLOSURE_KG} kg, "
     f"{ENCLOSURE_SH}% of mass)",
     "ADC12 / A380 die-cast aluminium",
     "A low-iron, high-elongation alloy resists rear-axle shock; downgrade the "
     "non-load-bearing bottom cover to ADC12 or AW5754."),
    ("MAT03 Terminal", f"PPS-GF30 with copper, aluminium and steel inserts ({TERM_KG} kg)",
     "PBT-GF30 or PA66-GF30",
     "PPS provides a heat-distortion temperature above 200 deg C, low moisture uptake "
     "and high CTI under phase current; use PBT-GF30 on low-temperature holders."),
    ("MAT04 Clamps", f"PPA-GF35 with brass and steel inserts ({CLAMP_N} pieces, 0.173 kg)",
     "PA66-GF30 with spring-steel clip",
     "PPA-GF35 keeps clamping-force relaxation below 10% at 150 deg C; keep PPA or swap "
     "to an elastic metal clip with a PBT guide."),
    ("MAT05 Ferrites", f"Sintered ferrite with PBT / ceramic (3 SKUs, {FERRITE_KG} kg)",
     "Compact nanocrystalline ring",
     f"At {round(FERRITE_KG/MASS*100,1)}% of mass, the EMC cores reflect the high di/dt "
     "filtering load; nanocrystalline tape can cut EMC mass by about 30%."),
    ("MAT06 Seals", "TPV / EPDM / AEM gaskets plus CIPG sealants (4 families)",
     "Unified EPDM O-rings with a single CIPG bead",
     "Four material specifications mean four molds and four compression-set data logs; "
     "verify 1,000 hours of glycol aging before merging TPV into EPDM."),
    ("MAT07 MOSFET", "Brass, copper, plastic and sealants (7.25 g each, 71 x 19 x 18 mm)",
     "Pure copper leads with mould compound",
     "Brass for wear-resistant threads and copper for conduction is the right pairing; "
     "confirm that the brass is not on the main current path, which would indicate an "
     "XRF artifact."),
    ("MAT08 Capacitor", f"Self-healing film capacitor, PPS-GF40 + PP + epoxy "
     f"({CAP_KG} kg, 16 interfaces)",
     "Electrolytic bank or parallel film capacitors",
     "The film capacitor withstands ripple current with no polarity failure; its "
     "sixteen interfaces make it the center of the busbar network, so optimize the "
     "PPS-GF40 casing."),
]
sync_table_rows(_mat, len(_matrows))
for i, row in enumerate(_matrows, start=1):
    for j, v in enumerate(row):
        set_cell(_mat, i, j, v)
stripe_rows(_mat)
set_rows_h(_mat, 0.4926)
resize(TB(10, 2), h=round(float(_mat.height) / 914400 + 0.021, 3))
T(10, 17, f"FUNCTIONAL MASS SPLIT ({MASS:.3f} KG):")
T(10, 19, f"Aluminium castings and covers: {45.4}%")
T(10, 20, f"DC-link capacitor: {round(CAP_KG/MASS*100,1)}%")
T(10, 21, f"Copper coolers and busbars: {round((COOLER_KG + 1.272)/MASS*100,1)}%")
T(10, 22, f"Ferrites and EMC: {round(FERRITE_KG/MASS*100,1)}%")
T(10, 23, f"PCBs, plastics and other: {round(100 - 45.4 - CAP_KG/MASS*100 - (COOLER_KG+1.272)/MASS*100 - FERRITE_KG/MASS*100,1)}%")
T(10, 29, f"Metals dominate the mass at roughly 64% aluminium and copper, supported by "
          f"specialty polymers (PPA-GF35 anti-creep clamps, PPS-GF30/40 high-voltage parts) "
          f"and {FERRITE_KG} kg of ferrites that offset the discrete P0 thermal and EMC "
          "loads. The priority is to zone the specifications: a stamped AW5754 cover, "
          "PBT-GF30 brackets and unified EPDM seals.")

# ============================================================ SLIDE 11 - D grid (D01-D09, keep)
T(11, 22, f"Inferred physical stack-up | ~{TAKT_MIN} min assembly + 5.0 min end-of-line")
T(11, 23, "Confidential | Note: Sequence D01-D09 reconstructed from physical teardown "
          "stack-up (Sheet D)")
T(11, 31, "Final Assembly Process Sequence (D01-D09)")
T(11, 41, "Cooler Sub-Assy and TIM Application")
T(11, 42, "Seat the four copper cooling plates (0176/0177) with TPV gaskets, then "
          "dispense or place the three TIM SKUs (2 + 7 + 3 pads) with a vision check.")
T(11, 44, "Locator and MOSFET Placement")
T(11, 45, "Install sixteen steel locators (0264) as datum pins, then pick and place "
          "twelve discrete MOSFETs (0174) and four EPDM gaskets.")
T(11, 47, "Power Stage Multi-Bar Clamping")
T(11, 48, "Fit four PBT spacers and four copper holders, then diagonal multi-spindle "
          "torque the three PPA-GF35 clamping bars (8 + 2 + 2 screws).")
T(11, 50, "HV Busbar and EMC Core Routing")
T(11, 51, "Mount four busbar brackets and a PBT holder, then route and bolt seven HV "
          "busbar SKUs (0.40 kg) and the 0.53 kg overmolded ferrite busbar.")
T(11, 53, "Film DC-Link Capacitor Installation")
T(11, 54, "Seat the heavy Samwha DC-link capacitor (0152) into the housing cavity and "
          "torque 16 fasteners (12 with washer and 4 flat).")
T(11, 56, "HV Terminal and Access Cover")
T(11, 57, "Bolt the PPS-GF30 HV terminal (four screws) with the AEM gasket; after "
          "internal HV mating, seal the aluminium access cover (seven dog-point screws).")
T(11, 59, "Main Housing and Cover Closure")
T(11, 60, "Apply the perimeter CIPG or sealant beads, then star-pattern torque the bottom "
          "cover (14 screws) and top cover (13 screws) onto the housing.")
T(11, 62, "PCBs, Sensor and Shielding")
T(11, 63, "Mount the control/drive PCBs, the LEM sensor with ferrite and sensor PCB, two "
          "jumper harnesses, the HV fuse and two steel EMC shields.")
T(11, 65, "Coolant Ports, Breather and End-of-Line Test")
T(11, 66, "Bolt the PA66 inlet and outlet adapters (four O-rings), install the breather "
          "vent (0063), then run the helium coolant/enclosure leak and five-minute "
          "Hi-Pot end-of-line test.")

# ============================================================ SLIDE 12 - roadmap
T(12, 13, FOOT)
T(12, 22, f"Benchmark Lesson: {FAST_PCS} fastener actions for {L2_SH}% VA share - the cost "
          "sits in part count (discrete P0) and inspection, not in unit price.")
T(12, 33, f"1. Screwdriving Density ({FAST_PCS} fasteners across {FAST_SKU} SKUs)")
T(12, 34, f"The {FAST_PCS} fastener actions, plus {MOSFET_N} placements and {LOCK_N} locators, "
          f"drive about {TAKT_MIN} minutes of assembly. The discrete P0 approach keeps unit "
          "cost low but consumes value-add in feeding, torque and foreign-object-debris "
          "control.")
T(12, 35, "2. Multi-Body Clamping and TIM Bond-Line Coplanarity")
T(12, 36, f"Stacking four copper plates, {TIM_N} TIM pads, {MOSFET_N} MOSFETs and eight "
          "spacer or holder pairs under three PPA clamping bars creates cumulative "
          "Z-tolerance risk and uneven thermal contact resistance.")
T(12, 37, "3. Fragmented Board-to-Board and Multi-Loop Sealing")
T(12, 38, f"The {PCB_N} separate PCBs and the split-off LEM sensor hinder automation, while "
          "four cooler gaskets and four power-module gaskets multiply the failure modes "
          "of the helium leak test.")
T(12, 42, "Horizon 1: Quick-Win SKU and Tooling Rationalization")
T(12, 43, "4-6 Weeks")
T(12, 39, "Unify the asymmetric 183 mm and 191 mm PPA brackets to remove one mold, "
          "standardize the 6.3 mm and 8.2 mm cooler plates, and replace the three die-cut "
          "TIM pads with a single dispensed gel.")
T(12, 44, "Horizon 2: Material & Sub-Assembly Integration")
T(12, 45, "6-10 Weeks")
T(12, 40, f"Merge the {LOCK_N} steel locators into a molded carrier frame, convert the "
          f"{BOTTOM_KG} kg cast bottom cover to stamped AW5754, unify the TPV seals into "
          "EPDM, and integrate the LEM sensor onto the main PCB.")
T(12, 46, "Horizon 3: Next-Gen Architecture Trade-Off")
T(12, 47, "Platform Gen+1")
T(12, 41, f"Evaluate three direct-cooled half-bridge modules with a housing-integrated "
          f"aluminium water jacket to eliminate the four copper plates, {TIM_N} TIMs, "
          f"{LOCK_N + 8 + CLAMP_N} clamp parts, and about half of the internal fasteners.")

# ============================================================ save
_total, _pages = renumber_footers(prs)
prs.save(str(OUT))
print(f"OK  {OUT}")
print(f"    identity  = {YEAR} {CAR} {TRIM} / {PART} / {ASSY_PN}")
print(f"    slides = {len(prs.slides)}")
print(f"    VA check = {PDC} + {PDOH_PAC} + {MOH} = {VA_CHECK} (target {L2})")
print(f"    method    = {M2_AMT} + {M4_AMT} + {M5_AMT} + {RES_AMT} = "
      f"{round(M2_AMT+M4_AMT+M5_AMT+RES_AMT,2)} (L1 {L1})")
print(f"    func ROWS = {ROW1} + {ROW2} + {ROW3} + {ROW4} = "
      f"{round(ROW1+ROW2+ROW3+ROW4,2)} (L1 {L1})")
print(f"    INV+Box   = {INV_AMT} + {BOX_AMT} = {round(INV_AMT+BOX_AMT,2)}")
if _IDENTITY_CHANGED:
    print("    WARN identity differs from the reference product: the benchmark prose on "
          "slides 2/3/8/9/12 still describes the rear-inverter teardown and must be "
          "rewritten before this deck is shown.")
if missing:
    print("    MISSING:", missing)