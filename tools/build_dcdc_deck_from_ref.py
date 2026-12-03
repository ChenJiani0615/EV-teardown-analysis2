"""EX90 Ultra DC-DC Converter deck - built by relabelling the reference deck.

Strategy requested by the user: copy the reference PPTX
(data/referance/Volvo_EX90_Rear_Inverter_Benchmark_&_Should-Cost_Analysis.pptx)
and rewrite its content in place, so every layout, icon, shape-drawn bar chart
and table keeps the exact geometry of the reference file.

Only three kinds of mutation happen:
  1. paragraph / table-cell text is replaced (run formatting preserved by
     copying the original <a:rPr> into the rebuilt runs);
  2. a few bar-chart rectangles are re-sized to the DC-DC splits;
  3. the exploded-view photo on slide 5 is swapped for the DC-DC teardown photo.

All numbers come from the CONST block below, which is traced to
reports/EX90_DCDC_ShouldCost_Analysis.md (v3) and reports/ex90-dcdc-benchmark.md (v3).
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
from deck_pages import clone_slide, renumber_footers, remove_d_cards, sync_table_rows

# ============================================================ CONST BLOCK
L1, L2, S1 = 734.82, 67.82, 802.63
L1_LOW, L1_HIGH = 258.32, 1087.18
DEP, LAB, EOL, CONS = 50.00, 9.15, 6.67, 2.00

BOM_ROWS, LEAF_N, STD_N, PHYS_N = 35, 21, 14, 105
MASS, MASS_ASSY = 4.560, 4.545
VERIFIED_COV, CLASSCD, CLASSCD_AMT = 0, 68.33, 502.12
CLASSCD_N = 24
L1_SH = round(L1 / S1 * 100, 1)                      # 91.6
L2_SH = round(100 - L1_SH, 1)                        # 8.4  (single source for every slide)

BU_N, BU_AMT, BU_MAT, BU_PROC = 10, 209.85, 108.24, 54.30
BU_OH = round(BU_AMT - BU_MAT - BU_PROC, 2)          # 47.31
EV_N, EV_AMT = 25, 524.96
MARKUP_CHAIN = 1.291

PCBA_AMT, PCBA_SH = 355.85, 48.43
HOUSE_AMT, HOUSE_SH = 152.82, 20.80
MAG_AMT, MAG_SH = 60.00, 8.17
EMC_AMT, EMC_SH = 38.71, 5.27
NONPCBA_AMT = round(L1 - PCBA_AMT, 2)                # 378.97
NONPCBA_SH = round(100 - PCBA_SH, 2)                 # 51.57
BAL_AMT = round(L1 - PCBA_AMT - HOUSE_AMT - MAG_AMT - EMC_AMT, 2)   # 127.44
BAL_SH = round(BAL_AMT / L1 * 100, 2)                                # 17.34

FAST_PN, FAST_PCS, FAST_KG, FAST_AMT = 14, 77, 0.158, 9.12
FAST_CNT_SHARE, FAST_COST_SHARE, FAST_UNIT = 73.3, 1.2, 0.12
FAST_MAT_MAX = 3.70

COVERS, COVERS_SHARE = 3.006, 66.1
BOTTOM_KG, BOTTOM_SHARE, TOP_KG, TOP_SHARE = 1.909, 42.0, 1.097, 24.1
PCB2_KG, PCB2_SHARE, PCB2_ITF = 0.692, 15.2, 31
TIM_KG, TIM_QTY = 0.107, 3
FERRITE_KG, CU_KG = 0.196, 0.261
M_FERRITE, M_FERRITE2 = 0.100, 0.096          # Ferrite Core x2 / Ferrite Core 2 (leaves csv)
ALLOY, ASSY_DIM, DENSITY = "AC44300", "295 x 333 x 102.6", 0.47
SCREW_N, NUT_N, ORING_N = 64, 4, 9
SEAL_PTS, SEAL_PARENTS = 12, 7          # Sheet A / M09: 2 gaskets + 9 O-rings + 1 breather
SEAL_SKU = 7                            # 2 gaskets + 4 O-ring IDs + breather (Sheet C / C06)
ORING_IDS, THREAD_SIZES = 4, "M3-M6"
SPRING_PCS, SPRING_WIRE, SPRING_FREE = 4, 1.19, 38.1   # Sheet A / M08
MIXED_SHARE, EE_SHARE, ASSY_UNDECOMP_SHARE = 70.4, 22.1, 93.0
TAKT_MIN, TAKT_PER_ACT, ACT_N = 12.2, 9.5, 77
SENS_PCBA, SENS_PCBA_SH = 533.77, 72.6

# leaf masses reused by several slides (all from dcdc-leaves-v3.csv)
M_TERM_IN, M_TERM_OUT = 0.031, 0.085
M_BUSBAR, M_BUSBAR2 = 0.108, 0.037
M_PCB, M_PIPE, M_GASKET, M_GASKET2, M_PLUG, M_BREATHER = 0.057, 0.011, 0.015, 0.004, 0.014, 0.002
M_JUMPER, M_SPRING, M_CAP, M_INDUCTOR = 0.025, 0.015, 0.001, 0.143
# exploded-view layer totals: a partition of every leaf in the Assy node,
# so LYR1 + LYR2 + LYR3 == MASS_ASSY exactly (springs sit outside the node)
LYR1 = TOP_KG + M_BUSBAR + M_BUSBAR2 + M_TERM_IN + M_TERM_OUT + M_PLUG + M_BREATHER + M_JUMPER
LYR2 = PCB2_KG + M_PCB + M_CAP + TIM_KG + M_INDUCTOR
LYR3 = BOTTOM_KG + FERRITE_KG + M_GASKET + M_GASKET2 + 2 * M_PIPE
# these three must partition the Assy node exactly (checked in the build output)
LYR_SUM = round(LYR1 + LYR2 + LYR3, 3)
# reference-inverter stamped cover (reports/ex90-rear-inverter-benchmark.md, M09)
REF_TOP_KG, REF_TOP_T = 0.167, 1.3
REF_TOP_RATIO = round(TOP_KG / REF_TOP_KG, 1)

ASSY_PN = "A2822800033"

# ---- identity: comes from the user's prompt on every run, never hardcoded ----
CAR = "Volvo EX90"              # 车名（含品牌）
YEAR = "2025"                  # 年款
TRIM = "Ultra"                 # 配置
PART = "DC-DC Converter"        # 部件名（版式与参考稿同结构才可沿用）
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
OUT = ROOT / "reports" / "EX90_DCDC_Deck_EN.pptx"
EXPLODE = (ROOT / "photos" / "ex90-ultra-DCDC" / "DCDC Converter" /
           "DCDC Converter" / "00_DC-DCConverterAssembly_DC-DCConverter (2).jpg")
if not EXPLODE.exists():
    for p in (ROOT / "photos" / "ex90-ultra-DCDC").rglob("*.jpg"):
        if "DC-DC" in p.name or "DC-DC" in p.parent.name:
            EXPLODE = p
            break

# two vehicle exterior photos - supplied per run, never hardcoded for a new car
VEHICLE_PHOTOS: list[Path] = []


# ============================================================ CLI
def parse_args(argv=None):
    """Image inputs are per-run parameters; nothing about the new car is in code."""
    ap = argparse.ArgumentParser(
        description="Build the DC-DC deck by relabelling the reference deck.")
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
    """value = str (single line) or list of str (multi-line paragraph)."""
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
    """Replace the text of existing runs one-by-one (keeps each run's own size).

    Falls back to rebuild_par when the run count does not match.
    """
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
    """Append n copies of the last table row (keeps cell formatting), grow the frame."""
    tbl = shape.table._tbl
    for _ in range(n):
        trs = tbl.findall(qn("a:tr"))
        trs[-1].addnext(deepcopy(trs[-1]))
    shape.height = Emu(int(sum(r.height for r in shape.table.rows)))


def set_rows_h(shape, h):
    """Force every row of a table to the same height and re-sync the frame height."""
    for r in shape.table.rows:
        r.height = Inches(h)
    shape.height = Emu(int(sum(r.height for r in shape.table.rows)))


def stripe_rows(shape):
    """Re-apply the deck's zebra fill after rows have been cloned."""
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


def dup_shape(slide, shape):
    """Deep-copy a shape into the same slide, giving it a fresh shape id."""
    ids = [int(e.get("id")) for e in slide.shapes._spTree.iter()
           if e.tag == qn("p:cNvPr") and e.get("id")]
    nid = max(ids) + 1
    el = deepcopy(shape._element)
    slide.shapes._spTree.append(el)
    cNvPr = el.find(".//" + qn("p:cNvPr"))
    if cNvPr is not None:
        cNvPr.set("id", str(nid))
        cNvPr.set("name", f"{shape.name} {nid}")
    for cand in slide.shapes:
        if cand._element is el:
            return cand
    raise RuntimeError("dup_shape: clone not found")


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


def add_text(slide, x, y, w, h, text, pt, bold=False, color=None, italic=False):
    """New plain text box (no fill, no outline) with Inter runs."""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    par = tf.paragraphs[0]
    run = par.add_run()
    run.text = text
    run.font.size = Pt(pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = "Inter"
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return box


# ============================================================ copy + open
_ARGS = parse_args()
if _ARGS.out:
    OUT = _ARGS.out
if _ARGS.explode:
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

# The layout can be reused for any product, but the benchmark prose below is
# written for this DC-DC converter. Changing the identity without rewriting that
# prose produces a deck that is geometrically right and factually wrong.
_IDENTITY_CHANGED = (CAR, PART) != ("Volvo EX90", "DC-DC Converter")

OUT.parent.mkdir(parents=True, exist_ok=True)
shutil.copyfile(REF, OUT)
prs = Presentation(str(OUT))
missing = []


def S(i):
    return prs.slides[i]


def T(slide_no, shape_no, value):
    """Set text on a shape; tolerate missing indices by recording them."""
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
T(1, 19, f"Target: {YEAR} {CAR} {TRIM} (Assy P/N {ASSY_PN})")
T(1, 20, "Benchmark v3 & Should-Cost v3")
T(1, 17, [f"{CAR} {PART}", "Product & Should-Cost Benchmark"])
set_runs(TB(1, 17), [f"{CAR} {PART}", "Product & Should-Cost Benchmark"])
T(1, 18, "Comprehensive teardown dissection, bottom-up & benchmark should-cost modeling "
         "(MAT & VA), and design-to-cost (DtC) insights across mechanical, material, and "
         "assembly domains.")
T(1, 21, "Two PA66-GF30 plastic coolant pipes (Araymond); no cold-plate part number exists. "
         "3x thermal paste (0.107 kg) is the only thermal interface in the data.")
T(1, 22, f"{LEAF_N} metered leaf SKUs + {STD_N} fastener SKUs / {FAST_PCS} pcs "
         f"({FAST_KG:.3f} kg already included in {MASS_ASSY:.3f} kg).")
T(1, 23, f"{L1_SH}% Purchased MAT (L1: {L1:,.2f} CNY) + {L2_SH}% Integration VA Scenario "
         f"(L2: {L2:,.2f} CNY).")
T(1, 30, "Stage Form Unverified, No Cold Plate")
T(1, 33, f"{BOM_ROWS} Rows ({PHYS_N} Pcs) | {MASS_ASSY:.3f} kg")
T(1, 36, f"{S1:,.2f} CNY / Unit")

# ============================================================ SLIDE 2 - summary
T(2, 11, FOOT)
T(2, 18, f"{CAR.upper()} {PART.upper()} PRODUCT BENCHMARK")
T(2, 20, f"Assy P/N: {ASSY_PN}")
T(2, 21, f"{MASS_ASSY:.3f} kg | {BOM_ROWS} BOM Rows ({PHYS_N} Pcs)")
T(2, 29, "Unlocated Power Stage, Cover-Dominated Mass")
T(2, 30, "No MOSFET, power module or cold-plate part number appears in the BOM; cooling is "
         f"two PA66-GF30 plastic pipes. Two die-cast Al covers ({COVERS:.3f} kg) plus PCB 2 "
         f"({PCB2_KG} kg, {PCB2_ITF} interfaces) carry almost everything else.")
T(2, 31, "Mass & Component Distribution")
T(2, 32, f"{MASS_ASSY:.3f} kg across {LEAF_N} metered leaf SKUs + {STD_N} fasteners "
         f"({FAST_PCS} pcs, {FAST_KG:.3f} kg included; {FAST_AMT:.2f} CNY / {FAST_COST_SHARE}% "
         f"of L1). Two Al covers ({COVERS:.3f} kg) represent {COVERS_SHARE}% of weight.")
T(2, 34, f"{S1:,.2f} CNY")
T(2, 35, f"S0 (L1): {L1:,.2f} (Low {L1_LOW:,.2f} / High {L1_HIGH:,.2f})")
T(2, 36, f"PURCHASED MAT (L1: {L1_SH}%)")
T(2, 37, f"{L1:,.2f} CNY")
T(2, 38, f"PCBA: {PCBA_AMT:,.2f} ({PCBA_SH}%) + Covers: {HOUSE_AMT:,.2f} ({HOUSE_SH}%)")
T(2, 39, f"INTEGRATION VA (L2: {L2_SH}%)")
T(2, 40, f"{L2:,.2f} CNY")
T(2, 41, f"Depr {DEP:.0f} + Assy {LAB:.2f} + EOL {EOL:.2f} + Cons {CONS:.2f}")
T(2, 42, "Hardware Consolidation: Merge the TPV/TPS gaskets (O02) and unify the 9 O-ring "
         "diameters; put both Cu busbars (Se-Cu58 / C10300) on one stamping route (O04).")
T(2, 43, "Material Optimization: Strip the top-cover foam / steel / adhesive composite (O01); "
         "merge the two ferrite core SKUs (O03); replace 3x thermal paste with preformed pads (O06).")
T(2, 44, f"Process & VA Reduction: {FAST_PCS} fastener actions = {FAST_CNT_SHARE}% of part count "
         f"for {FAST_COST_SHARE}% of L1; cut the 31-point torque sequence and the paste dispensing step.")
T(2, 45, "Model Calibration: RFQ the two PCBA lines (48.4% of L1 on one Class C factor); "
         "locate the power stage first (evidence request #1) - until it is found, the thermal "
         "path carries no cost model.")

# ============================================================ SLIDE 3 - vehicle & product
T(3, 16, f"{YEAR} {CAR} {TRIM}")
T(3, 17, FOOT)
T(3, 25, f"Vehicle & Product Introduction: {CAR} {PART}")
T(3, 34, f"Vehicle Platform: {CAR}")
T(3, 35, BODY)
T(3, 37, DIMS)
T(3, 38, WHEELBASE)
T(3, 40, BATTERY)
T(3, 41, CHARGE)
T(3, 26, "Role in the 12 V net: steps the HV pack down to the 12 V board net. A Tier-2/3 "
         "purchased assembly on SPA2 - not a traction component, so its cost driver is the "
         "board, not the die.")
T(3, 27, "Supplier coverage: PCB 2 = Guangdong Kingshine; PCB = Lear/Skytech; coolant pipes = "
         "Araymond; breather = Gore. Covers, busbars, terminals and inductors carry no "
         "Manufacturer field at all.")
T(3, 43, f"Product Profile: {PART} Assy")
T(3, 44, f"OEM P/N: {ASSY_PN} | Standalone {PART}")
T(3, 46, f"{MASS_ASSY:.3f} kg")
T(3, 48, f"{ASSY_DIM} mm (~{DENSITY} g/cm3)")
T(3, 50, "No part number in BOM (form not identifiable)")
T(3, 52, f"3x Thermal Paste ({TIM_KG} kg) + 2x PA66-GF30 Pipes")
T(3, 54, f"{FERRITE_KG} kg Ferrite (2 cores + in-cover insert)")
T(3, 56, f"2x PCBs (PCB 2: {PCB2_KG} kg / {PCB2_ITF} itf; PCB: {M_PCB} kg / 8 itf)")

# ============================================================ SLIDE 4 - spatial BOM
T(4, 28, f"{BOM_ROWS} BOM Rows | {PHYS_N} Parts | {FAST_PCS} Actions")
T(4, 29, FOOT)
T(4, 36, "SPATIAL BOM & SUB-ASSEMBLY ARCHITECTURE")
T(4, 37, f"Exploded System Dissection (Assy {ASSY_PN})")
T(4, 41, "Top Cover, HV Path & Sealing")
T(4, 42, f"Top Cover {TOP_KG} kg | 10x M5x16")
T(4, 43, "PE foam + steel + adhesive")
T(4, 44, "Core Power Stage & Thermal Path")
T(4, 45, f"PCB 2 {PCB2_KG} kg | {PCB2_ITF} interfaces")
T(4, 46, f"3x TIM ({TIM_KG} kg)")
T(4, 47, "Base, Ferrite Insert & Fasteners")
T(4, 48, f"{ORING_N} O-rings | 2 gaskets")
T(4, 49, f"{FAST_PCS} fasteners | {FAST_KG:.3f} kg")
T(4, 50, "LAYER 1: UPPER & HV PATH")
T(4, 51, f"~{LYR1:.2f} kg")
T(4, 52, "LAYER 2: CORE POWER & THERMAL")
T(4, 53, f"~{LYR2:.2f} kg")
T(4, 54, "LAYER 3: BASE & SEALING")
T(4, 55, f"~{LYR3:.2f} kg")
T(4, 56, f"Top Cover {TOP_KG} kg ({TOP_SHARE}%)")
T(4, 57, f"Al {ALLOY} die-cast top cover, {TOP_KG} kg = {TOP_SHARE}% of mass; PE foam + steel "
         "insert + adhesive are bonded in - the deepest cavity of the 102.6 mm stack.")
T(4, 58, "HV Busbar Network")
T(4, 59, f"2 Cu busbar SKUs, {round(M_BUSBAR + M_BUSBAR2, 3)} kg: Se-Cu58 machined "
         f"({M_BUSBAR} kg) + C10300 stamped ({M_BUSBAR2} kg); the two alloys split by process, "
         "not by function.")
T(4, 60, "HV Terminals, Plug & Breather")
T(4, 61, f"Terminal In {M_TERM_IN} kg (M5x16) / Out {M_TERM_OUT} kg (M5x16 + M6x14.1), "
         "1 O-ring each; Plug + Gore breather are hand-seated, tool-free.")
T(4, 62, "PCB 2 - The Main Board")
T(4, 63, f"PCB 2, 290 x 233 x 37.3 mm, {PCB2_KG} kg, {PCB2_ITF} interfaces. The power stage "
         "carries no part number in the data source, so its form cannot be identified.")
T(4, 64, "Thermal Paste x3 & Cooling Pipes")
T(4, 65, f"{TIM_QTY}x thermal paste, {TIM_KG} kg total (~35.7 g/point) - the only TIM. "
         "2x PA66-GF30 coolant pipes (Araymond), 2 O-rings and 2 screws each.")
T(4, 66, "Inductors & Signal Board")
T(4, 67, f"Inductor x2 (0.143 kg total, 160 x 82 x 20.5 mm) + PCB {M_PCB} kg with 8 interfaces; "
         "Jumper Harness 15.49 CNY is the only cable assembly.")
T(4, 68, f"Bottom Cover {BOTTOM_KG} kg ({BOTTOM_SHARE}%)")
T(4, 69, f"Al {ALLOY} die-cast bottom cover, {BOTTOM_KG} kg = {BOTTOM_SHARE}% of mass; carries "
         "the ferrite insert seat and has no interface count of its own.")
T(4, 70, "Formed Gaskets & O-rings")
T(4, 71, f"Gasket TPV + Gasket 2 TPS (passive, no fasteners) + {ORING_N} O-rings across 4 "
         "diameters; FIPG sealant is assumed 0 in the cost model.")
T(4, 72, "Fastener Pack & Mounting")
T(4, 73, f"{FAST_PN} fastener SKUs / {FAST_PCS} pcs / {FAST_KG:.3f} kg = {FAST_AMT:.2f} CNY "
         f"({FAST_COST_SHARE}% of L1, {FAST_CNT_SHARE}% of part count); 4 springs 0.015 kg sit "
         "outside the Assy node.")

# ============================================================ SLIDE 5 - exploded photo
T(5, 6, "SPATIAL BOM & SUB-ASSEMBLY ARCHITECTURE")
T(5, 7, f"Exploded System Dissection (Assy {ASSY_PN})")
T(5, 5, f"{BOM_ROWS} BOM Rows | {PHYS_N} Parts | {FAST_PCS} Actions")
# the slot geometry belongs to the reference layout; only the bitmap changes
if EXPLODE.exists():
    replace_exploded_photo(S(4), EXPLODE)
else:
    print(f"    WARN exploded photo missing, keeping the reference one: {EXPLODE}")

# vehicle exterior photos: two slots, two angles, left then right
if VEHICLE_PHOTOS:
    replace_vehicle_photos(S(2), VEHICLE_PHOTOS)
    if len(VEHICLE_PHOTOS) == 1:
        print("    NOTE only one vehicle photo given - both slots reuse it")

# ============================================================ SLIDE 6 - cost dissection
T(6, 17, f"S1 Base: {S1:,.2f} CNY (L1: {L1:,.2f} + L2: {L2:,.2f})")
T(6, 18, f"Confidential | Model Coverage: 100.0% | Verified Price Coverage: {VERIFIED_COV}% | "
         f"Class C+D Share: {CLASSCD}% of L1 ({CLASSCD_AMT:,.2f} CNY)")
# page number on this slide is rewritten by renumber_footers() at save time
T(6, 25, "SHOULD-COST DISSECTION (EXACT 4-SUMMARY VALUES, CNY / UNIT)")
T(6, 26, "Should-Cost Breakdown: MAT vs. VA")
T(6, 29, "PPC & LEVEL-1 STACK VIEWS (CNY)")
T(6, 30, "MAT vs. VA (S1), Function Split (PCBA vs. Covers), and Pricing Source Split")
set_par(TB(6, 30), 1, "Level 1 = the sum of delivered prices for every leaf part in the BOM "
                      f"({L1:,.2f} CNY / {L1_SH}% of S1), i.e. what it costs to buy each "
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
T(6, 39, f"{BOM_ROWS} Rows / {PHYS_N} Pcs")
T(6, 40, f"Value-Add Dissection: L2 Integration VA ({L2:,.2f} CNY) & L1 Supplier Process")
T(6, 41, f"L2 = {L2_SH}% of S1")
T(6, 42, f"{L1:,.2f}")
T(6, 43, f"L1 MAT ({L1_SH}%)")
T(6, 44, f"{NONPCBA_AMT:,.2f}")
T(6, 45, f"Non-PCBA ({NONPCBA_SH}%)")
T(6, 46, f"{PCBA_AMT:,.2f}")
T(6, 47, f"PCBA ({PCBA_SH}%)")
T(6, 50, "Scenario value (integrator unconfirmed)")
T(6, 51, "*AC01: Mat split pending; AC02: Bare PCB")
T(6, 52, "ELECTRONICS - PCB / PCBA x2 (Class C, area x factor)")
T(6, 53, f"{PCBA_AMT:,.2f} CNY ({PCBA_SH}%)")
T(6, 55, f"HOUSING - Bottom Cover 50.20 + Top Cover 31.28 + Die-Cast Process & Inserts "
         f"{round(HOUSE_AMT - 50.20 - 31.28, 2)}")
T(6, 56, f"{HOUSE_AMT:,.2f} CNY ({HOUSE_SH}%)")
T(6, 58, "BALANCE - HV 30.28 + Cooling 26.17 + E-Parts 26.46 + Signal 15.49 + Sealing 29.04")
T(6, 59, f"{BAL_AMT:,.2f} CNY ({BAL_SH}%)")
T(6, 61, f"MAGNETICS & EMC - Inductors {MAG_AMT:,.2f} + Ferrite/EMC {EMC_AMT:,.2f}")
T(6, 62, f"{round(MAG_AMT + EMC_AMT, 2):,.2f} CNY ({round(MAG_SH + EMC_SH, 2)}%)")
T(6, 64, "Level 2 Integration VA")
T(6, 65, f"{L2:,.2f} CNY")
T(6, 66, f"L1 Bottom-Up ({BU_N} SKUs)")
T(6, 67, f"{BU_AMT:,.2f} CNY")
T(6, 68, "Line Equip. Depreciation:")
T(6, 69, f"{DEP:,.2f} CNY")
T(6, 70, f"Final Assy Labor ({TAKT_MIN} min):")
T(6, 71, f"{LAB:,.2f} CNY")
T(6, 72, "Unit EOL Test (5.0 min):")
T(6, 73, f"{EOL:,.2f} CNY")
T(6, 74, "Aux Consumables (FIPG=0):")
T(6, 75, f"{CONS:,.2f} CNY")
T(6, 76, "Material Input:")
T(6, 77, f"{BU_MAT:,.2f} CNY")
T(6, 78, "Supplier Process VA:")
T(6, 79, f"{BU_PROC:,.2f} CNY")
T(6, 80, "Supplier OH/SG&A/Profit:")
T(6, 81, f"{BU_OH:,.2f} CNY")
T(6, 82, f"(Included inside L1 {L1:,.2f})")
T(6, 83, f"{round(BU_AMT / L1 * 100, 1)}% L1")
T(6, 87, f"{L2:,.2f}")
T(6, 88, f"{EOL:,.2f}")
T(6, 89, f"EOL+Cons ({round((EOL + CONS) / L2 * 100, 1)}%)")
T(6, 90, f"{LAB:,.2f}")
T(6, 91, f"Assy ({round(LAB / L2 * 100, 1)}%)")
T(6, 92, f"{DEP:,.2f}")
T(6, 93, f"Line Depr ({round(DEP / L2 * 100, 1)}%)")

# bar 2 = PCBA vs non-PCBA (total height 2.69 in, top at 3.58)
_tot_h = 2.69
_top_h = round(_tot_h * NONPCBA_SH / 100, 3)
_bot_h = round(_tot_h - _top_h, 3)
resize(TB(6, 7), h=_top_h)
resize(TB(6, 8), y=round(3.58 + _top_h, 3), h=_bot_h)
# progress tracks: scale = amount * 6.951 / L1  (4 rows sum to L1 -> closes)
for idx, amt in ((54, PCBA_AMT), (57, HOUSE_AMT), (60, BAL_AMT),
                 (63, round(MAG_AMT + EMC_AMT, 2))):
    resize(TB(6, idx), w=round(amt * 6.951 / L1, 3))

# ============================================================ SLIDE 7 - C table
T(7, 6, FOOT)
T(7, 14, "Cost Breakdown Insights & DtC Levers (C01-C07)")
_c = TB(7, 15)
_crows = [
    ("C01", f"Covers Are the Cost Body (~{COVERS:.2f} kg Al)",
     f"{COVERS:.3f} kg of {ALLOY} die-cast = {COVERS_SHARE}% of mass; the bottom cover alone is "
     f"{BOTTOM_KG} kg / {BOTTOM_SHARE}%, exposed to Al price (15% swing = 20.83 CNY).",
     "First cost target is the bottom cover - but any should-cost on it stays a guess until the "
     "ferrite insert split is sectioned out."),
    ("C02", f"{PCB2_ITF}-Interface Main Board",
     f"{PCB2_ITF} interfaces on 290 x 233 x 37.3 mm plus 8 on the signal board = 39 fastening "
     "points; each one is a torque action and a test point.",
     "Ask PCBA quotes split by 'board area + points + interfaces' - the only lever that locates "
     "cost to order of magnitude."),
    ("C03", "Fastener Volume, Not Fastener Price",
     f"{FAST_PN} SKUs / {FAST_PCS} pcs cost {FAST_AMT:.2f} CNY = {FAST_COST_SHARE}% of L1 but "
     f"{FAST_CNT_SHARE}% of part count ({FAST_UNIT:.2f} CNY/pc average).",
     f"Value is in action count, tooling and error-proofing - not unit price; the material gain "
     f"is capped at {FAST_MAT_MAX:.2f} CNY."),
    ("C04", "Supplier Field Is Too Thin",
     "13 rows carry a Manufacturer; covers, busbars, terminals and inductors are all blank.",
     "First establish whether the covers are in-house die-cast or bought - that alone decides "
     "whether a die-cast should-cost applies."),
    ("C05", "Cost Drivers Differ From OBCM",
     f"Material groups here: Mixed {MIXED_SHARE}% / EE {EE_SHARE}% (metered magnetics only "
     f"{MAG_SH + EMC_SH:.1f}%). Same car OBCM: Mixed 48.0% / EE 44.0% / Metal 5.0% over "
     "10.737 kg of leaves.",
     "Two complementary units - this one is carried by structure, OBCM by boards and "
     "magnetics - so their levers do not transfer. Group RFQs by driver type: die-casting, "
     "magnetics, PCBA. The rear inverter adds a third group (Metal 30.6%)."),
    ("C06", "Small-Part SKU Count Is Underrated",
     f"{SEAL_SKU} seal SKUs sit under {SEAL_PARENTS} parent parts, plus 6 plastic SKUs; every one "
     "of those parts weighs 1-15 g.",
     f"Small-part savings come from SKU count, not unit price: merging the {ORING_IDS} O-ring IDs "
     "and the TPV/TPS pair pays back in incoming inspection and error-proofing, never in the BOM "
     "line."),
    ("C07", f"Envelope-to-Mass Ratio Only {DENSITY} g/cm3",
     f"The {ASSY_DIM} mm envelope carries {MASS:.3f} kg; the 96 mm deep top cover is roughly "
     "half of the total height.",
     "Splitting the deep cavity into a shallow cover plus an internal bracket can only be "
     "justified by Z-space, not by cost - one part becomes three."),
]
sync_table_rows(_c, len(_crows))
for i, row in enumerate(_crows, start=1):
    for j, v in enumerate(row):
        set_cell(_c, i, j, v)
stripe_rows(_c)
set_rows_h(_c, 0.4985)
resize(TB(7, 2), h=round(float(_c.height) / 914400 + 0.020, 3))
T(7, 20, f"Purchased parts drive {L1_SH}% of S1 ({L1:,.2f} / {S1:,.2f} CNY), led by two PCBA "
         f"lines at {PCBA_SH}% - also sensitivity #1 ({SENS_PCBA:,.2f} CNY, {SENS_PCBA_SH}%). "
         f"Mass is different: covers hold {COVERS_SHARE}%, so weight and cost cut different parts.")
set_font(TB(7, 20), 8.25)

# ============================================================ SLIDE 8 - M01..M04
T(8, 25, FOOT)
T(8, 33, "Mechanical Comparison & Insights: Structure, Thermal & Board Split (M01-M04)")
T(8, 42, "M01 Al Covers")
T(8, 43, f"{COVERS:.3f} kg | {COVERS_SHARE}% of mass")
T(8, 38, "Two Deep Die-Cast Covers vs. Flat Stamped Cover")
T(8, 50, f"{short_car()} Design")
T(8, 52, f"2x {ALLOY} die-cast covers: Top {TOP_KG} kg (deepest point of the 102.6 mm stack) + "
         f"Bottom {BOTTOM_KG} kg, both machined after casting.")
T(8, 53, f"Deep structural die-cast housing + flat {REF_TOP_T} mm stamped Al cover, as used on "
         f"the reference inverter's {REF_TOP_KG} kg top cover.")
T(8, 34, "Insight: the covers are 66.1% of mass AND the cost body - weight-reduction priority #1 "
         "is the 1.909 kg bottom cover, but it has no interface count and must be torn down first.")
T(8, 44, "M02 Embedded Ferrite")
T(8, 45, f"{FERRITE_KG} kg metered")
T(8, 39, "Ferrite Cast Into the Cover vs. Separate Shield")
T(8, 54, f"{short_car()} Design")
T(8, 55, f"Ferrite appears in three places: two separate core SKUs (0.100 / 0.096 kg) plus an "
         f"insert sitting in the bottom cover - {FERRITE_KG} kg metered in total.")
T(8, 57, "Standalone snap/clip ferrite core plus a separate Al shield wall, so the core can be "
         "re-sourced and recycled independently.")
T(8, 35, "Insight: one part fewer and shield continuity by casting - but the insert process cost "
         "and mixed-scrap recycling are unresolved, and the in-cover mass cannot be measured.")
T(8, 46, "M03 Power Stage")
T(8, 47, "No part number")
T(8, 40, "Unlocated Power Stage vs. Baseplate Module")
T(8, 58, f"{short_car()} Design")
T(8, 59, f"No MOSFET, module or cold-plate part number exists in the BOM. {TIM_KG} kg of thermal "
         f"paste x{TIM_QTY} is the only evidence that a heat source exists.")
T(8, 61, "3x half-bridge DBC/AMB modules on a pin-fin baseplate, or 1 module on an Al cold plate "
         "with a 50-100 um TIM layer.")
T(8, 36, "Insight: the largest evidence gap in the whole teardown - locate the 3 paste points and "
         "the device list before any power-stage should-cost is attempted.")
T(8, 48, "M04 Two-Board Split")
T(8, 49, f"{PCB2_ITF} + 8 interfaces")
T(8, 41, "Two-Board Split vs. Single Control/Drive PCB")
T(8, 62, f"{short_car()} Design")
T(8, 63, f"PCB 2 is a 290 x 233 x 37.3 mm board with {PCB2_ITF} interfaces; PCB is a small "
         f"{M_PCB} kg board with 8. Each interface is one assembly action and one test point.")
T(8, 65, "1x control/drive PCB with the sensor integrated on board - the reference inverter needs "
         "4 PCBs, so 2 is already lean for this power class.")
T(8, 37, "Insight: interface count is the under-rated cost item - 31 points on one board is a "
         "torque-sequence and flatness problem, not a BOM problem.")

# ============================================================ SLIDE 9 - M05..M09
T(9, 9, FOOT)
T(9, 17, "Mechanical Comparison & Insights: Cooling, HV & Sealing (M05-M09)")
_m = TB(9, 18)
_mrows = [
    ("M05 Cooling Loop",
     "2x PA66-GF30 plastic coolant pipes (Araymond, 0.011 kg each) + 2 O-rings + 2x M5x12.1 "
     "each. No cold plate, no water jacket, no coolant P/N in the BOM.",
     "Al cold plate or extruded channel; die-cast housing with an integrated water jacket.",
     "Implies low loss density - benchmark power density first, or 'plastic pipes' reads as "
     "over-costing. A 10.9 M5 screw on a plastic flange is also over-specified."),
    ("M06 HV Connection",
     f"Busbar Se-Cu58 {M_BUSBAR} kg (machined) + Busbar 2 C10300 {M_BUSBAR2} kg (stamped) + "
     f"Terminal In {M_TERM_IN} / Out {M_TERM_OUT} kg; direct bolted, no HVIL interlock.",
     "HV connector body with HVIL interlock and shielded cable entry.",
     "Cost-first by design: no connector body, no pins, no interlock. Add the HVIL cost back "
     "before comparing serviceability or safety concept."),
    ("M07 Fastener System",
     f"All {SCREW_N} screws Torx (one tool chain), {THREAD_SIZES} thread sizes; 13 rows carry a "
     f"6-Point Tool-Size, 6 rows Hand Removal; {FAST_PN} SKUs / {FAST_PCS} pcs.",
     "Mixed drive forms (Phillips / hex / Torx) as an anti-tamper measure.",
     f"One tool chain pays twice, on the line and in aftersales - a design-rule win rather than a "
     f"part choice. But M4x8 is used on 35 places at 8 mm engagement: check it against plate + "
     "cover thickness, this is a reliability risk, not a cost line."),
    ("M08 Mounting Springs",
     f"{SPRING_PCS} steel wire springs, {SPRING_WIRE} mm wire x {SPRING_FREE} mm free height, "
     f"{M_SPRING} kg. Mounted outside the Assy node, after the seal check.",
     "Rubber isolators or rigid bolted mounting at the body interface.",
     f"A {SPRING_WIRE} mm wire at {SPRING_FREE} mm free height is very soft: the intent is "
     "large-travel tolerance compensation, not isolation. Steel on Al still needs galvanic "
     "protection, and this is the only NVH tuning entry point available."),
    ("M09 Sealing System",
     f"{SEAL_PTS} seal points across {SEAL_PARENTS} parent parts: Gasket TPV + Gasket 2 TPS + "
     f"{ORING_N} O-rings in {ORING_IDS} diameters + Breather; FIPG sealant assumed 0.",
     "One large formed gasket plus a few O-rings.",
     f"Right seal for each interface, all hand-removable - but {SEAL_SKU} SKUs over "
     f"{SEAL_PARENTS} parents invites mixing on the line. Error-proofed packaging is the cheap "
     "immediate fix; merging TPV/TPS and the O-ring IDs pays in management, not in BOM."),
]
sync_table_rows(_m, len(_mrows))
for i, row in enumerate(_mrows, start=1):
    for j, v in enumerate(row):
        set_cell(_m, i, j, v)
stripe_rows(_m)
set_rows_h(_m, 0.60)
resize(TB(9, 2), h=round(float(_m.height) / 914400 + 0.021, 3))
set_runs(TB(9, 19), [f"{COVERS_SHARE}%"])
set_runs(TB(9, 20), ["Two Al Covers Share",
                     f"{COVERS:.3f} kg of {MASS_ASSY:.3f} kg functional BOM"])
set_runs(TB(9, 21), [f"{FAST_PCS} pcs"])
set_runs(TB(9, 22), ["Fastener Count Share",
                     f"{FAST_PCS} of {PHYS_N} physical parts "
                     f"({FAST_CNT_SHARE}% of part count)"])
set_runs(TB(9, 23), [f"{REF_TOP_RATIO}x"])
set_runs(TB(9, 24), ["Top Cover Mass vs. Stamped Ref.",
                     f"{TOP_KG} kg casting vs. {REF_TOP_KG} kg / {REF_TOP_T} mm stamping"])
T(9, 30, f"{short_car()} achieves a genuinely lean bolt-on concept - no HVIL, no cold plate, no connector "
         "body - and one Tool chain (64 Torx screws). Its weakness is the opposite of the reference "
         f"inverter: mass and cost sit in two die-cast covers and two PCBA lines, while "
         f"{ASSY_UNDECOMP_SHARE}% of the mass is still undecomposed in Assembly-type rows.")

# ============================================================ SLIDE 10 - MAT table
T(10, 7, FOOT)
T(10, 15, "Material Application Comparison & Insights (MAT01-MAT08)")
_mat = TB(10, 16)
_matrows = [
    ("MAT01 Al Alloy", f"{ALLOY} only (3.006 kg, {COVERS_SHARE}% of mass) in two die-cast covers.",
     "EN AC-46000 (AlSi9Cu3) or ADC12/A380 for non-structural covers.",
     "One melt parameter, one scrap stream, low-Fe high-elongation. Same alloy as the rear "
     "inverter, unlike OBCM's two alloys - platform consolidation is the easy win."),
    ("MAT02 Ferrite", f"{FERRITE_KG} kg metered (4.3%): 2 core SKUs plus an insert cast into the "
     "bottom cover.",
     "Sintered ferrite ring or nanocrystalline tape core.",
     "True ferrite mass needs a cover teardown, so any tape-core substitution is a design "
     "study, not a cost cut: inductance, DC bias and EMI must be re-qualified before mass can "
     "be claimed."),
    ("MAT03 Copper", f"Se-Cu58 (free-cutting, machined busbar) and C10300 (conductive, stamped) "
     f"coexist - {CU_KG} kg of Cu path in total.",
     "One alloy (C10300 or C1100) on a single stamping route.",
     "If both can go C10300 + stamping: one SKU fewer and one process fewer; verify by "
     "temperature rise only - cheap and certain."),
    ("MAT04 TIM", f"One TIM species, {TIM_KG} kg over {TIM_QTY} points (~35.7 g/point), recorded "
     "under 'Sealants' in the data source.",
     "Grease + pads/PCM by interface class; 50-100 um screen-printed layer.",
     "The species field cannot tell paste from sealant, and ~35.7 g/point is large for grease. "
     "Locate the 3 points - they mark the heat source."),
    ("MAT05 Plastics", "6 plastics, none structural: HDPE cap, PBT breather, PA66-GF30 pipes, PA6 "
     "terminals, TPV/TPS gaskets.",
     "Grade by temperature / insulation class / cost; consolidate families.",
     "Right material at each spot. The merge candidate sits between the HDPE cap and the PA6 "
     "terminals; max operating temperature decides it."),
    ("MAT06 Fastener Grades", "Property class recorded on only 3 of 14 fastener rows (8 on "
     "S0B00100046ABC, 10.9 on S0B50600305A0G); the other 12 rows are blank.",
     "Grade and torque declared on every critical fastener; 8.8 where 10.9 bears on plastic.",
     "A grade gap is a reliability field, not a cost field: the whole fastener pack is "
     f"{FAST_AMT} CNY ({FAST_COST_SHARE}% of L1, {FAST_UNIT} CNY/pc), so re-grading can never pay "
     "for its own validation. It matters because torque values cannot be set without a grade."),
    ("MAT07 Cover Composite", f"The {TOP_KG} kg top cover is a 4-material composite: Aluminium "
     f"{ALLOY} + Foam PE + Steel (grade blank) + Adhesive, forming a 96 mm deep cavity.",
     "Pure Al die-cast cover with a separate acoustic part attached downstream.",
     "The foam is the invisible cost - material, bonding labour and fall-off risk inside a deep "
     "cavity - and a composite cannot be split for recycling. The Steel's position and function "
     "are entirely unknown from the data."),
    ("MAT08 Glue vs Gasket", "The bottom cover declares Sealants (glue), yet separate moulded "
     "gaskets also exist: Gasket TPV 180x132x4 and Gasket 2 TPS 250x300x1.6.",
     "Pick one seal strategy per interface - glue on the casting, gasket on the removable joint.",
     "Glue plus gasket is belt-and-braces for a 333 mm die-cast flatness error, a pragmatic call. "
     "Whether one of the two is redundant can only be settled by sectioning the joint."),
]
sync_table_rows(_mat, len(_matrows))
for i, row in enumerate(_matrows, start=1):
    for j, v in enumerate(row):
        set_cell(_mat, i, j, v)
stripe_rows(_mat)
set_rows_h(_mat, 0.4926)
resize(TB(10, 2), h=round(float(_mat.height) / 914400 + 0.021, 3))
T(10, 17, f"FUNCTIONAL MASS SPLIT ({MASS_ASSY:.3f} KG):")
T(10, 19, f"Al Covers: {COVERS_SHARE}%")
T(10, 20, f"PCB 2: {PCB2_SHARE}%")
T(10, 21, f"Cu Path: {round(CU_KG / MASS_ASSY * 100, 1)}%")
T(10, 22, f"Ferrites & EMC: {round(FERRITE_KG / MASS_ASSY * 100, 1)}%")
T(10, 23, f"Plastics, Seals & Fasteners: {round(100 - COVERS_SHARE - PCB2_SHARE - CU_KG / MASS_ASSY * 100 - FERRITE_KG / MASS_ASSY * 100, 1)}% (residual)")
T(10, 29, f"Two material families dominate: {COVERS_SHARE}% of the mass is one Al die-cast alloy "
          f"and a further {PCB2_SHARE}% is PCB 2. The blind spot is the same as in the mechanical "
          f"view - {ASSY_UNDECOMP_SHARE}% of mass sits in Assembly-type rows that were never "
          "decomposed, so no material model can be closed on them yet.")

# ============================================================ SLIDE 11 - D grid
# Sheet D holds 12 steps (D01-D12), so the reference deck's 3x3 nine-card grid is
# re-flowed to 3 cols x 4 rows: 3 cards are cloned and every card is re-laid out.
T(11, 23, "Confidential | Sheet D records only part no., qty, interface count and fastening "
          "action - NOT sequence, torque, glue volume or cure. D01-D12 order is inferred from "
          "the physical stack-up.")
resize(TB(11, 23), w=11.900)
set_font(TB(11, 23), 7.0)
T(11, 31, "Final Assembly Process Sequence (D01-D12)")
T(11, 22, f"Inferred Stack-Up | {SCREW_N} screws + {NUT_N} nuts across D01-D12")

_s11 = S(10)
_CARD_X = (0.333, 4.597, 8.861)
_CARD_W, _CARD_H = 4.139, 1.4425
_ROW_Y = (1.021, 2.5635, 4.106, 5.6485)
_PAD = 0.157
_IW = 3.825
_ids = {
    "rect": [2 + i for i in range(9)],
    "badge": [11 + i for i in range(9)],
    "ctrl": [32 + i for i in range(9)],
    "icon": [43 + 3 * i for i in range(9)],
    "title": [41 + 3 * i for i in range(9)],
    "desc": [42 + 3 * i for i in range(9)],
    "btxt": [68 + 2 * i for i in range(9)],
    "stat": [69 + 2 * i for i in range(9)],
}
_d = [
    # (title, desc, control+failure, badge, mass|fastener stat)
    ("Bottom Cover + Ferrite Insert",
     f"Load the {BOTTOM_KG} kg die-cast carrier and seat the ferrite insert in its cast pocket. "
     "Largest part in the assembly, and it carries no fastener of its own.",
     "Control: insert seat & retention | Fail: insert falls out, glue voids",
     "D01", f"{BOTTOM_KG} kg | 0 screws"),
    ("Thermal Paste x3 (Dispense)",
     f"Dispense {TIM_QTY} TIM beads ({TIM_KG} kg, ~35.7 g per point) on the cover floor. Line 1 of "
     "the thermal path to the power stage starts here.",
     "Control: bead volume & spread area | Fail: voids, or squeeze-out",
     "D02", f"{TIM_KG} kg | {TIM_QTY} beads"),
    ("PCB 2 Screw-In (31 Points)",
     f"Place PCB 2 ({PCB2_KG} kg, 290x233x37.3 mm) and drive 27x M4x8 + 4x M3x12. All "
     f"{PCB2_ITF} interfaces are screw-fixed, pressed down onto the TIM.",
     f"Control: {PCB2_ITF}-point torque & order | Fail: board warp, bond-line drift",
     "D03", f"{PCB2_KG} kg | {PCB2_ITF} screws"),
    ("Signal PCB Screw-In (8)",
     f"Drive 8x M4x8 into the {M_PCB} kg, 120x96 mm control board. Interface count 8 equals the "
     "screw count exactly.",
     "Control: torque consistency | Fail: board warp, solder stress",
     "D04", f"{M_PCB} kg | 8 screws"),
    ("HV Terminals In / Out",
     "Bolt Terminal In (2x M5x16, 2 O-rings) and Terminal Out (2x M5x16 + 1x M6x14.1, 1 O-ring). "
     "The only step where screws (3) exceed interfaces (2).",
     "Control: O-ring seating & torque | Fail: cut O-ring, seal leak",
     "D05", f"{round(M_TERM_IN + M_TERM_OUT, 3)} kg | 5 screws"),
    ("Cu Busbars + Locking Nuts",
     f"Spin on 3 + 1 self-locking M6 nuts onto the Se-Cu58 and C10300 busbars - the only two "
     "'Screwing On' rows in the whole sheet.",
     "Control: nut lock & contact face | Fail: rising contact resistance",
     "D06", f"{round(M_BUSBAR + M_BUSBAR2, 3)} kg | {NUT_N} nuts"),
    ("Ferrite Core 2 + Jumper",
     "Drive Ferrite Core 2 (4x M4x8.1) and the Jumper Harness (2x M6x20). Interface count 4 and 2 "
     "match the screw count 4 and 2.",
     "Control: no assembly stress on the core | Fail: core crack",
     "D07", f"{round(M_FERRITE2 + M_JUMPER, 3)} kg | 6 screws"),
    ("Coolant Pipes In / Out",
     "Press in the two PA66-GF30 coolant pipes, each with 2x M5x12.1 + 2 O-rings. Grade-10.9 M5 "
     "screws bear on a plastic flange.",
     "Control: flange compression & groove | Fail: flange crack, leak",
     "D08", f"{round(2 * M_PIPE, 3)} kg | 4 screws"),
    ("Gaskets TPV / TPS",
     f"Lay in Gasket TPV (180x132x4, {M_GASKET} kg) and Gasket 2 TPS (250x300x1.6, {M_GASKET2} "
     "kg). No fastener and no interface count - both are passive seals.",
     "Control: position & compression | Fail: misalignment, seal leak",
     "D09", f"{round(M_GASKET + M_GASKET2, 3)} kg | 0 screws"),
    ("Plug + Breather",
     f"Push in the Plug ({M_PLUG} kg) and the Gore breather ({M_BREATHER} kg), one O-ring each. "
     "Both are hand-removable.",
     "Control: O-ring not twisted | Fail: leak, blocked breather",
     "D10", f"{round(M_PLUG + M_BREATHER, 3)} kg | 0 screws"),
    ("Top Cover Closure (10)",
     f"Place the {TOP_KG} kg top cover and torque 10x M5x16 diagonally. 10 interfaces, 10 screws - "
     f"the {ASSY_DIM.split('x')[2].strip()} mm stack is closed here.",
     "Control: flatness & bolt-up order | Fail: deep-cavity warp, seal gap",
     "D11", f"{TOP_KG} kg | 10 screws"),
    ("Leak Test, EOL, 4 Springs",
     f"Run the enclosure leak test first, then mount the {SPRING_PCS} springs ({M_SPRING} kg). "
     "They sit outside the Assy node - after the seal check, not before.",
     "Control: leak rate & spring height | Fail: leak, spring binds",
     "D12", f"{M_SPRING} kg | EOL"),
]
# clone cards so the grid holds exactly len(_d) cards (reference grid = 9)
_need = len(_d)
_clone_n = max(0, _need - 9)
_remove_n = max(0, 9 - _need)
for _ in range(_clone_n):
    for _k in ("rect", "badge", "btxt", "stat", "title", "desc", "ctrl", "icon"):
        dup_shape(_s11, list(_s11.shapes)[_ids[_k][-1]])
        _ids[_k].append(len(_s11.shapes) - 1)
if _remove_n:
    remove_d_cards(_s11, _ids, _remove_n)
for _i, (_title, _desc, _ctrl, _badge, _stat) in enumerate(_d):
    _cx, _cy = _CARD_X[_i % 3], _ROW_Y[_i // 3]
    _sh = list(_s11.shapes)
    _r = _sh[_ids["rect"][_i]]
    resize(_r, x=_cx, y=_cy, w=_CARD_W, h=_CARD_H)
    resize(_sh[_ids["badge"][_i]], x=round(_cx + 0.157, 3), y=round(_cy + 0.098, 3),
           w=0.440, h=0.190)
    resize(_sh[_ids["btxt"][_i]], x=round(_cx + 0.240, 3), y=round(_cy + 0.114, 3),
           w=0.340, h=0.165)
    resize(_sh[_ids["title"][_i]], x=round(_cx + 0.157, 3), y=round(_cy + 0.290, 3),
           w=_IW, h=0.148)
    resize(_sh[_ids["desc"][_i]], x=round(_cx + 0.157, 3), y=round(_cy + 0.452, 3),
           w=_IW, h=0.682)
    resize(_sh[_ids["ctrl"][_i]], x=round(_cx + 0.157, 3), y=round(_cy + 1.158, 3),
           w=_IW, h=0.145)
    _ic = _sh[_ids["icon"][_i]]
    _w0 = float(_ic.width) / 914400
    resize(_ic, x=round(_cx + 0.157, 3), y=round(_cy + 1.180, 3),
           w=round(_w0 * 0.913, 3), h=0.095)
    resize(_sh[_ids["stat"][_i]], x=round(_cx + 2.632, 3), y=round(_cy + 0.114, 3),
           w=1.350, h=0.165)
    T(11, _ids["title"][_i], _title)
    T(11, _ids["desc"][_i], _desc)
    T(11, _ids["ctrl"][_i], _ctrl)
    T(11, _ids["btxt"][_i], _badge)
    T(11, _ids["stat"][_i], _stat)
    set_font(_sh[_ids["btxt"][_i]], 7.5, bold=True)
    set_font(_sh[_ids["title"][_i]], 8.5, bold=True)
    set_font(_sh[_ids["desc"][_i]], 7.5, bold=False)
    set_font(_sh[_ids["ctrl"][_i]], 6.5, bold=True)
    set_font(_sh[_ids["stat"][_i]], 6.8, bold=True)
    set_align(_sh[_ids["stat"][_i]], PP_ALIGN.RIGHT)

# ============================================================ SLIDE 12 - roadmap
T(12, 13, FOOT)
T(12, 22, f"Benchmark Lesson: {FAST_PCS} fastener actions for {FAST_COST_SHARE}% of L1 - the VA "
          "cost sits in part count and inspection, not in unit price.")
T(12, 33, f"1. Screwdriving Density ({FAST_PCS} Fasteners / {FAST_PN} SKUs)")
T(12, 34, f"{FAST_PCS} fastener actions across {FAST_PN} SKUs drive ~{TAKT_MIN} min of assembly, "
          f"but cost only {FAST_AMT:.2f} CNY ({FAST_COST_SHARE}% of L1). Multiple bowl feeders, "
          f"torque spindles and FOD metal-shaving control - the burden is time, not material.")
T(12, 35, "2. Deep-Cavity Closing & TIM Bond-Line")
T(12, 36, f"A 102.6 mm tall stack is closed by a {TOP_KG} kg die-cast cover with 10 screws. "
          f"Casting flatness error competes directly with TIM thickness across a 290 x 233 mm "
          "interface.")
T(12, 37, "3. Multi-Loop Sealing & FOD Risk")
T(12, 38, f"{SEAL_PTS} seal points on {SEAL_PARENTS} parent parts (TPV + TPS + {ORING_N} O-rings "
          f"+ breather) plus {FAST_PCS} fastener actions. Every extra seal loop multiplies "
          "leak-test failure modes and metal-shaving FOD risk.")
T(12, 42, "Horizon 1: Quick-Win SKU & Tooling Rationalization")
T(12, 43, "4-6 Weeks")
T(12, 39, "Strip the top-cover foam/steel/adhesive composite (O01) and merge the TPV/TPS gaskets "
          "(O02) - both low risk, neither re-qualifies the thermal path.")
T(12, 44, "Horizon 2: Material & Sub-Assembly Integration")
T(12, 45, "6-10 Weeks")
T(12, 40, "Replace 3x thermal paste with preformed pads (O06), merge the two ferrite core SKUs "
          "(O03) and put Se-Cu58 / C10300 busbars on one stamping route (O04).")
T(12, 46, "Horizon 3: Next-Gen Architecture Trade-Off")
T(12, 47, "16-24 Weeks")
T(12, 41, f"Challenge PCB 2 area, layer count and interface count against peer boards (O05) - the "
          f"only lever touching {PCBA_SH}% of Level 1, and the highest-risk gate (HV creepage & EMC).")

# ============================================================ save
_total, _pages = renumber_footers(prs)
prs.save(str(OUT))
print(f"OK  {OUT}")
print(f"    identity = {YEAR} {CAR} {TRIM} / {PART} / {ASSY_PN}")
print(f"    slides = {len(prs.slides)}")
print(f"    photo  = {EXPLODE.name} exists={EXPLODE.exists()}")
print(f"    gap    = {round(L1 - PCBA_AMT - HOUSE_AMT - MAG_AMT - EMC_AMT, 2)}")
print(f"    BU     = {BU_MAT} + {BU_PROC} + {BU_OH} = {round(BU_MAT + BU_PROC + BU_OH, 2)}")
print(f"    layers = {LYR1:.3f} + {LYR2:.3f} + {LYR3:.3f} = {LYR_SUM} "
      f"(assy {MASS_ASSY}, delta {round(LYR_SUM - MASS_ASSY, 3)})")
if _IDENTITY_CHANGED:
    print("    WARN identity differs from the reference product: the benchmark prose on "
          "slides 2/3/8/9/12 still describes the DC-DC teardown and must be rewritten "
          "before this deck is shown.")
if missing:
    print("    MISSING:", missing)
