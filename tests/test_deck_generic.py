"""Generic deck generator + demo JSON: one data file drives the whole deck.

The failure mode this test locks out: the generic generator (build_deck_generic.py)
copies the EX90 reference PPTX and rewrites text from a JSON data file, so any
reference string the JSON forgets to override silently keeps describing the
reference car. The demo JSON is the contract every new user data file must match,
so this test runs the **real generator through its CLI**, reads the deck back,
and asserts structure (12 slides, table row counts, D-grid cards) plus absence of
EX90 contamination and presence of the demo identity / formatted numbers.

Run:  py -3 tests/test_deck_generic.py
"""
from __future__ import annotations

import subprocess
import sys
import tempfile
from pathlib import Path

from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
TOOLS = ROOT / "tools"
GENERIC = TOOLS / "build_deck_generic.py"
DATA = ROOT / "samples" / "deck-demo.json"

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, ok, detail))


def slide_texts(prs):
    """Yield (slide_index_1based, shape_pos, text) for every non-empty text shape."""
    for i, slide in enumerate(prs.slides, 1):
        for pos, sh in enumerate(slide.shapes):
            texts = []
            if sh.has_text_frame and sh.text_frame.text.strip():
                texts.append(sh.text_frame.text)
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            texts.append(cell.text)
            for t in texts:
                yield i, pos, t


def run_generator(out: Path, extra: list[str]) -> tuple[int, str]:
    cmd = [sys.executable, "-X", "utf8", str(GENERIC),
           "--data", str(DATA), "--out", str(out), *extra]
    p = subprocess.run(cmd, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def table_rows(prs, slide_no, shape_pos):
    sh = list(prs.slides[slide_no - 1].shapes)[shape_pos]
    assert sh.has_table
    return len(sh.table.rows)


def main() -> int:
    if not GENERIC.exists() or not DATA.exists():
        print("  SKIP  generic generator or demo JSON not present (fresh clone)")
        print("全部通过（跳过）")
        return 0

    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "demo.pptx"
        rc, log = run_generator(out, [])
        check("runs", rc == 0, log[-400:] if rc else "")
        if rc:
            return 1

        check("prints-identity", "identity" in log and "Demo EV" in log,
              [l for l in log.splitlines() if "identity" in l][:1])

        prs = Presentation(str(out))
        check("slide-count", len(prs.slides) == 12, str(len(prs.slides)))

        # table row counts (header + data rows), mirroring the demo JSON schema
        check("C-table-7-rows", table_rows(prs, 7, 15) == 1 + 7,
              str(table_rows(prs, 7, 15)))
        check("M-table-5-rows", table_rows(prs, 9, 18) == 1 + 5,
              str(table_rows(prs, 9, 18)))
        check("MAT-table-8-rows", table_rows(prs, 10, 16) == 1 + 8,
              str(table_rows(prs, 10, 16)))

        # D-grid: exactly 9 cards, badges D01..D09
        s11 = prs.slides[10]
        badges = [sh.text_frame.text.strip() for sh in s11.shapes
                  if sh.has_text_frame and sh.text_frame.text.strip().startswith("D0")]
        check("D-9-cards", len(badges) == 9, f"badges={badges}")
        check("D-badges-D01..D09",
              sorted(badges) == [f"D{i:02d}" for i in range(1, 10)],
              f"badges={badges}")

        texts = [t for _, _, t in slide_texts(prs)]
        joined = "\n".join(texts)

        # zero reference identity may survive
        leftovers = [t.replace("\n", " | ")[:90]
                     for t in texts if any(b in t for b in
                                           ("Volvo", "EX90", "A282", "DC-DC"))]
        check("no-reference-identity", not leftovers, f"{leftovers[:4]}")

        # zero EX90-specific content may survive anywhere (text + table cells).
        # 'MOSFET' / 'DBC' are deliberate demo words, so ban only EX90 tokens.
        ex90_tokens = ("173 kW", "127 kW", "380 kW", "Twin Motor", "AWD",
                       "4.9 s", "7.25 g", "Samwha", "Eolane", "rear-axle",
                       "A2822800174", "PPA-GF35", "AC44300", "8,570", "9,120")
        leaks = [t.replace("\n", " | ")[:90]
                 for t in texts if any(b in t for b in ex90_tokens)]
        check("no-ex90-content", not leaks, f"{leaks[:4]}")

        # the demo identity must be visible
        check("shows-demo-car", "Demo EV" in joined)
        check("shows-demo-part", "OBC" in joined)
        check("shows-demo-pn", "DEMO-0001" in joined)

        # formatted numbers from the demo data must render
        check("S1-formatted", "1,200.00" in joined)
        check("L1-formatted", "1,050.00" in joined)
        check("L2-formatted", "150.00" in joined)

        # layer mass split closes to the assembly mass (LYR1+LYR2+LYR3 = MASS_ASSY)
        check("LYR-closure",
              "~1.10 kg" in joined and "~0.70 kg" in joined and "~1.40 kg" in joined,
              [t for t in texts if "LAYER" in t or t.startswith("~")][:3])

        # header overrides removed 'EX90' from the M/MAT table headers
        check("hdr-override-M", "Demo EV Teardown Implementation" in joined)
        check("hdr-override-MAT", "Demo EV Material Specification" in joined)

        # slide 3 powertrain table (shape 29) is fully data-driven
        s3t = list(prs.slides[2].shapes)[29]
        cells = [s3t.table.cell(r, c).text
                 for r in range(len(s3t.table.rows))
                 for c in range(len(s3t.table.columns))]
        check("slide3-powertrain-table",
              all(x in cells for x in ("Drive Mode", "GT Std", "GT Performance",
                                       "150 kW", "200 kW", "360 kW / 4.6 s")),
              f"cells={cells}")

        # slide 8 M-cards: the four description slots (51/55/59/63) and the
        # four 'Industry Benchmark' label slots (52/56/60/64) are all filled
        s8 = list(prs.slides[7].shapes)
        m_desc_slots = [51, 55, 59, 63]
        m_bench_lab_slots = [52, 56, 60, 64]
        m_filled = [s8[i].text_frame.text.strip() for i in m_desc_slots]
        m_bench = [s8[i].text_frame.text.strip() for i in m_bench_lab_slots]
        check("m-cards-desc-filled",
              all(t and not any(b in t for b in ex90_tokens) for t in m_filled),
              f"m_desc={m_filled}")
        check("m-cards-bench-labels",
              all(t == "Industry Benchmark" for t in m_bench),
              f"m_bench={m_bench}")

        # page footers renumbered to 12-page deck, in slide order
        footers = [(i, t) for i, _, t in slide_texts(prs)
                   if t.startswith("Slide ") and "/" in t]
        nums = [t.split()[1] for i, t in sorted(footers, key=lambda ft: ft[0])]
        check("footers-sequential",
              nums == [str(i) for i in range(2, 12)],
              f"footers={[t for _, t in footers]}")

    fails = [r for r in RESULTS if not r[1]]
    for name, ok, detail in RESULTS:
        print(f"  {'PASS' if ok else 'FAIL'} {name}" + (f"  {detail}" if not ok else ""))
    print("=" * 60)
    print(f"deck-generic：{len(RESULTS) - len(fails)}/{len(RESULTS)} 通过")
    if fails:
        return 1
    print("全部通过")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
