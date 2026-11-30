"""Page-splitting (clone + footer renumber) regression test.

The contract under test:

  * `clone_slide` duplicates a slide 1:1 (geometry + text) and inserts the copy
    immediately after the source;
  * `renumber_footers` makes every "Slide N / M" sequential (first numbered
    page = 2) and sets M to the true count of numbered pages - so after a clone
    the inserted page and every page after it shift by one automatically.

The failure mode this locks out: a page number is hardcoded ("Slide 5 / 11")
in the generators, so a cloned overflow page would leave two pages claiming
the same number and the total would lie.

Run:  py -3 tests/test_deck_pages.py
"""
from __future__ import annotations

import re
import subprocess
import sys
import tempfile
from pathlib import Path

from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
TOOLS = ROOT / "tools"
sys.path.insert(0, str(TOOLS))

from deck_pages import clone_slide, renumber_footers

REF = ROOT / "data" / "referance" / \
    "Volvo_EX90_Rear_Inverter_Benchmark_&_Should-Cost_Analysis.pptx"

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, ok, detail))


def page_numbers(prs):
    """[(slide_index, n, m), ...] for every 'Slide N / M' shape, in slide order."""
    out = []
    for i, slide in enumerate(prs.slides):
        for sh in slide.shapes:
            if sh.has_text_frame:
                m = re.fullmatch(r"Slide\s*(\d+)\s*/\s*(\d+)",
                                 sh.text_frame.text.strip())
                if m:
                    out.append((i, int(m.group(1)), int(m.group(2))))
    return out


def slide_texts(slide):
    return [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]


def main() -> int:
    prs = Presentation(str(REF))

    # --- baseline: 12 slides = cover + 10 numbered pages + exploded view.
    #     numbers run 2..11 / 11 (cover is the implicit page 1; exploded unnumbered).
    base = page_numbers(prs)
    check("baseline-10-numbered", len(base) == 10, str(len(base)))
    check("baseline-numbers", [n for _, n, _ in base] == list(range(2, 12)),
          str([n for _, n, _ in base]))
    check("baseline-total", all(m == 11 for _, _, m in base))

    # --- clone slide index 6 (cost dissection) -> 13 slides
    idx, clone = clone_slide(prs, 6)
    check("clone-inserted-after", idx == 7 and len(prs.slides) == 13,
          f"idx={idx} n={len(prs.slides)}")
    check("clone-text-equal", slide_texts(prs.slides[6]) == slide_texts(prs.slides[7]))

    # clone geometry matches the source shape count
    src_n = len(list(prs.slides[6].shapes))
    clone_n = len(list(prs.slides[7].shapes))
    check("clone-shape-count", src_n == clone_n, f"{src_n} vs {clone_n}")

    # --- renumber -> 11 numbered pages (clone adds one), total 12, numbers 2..12
    total, assigned = renumber_footers(prs)
    check("renumber-total-12", total == 12, str(total))
    nums = page_numbers(prs)
    check("renumber-sequential", [n for _, n, _ in nums] == list(range(2, 13)),
          str([n for _, n, _ in nums]))
    check("renumber-all-same-total", all(m == 12 for _, _, m in nums))

    # exploded view (index 4, untouched by the index-6 clone) must remain unnumbered
    exploded = [i for i, s in enumerate(prs.slides)
                if not any(sh.has_text_frame and re.fullmatch(
                    r"Slide\s*\d+\s*/\s*\d+", sh.text_frame.text.strip())
                    for sh in s.shapes)]
    check("exploded-still-unnumbered", 4 in exploded, str(exploded))

    # --- idempotent: renumber again, nothing changes
    renumber_footers(prs)
    check("renumber-idempotent", page_numbers(prs) == nums)

    # --- real generator end-to-end: the deck it produces numbers itself
    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "dcdc.pptx"
        p = subprocess.run(
            [sys.executable, str(TOOLS / "build_dcdc_deck_from_ref.py"),
             "--out", str(out)],
            cwd=str(TOOLS), capture_output=True, text=True,
            encoding="utf-8", errors="replace")
        check("gen-runs", p.returncode == 0, (p.stdout + p.stderr)[-400:])
        if p.returncode == 0:
            gen = Presentation(str(out))
            gn = page_numbers(gen)
            check("gen-10-numbered", len(gn) == 10, str(len(gn)))
            check("gen-numbers", [n for _, n, _ in gn] == list(range(2, 12)),
                  str([n for _, n, _ in gn]))
            check("gen-total", all(m == 11 for _, _, m in gn))

    fails = [r for r in RESULTS if not r[1]]
    for name, ok, detail in RESULTS:
        print(f"  {'PASS' if ok else 'FAIL'} {name}" + (f"  {detail}" if not ok else ""))
    print("=" * 60)
    print(f"deck-pages：{len(RESULTS) - len(fails)}/{len(RESULTS)} 通过")
    if fails:
        return 1
    print("全部通过")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
