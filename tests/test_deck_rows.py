"""Table row / D-grid card count regression test.

The contract under test:

  * generators must size every copied table to exactly their own row count -
    never leave stale reference rows alive when the current product has FEWER
    findings than the reference deck (the old `add_rows` only ever grew a
    table, so a deck with fewer rows kept dead reference content);
  * the D-grid (slide 11) must hold exactly as many process-step cards as the
    generator writes (the reference grid holds 9; the DC-DC deck needs 12).

This is an end-to-end test: it runs the real generator CLIs (subprocess, like
test_deck_pages.py) and reads the output back, because a unit test on the leaf
helpers cannot see whether the generators actually call them with the right
targets (memory: "unit tests green != real call chain green").

The shrink path of `sync_table_rows` is also exercised directly on the real
reference deck, and a finding-SHORT end-to-end scenario (rows/cards fewer than
the reference) is injected by truncating the generator's row lists, so a deck
with fewer findings than the reference is locked against stale leftover rows.

Run:  py -3 tests/test_deck_rows.py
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

from deck_pages import remove_d_cards, sync_table_rows

REF = ROOT / "data" / "referance" / \
    "Volvo_EX90_Rear_Inverter_Benchmark_&_Should-Cost_Analysis.pptx"

# The two EX90 generators are repo-private (gitignored: they embed EX90
# teardown figures and photo paths). On a fresh clone they do not exist, so
# the end-to-end groups below degrade to SKIP instead of FAIL.
GEN_DCDC = TOOLS / "build_dcdc_deck_from_ref.py"
GEN_INV = TOOLS / "build_inverter_deck_v1x.py"

RESULTS: list[tuple[str, bool, str]] = []


def skip(name: str, why: str) -> None:
    print(f"  SKIP {name}  {why}")


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, ok, detail))


def data_rows_of(prs, slide_no, shape_idx):
    """(header text, data row count) of the table at a fixed shape index."""
    sh = list(prs.slides[slide_no - 1].shapes)[shape_idx]
    tbl = sh.table
    return tbl.cell(0, 0).text, len(tbl.rows) - 1


def d_badges(prs):
    """Sorted list of D-grid badge texts on slide 11."""
    out = []
    for sh in list(prs.slides[10].shapes):
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if re.fullmatch(r"D\d\d", t):
                out.append(t)
    return sorted(out)


def main() -> int:
    # ============================================================
    # 1) direct shrink path on the REAL reference deck:
    #    C table (s7 idx15) holds hdr + 6 data; shrink to 3 data rows.
    # ============================================================
    prs = Presentation(str(REF))
    c = list(prs.slides[6].shapes)[15]
    before = len(c.table.rows)
    delta = sync_table_rows(c, 3)
    after = len(c.table.rows)
    check("shrink-c-delta", delta == -3, f"delta={delta}")
    check("shrink-c-rows", after == 4, f"before={before} after={after}")
    check("shrink-c-keeps-hdr", c.table.cell(0, 0).text == "ID",
          c.table.cell(0, 0).text)
    # first and last surviving data rows must be C01 / C03 (not reference leftovers)
    check("shrink-c-first", c.table.cell(1, 0).text == "C01",
          c.table.cell(1, 0).text)
    check("shrink-c-last", c.table.cell(3, 0).text == "C03",
          c.table.cell(3, 0).text)

    # grow path must still work after a shrink
    delta2 = sync_table_rows(c, 5)
    check("grow-back-delta", delta2 == 2, f"delta={delta2}")
    check("grow-back-rows", len(c.table.rows) == 6,
          f"rows={len(c.table.rows)}")

    # ============================================================
    # 2) remove_d_cards on the REAL reference deck's slide 11:
    #    9 cards -> drop 2 -> 7 cards, ids consistent afterwards.
    # ============================================================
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
    s11 = list(prs.slides)[10]
    removed = remove_d_cards(s11, _ids, 2)
    check("rm-cards-count", removed == 2, f"removed={removed}")
    check("rm-cards-ids", all(len(v) == 7 for v in _ids.values()),
          str([len(v) for v in _ids.values()]))
    check("rm-cards-badges", len(d_badges(prs)) == 7, str(len(d_badges(prs))))

    # ============================================================
    # 3) end-to-end: the REAL DC-DC generator (12 D cards, 7 C rows,
    #    5 M rows, 8 MAT rows) must size its tables exactly.
    #    (generator is repo-private -> skipped on a fresh clone)
    # ============================================================
    if not GEN_DCDC.exists():
        skip("gen-dcdc-e2e", "build_dcdc_deck_from_ref.py not in repo (private)")
    else:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "dcdc.pptx"
            p = subprocess.run(
                [sys.executable, str(TOOLS / "build_dcdc_deck_from_ref.py"),
                 "--out", str(out)],
                cwd=str(TOOLS), capture_output=True, text=True,
                encoding="utf-8", errors="replace")
            check("gen-dcdc-runs", p.returncode == 0, (p.stdout + p.stderr)[-400:])
            if p.returncode == 0:
                gen = Presentation(str(out))
                hdr, n = data_rows_of(gen, 7, 15)
                check("dcdc-c-hdr", hdr == "ID", hdr)
                check("dcdc-c-rows", n == 7, f"n={n}")
                hdr, n = data_rows_of(gen, 9, 18)
                check("dcdc-m-rows", n == 5, f"n={n}")
                hdr, n = data_rows_of(gen, 10, 16)
                check("dcdc-mat-rows", n == 8, f"n={n}")
                check("dcdc-d-badges", d_badges(gen) == [f"D{i:02d}" for i in range(1, 13)],
                      str(d_badges(gen)))
                # no stale reference content: last C row must be C07
                c = list(gen.slides[6].shapes)[15]
                check("dcdc-c-last", c.table.cell(7, 0).text == "C07",
                      c.table.cell(7, 0).text)

    # ============================================================
    # 4) end-to-end: the REAL inverter generator (7 C rows, 8 MAT rows).
    #    (generator is repo-private -> skipped on a fresh clone)
    # ============================================================
    if not GEN_INV.exists():
        skip("gen-inv-e2e", "build_inverter_deck_v1x.py not in repo (private)")
    else:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "inv.pptx"
            p = subprocess.run(
                [sys.executable, str(TOOLS / "build_inverter_deck_v1x.py"),
                 "--out", str(out)],
                cwd=str(TOOLS), capture_output=True, text=True,
                encoding="utf-8", errors="replace")
            check("gen-inv-runs", p.returncode == 0, (p.stdout + p.stderr)[-400:])
            if p.returncode == 0:
                gen = Presentation(str(out))
                hdr, n = data_rows_of(gen, 7, 15)
                check("inv-c-hdr", hdr == "ID", hdr)
                check("inv-c-rows", n == 7, f"n={n}")
                hdr, n = data_rows_of(gen, 10, 16)
                check("inv-mat-rows", n == 8, f"n={n}")

    # ============================================================
    # 5) finding-SHORT end-to-end: a deck whose rows/cards are FEWER
    #    than the reference must shrink, not keep dead reference rows.
    #    (The generators default to >= the reference counts, so this is
    #    injected by patching the source; the patch only truncates the
    #    row/card lists and is harmless to the normal build.)
    #    (generator is repo-private -> skipped on a fresh clone)
    # ============================================================
    if not GEN_DCDC.exists():
        skip("gen-short-e2e", "build_dcdc_deck_from_ref.py not in repo (private)")
    else:
        with tempfile.TemporaryDirectory() as td:
            gen_src = (TOOLS / "build_dcdc_deck_from_ref.py").read_text(encoding="utf-8")
            pairs = [
                ("sync_table_rows(_c, len(_crows))",
                 "_crows = _crows[:5]\nsync_table_rows(_c, len(_crows))"),
                ("sync_table_rows(_m, len(_mrows))",
                 "_mrows = _mrows[:3]\nsync_table_rows(_m, len(_mrows))"),
                ("sync_table_rows(_mat, len(_matrows))",
                 "_matrows = _matrows[:4]\nsync_table_rows(_mat, len(_matrows))"),
                ("_need = len(_d)",
                 "_d = _d[:7]\n_need = len(_d)"),
            ]
            patched = gen_src
            for old, new in pairs:
                if patched.count(old) != 1:
                    check("short-patch-format", False, old)
                    break
                patched = patched.replace(old, new)
            else:
                # write the patched generator next to the real one so its
                # ROOT/REF resolution (based on __file__) still points at the
                # real workspace data, then run it from tools/
                out_gen = TOOLS / "_deck_short_tmp.py"
                out_gen.write_text(patched, encoding="utf-8")
                out = Path(td) / "short.pptx"
                p = subprocess.run(
                    [sys.executable, str(out_gen), "--out", str(out)],
                    cwd=str(TOOLS), capture_output=True, text=True,
                    encoding="utf-8", errors="replace")
                try:
                    out_gen.unlink()
                except OSError:
                    pass
                check("gen-short-runs", p.returncode == 0, (p.stdout + p.stderr)[-400:])
                if p.returncode == 0:
                    gen = Presentation(str(out))
                    hdr, n = data_rows_of(gen, 7, 15)
                    check("short-c-rows", n == 5, f"n={n}")
                    hdr, n = data_rows_of(gen, 9, 18)
                    check("short-m-rows", n == 3, f"n={n}")
                    hdr, n = data_rows_of(gen, 10, 16)
                    check("short-mat-rows", n == 4, f"n={n}")
                    check("short-d-badges", d_badges(gen) == [f"D{i:02d}" for i in range(1, 8)],
                          str(d_badges(gen)))
                    # last surviving row is the truncated one, not a reference leftover
                    c = list(gen.slides[6].shapes)[15]
                    check("short-c-last", c.table.cell(5, 0).text == "C05",
                          c.table.cell(5, 0).text)

    fails = [r for r in RESULTS if not r[1]]
    for name, ok, detail in RESULTS:
        print(f"  {'PASS' if ok else 'FAIL'} {name}" + (f"  {detail}" if not ok else ""))
    print("=" * 60)
    print(f"deck-rows：{len(RESULTS) - len(fails)}/{len(RESULTS)} 通过")
    if fails:
        return 1
    print("全部通过")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
