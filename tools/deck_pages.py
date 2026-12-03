"""Slide page-number and card/table row management for copy-and-relabel decks.

Operations the generators need when their content does not line up 1:1 with
the reference deck:

  * `clone_slide(prs, src_index)` - deep-copy one slide (spTree, images, layout)
    and insert the copy immediately after it, so the overflow content can be
    spread across the original page and its clone;
  * `renumber_footers(prs)` - rewrite every "Slide N / M" page number in the
    deck so N and M stay sequential and truthful after a clone was inserted;
  * `sync_table_rows(shape, target)` - grow or shrink a table to exactly
    `target` data rows (the reference deck's tables may hold MORE rows than
    the current product's findings; the generators must not leave stale
    reference rows alive);
  * `remove_d_cards(slide, ids, extra_n)` - drop the last `extra_n` D-grid
    card shape sets and pop their ids, so a deck with fewer process steps
    than the reference does not keep dead cards.

Page-number convention (copied from the reference deck - do not "fix" it):
  * the cover is page 1 but carries no visible number;
  * the exploded-view page is unnumbered and NOT counted in the total;
  * every other page shows "Slide N / M" where the first numbered page is 2
    and M = (number of numbered pages) + 1.

`renumber_footers` therefore numbers the slides that actually carry a
"Slide N / M" shape in slide order starting at 2, and sets M from their count.
It never looks at a slide's old number, so a freshly cloned page (which carries
a stale copy of the source page's number) is renumbered correctly and every
page after it shifts by one automatically.
"""
from __future__ import annotations

import re
from copy import deepcopy

from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

PAGE_RE = re.compile(r"Slide\s*(\d+)\s*/\s*(\d+)")

_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
_LINK = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}link"


def _set_shape_text(shape, text):
    """Replace a shape's text, keeping the first run's <a:rPr> formatting."""
    txBody = shape.text_frame._txBody
    first_rPr = None
    for r in txBody.iter(qn("a:rPr")):
        first_rPr = deepcopy(r)
        break
    for p in txBody.findall(qn("a:p")):
        for child in list(p):
            if child.tag in (qn("a:r"), qn("a:br"), qn("a:fld")):
                p.remove(child)
    ps = txBody.findall(qn("a:p"))
    if not ps:
        return
    p = ps[0]
    r = p.makeelement(qn("a:r"), {})
    if first_rPr is not None:
        r.append(first_rPr)
    t = r.makeelement(qn("a:t"), {})
    t.text = text
    r.append(t)
    end = p.find(qn("a:endParaRPr"))
    if end is not None:
        end.addprevious(r)
    else:
        p.append(r)


def clone_slide(prs, src_index):
    """Deep-copy slides[src_index] and insert the copy right after it.

    Returns (new_index, new_slide).  The copy shares the source slide's layout,
    duplicates every spTree shape with fresh ids, and re-links any image
    relationship so the clone's pictures point at their own copies.
    """
    src = prs.slides[src_index]
    dest = prs.slides.add_slide(src.slide_layout)

    # drop the blank layout's auto placeholders, then re-populate from the source
    for el in list(dest.shapes._spTree):
        dest.shapes._spTree.remove(el)

    # map image rels from the source slide to the new one
    rId_map = {}
    for rId, rel in src.part.rels.items():
        if rel.reltype == RT.IMAGE:
            rId_map[rId] = dest.part.relate_to(rel.target_part, RT.IMAGE)

    for el in src.shapes._spTree:
        new_el = deepcopy(el)
        for blip in new_el.iter(qn("a:blip")):
            for attr in (_EMBED, _LINK):
                v = blip.get(attr)
                if v and v in rId_map:
                    blip.set(attr, rId_map[v])
        dest.shapes._spTree.append(new_el)

    # move the new slide (currently last) to just after src_index
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    sldIdLst.remove(ids[-1])
    sldIdLst.insert(src_index + 1, ids[-1])

    return src_index + 1, prs.slides[src_index + 1]


def sync_table_rows(shape, target_data_rows):
    """Grow or shrink a table so it holds exactly `target_data_rows` data rows.

    The header row is always kept.  Extra rows are appended by cloning the last
    row (keeps cell formatting), and surplus rows are removed from the bottom.
    The table frame height is re-synced from the sum of its row heights, and
    the caller must refresh zebra stripes afterwards (see `stripe_rows`).

    Returns the number of rows added (>0), removed (<0), or 0 when unchanged.
    """
    tbl = shape.table._tbl
    rows = tbl.findall(qn("a:tr"))
    data_rows = len(rows) - 1
    delta = target_data_rows - data_rows
    if delta > 0:
        for _ in range(delta):
            trs = tbl.findall(qn("a:tr"))
            trs[-1].addnext(deepcopy(trs[-1]))
    elif delta < 0:
        # keep header + (data_rows + delta) rows, drop the tail of -delta rows
        trs = tbl.findall(qn("a:tr"))
        for tr in trs[-1:data_rows + delta:-1]:
            tbl.remove(tr)
    shape.height = Emu(int(sum(r.height for r in shape.table.rows)))
    return delta


def remove_d_cards(slide, ids, extra_n):
    """Drop `extra_n` D-grid card shape sets from a slide, keeping the ids dict consistent.

    Each D-grid card owns the 8 shapes registered under ids['rect'/'badge'/'btxt'/
    'stat'/'title'/'desc'/'ctrl'/'icon']; card n occupies slots [8*n .. 8*n+7] of
    every list, and every value in those lists is a **positional index** into
    `slide.shapes` (the generators build them that way - do not treat them as
    shape ids).  This removes the LAST `extra_n` cards and pops their ids, so
    the caller can then write exactly its own card count.

    A card's 8 shape indices are interleaved with the other cards' indices
    (e.g. card 9 owns rect=10, badge=19, ctrl=40, icon=67, title=65, desc=66,
    btxt=84, stat=85), so the elements are collected FIRST - while every
    positional index is still valid against the untouched shape list - and the
    elements are removed by object reference afterwards.  Removing elements
    shifts every later shape one slot left, so the surviving indices in `ids`
    are re-mapped to their new positions before returning; the caller can keep
    indexing `slide.shapes` with `ids[k][i]` as before.

    Returns the number of cards removed.
    """
    _KEYS = ("rect", "badge", "btxt", "stat", "title", "desc", "ctrl", "icon")
    removed_positions: list[int] = []
    elements = []
    for _ in range(extra_n):
        tail = [ids[k][-1] for k in _KEYS]
        for idx in sorted(tail, reverse=True):
            removed_positions.append(idx)
            elements.append(list(slide.shapes)[idx]._element)
        for k in _KEYS:
            ids[k].pop()
    for el in elements:
        el.getparent().remove(el)
    # re-map surviving positional indices: each removed slot left of v shifts v -1
    removed_positions.sort()
    for k in _KEYS:
        ids[k] = [v - sum(1 for p in removed_positions if p < v) for v in ids[k]]
    return extra_n


def _page_number_shapes(prs):
    """Yield (slide_index, shape) for every shape whose text is 'Slide N / M'."""
    for i, slide in enumerate(prs.slides):
        for sh in slide.shapes:
            if sh.has_text_frame:
                text = sh.text_frame.text.strip()
                if text and PAGE_RE.fullmatch(text):
                    yield i, sh


def renumber_footers(prs):
    """Rewrite every 'Slide N / M' to a sequential N and the true total M.

    Numbered pages are the slides that carry a page-number shape, in slide
    order; the first one is page 2 (the cover is page 1).  Returns the new
    total M and the list of (slide_index, new_page_number) assignments.
    """
    entries = list(_page_number_shapes(prs))
    total = len(entries) + 1
    assigned = []
    for k, (i, sh) in enumerate(entries):
        n = k + 2
        _set_shape_text(sh, f"Slide {n} / {total}")
        assigned.append((i, n))
    return total, assigned


# ============================================================ text / table / geometry helpers
# Shared by every deck generator (generic + EX90-specific).  Kept free of any
# module-level side effect so the generators can import them safely.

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
