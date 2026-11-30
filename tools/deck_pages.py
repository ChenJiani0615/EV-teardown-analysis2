"""Slide page-number management for copy-and-relabel decks.

Two operations the generators need when a section overflows its reference page
and must be split onto an extra page:

  * `clone_slide(prs, src_index)` - deep-copy one slide (spTree, images, layout)
    and insert the copy immediately after it, so the overflow content can be
    spread across the original page and its clone;
  * `renumber_footers(prs)` - rewrite every "Slide N / M" page number in the
    deck so N and M stay sequential and truthful after a clone was inserted.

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

from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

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
