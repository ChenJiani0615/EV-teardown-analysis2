# Clean Benchmark PPT layout prototypes (review candidate)

This is the first step in the PPT redesign. The existing Excel/Markdown analysis workflow and pricing logic are unchanged. Do not use the old product-specific deck or the legacy shape-ID replacement generator as a new report template. PPT generation remains opt-in; this file is a layout review artifact, not a completed report or a production renderer.

## Files

- benchmark_blank.pptx: editable 16:9 page prototypes created from a fresh PowerPoint package. No original reference deck is copied, and no historical product text, photos, charts, embedded workbooks, notes or sample pricing are included.
- layout_config.json: semantic slot names, geometry, style palette, section order and repeatable page/table capacities. These are prototypes, not a limit on actual findings.
- ../../build_blank_ppt_template.py: repeatable creation script (python-pptx).

Reference inspected and rendered: existing 12-page reference at base commit 2827a7c. The new 10-page template keeps the cover, Summary, Vehicle & Product Introduction, Exploded View, Cost Breakdown, Cost Insights, Mechanical Insights (card and table variants), Material Insights and Assembly Process. The separate spatial BOM and strategic synthesis pages are not default chapters. Mechanical table is an alternative/continuation layout, not a ninth required section.

The template uses the reference's Inter/teal visual language, editable shapes, table cells, and named placeholders. Image and chart regions contain no data: future rendering must fill these from approved current-task photos and recalculated source workbooks. Missing inputs remain explicit. No default demo data; no raw shape ID operations. Do not shrink text to fit; paginate repeated content. Use locally installed font fallback consistently if Inter is unavailable.

Regenerate from repository root:

    python tools/build_blank_ppt_template.py --out tools/templates/pptx/benchmark_blank.pptx --manifest tools/templates/pptx/layout_config.json

Review performed: original and clean templates rendered with LibreOffice; all ten prototype pages inspected in a contact sheet; reopened using python-pptx; semantic slot names checked for uniqueness per page and shapes checked for canvas bounds. ZIP package checks confirmed absence of old-product tokens, media, chart cache, embeddings and notes. Inter was not installed in the Linux review environment, so rendering used fallback fonts. The template remains a visual prototype, not a fixed-page content container.

The data/plan interface and opt-in native PPTX review renderer are implemented; see [presentation-interface.md](presentation-interface.md). Renderer creates fresh editable pages from the shared design language and data, not by copying the template binary. The saved-file quality gate (validate_presentation.py) is available; real-product PowerPoint visual and engineering acceptance remain pending. Do not alter analysis logic or treat the generated review deck as an accepted final deck.
