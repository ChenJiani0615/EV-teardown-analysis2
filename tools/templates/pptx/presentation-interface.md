# PPT data and narrative interface (stage 2, opt-in development)

The approved Excel workbooks are the single source of truth. No historical presentation, product-specific script, or default example dataset is an input. Do not invoke the old deck builders for a new report. The opt-in editable PPTX review renderer is implemented; final visual and semantic acceptance gates remain pending. Excel/Markdown remain the default deliverables and HTML is unchanged.

## 1. Prepare the machine-owned data

Run only with approved local source files from the current task. Complete the existing Benchmark/Finding and Should-Cost acceptance process, then use Excel to fully recalculate and save the cost workbook. The extractor reads cached values, not formulas as text.

From the repository root (replace task and product with the current identifiers):

```powershell
python tools/extract_presentation_data.py --benchmark reports/task/Benchmark.xlsx --should-cost reports/task/Should-Cost.xlsx --product "Current product display name" --out-dir reports/task
```

Optional approved local images: `--vehicle-photo-1 <file>`, `--vehicle-photo-2 <file>`, `--explode <file>`. Missing photos are explicit; never reuse old images or silently duplicate an angle. Image path, content hash and pixel dimensions are recorded, not pixels embedded. No network access is required. Source workbooks and JSON stay local; never publish business data or paths to the public repository.

Outputs:

- **presentation-data.json**: machine-owned immutable data. Explicit Product ID/Scope ID and source workbook hashes, all four-table rows in source order with original text and cell refs, scope/conclusion context, validated M1–M5 cost metrics with units, functional-domain MAT breakdown derived from counted rows, BOM coverage and quantity status, physical mass if supported by source boundaries, current photo manifest. No generated market claims.
- **presentation-plan.json**: empty model-editable outline, bound by the data snapshot SHA-256 and identity. Contains no historical prose or demo numbers.

Default refuses missing/conflicting identity, inconsistent or missing required cost caches, nonzero historical reserves, M5 share errors, quantity status errors, incomplete L0 coverage, inconsistent final-step/VA and L2 subtotals. These checks inspect existing estimates without changing the pricing model. `--allow-draft` retains diagnostic data with all unavailable cost metrics suppressed, not zeroed. A real partial priced subtotal is labeled partial; estimated quantity is separately planning-only. Do not call either a fully verified cost. Cache freshness cannot be proved: recalculate after any edits. Use explicit `--overwrite` only when regenerating the same task; this regenerates the empty prose plan, so preserve an earlier plan separately if needed.

## 2. Agent fills only the plan

Read presentation-data.json. Do not alter its source values, row IDs, order, evidence or hashes. Fill the empty presentation-plan.json:

- system_summary: concise engineering narrative and existing Benchmark row IDs.
- key_findings: evidence-linked takeaways using current row IDs; no forced number of findings and no new analysis masquerading as existing conclusions.
- product_profile / vehicle_profile: prose grounded in current workbook context refs. Leave empty if not supplied; the renderer must state unavailable. New external specifications require an approved source update, not a made-up profile.
- rows.A/B/C: rewrite topic, baseline, benefit, tradeoff and insight in readable English by default. Retain conditions, uncertainty, cost boundary and meaningful evidence. One plan row per source row, identical order and IDs. Do not make up numerical benefits or remove disadvantages.
- rows.D: rewrite object, action, prerequisite, control, defect_check and evidence; use existing D identifier. Candidate sequence stays candidate; do not invent cycle time.
- `language` can be en or zh. A source-backed metric may be referenced by the literal token `{{metric:ppc_base}}`, not by retyping a second total. Numeric cards/charts must come only from the data JSON. Other quantitative engineering prose must retain the source meaning and units; structural validation cannot prove semantic truth.

No x/y coordinates, Shape IDs, drawing ops, arbitrary expressions, alternate costs, history-based content, or user-provided style overrides are accepted by this schema. Do not fill a page with an unverified sentence just to satisfy a required field. Where the source row records uncertainty, express that uncertainty.

## 3. Validate before rendering

```powershell
python tools/validate_presentation_plan.py --benchmark reports/task/Benchmark.xlsx --should-cost reports/task/Should-Cost.xlsx --data reports/task/presentation-data.json --plan reports/task/presentation-plan.json
```

Validation re-extracts from the workbook files and rechecks photos. It rejects changed inputs, hand-edited machine-owned data, incompatible plan schemas, missing or duplicated/reordered source rows, unknown references, unresolved metric tokens, and extra fields that attempt numerical or layout overrides. It is not a semantic fact checker; a human still checks selected findings, translations, claims and source applicability. A valid plan is not an accepted PPTX.

## 4. Render the review PPTX

Install the optional dependencies:

```powershell
python -m pip install -r requirements-ppt.txt
```

Then generate the native editable deck (the renderer revalidates both source workbooks, image hashes, data snapshot and prose plan):

```powershell
python tools/build_presentation.py --benchmark reports/task/Benchmark.xlsx --should-cost reports/task/Should-Cost.xlsx --data reports/task/presentation-data.json --plan reports/task/presentation-plan.json --out reports/task/Benchmark.pptx
```

The new renderer starts with a fresh PowerPoint package. It uses the clean template's shared design palette and section order, and builds the page components dynamically; it never opens or duplicates a historical presentation. The blank PPTX is a visual reference for these components, not a deck with prefilled content. It creates native editable text boxes, shapes, tables and PowerPoint charts, and embeds only current-task raster images with their aspect ratio preserved.

- Cover + eight fixed sections; page count follows the data.
- MAT/VA Base, Low/Base/High and functional-domain MAT use machine-owned data only. Functional-domain charts paginate rather than omit smaller domains. Estimated/partial and assumed-quantity status is disclosed; cost unavailable blocks normal rendering. Use explicit `--allow-draft` only for an unavailable-cost diagnostic deck; it suppresses all machine-owned cost figures/charts. All decks carry a review-draft designation.
- All source A/B/C/D rows are rendered. Concise A uses 2x2 cards; dense A uses native tables. C and B tables paginate; any single oversized row switches to full-width detail pages. D uses a 3x3 grid if concise, otherwise full-width steps with continuations. Source row IDs and evidence markers remain attached. The renderer measures text with one installed font and wraps/splits by available space, not by cutting text or shrinking font. Extremely long fixed metadata can cause an explicit fit error; correct the display metadata, never remove engineering evidence to fit.
- Inter preferred for Latin-only content when installed. If CJK appears, use an installed CJK font (Microsoft YaHei on Windows; Noto Sans CJK SC on Linux). Otherwise use a supported installed Latin font. Fonts are not embedded.
- Missing photos are explicit missing regions. No default example content, arbitrary shape ID operations, copied historical images, or unverified vehicle specs.
- `Benchmark.manifest.json` binds the deck to the source data hash, PPTX hash, page/section/source row coverage, cell refs, metrics, image hashes and chosen font. This is a local review artifact; do not publish real business data. Output and manifest are not overwritten without `--overwrite`.

Basic renderer checks: all eight sections in order, source rows represented, shape bounds, successful PPTX reopen and no unresolved placeholders in slide XML. These do not establish collision-free layouts for all inputs, semantic factuality, or PowerPoint visual fidelity on another workstation. Review in PowerPoint, check every page and verify references before delivery. Independent automated visual/overlap/semantic checks and real-product acceptance are next-stage work.

## 5. Synthetic regression

```powershell
python tests/test_presentation_renderer.py
python tests/test_presentation_renderer.py --demo-dir reports/ppt-render-demo
```

The test suite generates compact and dense synthetic source workbooks and presentation plans; these are not a default production input. Dense fixture covers 50 analysis rows, 10 functional domains, an oversized Insight and process step, partial pricing and assumed quantity; missing photos stay explicit. Tests also cover repeated card/grid pagination, Chinese text, source mismatch, no-overwrite and unavailable-cost draft behavior.
