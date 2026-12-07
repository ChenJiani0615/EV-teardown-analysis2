# AI Benchmark Phase 1–5 implementation and validation

Branch: `dev/benchmark-html`. Baseline: `be9d0f047c3e3728b9601a47d4db1e0ba324797b`.
The five phase commits are followed by one regression/cleanup commit; main was not changed or merged.

| Stage | SHA | Files | Added / removed lines |
|---|---|---:|---:|
| Phase 1 BOM | 1b952d26b12e1360fd751a83e3f70c89f0de9cad | 6 | 113 / 58 |
| Phase 2 pricing | a692ee9753b4c1763b5b3127f9ca91193f53102b | 10 | 178 / 266 |
| Phase 3 process | 7db54b0c6eb48c3e569cdf97e1d7a7b09c6370cd | 4 | 65 / 10 |
| Phase 4 four tables | 082c3a6d66c999a20612e8928a0b34c496ed3f4d | 11 | 127 / 7 |
| Phase 5 HTML | 52fa70604dbe6e355ea14a74ee19baef2ef5f5f1 | 5 | 266 / 2 |
| Final numeric regression and cleanup | 50ac11ce897621b68dcf4a87bcceb4029ffd9d02 | 17 | 339 / 485 |

## Phase 1 — BOM regression
`build_leaf_list.py` retains unweighed structural leaves and unexpanded assemblies. Source row/path and Record ID/Parent Record ID persist; scope reconciliation counts input/selected/nonleaf/output records. The original workbook remains the record of expanded assemblies outside leaf scope. Historical unique CS Part is supported; duplicate positions require Record ID and position-specific attrs/prices. Duplicate joins, ambiguous parents and cycles fail explicitly. Immutable raw quantities fix multilevel multiplication. Unknown mass remains unknown.
`extend_leaves_with_standard_parts.py` no longer groups distinct positions, guesses the last nonstandard row as parent, asserts unknown mass is included, or generates product-part-number-specific prices. Its CLI/output suffixes remain compatible; it preserves evidence inputs and queues missing pricing.
Tests: `python tests/test_system_bom.py` (6), `python tests/test_part_table_check.py` (2 existing baselines), architecture gate passed. Initial tests demonstrated unknown mass/identity failures before the implementation.

## Phase 2 — pricing and coverage regression
`tools/build_should_cost_workbook_v1x.py`: load_leaves L229, load_attrs L307, load_prices L348, valid_interval L537, evidence_candidate L541, resolve_price L578. Finite positive ordered L/B/H and quantity; explicit Base retained. Evidence input no longer returns before better candidates. M1 requires quotation evidence, date, quantity and delivery scope; comparable evidence requires full M3 fit checks; unknown types do not default M1. Invalid/expired/rejected evidence does not contribute.
Removed token→by_key family proxies, direct mass-axis bypass and the now-unused mass-axis helper functions. Catalog remains the single guarded path (Use/Species/Required Attribute/unit). Missing parent specifications downgrade to M5. A reasoned M5 is task-local; no new permanent prices were added.
Live Valid Interval/physical-mass columns drive Summary/PPT_EXPORT/Evidence. Quantity multiplies mass; unverified parent containment yields unknown mass coverage. Reference pricing and PPC boundary completeness are separate. Counted In Total is a formula, so manual invalidation removes the contribution. Necessary VA intervals are part of completeness.
Tests: `test_system_pricing.py` (6, including actual catalog M4=100 defeating supplied M5=13, constraint negatives and invalid intervals); `test_should_cost_m1m5.py` 236/236; `test_cross_category.py` 30; `test_revised_invariants.py` PASS; `test_workbook_generic.py` 172.

## Phase 3 — actual Excel numeric regression
Previous: terminal costs summed without Qty, cumulative cost did not pass upstream costs through downstream scrap, k used Base MAT in every scenario.
Current: `C_i=(C_(i-1)+raw_step_i)/Y_i`; terminal cost times per-unit quantity; k uses scenario MAT minus the matching routed MAT. Site identifies subcontract operations. Rates are combined; no extra labor/energy/depreciation is added. Optional task-local process scenario factors require an explicit basis.
Commands: `python tests/test_system_excel.py --run --out <local-output>` and `python tests/test_system_coverage_excel.py --run --out <local-output>`.
Real Excel CalculateFullRebuild/save results:
- Quantity: `4×1.76+6×2.50=22.04`; Low/Base/High PDC = `17.632 / 22.04 / 28.652`.
- Serial scrap: `(2/.8+3)/.5=11`; Qty=2 → `22 / 22 / 22`.
- Both workbooks: zero Excel error cells across all seven sheets.
- Priced A=10×0.1 kg and missing B=1×1 kg → mass coverage 50%; after both priced →100%.
- Priced parent/missing reference: PPC complete, full-row coverage 50%, mass coverage unknown. Missing parent/priced child: partial, no silent boundary switch; zero useful subtotal is not displayed as a valid positive PPC interval.
The first real Excel run caught a mismatched cross-column mass range; it was fixed and rerun. Sandboxed COM was denied; approved native execution succeeded. These are actual recalculated values, not formula-string claims.

## Phase 4 — engineering four-table regression
Existing A/B/C five-column and D seven-column structures remain. Updated architecture-discovery, mechanism-library, benchmark-sources, output-template and evidence-rules with minimum-part screening, Ashby translation, six cost drivers/common IDs, handling/access/poka-yoke/rework and metric-level comparability. Added `--engineering-contract` to the existing gate. It checks structural claims; it does not prove engineering truth.
Both `tests/fixtures/system/*-benchmark.md` exported through existing Markdown→xlsx and passed `benchmark_basis_check.py <xlsx> --engineering-contract`. D dependencies are D01→D02. C links the actual `O-SYN-01` task opportunity and Part IDs; no unsupported numerical saving is invented. Human review in this session confirmed explicit mechanisms, alternative explanations, penalties, target conditions and falsifiable tests. Three negative gate tests passed.

## Phase 5 — offline HTML regression
Entry: `tools/build_benchmark_html.py`; fixed template: `tools/templates/benchmark.html`; JSON schema: `benchmark-presentation/v1`. The CLI writes the HTML and sibling presentation JSON. It preserves workbook hashes, row/cell references, four tables, BOM/process evidence, cost export and reviewed insight references. Eight sections remain ordered. One-workbook input is allowed and missing analysis stays visible. No PPTX code/template changed.
Command:
`python tools/build_benchmark_html.py --benchmark <benchmark.xlsx> --should-cost <should-cost.xlsx> --product <identity-and-scope> --out <report.html>`
Optional: --explode, --vehicle-photo (validated local PNG/JPEG/WebP, Pillow); --insights (text plus existing workbook cell refs). No LLM or recalculation in the renderer. MAT+VA/PPC, positive ordered ranges, counted MAT, boundary completeness and critical cached values are checked. Cached intentional empty strings are distinguished from missing formula caches. Freshness cannot be proven from xlsx alone.
Tests: `test_system_html.py` (5): two synthetic numeric inputs, all eight sections, source refs, unavailable caches, partial/invalid intervals, safe HTML/JSON escaping, local-only assets/CSP, responsive and print rules, SVG rejection. Actual Edge desktop rendering (1440×1100) and Chrome CDP mobile rendering (390×844) were inspected. Chrome reported innerWidth=390, body.scrollWidth=390, eight sections and zero external requests. Print CSS/beforeprint handling is structurally tested; no PDF was requested/generated and physical print pagination was not certified.
Reproduce actual synthetic-session examples:
`python tests/generate_system_examples.py --out <local-output> --recalculate`
Then run the HTML CLI above on each generated pair. All published fixtures are newly authored synthetic inputs, not renamed business data. Local screenshots and workbooks are not required repository assets.

## Agent-session behavior, separate from deterministic tests
The agent authored two different planning estimates in this session after checking the local candidate path. No supplier quotation was fabricated and no permanent catalog price was created. Public method references informed the input structure; these fictional objects have no real market quotation.
- Winding: core/copper `4/6/9` + winding/insulation/test `3/5/8` + delivery `1/2/3` → delivered `8/13/20`; Qty2 → `16/26/40`.
- Coolant valve: molded housing `3/5/8` + actuator `6/9/15` + assembly/test/delivery `3/5/8` → `12/19/31`; Qty3 → `36/57/93`.
Each before-generation had 0/1 priced; each after had 1/1 valid M5 and 100% full-row coverage. Both were recalculated in Excel and reported complete with M5/reserve share 100%, so these are low-confidence planning estimates, not quotations. No supplier process is added again to internal VA.
Independent Base check under unchanged v1x reserve/k assumptions: winding `26/.949 + 26×.096 = 29.8932602739726`; coolant `57/.949 + 57×.096 = 65.5352244467861`, matching actual Excel PPC. This includes the existing reserve model, not profit/tax/SG&A.

## Full-suite result and remaining checks
Full run of 20 test scripts with UTF-8 child processes: 14 ordinary suites passed, two optional COM suites reported SKIP without --run, four legacy reference-PPT suites exited nonzero because the original product reference PPTX is absent (`test_deck_identity`, `test_deck_images`, `test_deck_pages`, `test_deck_rows`). Generic synthetic PPT regression passed. Both optional COM suites were then explicitly run successfully as described above. No claim of 20/20 or full PPT validation is made.
`python -m compileall -q tools .github/skills/ev-teardown-benchmark/scripts tests` and `git diff --check` passed. PPT/Word test dependencies were installed only into a local isolated workspace directory, not added as a production runtime service.
Remaining limitations: full legacy reference-PPT tests; material loss/recoverable scrap and cavities/tooling amortization are not connected to new parameters; process scenarios use disclosed route cost factors, not independent per-step scenario inputs; set-priced objects are still rejected rather than automatically decomposed; qualitative fit/rewritten insight truth still needs engineering review. Leaf export keeps structural-leaf scope and reconciles excluded expanded source rows rather than automatically changing the selected procurement boundary. Unknown physical containment stays unknown. Chrome CDP observed zero external requests in the synthetic mobile run. Physical print pagination was not certified; local assets/CSP and desktop/mobile rendering were checked.
Remote check before push: main remains `069807001c0342e7bf8b59d70545f0470e0944d4`, ancestor of this branch; review/dev baseline remains be9d0f0. No conflict with unchanged main at that check. No merge or force push.

## Public method references (methods only, no third-party source copied)
- [Mechanical teardown](https://github.com/BaratiLab/mechanical-engineering-skills/tree/main/skills/mechanical-teardown): structured engineering inputs and deterministic calculation; excluded missing-buy-price-as-zero behavior.
- [unit-bot](https://github.com/fifteenbao/unit-bot): separate component/material/process knowledge and read-only analysis; excluded consumer defaults and profit convention.
- [Hardware cost estimate](https://github.com/jianjettfu-oss/ai-hardware-toolkit/tree/main/plugins/ai-hardware-toolkit/skills/hardware-cost-estimate): scenario/volume/delivery boundary; excluded reference prices.
- [Technical benchmarking](https://github.com/cmudrc/engineering-design-skills/tree/main/skills/technical-benchmarking), [architecture/interfaces](https://github.com/cmudrc/engineering-design-skills/tree/main/skills/product-architecture-interfaces), [DFMA](https://github.com/cmudrc/engineering-design-skills/tree/main/skills/design-for-manufacture-assembly): per-metric comparability, function/interfaces, manufacturing tradeoffs.
- [DFM review](https://github.com/BaratiLab/mechanical-engineering-skills/tree/main/skills/dfm-review), [material selection](https://github.com/BaratiLab/mechanical-engineering-skills/tree/main/skills/material-selection): minimum-part candidates and Ashby translation with required inputs.
- [Product teardown](https://github.com/CometWeb-io/agent-skills/tree/main/skills/product-teardown): source evidence→mechanism→target need→candidate→validation.
- Existing frontend-slides was read for single-file/progressive-disclosure ideas only; fixed-stage slide layouts/themes were not adopted for the responsive report.

## Publication metadata
Local Git had no noninteractive push credentials. The connected GitHub plugin recreated the eight commits in order; every created tree SHA was verified identical to the tested local commit tree before publishing. The final report-only commit updates this SHA table. Additional published commits: documentation `d3561af0dd7fff0beff55a38cf1da13f9c38a3b2`; mobile overflow correction `ab47296b205563f7e55104f148d4b0c193cf6f46` (one template line replaced). All branch updates are fast-forward with an expected baseline; no main update.
