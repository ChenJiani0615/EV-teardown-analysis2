# ev-teardown-analysis

Agent Skill for automotive electronics teardown benchmarking. Runs the requested part-list checks, engineering comparison tables, Should-Cost estimate, or presentation. Should-Cost gives every physical part a documented Low/Base/High estimate.

Decoupled from `vehicle-data-hub-main`; works standalone.

> 🌐 中文说明：[README.md](README.md)

## Repository Layout

```
ev-teardown-analysis/
├── README.md / README.en.md
├── .github/skills/
│   └── ev-teardown-benchmark/         # The single skill: part-list QA, engineering tables, Should-Cost
│       ├── SKILL.md                   # Main workflow (entry point, includes the Should-Cost path)
│       ├── references/                # Output template, evidence rules, part mapping, surface-feature matrix, mechanism library, benchmark sources, architecture discovery, workbook spec, process cost models
│       ├── scripts/                   # part_table_check.py BOM self-check / surface_scan.py surface-feature scan / benchmark_basis_check.py comparison gate
│       └── targets/                   # Comparison target registry
├── docs/                              # Plain-language install & usage guide (Chinese)
├── tests/                             # Script tests (fixtures are anonymized demo data)
└── tools/                             # Generic tooling (workbook builders, leaf-list expansion, report export, CS record parsing, etc.)
```

> Benchmark and Should-Cost run through the **same skill** via different paths; no rule is defined twice. The only official Should-Cost path is `tools/build_should_cost_workbook_v1x.py` + `data/benchmark/benchmark-price-catalog-v1x.csv`.

> `samples/` contains demonstration data. Provide the relevant part list and photos for a new product; do not treat the demo as evidence for that product.

## Installation

**Install to your user environment (works across projects)**

```powershell
# Windows
New-Item -ItemType Directory -Force "$env:USERPROFILE\.copilot\skills" | Out-Null
Copy-Item -Recurse -Force ".github\skills\ev-teardown-benchmark" "$env:USERPROFILE\.copilot\skills\"
```

```bash
# macOS / Linux
mkdir -p ~/.copilot/skills
cp -R .github/skills/ev-teardown-benchmark ~/.copilot/skills/
```

> Skills are only discovered in `.github/skills/`, `.agents/skills/`, `.claude/skills/`, or `~/.copilot/skills/`; user-level prompts directories do not host skills.

> ⚠️ **The Should-Cost path depends on the repository root**: the `Copy-Item` above installs only the skill directory itself. The per-part cost-model path (the same skill's other path, not a second skill) needs its generator and price catalogs under `tools/` and `data/benchmark/` at the repository root (the SKILL.md runs `python tools/build_should_cost_workbook_v1x.py ...`, relative to the repo root). If you copy only the skill subdirectory to your user environment, neither formal delivery path can run. **To use both paths, clone the whole repository and run from the repository root** — do not copy just the skill subdirectory.

## Usage

1. Type `/ev-teardown-benchmark` in the chat, or just describe the task (auto-loads when keywords match).
2. Provide: vehicle model / model year / trim + assembly or location + teardown photos or part data.
3. Verify the active version, then follow the [signed vision workflow](.github/skills/ev-teardown-benchmark/references/vision-workflow.md) before BOM interpretation. Photo tasks require an independently managed runner and image acknowledgements. A URI alone cannot pass. Check requirements.txt.
4. Part-list check:

```bash
python .github/skills/ev-teardown-benchmark/scripts/part_table_check.py <part-list.csv>
```

The output reports: total mass across part numbers, per-part mass share, material-group summary, dimension-field misalignment warnings, parts with missing fields, and a gap-check hint such as "no power-module / thermal keywords found in the list".

## Example Requests

```
/ev-teardown-benchmark Volvo EX90 Ultra MY2025 rear inverter, part list in parts.csv
/ev-teardown-benchmark OBC of a certain vehicle, full version (per-part deep dive + process step table)
/ev-teardown-benchmark Check field consistency and mass share of this teardown dataset
```

## Four-table deliverable

Formal export rechecks the active version, discovery and workbook. Only reports/_drafts/ allows preview without acceptance. Use --limited-no-photo instead of --photo-root and its value only for actual no-photo tasks and disclose LIMITED.

```bash
python tools/export_report.py --active-skill <SKILL.md> --discovery <discovery> --photo-root <photos> reports/<four-tables>.md --xlsx reports/<four-tables>.xlsx --alias-names
```

Sheet names are fixed: `0-Scope` / `A-Mech` / `B-Material` / `C-Cost` / `D-Process` / `E-Conclusion` / `F-Requests`. Long Chinese headings get cut mid-character by Excel's 31-char limit, hence the short names. To merge with the 7-sheet Should-Cost workbook:

```bash
python tools/export_report.py --active-skill <SKILL.md> --discovery <discovery> --photo-root <photos> reports/<four-tables>.md --append-to reports/<Should-Cost>.xlsx --sheet-prefix 8-Bench- --alias-names
```

Word/PDF only on explicit request (add `--docx`). After exporting, open in Excel and recalculate: all sheets present, no `#REF!`/`#VALUE!`, wide tables not collapsed to `####`.

## Extending

| To add… | Edit… |
|---|---|
| Common part classes for new assemblies (BMS, domain controller, thermal) | Section 3 of `references/part-mapping.md` |
| New field traps | Section 2 of `references/evidence-rules.md` |
| New mechanism formulas (e.g. NVH, fatigue) | `references/mechanism-library.md` |
| New surface-feature types or interpretation rules | `references/surface-feature-matrix.md` |
| Output format changes | `references/output-template.md` + delivery checks in `SKILL.md` |
| New part-list column names | `FIELD_ALIASES` in `scripts/part_table_check.py` |

## Dependencies

- Required: Python 3.9+ (standard library only)
- Optional: `openpyxl` (for reading .xlsx)

## Design Trade-offs

- **Run only the requested path**: part-list QA, engineering tables, pricing, and presentation are separate scopes.
- **Price every part, disclose confidence separately**: missing quotes use clearly labeled M5 planning proxies from the local catalog, with Low/Base/High and evidence gaps. PPC is a cost estimate, not a purchase quote.
- **Candidate grading**: when evidence is insufficient, A/B/C candidates are listed side by side with the evidence that would "cut between them", instead of guessing a single answer.
- **Degradation checked beyond steady state**: thermal-path conclusions cover 1-D steady state only; when thick TIM, substrate-less devices, large planar interfaces, phase-change materials, or power cycling appear, pump-out / creep / fatigue lifetime mechanisms must be added, with model limitations declared.
- **Per-face surface-feature reading**: the same texture can serve entirely different functions toward different counterparts (coolant / device / TIM / seal / structure / process); writing only one side systematically misses mechanisms.
