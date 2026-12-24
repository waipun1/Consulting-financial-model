# Consulting Financial Model

An agent skill for building, revising and auditing editable, consulting-standard Excel financial and quantitative models. It combines a reusable model blueprint, a consistent workbook template and a deterministic quality assurance (QA) pipeline, so the agent can focus on business judgement rather than repetitive spreadsheet construction.

## What it does

- Builds driver-based market sizing, business plans, revenue forecasts, profit and loss (P&L) statements, pricing, cost, capacity and valuation models.
- Produces editable `.xlsx` workbooks with centralized assumptions, formula-driven outputs, documented sources and a consistent visual hierarchy.
- Supports multiple periods, markets, products, business units and scenarios using reusable calculation schedules.
- Requires an approved modelling blueprint and Excel output preview for new models and material revisions; expedites authorized routine updates.
- Validates calculations, template fidelity, source traceability and sensitivity results before delivery.

## Quick start in ChatGPT

Import the installable skill ZIP (`skill.zip`) into a ChatGPT environment that supports custom Skills, using the available skill import workflow. If you downloaded this repository instead, ZIP the entire `consulting-financial-model/` directory (including the directory itself) to create the installable package. Keep `SKILL.md`, its supporting scripts, references and assets together.

Select **Consulting Financial Model** in your conversation and describe the model you need, including the desired output, periods, dimensions, calculation methodology and any available data.

Example prompt:

> Create a bottom-up bubble tea market sizing model for Hong Kong, mainland China and Japan from 2023A to 2030E, using 2026E onward as estimates. Calculate market size as population by age segment × penetration × annual purchase frequency × average ticket size. Keep all assumptions on one worksheet, use one calculation worksheet per market, and show country-level market size in local currencies on the output sheet. Start with clearly labeled illustrative data.

The skill proposes a blueprint and a one-sheet Excel preview for approval. After approval, it builds the full model, runs automated QA, and completes independent business-logic and visual review. Routine changes to an already approved model can proceed directly when the scope is explicitly authorized.

## How it works

```mermaid
flowchart TD
    A[Define model scope and canonical blueprint] --> B{New build or material revision?}
    B -->|Yes| C[Generate one-sheet Excel preview]
    C --> D[Review layout and approve logic]
    D --> E[Compile workbook from template]
    B -->|Authorized routine revision| E
    E --> F[Recalculate and run automated QA]
    F --> G[Inspect visual evidence and reconcile results]
    G --> H{Validation passed?}
    H -->|Yes| I[Deliver workbook, QA report and blueprint]
    H -->|No| J[Correct issues or resume failed stage]
    J --> F
```

### Model design principles

| Principle | Implementation |
|---|---|
| Consistent formatting | Immutable Excel template, inherited styles, dedicated units and time-series headers |
| Clear hierarchy | Output-first layouts for driver build-ups; sequential layouts for financial statements |
| Editable inputs | Centralized, documented assumptions; Excel formulas for all derived values |
| Reusable logic | Parameterized schedules and stable row/column keys rather than manually repeated formulas |
| Auditability | Independent reconciliations, formula-cache checks, source comments and sensitivity tests |
| Safe revisions | Preserve unchanged inputs and source comments; verify authorized changes against the prior workbook |

### Performance and resilience

The optimized pipeline reduces repetitive agent work without relaxing QA requirements:

- **Single canonical blueprint:** reuse the same specification for previews, production builds and later revisions.
- **Compact schedule definitions:** replicate calculation structures across relevant dimensions without duplicating formula definitions.
- **Checkpointed QA:** save successful numerical, sensitivity and rendering stages; resume incomplete stages against unchanged, hash-bound evidence.
- **Bounded visual review:** render representative worksheet ranges, including materially different sections; split failed ranges into smaller tiles and reuse a template-only render cache.
- **Conservative parallelism:** choose sensitivity workers based on workload and memory; use serial execution for small models and fall back to it when needed.
- **Stage profiling:** record processing times to support future optimization and benchmarking.

Performance depends on the model, calculation engine and runtime. Parallelism is not assumed to be faster for small workbooks. Representative visual review does not mean that every cell was individually inspected; automated formatting checks cover all model worksheets.

## Repository structure

```text
.
├── README.md
├── .gitignore
└── consulting-financial-model/
    ├── SKILL.md                         # Agent workflow and mandatory quality gates
    ├── agents/
    │   └── openai.yaml                  # Skill display metadata
    ├── assets/
    │   ├── consulting_model_template.xlsx
    │   └── icon.svg
    ├── references/
    │   ├── blueprint-guide.md           # Specification and execution guide
    │   ├── spec-schema.json             # Machine-readable blueprint schema
    │   ├── workbook-standard.md         # Template and styling requirements
    │   └── qa-standard.md               # Validation and sign-off requirements
    └── scripts/
        ├── model_pipeline.py            # Unified command-line interface
        ├── compile_blueprint.py         # Compact specification compiler
        ├── apply_template_formatting.py # Template-based workbook builder
        ├── recalculate_preserving_layout.py
        ├── run_model_qa.py              # Checkpointed QA and sensitivity tests
        ├── render_optimized.py          # Bounded rendering and fallback
        ├── validate_formatting.py
        ├── audit_model.py
        ├── number_display.py
        └── selftest.py                  # Synthetic regression tests
```

## Developer usage

### Runtime requirements

The skill is designed for a spreadsheet-capable agent runtime. The Python scripts use Python 3.10+ and packages including `openpyxl` (3.1+), `lxml`, `Pillow` and `jsonschema`. `psutil` supports workload and memory checks. The default full pipeline requires a compatible `artifact_tool` spreadsheet calculation and rendering engine. A LibreOffice recalculation option exists in the lower-level recalculation/QA scripts, but it does not replace the rendering engine.

The compatible spreadsheet engine may be provided by the agent environment and is not bundled with this repository. Installing the general Python dependencies alone does not guarantee that full recalculation and rendering will work on a standalone machine. Consult the engine provider's setup instructions for your runtime.

### Command-line workflow

Run commands from the `consulting-financial-model/` directory. Put project-specific blueprints, input data, outputs and QA evidence in a separate project workspace; the filenames below are illustrative. See the [blueprint guide](consulting-financial-model/references/blueprint-guide.md) for the compact specification syntax and [QA standard](consulting-financial-model/references/qa-standard.md) for the independent sensitivity-test JSON format.

```bash
cd consulting-financial-model

# Generate a starter specification to adapt to your model.
python scripts/model_pipeline.py example \
  --output example.json --hierarchy-mode output_first

# After preparing model.json, create the illustrative output preview.
python scripts/model_pipeline.py preview \
  --spec model.json --output preview.xlsx --qa-dir preview_qa

# Inspect the rendered evidence before recording visual review.
python scripts/model_pipeline.py signoff \
  --output preview.xlsx --qa-dir preview_qa \
  --visual-review pass --review-note "Actual inspected layout findings"

# Only after the user approves both the blueprint and preview:
# Prepare sensitivity.json with independently derived expected results.
python scripts/model_pipeline.py build \
  --spec model.json --output model.xlsx --qa-dir qa \
  --mode new --confirmed \
  --approved-preview preview_qa/preview_receipt.json \
  --tests sensitivity.json

# If rendering is interrupted, resume without rebuilding the workbook.
python scripts/model_pipeline.py resume \
  --output model.xlsx --qa-dir qa --stage render

# After independent business reconciliation and visual inspection:
python scripts/model_pipeline.py signoff \
  --output model.xlsx --qa-dir qa --visual-review pass \
  --review-note "Actual visual review findings" \
  --business-review-note "Actual independent calculation and source review"
```

Replace the illustrative review notes with actual observed findings. Do not use `--confirmed` before genuine approval, or record visual PASS without inspecting the images. The CLI exits with code `2` for pending/unverified QA, `1` for failure and `0` for success. An interrupted or incomplete run is not a validated model.

Other supported commands include `expand` to inspect a compiled blueprint, `qa` to validate an existing template-built workbook, and `resume --stage sensitivity` to continue sensitivity testing. Run `python scripts/model_pipeline.py --help` for command details. Authorized routine revisions use `--mode routine --confirmed --previous-workbook prior.xlsx`; material revisions also require the revised approved preview.

### Regression tests

```bash
python scripts/selftest.py
python scripts/selftest.py --integration
```

The standard suite covers synthetic repeated schedules, financial statement hierarchy, scenario layout, approval controls, input preservation, render planning and checkpoint behavior. Integration testing additionally requires the compatible spreadsheet engine and exercises real recalculation and sensitivity equivalence. Use independent expected calculations and compare stage timings, outputs and validation coverage when benchmarking further changes.

## Quality and data limitations

A successful automated run is necessary but not sufficient for final sign-off. The model also requires independent business-logic reconciliation, review of source accuracy and actual inspection of representative layout evidence. Illustrative or dummy data must be clearly labeled; the skill does not automatically establish that assumptions are factual or forecast estimates are reliable.

The original Excel template is bundled as the structural and visual standard. Keep it unchanged when running the skill. Keep client-specific workbooks, blueprints, source data, QA logs and rendered images outside this repository.

## Publication and licensing

No open-source license is included. Before publishing or redistributing the repository, confirm that you have the necessary rights to share all code, assets and the Excel template, and review embedded document metadata. Select an appropriate license only if you have authority to do so.
