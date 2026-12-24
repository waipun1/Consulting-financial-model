---
name: consulting-financial-model
description: Build, revise or audit editable Excel financial and quantitative models for management consulting, including market sizing, P&L, business plans, pricing, cost, valuation, capacity and other driver-based analyses. Use the bundled template as the mandatory structural and visual standard; obtain blueprint and single-sheet Excel preview approval for new builds and material modelling changes, and expedite authorized routine revisions. Validate source traceability, calculations, sensitivity magnitude and direction, and template fidelity before delivery.
---

# Consulting financial model

Deliver editable, auditable `.xlsx` models using the immutable template and spreadsheet capability. Keep project/client data outside the reusable skill.

## 1. Route and agree scope

- **New build / material revision:** agree decision, outputs, dimensions, units, periods, cases, sources, equations, dependencies, timing, signs, weights and worksheet hierarchy. Distinguish actuals from assumptions. Generate a one-tab `Output sheet` with illustrative data/simple local formulas and the proposed layout. Inspect and deliver it with the concise blueprint. **Stop until the user explicitly approves both logic and layout.** Reconfirm material changes.
- **Routine revision:** proceed directly only within explicitly authorized, previously approved logic, units, layout and conventions. Preserve unchanged inputs, sources, logic and outputs. Unresolved new methodology, currency, scenario or material output decisions require the material-revision gate. For audits, audit first; no preview.

Read `references/workbook-standard.md` for template rules, `references/blueprint-guide.md` for specification/commands and `references/qa-standard.md` for validation; load only what the stage needs. Keep approval in conversation.

## 2. Compile once

Use `scripts/model_pipeline.py` with one project-specific JSON blueprint (`references/spec-schema.json`). Save it for revisions. Prefer stable keys, reusable schedules, column-wise formulas and series comments over repeated cell definitions or bespoke code. Use the original template builder for unsupported requirements; inspect code only when necessary. Never modify the bundled template or build production before approval.

Set `output_first` for driver build-ups; `sequential` for financial statements. Declare `group_output` and explain label-only headings. Maintain centralized inputs, formulas, semantic styles, comments, correct aggregation and dynamic number display. For revisions use the prior workbook as input-preservation baseline, list explicitly authorized changed/removed inputs, and independently tie unchanged logic/outputs.

```bash
python scripts/model_pipeline.py preview --spec model.json --output preview.xlsx --qa-dir preview_qa
# Inspect and sign off the preview; obtain user approval of logic and layout.
python scripts/model_pipeline.py signoff --output preview.xlsx --qa-dir preview_qa --visual-review pass --review-note "Actual inspected layout"
python scripts/model_pipeline.py build --spec model.json --output model.xlsx --qa-dir qa --mode new --confirmed --approved-preview preview_qa/preview_receipt.json --tests sensitivity.json
```

Use `--confirmed` only after conversation approval/authorized routine scope. For routine revisions use `--mode routine --confirmed --previous-workbook old.xlsx`; material revisions require both prior workbook and approved preview receipt. Legacy builder/QA CLIs remain supported.

## 3. Validate and recover

Derive independent expectations and review source/logic. Check all sheets' formatting, formula caches and risk-based sensitivities: direction **and** magnitude, including isolation where applicable. Preserve layout during recalculation; use disposable variants and never reduce meaningful tests. Auto sensitivity workers are workload/memory-gated. The runner checkpoints numerical stages, renders bounded representative ranges on each functional sheet and saves successful pages. Open all planned pages and template exemplar; request `--full-render` for required complete tiled review.

Resume failed/interrupted rendering or sensitivity without rebuilding/recalculating successful stages. Reuse evidence only for identical workbook, template, tests and QA implementation. Changed inputs or failed pre-baseline calculation require initial QA. Never sign off incomplete evidence or fabricate review notes. `--sensitivity-na` needs a valid reason.

```bash
python scripts/model_pipeline.py resume --output model.xlsx --qa-dir qa --stage render
python scripts/model_pipeline.py signoff --output model.xlsx --qa-dir qa --visual-review pass --review-note "Actual visual findings" --business-review-note "Independent calculation and source review"
```

## 4. Deliver

Return model, compact QA report, canonical blueprint when useful, assumptions, exceptions and truthful validation status. Claim PASS only after independent logic/source, sensitivity, formula/cache, all-sheet programmatic layout and actual visual review pass. Disclose representative coverage, unresolved areas and dummy data. Add a detailed QA worksheet only when warranted. Never present a draft as final.
