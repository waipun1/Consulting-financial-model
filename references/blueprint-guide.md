# Canonical blueprint and execution interface

Use `model_pipeline.py` rather than recreating a custom builder or reading long scripts. Commands run from the skill directory; project files belong in the task workspace. `--help` documents parameters. The JSON Schema is `spec-schema.json`. Existing expanded builder JSON is supported; use `example --hierarchy-mode sequential` or `output_first` for a minimal conventional example.

## Compact specification

Top-level fields: `overview` (same template metadata as legacy), `parameters` (named reusable values), `schedules` (named arrays of row/sheet definitions), `groups` (kind/title/description/sheets). Each sheet defines `kind`, `name`, `title`, `hierarchy_mode`, `columns`, `rows`, optional `unit_note`, `purpose`, `freeze_before`, `case_selector`. Rows use stable `key`, `role`, `label`, `unit`, `group_output`/`heading_reason` for hierarchy, `supporting_driver`, and one or more of the data forms below. See workbook-standard for styling rules.

- `cells`: existing keyed per-cell payloads; values may be formula strings or `{ "value": ..., "semantic": ..., "comment": ..., "number_format": ... }`.
- `series`: array in analytical (non-divider) column order, or a mapping by column key. Set `default_semantic: "input"` and `input_comment` to generate an individual documented comment on every genuinely same-source input. Distinct-source inputs require cell-level comments. For `source`, use `source_comment` for a genuinely same-source series. Supply explicit `semantic` in exceptional cells. Do not combine `series` and `cells` for the same key.
- `formula`: one formula applied across analytical columns. `@{row_key}` resolves to the same column in the current sheet; `@{row_key|sheet_name}` resolves across sheets; `@{row_key|sheet_name|column_key}` targets a specific column (omit sheet name for current sheet, e.g. `@{revenue||2026}`). For local ranges, `SUM(@{first}:@{last})` is valid. For cross-sheet references use individual references or explicit A1 ranges; verify complex ranges and anchors. Raw Excel formulas remain supported. Missing references/duplicate row keys fail instead of generating broken formulas. Use explicit formulas for varying first-year/growth calculations.
- `${parameter}` substitutes a value, preserving arrays/objects/numbers if the entire string is a placeholder. `${item.field}` resolves a named repeat record. Interpolate only explicitly defined data; no code evaluation.
- `$repeat` expands at sheet or row level: `{"$repeat":{"var":"item","over":"${markets}","schedule":"market_rows"}}` uses a named schedule; replace `schedule` with `items` for inline definitions. Nested repeats work, with unique variable names. Use a common schedule for replicated markets/products/factories, not duplicated formulas.
- For output previews, use `preview_series`, `preview_cells`, or `preview_formula` to replace cross-sheet results with clearly illustrative values/local formulas. `preview_semantic` and `preview_source_comment` document them. Hierarchy output bands require formulas, so use dummy local formulas (e.g. `=100` or a simple local product) rather than hardcoded numerical cells in a band. Preserve actual proposed labels, roles, periods, units and ordering. No cross-sheet formula may survive the preview. Non-output sheets are never created in preview mode.

Example patterns (replace data/units with task-specific values; all values here synthetic):

```json
{
  "parameters": {
    "years": [{"key":"2025","label":"2025A"},{"key":"2026","label":"2026E"}],
    "markets": [{"id":"A","name":"Market A","volume":[10,12],"price":[3,4]}, {"id":"B","name":"Market B","volume":[15,18],"price":[2,3]}]
  },
  "schedules": {
    "driver_rows": [
      {"key":"${m.id}_volume","role":"detail","label":"${m.name} volume","unit":"m units","series":"${m.volume}","default_semantic":"input","input_comment":"Illustrative assumption; as of 2026; m units; dummy"},
      {"key":"${m.id}_price","role":"detail","label":"${m.name} price","unit":"USD/unit","series":"${m.price}","default_semantic":"input","input_comment":"Illustrative assumption; as of 2026; USD/unit; dummy"}
    ]
  },
  "groups": [
    {"kind":"output","title":"Key output>>","sheets":[{"kind":"output","name":"Summary","title":"Illustrative sizing","columns":"${years}","rows":[{"key":"total","role":"level1","label":"Combined revenue","unit":"USD m","group_output":true,"formula":"=@{total|Calculation A}+@{total|Calculation B}","preview_formula":"=60"}]}]},
    {"kind":"input","title":"Input>","sheets":[{"kind":"input","name":"Assumptions","title":"Drivers","columns":"${years}","rows":[{"$repeat":{"var":"m","over":"${markets}","schedule":"driver_rows"}}]}]},
    {"kind":"calculation","title":"Calculation>","sheets":[{"$repeat":{"var":"m","over":"${markets}","items":[{"kind":"calculation","name":"Calculation ${m.id}","title":"${m.name} calculation","columns":"${years}","rows":[{"key":"total","role":"level1","label":"Revenue","unit":"USD m","group_output":true,"formula":"=@{volume}*@{price}"},{"key":"volume","role":"detail","label":"Volume","unit":"m units","formula":"=@{${m.id}_volume|Assumptions}"},{"key":"price","role":"detail","label":"Price","unit":"USD/unit","supporting_driver":true,"formula":"=@{${m.id}_price|Assumptions}"}]}]}}]}
  ]
}
```

Use `expand --spec model.json --output expanded.json` to debug or locate sensitivity cells; `--preview` expands only the preview output. The expanded spec is disposable; save the compact blueprint and use it for revisions. For unusual unsupported constructs use the original builder API, not generic worksheet formatting; preserve all approval and QA gates.

## Workflow commands

```
python scripts/model_pipeline.py example --output example.json --hierarchy-mode sequential
python scripts/model_pipeline.py preview --spec model.json --output preview.xlsx --qa-dir preview_qa
python scripts/model_pipeline.py signoff --output preview.xlsx --qa-dir preview_qa --visual-review pass --review-note "Actual inspected layout"
# Obtain user approval of blueprint AND preview first.
python scripts/model_pipeline.py build --spec model.json --output model.xlsx --qa-dir qa --mode new --confirmed --approved-preview preview_qa/preview_receipt.json --tests sensitivity.json
python scripts/model_pipeline.py resume --output model.xlsx --qa-dir qa --stage render
python scripts/model_pipeline.py signoff --output model.xlsx --qa-dir qa --visual-review pass --review-note "Actual findings" --business-review-note "Independent numerical and source reconciliation"
```

`--mode routine --confirmed --previous-workbook prior.xlsx` is for authorized routine revisions within the approved design only. `--mode material` additionally requires `--previous-workbook` and the revised approved preview receipt. The previous workbook is never overwritten. Preserve inputs and comments by stable `(sheet, row key, column key)`, not by cell address; `--allow-input-changes allowed.json` is an explicit JSON array of authorized identities (e.g. `[["Assumptions","A_price","2026"]]`). Removed/rekeyed/changed source or assumption values fail unless authorized. Prior workbook inputs, including manual edits, take precedence over stale blueprints. Independently reconcile all unchanged outputs and logic as well. If no prior manifest exists, audit/migrate deliberately; do not silently bypass preservation.

Use `qa` for an existing workbook with a manifest (no rebuilding), `--skip-render` to checkpoint numerical stages only, `resume --stage sensitivity` to retry failed or interrupted sensitivity execution, `--workers 1` for serial mode, or `--workers auto` (default) for conservative workload- and memory-gated parallelism. Small models or fewer than eight tests default to serial (worker startup can dominate); use `--workers 2` explicitly when a benchmark supports it and RAM permits. `--render-timeout` bounds individual render worker calls; `--render-budget` bounds a render invocation (default 90s). A budget expiry is UNVERIFIED, not a failure of the workbook, and can resume using saved pages. `--full-render` requests tiled complete review; default samples distinct row/column layouts on every functional sheet. `--cache-dir` optionally selects a shared template-only render cache. `--sensitivity-na` needs a documented valid reason. Exit code 2 means UNVERIFIED/review pending, not PASS; exit code 1 means failure. Sign-off requires actual review. The original `apply_template_formatting.py` and `run_model_qa.py` CLI remain compatible for existing projects.

## Regression checks for maintainers

Run `python scripts/selftest.py` for synthetic structural, approval, revision, checkpoint, timeout/fallback and input-preservation tests. Add `--integration` to exercise real recalculation, independent expected values, sensitivity equivalence and variant reuse. Benchmark representative project models separately; do not package client models, inputs, logs or rendered evidence in this skill. Compare per-stage timings, schema size, QA coverage and unchanged outputs; actual model token consumption and runtime improvements require measured telemetry. Parallelism is not automatically faster for small workbooks.
