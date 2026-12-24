# Consulting Financial Model

An AI skill that helps consultants and business teams build **editable, auditable, consulting-standard Excel models**. Describe the business question, calculation logic and desired outputs in plain language, and the skill turns them into a structured financial model using a consistent Excel template.

## What it does

- **Market sizing and growth forecasts:** Estimate market opportunities by geography, customer segment, product or channel using bottom-up or top-down calculations.
- **Business plans and financial forecasts:** Translate commercial and operational assumptions into revenue, cost, profitability and cash flow projections.
- **Commercial and operational analysis:** Model pricing, unit economics, capacity, cost reduction, investment returns and valuation.
- **Scenario and sensitivity analysis:** Assess how changes in key assumptions affect business outcomes.
- **Model revisions and reviews:** Update existing models, extend forecasts, add business segments or review calculation logic while preserving the approved structure and unchanged inputs.

## Quick start in ChatGPT

1. Import `skill.zip` into a ChatGPT environment that supports custom Skills. If downloading this repository, ZIP the entire `consulting-financial-model/` folder, including the folder itself, to create the installable package.
2. Select **Consulting Financial Model** in your conversation.
3. Describe the model you need, including the business objective, time horizon, calculation methodology, relevant segments and available data. You can also provide an existing Excel model or request illustrative assumptions to start.
4. Review the proposed model structure and Excel preview, then approve them before the full model is built.

**Example prompt:**

> Create a bottom-up bubble tea market sizing model for Hong Kong, mainland China and Japan from 2023A to 2030E, with 2026 onward treated as estimates. Calculate market size as population by age segment × penetration × annual purchase frequency × average ticket size. Keep all assumptions on one worksheet, use one calculation worksheet per market, and show market size by geography in local currencies on the output sheet. Start with clearly labeled dummy data.

## How it works

**1. Align on the modelling approach.** The skill defines the business question, key outputs, calculation logic, assumptions, units and workbook structure. For new models and material revisions, it creates an illustrative Excel output preview so users can confirm both the methodology and layout before the full build.

**2. Build the Excel model.** Once approved, the skill constructs the workbook using a standardized consulting template. Inputs are centralized and clearly distinguished from formulas, with detailed calculation schedules linked to the key outputs. Source information and assumption status are documented for traceability.

**3. Validate accuracy and consistency.** Before delivery, the skill performs a structured quality assurance (QA) review:

- **Calculation checks:** Recalculate Excel formulas, detect errors and independently reconcile key outputs, segment totals, subtotals and weighted averages where applicable.
- **Sensitivity tests:** Change critical assumptions and verify that outputs respond in the expected direction and by the independently calculated magnitude. Check that changes do not unintentionally affect unrelated segments or scenarios.
- **Input and source review:** Check units, periods, input ranges, completeness and source documentation. Clearly distinguish verified data from illustrative assumptions.
- **Formatting and visual review:** Check template consistency across all model worksheets and inspect representative sections for readability, alignment, hierarchy and presentation quality.

**4. Deliver and refine.** The skill provides the editable Excel workbook alongside a concise QA summary and any material exceptions. Users can update assumptions directly in Excel or request further changes. Routine revisions within an approved modelling structure can proceed without another preview approval cycle when authorized.

## Model structuring

The skill supports two complementary ways of organizing model calculations, depending on the business question and the purpose of each worksheet.

| Structure | How it is organized | When to use it |
| --- | --- | --- |
| **Aggregated / output-first** | The key result appears at the top of each section, followed by the underlying components and drivers that explain it. | Market sizing, revenue build-ups, cost estimation, capacity planning and other driver-based analyses where users want to understand what drives a headline number. |
| **P&L / sequential** | Line items follow the calculation sequence, with intermediate subtotals and financial results presented beneath their contributing items. | Profit and loss (P&L) statements, cash flow forecasts, profitability bridges and other financial analyses where the progression from inputs to results matters. |

### Illustrative layouts
For reference only, below picture is generated / rendered by ChatGPT, and therefore has a few alignment issues which would not happen in the real excel model

**Aggregated / output-first — market sizing example**

![Output-first Excel layout showing total market size above segment-level results and supporting assumptions](docs/images/aggregated-layout.png)

**P&L / sequential — financial forecast example**

![Sequential P&L Excel layout showing revenue and costs followed by gross profit, EBITDA and operating profit](docs/images/pnl-layout.png)

Both structures can coexist in the same workbook. For example, a business plan may use output-first schedules to calculate revenue and operating costs, then consolidate these results into a sequential P&L statement. The structure is selected for each worksheet to make the model intuitive to read, review and update.

## What you receive

- An editable Excel model with consistent formatting, clearly identified assumptions and formula-driven outputs.
- A documented modelling approach that can be reused for future updates.
- A QA summary covering calculation accuracy, sensitivity testing, formatting review and any outstanding issues.
