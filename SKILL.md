---
name: build-calculated-excel
description: Create, edit, or audit professional Excel .xlsx workbooks that encode requirements, rules, numerical calculations, assumptions, balancing parameters, scenarios, acceptance cases, and open questions. Use when Codex is asked to make, pull together, organize, or update an Excel spreadsheet; convert product, game, engineering, or business requirements into a workbook; add formulas, units, data validation, conditional formatting, or scenario comparisons; or verify an existing workbook's calculations and structure.
---

# Build Calculated Excel

Produce an auditable workbook, not a formatted text dump. Preserve the distinction between source facts, calculated results, recommendations, and unresolved decisions.

## Workflow

1. Load the bundled workspace dependencies before spreadsheet work. Prefer the bundled Python runtime with `openpyxl`; do not install packages globally.
2. Inspect all source material that defines the workbook. Extract confirmed rules, numeric inputs, units, constraints, exceptions, and unresolved questions.
3. Design the calculation model before styling the workbook.
4. Create only the sheets required by the task. A design workbook commonly uses:
   - `策划总览` or `Overview`: scope, conclusions, status, source.
   - `数值计算` or `Parameters`: inputs, formulas, outputs, units, boundaries.
   - `规则`: triggers, preconditions, effects, exceptions, priorities.
   - `交互与验收`: Given/When/Then scenarios and expected numeric outcomes.
   - `待确认项`: decisions that must not be silently guessed.
5. Generate the workbook with `scripts/build_workbook.py` when its schema fits. Use direct `openpyxl` only for genuinely custom layouts.
6. Reopen and validate the saved workbook. Report the output path and any calculations or decisions still pending.

## Numerical Model

For every calculated quantity, record:

- input values and their sources;
- units and time basis;
- formula or derivation;
- rounding rule and display precision;
- lower/upper bounds and invalid-input behavior;
- stacking order, caps, and reset conditions when modifiers combine;
- at least one representative scenario and one boundary scenario.

Put formulas in formula cells and reference input cells instead of repeating magic numbers. Use formulas such as `=B5*C5`, not a pasted result. Guard division and optional inputs with `IF`, `IFERROR`, or explicit validation when appropriate. Avoid volatile functions unless the workbook specifically needs them.

Calculate important results independently once outside Excel, then compare them with the intended spreadsheet formula. A formula that merely opens without an error is not proof that the model is correct.

When recommending values:

- label them `建议`, never `已确认`;
- show the baseline and the gameplay/business threshold that motivates the value;
- include the combined worst case when several modifiers can coexist;
- prefer a small sensitivity table over false precision.

## Rules And Decisions

Give each rule a stable ID. Express it as trigger, preconditions, effect, exception, and cleanup/reset behavior. Separate these statuses:

- `已确认`: explicitly provided by an authoritative source or the user;
- `建议`: reasoned recommendation that still needs approval;
- `待确认`: missing decision that can materially change behavior or calculations.

Do not convert ambiguity into implementation truth. Put unresolved conflicts in `待确认项` and describe why the decision matters.

Translate high-risk rules into acceptance cases. Include lifecycle cases such as creation, repeated application, expiry, destruction, pooling/reuse, level cleanup, and conflicting modifiers when relevant.

## Workbook Quality

- Use a restrained professional palette, readable column widths, wrapped text, frozen headers, and filters.
- Use yellow for editable inputs or pending decisions, blue for formulas, and green for confirmed outcomes.
- Include explicit units in headers or a dedicated unit column.
- Use data validation for finite states or enums.
- Keep raw inputs separate from calculated outputs.
- Do not merge cells inside data regions; title rows may be merged.
- Prevent formula injection: only designated formula columns may interpret strings beginning with `=`. Treat external text beginning with `=`, `+`, `-`, or `@` as text.
- Avoid hidden sheets or hidden assumptions unless the user specifically asks for them.

## Generator

Read [references/workbook-spec.md](references/workbook-spec.md) when using the bundled generator.

Run:

```bash
python scripts/build_workbook.py spec.json output.xlsx --require-formulas
```

Omit `--require-formulas` for a rules-only workbook. Add `--recalculate` when LibreOffice is available and cached formula results are needed immediately.

## Validation

Before delivery:

1. Reopen the workbook with `openpyxl` using `data_only=False`.
2. Verify expected sheet names, row counts, formulas, validations, freeze panes, and filters.
3. Reject formulas containing `#REF!`, `#NAME?`, or broken sheet references.
4. Confirm the `.xlsx` ZIP container is valid.
5. If cached values matter, recalculate with LibreOffice and reopen using `data_only=True`.
6. Spot-check key calculations against an independent calculation.
7. State any unverified formulas or unavailable recalculation engine in the handoff.
