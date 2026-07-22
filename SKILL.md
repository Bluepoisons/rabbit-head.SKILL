---
name: build-calculated-excel
description: Create, edit, or audit Excel .xlsx workbooks for game numerical calculations. Use when Codex needs to calculate DPS, TTK, total damage, attack speed, critical-hit expectation, buff stacking, uptime, movement speed, resource efficiency, thresholds, or scenario comparisons with explicit inputs, units, formulas, and independently checked results.
---

# Build Calculated Excel

Calculate first. Keep the workbook plain, auditable, and easy to change.

## Scope

Use this skill for numerical questions that benefit from Excel formulas. Do not turn a simple answer into a dashboard. Do not add charts, decorative covers, rule catalogs, acceptance matrices, or extra sheets unless the user asks for them or they are required to understand the calculation.

The default workbook contains only:

- `输入`: source values, units, and confirmed assumptions;
- `计算`: formulas and results;
- `场景`: only when comparing builds, time windows, targets, or boundary cases;
- `待确认`: only when an unresolved definition can materially change the result.

## Workflow

1. Load the bundled workspace dependencies. Prefer the bundled Python runtime and `openpyxl`; do not install packages globally.
2. Extract the inputs, units, game rules, target attributes, time window, and requested outputs.
3. Resolve calculation conventions before calculating: first-hit timing, attack-speed definition, defense formula, modifier order, caps, rounding, and random-effect treatment.
4. Build the smallest model that answers the question. Keep source inputs separate from formulas.
5. Calculate the baseline first, then apply one modifier at a time in the declared order.
6. Add only useful comparisons: baseline, requested variants, a boundary case, and the combined worst or best case when modifiers can coexist.
7. Write formulas into formula cells. Do not paste calculated constants where a cell reference can be used.
8. Independently recompute key outputs outside Excel and compare them with the intended workbook formulas.
9. Reopen the workbook, validate its structure and formulas, then report the file path and unresolved conventions.

## Required Conventions

Every model must state:

- value and unit for each input;
- whether a percentage is additive, multiplicative, or replacing;
- whether attack speed changes frequency or interval;
- when the first hit occurs;
- whether a duration includes the endpoint;
- rounding location and method;
- cap, floor, minimum damage, and invalid-input behavior;
- whether random effects use expectation, a probability distribution, or a concrete proc sequence.

Never invent a defense or damage formula. If the game-specific formula is missing, expose it as a named input or put it in `待确认`.

## Core Formula Patterns

Use these only after confirming that their assumptions match the game.

| Quantity | Formula | Important convention |
| --- | --- | --- |
| Attack frequency | `1 / attack_interval` | Interval is seconds per hit. |
| Sustained DPS | `damage_per_hit / attack_interval` | Ignores startup, downtime, and discrete window edges. |
| Expected crit multiplier | `1 + crit_chance * (crit_multiplier - 1)` | An expectation, not a guarantee in a short fight. |
| Expected hit damage | `normal_hit_damage * expected_crit_multiplier` | Apply defense at the game-defined stage. |
| Hits to kill | `CEILING(target_hp / damage_per_hit, 1)` | Valid only for fixed nonzero hit damage and no healing. |
| TTK, immediate first hit | `MAX(hits_to_kill - 1, 0) * attack_interval` | First hit occurs at `t = 0`. |
| TTK, delayed first hit | `hits_to_kill * attack_interval` | First hit occurs after one interval. |
| Hits in a window | `IF(window < first_hit_delay, 0, 1 + FLOOR((window - first_hit_delay) / attack_interval, 1))` | State whether a hit exactly at the endpoint counts. |
| Total window damage | `hits_in_window * damage_per_hit` | Prefer this over `DPS * time` for discrete attacks. |
| Cycle uptime | `active_duration / cycle_duration` | Cap at 100%; define startup and downtime. |
| Relative improvement | `new_result / baseline_result - 1` | Baseline must be nonzero. |

For attack speed, distinguish these common but non-equivalent rules:

- frequency increase by `x`: `new_interval = base_interval / (1 + x)`;
- interval reduction by `x`: `new_interval = base_interval * (1 - x)`;
- flat interval change: `new_interval = base_interval - seconds`.

For modifiers, write the actual order. For example, do not replace `(base + flat) * (1 + additive_bonus) * multiplicative_bonus` with a single unexplained multiplier.

## Workbook Rules

- Use explicit units in headers or a unit column.
- Use restrained formatting: readable widths, frozen headers, filters, and number formats.
- Mark editable inputs consistently and distinguish them from formula cells.
- Use formulas such as `=B5/C5`, not repeated magic numbers.
- Guard zero denominators and optional values with validation or explicit `IF` logic.
- Avoid volatile formulas unless the task needs them.
- Keep full precision in calculations and round only at the game-defined step or for display.
- Treat external strings beginning with `=`, `+`, `-`, or `@` as text. Only designated formula cells may evaluate formulas.

Use `已确认`, `建议`, and `待确认` only when assumptions need status tracking. A recommendation must show its baseline, target, and sensitivity; it is never an established fact.

## Generator

Read [references/workbook-spec.md](references/workbook-spec.md) when the bundled JSON generator fits the calculation.

```bash
python scripts/build_workbook.py spec.json output.xlsx --require-formulas
```

Use direct `openpyxl` for layouts the generator cannot express. Add `--recalculate` only when LibreOffice is available and cached values are required.

## Validation

Before delivery:

1. Reopen with `openpyxl` using `data_only=False`.
2. Verify sheet names, formulas, units, number formats, validations, freeze panes, and filters.
3. Reject broken references and formula error tokens.
4. Confirm the `.xlsx` ZIP container is valid.
5. Compare key results with an independent calculation.
6. If cached results matter, recalculate with LibreOffice and inspect with `data_only=True`.
7. State any formula that could not be evaluated or any convention that remains unresolved.
