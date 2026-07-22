# Workbook Specification

Use this format with `scripts/build_workbook.py`. JSON keeps inputs and formulas reviewable and avoids rewriting workbook-generation code.

For a runnable specimen, use `references/example-spec.json` from the skill directory.

## Top-level fields

| Field | Required | Meaning |
| --- | --- | --- |
| `title` | yes | Workbook title used in metadata. |
| `subtitle` | no | Default subtitle for sheets without their own description. |
| `author` | no | Workbook author; defaults to `Codex`. |
| `sheets` | yes | Non-empty array of sheet definitions. |

## Sheet fields

| Field | Required | Meaning |
| --- | --- | --- |
| `name` | yes | Unique Excel sheet name, at most 31 characters. |
| `description` | no | Text shown below the sheet title. |
| `columns` | yes | Ordered column definitions. |
| `rows` | yes | Array of objects keyed by column `key`. |
| `freeze` | no | Freeze pane; defaults to `A5`. |
| `autofilter` | no | Add a filter to the data region; defaults to `true`. |
| `validations` | no | List validations for finite values. |

## Column fields

| Field | Required | Meaning |
| --- | --- | --- |
| `key` | yes | Stable key used by row objects. |
| `header` | yes | Display header. Include the unit here or use a unit column. |
| `width` | no | Width from 8 to 80; defaults to 18. |
| `kind` | no | `text`, `id`, `input`, `formula`, `status`, `number`, `percent`, or `date`. |
| `number_format` | no | Explicit Excel number format. |
| `required` | no | Fail generation when a row omits the value. |

`input` cells are yellow, `formula` cells are blue, and `status` cells are colored by value. Only `formula` columns accept formulas beginning with `=`.

## Validation fields

| Field | Required | Meaning |
| --- | --- | --- |
| `column` | yes | Column key receiving validation. |
| `values` | yes | Non-empty finite list of allowed values. |
| `allow_blank` | no | Defaults to `false`. |

## Example

```json
{
  "title": "Combat calculation",
  "subtitle": "Inputs, formulas, units, and conventions",
  "author": "Codex",
  "sheets": [
    {
      "name": "计算",
      "description": "Yellow cells are editable inputs; blue cells are formulas.",
      "columns": [
        {"key": "name", "header": "结果项", "width": 24, "kind": "text", "required": true},
        {"key": "damage", "header": "单次伤害", "width": 14, "kind": "input", "number_format": "0.00"},
        {"key": "interval", "header": "攻击间隔（秒）", "width": 16, "kind": "input", "number_format": "0.00"},
        {"key": "result", "header": "DPS", "width": 14, "kind": "formula", "number_format": "0.00"},
        {"key": "unit", "header": "单位", "width": 14, "kind": "text"},
        {"key": "convention", "header": "口径", "width": 36, "kind": "text"}
      ],
      "rows": [
        {"name": "持续 DPS", "damage": 100, "interval": 1.5, "result": "=B5/C5", "unit": "伤害/秒", "convention": "单次伤害 / 攻击间隔"}
      ]
    }
  ]
}
```

Excel formulas use final worksheet coordinates. Data starts on row 5 because rows 1-2 are title/description and row 4 is the header.
