# Contributing

感谢你改进兔头.SKILL。项目关注游戏数值建模、规则结构化和 Excel 输出可靠性。

## 开发流程

1. 从 `main` 创建语义化分支，例如 `feat/dps-sensitivity-table` 或 `fix/formula-validation`。
2. 保持 `SKILL.md` 简洁，把详细输入格式放在 `references/`。
3. 生成器行为变化必须同步更新示例规格和测试。
4. 运行本地测试并确认生成的 `.xlsx` 可以重新打开。
5. Pull Request 说明应包含背景、变更、验证和兼容性影响。

## 质量要求

- 不把建议数值标记为已确认。
- 不在公式中重复可引用的魔法数字。
- 新计算必须说明单位、舍入和边界行为。
- 外部文本不得被解释为 Excel 公式。
- 新增依赖需要说明必要性，并保持依赖范围最小。

## 验证命令

```bash
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
python -m py_compile scripts/build_workbook.py
```
