# 兔头.SKILL

> 还在为苦于算dps而烦恼吗，兔头skil他来了。

先说结论：这是一个计算游戏数值的 Codex Skill。

它把伤害、攻击间隔、攻速、暴击、持续时间、覆盖率、叠加规则和目标属性写成输入与 Excel 公式，再计算 DPS、总伤、TTK、提升率和不同场景的结果。它不负责做华丽报表，也不会用主观印象代替公式。

## 能算什么

- 单次伤害、攻击频率、持续 DPS 和时间窗总伤
- 击杀次数与 TTK，并区分首击立即发生或延迟一个攻击间隔
- 攻击力、攻速、易伤、减伤、暴击和 Buff 的叠加结果
- 技能持续时间、周期、覆盖率与期望收益
- 多套方案的提升率、阈值、边界情况和最坏组合
- 移速、产能、费用效率、刷新频率等带单位的游戏数值

具体伤害公式必须以游戏规则为准。护甲、减伤、攻速和倍率的定义不清楚时，Skill 会把它标为待确认，而不是自行补一套规则。

## “拉 Excel”

“拉 Excel”在相关社区语境里，指把游戏机制拆成参数和公式，用计算回答“DPS 怎么样”“多少数值才能变强”“提升率是多少”。“兔头”也常被用来调侃关注角色强度、会先问 DPS 的玩家。

本项目只借用这层含义：先统一口径，再拉表计算。诸如“小杯 / 大杯 / 超大杯”的评价，只有在用户给出明确阈值后才会生成，不靠感觉分杯。

公开语境可参考：

- [血狼破军 - 萌娘百科](https://mzh.moegirl.org.cn/%E8%A1%80%E7%8B%BC%E7%A0%B4%E5%86%9B)：收录“拉 Excel”“兔头”“DPS 怎么样”“杯论”等社区用法。
- [Bilibili：血狼破军 Excel 搜索](https://search.bilibili.com/all?keyword=%E8%A1%80%E7%8B%BC%E7%A0%B4%E5%86%9B%20Excel)：可见 DPS 对比、总伤计算、礼包横向比较等直播切片。

这些名称只用于说明项目命名语境，不表示本项目与相关主播或社区存在关联或授权关系。

## 安装

```bash
git clone https://github.com/Bluepoisons/rabbit-head.SKILL.git \
  ~/.codex/skills/build-calculated-excel
```

在 Codex 中调用：

```text
使用 $build-calculated-excel，按以下角色数据计算基础 DPS、技能期 DPS、
30 秒总伤和 TTK，并列出公式、单位、叠加顺序与待确认口径。
```

仓库品牌名是“兔头.SKILL”；Skill 标识使用符合 Codex 命名规范的 `build-calculated-excel`。

## 计算原则

1. 先定义单位、时间基准、首击时点和舍入规则。
2. 输入写在输入单元格，结果使用引用输入的 Excel 公式。
3. 加算、乘算、覆盖、上限和结算顺序必须明确。
4. 期望值与单次实战结果分开，持续 DPS 与时间窗总伤分开。
5. 关键结果至少用另一种方式独立复算一次。
6. 没有确认的数值标为“建议”或“待确认”，不伪装成既定规则。

## 命令行生成

```bash
python -m pip install -r requirements.txt
python scripts/build_workbook.py \
  references/example-spec.json \
  output.xlsx \
  --require-formulas
```

JSON 格式见 [references/workbook-spec.md](references/workbook-spec.md)。生成器负责把输入和公式稳定写入 `.xlsx`，并检查公式、工作表结构和文件容器。

## 验证

```bash
python -m unittest discover -s tests -v
python -m py_compile scripts/build_workbook.py
```

## License

[MIT](LICENSE)
