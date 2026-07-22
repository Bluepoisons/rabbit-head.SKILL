<p align="center">
  <img src="docs/workbook-preview.png" alt="兔头.SKILL 数值工作簿预览" width="960">
</p>

<h1 align="center">兔头.SKILL</h1>

<p align="center">
  面向游戏数值分析的可审计 Excel 计算 Skill
</p>

<p align="center">
  <a href="https://github.com/Bluepoisons/rabbit-head.SKILL/actions/workflows/ci.yml"><img src="https://github.com/Bluepoisons/rabbit-head.SKILL/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-2F75B5.svg" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/Python-3.10%2B-3776AB.svg" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/output-.xlsx-217346.svg" alt="Excel .xlsx">
  <img src="https://img.shields.io/badge/focus-DPS%20%7C%20TTK%20%7C%20Total%20Damage-CB3837.svg" alt="DPS TTK Total Damage">
</p>

<p align="center"><strong>还在为苦于算dps而烦恼吗，兔头skil他来了。</strong></p>

---

## 先说结论

兔头.SKILL 把伤害、攻击间隔、攻速、暴击、持续时间、覆盖率、Buff 叠加和目标属性拆成明确输入，再用 Excel 公式计算 **DPS、总伤、TTK、提升率与边界场景**。

它输出的不是一张只有结论的表，而是一份可以追踪输入、检查口径、修改参数并重新计算的数值模型。

```text
游戏规则 + 原始数值
        ↓
单位与计算口径
        ↓
Excel 输入与公式
        ↓
DPS / TTK / 总伤 / 提升率 / 场景对比
        ↓
独立复算与边界检查
```

## 计算能力

| 领域 | 可以计算 | 关键口径 |
| --- | --- | --- |
| 输出 | 单次伤害、持续 DPS、技能期 DPS、时间窗总伤 | 首击时点、攻击间隔、端点是否计入 |
| 生存 | 击杀次数、TTK、治疗或减伤后的有效生命 | 防御公式、最低伤害、舍入阶段 |
| 随机 | 暴击期望、触发收益、概率加权结果 | 期望值不等于单次实战结果 |
| 强化 | 攻击力、攻速、易伤、减伤与 Buff 组合 | 加算、乘算、覆盖、上限、结算顺序 |
| 周期 | 技能持续时间、冷却周期、覆盖率 | 启动时间、空窗期、循环边界 |
| 效率 | 移速、费用效率、产能、刷新频率 | 单位统一、时间基准、比较分母 |

## 公式不是黑箱

| 结果 | 基础公式 | 必须确认的条件 |
| --- | --- | --- |
| 攻击频率 | `1 / 攻击间隔` | 攻击间隔单位为秒/次 |
| 持续 DPS | `单次伤害 / 攻击间隔` | 不包含前摇、停顿和离散边界 |
| 暴击期望倍率 | `1 + 暴击率 × (暴击倍率 - 1)` | 只表示长期期望 |
| 击杀次数 | `CEILING(目标生命 / 单次伤害)` | 伤害固定且目标不治疗 |
| TTK | `首击延迟 + (击杀次数 - 1) × 攻击间隔` | 首击是否在 `t = 0` 发生 |
| 提升率 | `新结果 / 基准结果 - 1` | 基准结果不能为 0 |

护甲、减伤、攻速和倍率的实际公式必须以对应游戏规则为准。规则不明确时，Skill 会标记为 `待确认`，不会自行发明一套结算逻辑。

## “拉 Excel”

“拉 Excel”在相关社区语境中，是把游戏机制拆成参数和公式，用计算回答：

> DPS 怎么样？多少数值才能变强？提升率是多少？

“兔头”则常被用来调侃关注角色强度、看到新角色先问 DPS 的玩家。本项目取的是这层含义：**先统一口径，再拉表计算。**

小杯、大杯、超大杯也可以算，但需要先给出明确阈值。没有阈值就不凭感觉分杯。

<details>
<summary><strong>查看项目命名的公开语境来源</strong></summary>

公开资料可参考：

- [血狼破军 - 萌娘百科](https://mzh.moegirl.org.cn/%E8%A1%80%E7%8B%BC%E7%A0%B4%E5%86%9B)：收录“拉 Excel”“兔头”“DPS 怎么样”“杯论”等社区用法。
- [Bilibili：血狼破军 Excel 搜索](https://search.bilibili.com/all?keyword=%E8%A1%80%E7%8B%BC%E7%A0%B4%E5%86%9B%20Excel)：可见 DPS 对比、总伤计算和横向比较等直播切片。

这些名称只用于说明项目命名语境，不表示本项目与相关主播或社区存在关联或授权关系。

</details>

## 快速开始

### 安装为 Codex Skill

```bash
git clone https://github.com/Bluepoisons/rabbit-head.SKILL.git \
  ~/.codex/skills/build-calculated-excel
```

### 在 Codex 中调用

```text
使用 $build-calculated-excel，按以下角色数据计算基础 DPS、技能期 DPS、
30 秒总伤和 TTK，并列出公式、单位、叠加顺序与待确认口径。
```

仓库品牌名为“兔头.SKILL”；Skill 标识使用符合 Codex 命名规范的 `build-calculated-excel`。

### 命令行生成

```bash
python -m pip install -r requirements.txt

python scripts/build_workbook.py \
  references/example-spec.json \
  output.xlsx \
  --require-formulas
```

安装 LibreOffice 后可以增加 `--recalculate`，为工作簿写入公式缓存值。

## 输出约定

| 工作表 | 何时创建 | 内容 |
| --- | --- | --- |
| `输入` | 默认 | 原始数值、单位、来源和计算假设 |
| `计算` | 默认 | 引用输入单元格的公式与结果 |
| `场景` | 需要比较时 | 不同配装、目标、时间窗或边界条件 |
| `待确认` | 口径不完整时 | 足以改变结果、不能静默猜测的问题 |

- 黄色单元格：可编辑输入
- 蓝色单元格：Excel 公式
- 完整精度参与计算，显示精度与结算舍入分开
- 外部文本默认不作为公式执行，避免公式注入
- 关键结果使用独立计算再复核一次

## 项目结构

```text
.
├── SKILL.md                       # Codex Skill 计算流程与公式约定
├── agents/openai.yaml             # Skill 展示元数据
├── scripts/build_workbook.py      # JSON -> XLSX 生成器
├── references/
│   ├── workbook-spec.md           # 输入规格说明
│   └── example-spec.json          # 基础战斗计算示例
├── examples/
│   └── combat-balance-demo.xlsx   # 可直接打开的示例工作簿
├── tests/                         # 生成器与元数据测试
└── .github/workflows/ci.yml       # 持续集成
```

JSON 规格详见 [references/workbook-spec.md](references/workbook-spec.md)。

## 本地验证

```bash
python -m unittest discover -s tests -v
python -m py_compile scripts/build_workbook.py
```

## 贡献与许可

问题反馈和计算模型建议请使用 [GitHub Issues](https://github.com/Bluepoisons/rabbit-head.SKILL/issues)。提交代码前请阅读 [CONTRIBUTING.md](CONTRIBUTING.md)，并确保示例工作簿、公式测试与 Skill 元数据保持一致。

本项目使用 [MIT License](LICENSE)。
