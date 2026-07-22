<p align="center">
  <img src="docs/workbook-preview.png" alt="兔头.SKILL 工作簿预览" width="920">
</p>

<h1 align="center">兔头.SKILL</h1>

<p align="center">面向游戏数值策划与规则设计的可审计 Excel 生成 Skill</p>

<p align="center">
  <a href="https://github.com/Bluepoisons/rabbit-head.SKILL/actions/workflows/ci.yml"><img src="https://github.com/Bluepoisons/rabbit-head.SKILL/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-2F75B5.svg" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/Python-3.10%2B-3776AB.svg" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/output-.xlsx-217346.svg" alt="Excel .xlsx">
</p>

> 还在为苦于算dps而烦恼吗，兔头skil他来了。

兔头.SKILL 将零散的游戏机制、平衡参数和验收规则整理成结构清晰、公式可追踪、结论可复核的 Excel 工作簿。它既可以作为 Codex Skill 使用，也可以通过命令行独立生成 `.xlsx` 文件。

## 核心能力

- 数值建模：记录基础值、倍率、单位、公式、舍入、边界与叠加顺序。
- DPS 与 TTK：把伤害、攻击间隔、攻速、暴击和 Buff 组合拆成可复核公式。
- 规则结构化：使用稳定 ID 记录触发条件、前置条件、效果、例外和清理逻辑。
- 平衡场景：同时保留基准、边界、压力和最坏组合场景。
- 决策分层：严格区分“已确认”“建议”和“待确认”，不把猜测写成事实。
- 验收设计：自动组织 Given/When/Then 场景和预期数值结果。
- 专业输出：冻结表头、筛选、状态配色、输入/公式区分和数据验证。
- 安全与校验：防止公式注入，重新打开文件并检查公式、工作表和 XLSX 容器完整性。

## 快速安装

将仓库克隆到 Codex Skills 目录：

```bash
git clone https://github.com/Bluepoisons/rabbit-head.SKILL.git \
  ~/.codex/skills/build-calculated-excel
```

之后在 Codex 中调用：

```text
使用 $build-calculated-excel，计算这个单位的 DPS、TTK 和三种 Buff 叠加结果，
并生成包含规则、数值公式、验收场景和待确认项的 Excel。
```

仓库使用“兔头.SKILL”作为项目品牌；Skill 内部名称遵循 Codex 命名规范，保持为 `build-calculated-excel`。

## 命令行使用

安装依赖：

```bash
python -m pip install -r requirements.txt
```

生成示例工作簿：

```bash
python scripts/build_workbook.py \
  references/example-spec.json \
  output.xlsx \
  --require-formulas
```

本机安装 LibreOffice 后，可增加 `--recalculate`，让生成文件立即携带公式缓存值：

```bash
python scripts/build_workbook.py \
  references/example-spec.json \
  output.xlsx \
  --require-formulas \
  --recalculate
```

## 工作簿结构

典型游戏数值工作簿包含以下页面：

| 工作表 | 用途 |
| --- | --- |
| 策划总览 | 记录范围、核心结论、来源和决策状态 |
| 数值计算 | 保存输入、单位、公式、输出和敏感性场景 |
| 规则 | 描述触发、前置条件、效果、例外和重置 |
| 交互与验收 | 保存 Given/When/Then 与预期数值 |
| 待确认项 | 阻止未决策内容被静默实现 |

## 设计原则

1. 输入与结果分离：黄色单元格表示输入，蓝色单元格表示公式。
2. 数值必须可解释：每个关键结果都要能追溯到来源、单位和公式。
3. 推荐值不是事实：没有被确认的平衡参数必须标记为“建议”。
4. 组合必须计算：永久 Buff、场地倍率和特殊状态需要验证共同生效的最坏情况。
5. 规则必须可验收：高风险生命周期规则应至少覆盖创建、重复应用、失效、销毁和复用。

## 项目结构

```text
.
├── SKILL.md                       # Codex Skill 核心工作流
├── agents/openai.yaml             # Skill UI 元数据
├── scripts/build_workbook.py      # JSON -> XLSX 生成器
├── references/
│   ├── workbook-spec.md           # 输入规格说明
│   └── example-spec.json          # 可运行示例
├── examples/
│   └── combat-balance-demo.xlsx   # 示例输出
├── tests/                         # 生成器与 Skill 元数据测试
└── .github/workflows/ci.yml       # 持续集成
```

## 本地验证

```bash
python -m unittest discover -s tests -v
python -m py_compile scripts/build_workbook.py
```

## 贡献

问题反馈和功能建议请使用 GitHub Issues。提交代码前请阅读 [CONTRIBUTING.md](CONTRIBUTING.md)，并确保示例工作簿、公式测试与 Skill 元数据保持一致。

## License

本项目使用 [MIT License](LICENSE)。
