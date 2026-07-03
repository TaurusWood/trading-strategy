# A 股波段交易日志生成器

一个轻量 Python 工具，用于生成结构化的 Excel 交易日志模板：

```text
dist/A股波段交易日志-v0.1.xlsx
```

服务于 A 股中短线波段交易流程：交易前写计划、交易中记录执行、交易后复盘验证。

> **定位**：这是交易计划、执行记录和复盘验证工具，不是行情终端、荐股系统或自动交易系统。

---

## 快速开始

```bash
# 1. 创建并激活虚拟环境
python3 -m venv .venv
source .venv/bin/activate

# 2. 安装项目及开发依赖
pip install -e ".[dev]"

# 3. 生成 Excel 模板
python scripts/generate_template.py

# 4. 运行测试
pytest
```

生成产物：

```text
dist/A股波段交易日志-v0.1.xlsx
```

---

## 工作簿结构

| Sheet        | 说明                              |
| ------------ | --------------------------------- |
| 交易计划记录 | 核心：计划、执行、复盘            |
| 枚举配置     | 下拉选项数据源                    |
| 策略版本     | 策略迭代记录                      |
| 统计面板     | 汇总指标（公式/透视表）           |

核心字段包括：计划 ID、B 点类型、市场状态、板块强度、买入区间、止损价、目标价、每股风险、盈亏比、计划股数/金额/仓位、实际成交、R 倍数、复盘结论等。

详细字段说明与枚举值见 [`docs/trading/JOURNAL.md`](docs/trading/JOURNAL.md)。

---

## 项目文档

| 文件                              | 用途                       |
| --------------------------------- | -------------------------- |
| [`README.md`](README.md)          | 项目说明与快速开始         |
| [`AGENTS.md`](AGENTS.md)          | AI 协作规则、边界、工作流  |
| [`TASK.md`](TASK.md)              | 当前任务、路线图、完成状态 |
| [`docs/README.md`](docs/README.md)| 交易体系文档索引           |
| [`docs/trading/STRATEGY.md`](docs/trading/STRATEGY.md) | 交易策略总纲     |
| [`docs/trading/B_POINTS.md`](docs/trading/B_POINTS.md) | B 点分类细则     |
| [`docs/trading/RISK.md`](docs/trading/RISK.md)         | 止损、止盈、仓位 |
| [`docs/trading/JOURNAL.md`](docs/trading/JOURNAL.md)   | 日志结构与复盘   |

---

## 项目结构

```text
project-root/
├── AGENTS.md
├── README.md
├── TASK.md
├── pyproject.toml
├── src/trading_journal/
│   ├── __init__.py
│   ├── enums.py
│   ├── schema.py
│   ├── formulas.py
│   ├── validation.py
│   ├── styles.py
│   └── excel_generator.py
├── scripts/
│   └── generate_template.py
├── tests/
│   ├── test_schema.py
│   ├── test_formulas.py
│   └── test_excel_generation.py
├── docs/
│   └── trading/
└── dist/
    └── A股波段交易日志-v0.1.xlsx
```

---

## 开发约定

1. **Schema-driven**：字段、sheet、枚举、公式、格式优先定义在 `schema.py`。
2. **先改 schema，再改生成器与测试**：修改字段时同步更新 `docs/trading/JOURNAL.md` 和 `TASK.md`。
3. **Excel 公式优先**：核心计算写入 Excel 公式，并防御空值与除零。
4. **中文 Excel，英文代码**：Excel 面向用户使用中文；Python 模块/变量/字段 key 使用英文 snake_case。

完整规则见 [`AGENTS.md`](AGENTS.md)。

---

## 版本

当前版本：`v0.1`

- 已生成 `dist/A股波段交易日志-v0.1.xlsx`
- 已通过 pytest 测试

---

## 金融边界

本项目仅用于记录和复盘交易计划，不提供投资建议，不保证盈利，不替用户做交易决策。

用户应自行承担投资风险。
