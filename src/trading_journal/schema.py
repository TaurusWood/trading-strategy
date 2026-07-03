"""工作簿 schema 定义。

本文件是项目的核心配置文件：所有 sheet、字段、枚举引用、公式引用、列宽和
数字格式都在这里定义。生成器读取本 schema 后构造 Excel 工作簿。

修改字段时请先修改本文件，再同步调整公式和测试。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, List, Optional



@dataclass
class Field:
    """一个 Excel 列字段的定义。"""

    key: str
    title: str
    type: str = "text"  # text | number | date | percent | enum | formula
    required: bool = False
    enum: Optional[str] = None  # 引用 enums.ENUM_REGISTRY 中的 key
    formula: Optional[str] = None  # 引用 formulas.FORMULAS 中的 key
    width: int = 14
    number_format: Optional[str] = None
    manual: bool = True  # 是否手动输入；公式列自动为 False

    def __post_init__(self):
        if self.formula:
            self.type = "formula"
            self.manual = False
        elif self.enum:
            self.type = "enum"


@dataclass
class StatMetric:
    """统计面板上的一个指标行。"""

    label: str
    value: Any = ""
    number_format: Optional[str] = None
    is_formula: bool = False


@dataclass
class Sheet:
    """一个 Excel sheet 的定义。"""

    key: str
    name: str
    fields: List[Field] = field(default_factory=list)
    default_rows: Optional[List[dict]] = None
    stat_metrics: Optional[List[StatMetric]] = None
    is_enum_source: bool = False  # 是否为枚举配置 sheet


@dataclass
class WorkbookSchema:
    """整个工作簿的 schema。"""

    version: str
    filename: str
    sheets: List[Sheet]


# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

OUTPUT_FILENAME = "A股波段交易日志-v0.1.xlsx"


# ---------------------------------------------------------------------------
# Sheet：交易计划记录
# ---------------------------------------------------------------------------

PLAN_FIELDS: List[Field] = [
    Field(key="plan_id", title="计划ID", required=True, width=16),
    Field(
        key="strategy_version",
        title="策略版本",
        enum="strategy_version",
        required=True,
        width=16,
    ),
    Field(
        key="plan_date",
        title="计划日期",
        type="date",
        required=True,
        width=14,
        number_format="yyyy-mm-dd",
    ),
    Field(key="stock_code", title="股票代码", required=True, width=14),
    Field(key="stock_name", title="股票名称", required=True, width=14),
    Field(key="sector", title="所属板块", width=16),
    Field(
        key="trading_cycle",
        title="交易周期",
        enum="trading_cycle",
        width=14,
    ),
    Field(
        key="b_point_type",
        title="B点类型",
        enum="b_point_type",
        required=True,
        width=14,
    ),
    Field(
        key="current_stage",
        title="当前阶段",
        enum="current_stage",
        required=True,
        width=14,
    ),
    Field(
        key="market_status",
        title="市场状态",
        enum="market_status",
        required=True,
        width=12,
    ),
    Field(
        key="sector_strength",
        title="板块强度",
        enum="sector_strength",
        required=True,
        width=12,
    ),
    Field(
        key="planned_action",
        title="计划动作",
        enum="planned_action",
        width=12,
    ),
    Field(
        key="plan_buy_price",
        title="计划买入价",
        type="number",
        required=True,
        width=14,
        number_format="0.00",
    ),
    Field(
        key="buy_range_low",
        title="买入区间下限",
        type="number",
        width=14,
        number_format="0.00",
    ),
    Field(
        key="buy_range_high",
        title="买入区间上限",
        type="number",
        width=14,
        number_format="0.00",
    ),
    Field(
        key="stop_loss",
        title="止损价",
        type="number",
        required=True,
        width=12,
        number_format="0.00",
    ),
    Field(
        key="target_price_1",
        title="目标价1",
        type="number",
        required=True,
        width=12,
        number_format="0.00",
    ),
    Field(
        key="target_price_2",
        title="目标价2",
        type="number",
        width=12,
        number_format="0.00",
    ),
    Field(
        key="risk_per_share",
        title="每股风险",
        formula="risk_per_share",
        width=12,
        number_format="0.00",
    ),
    Field(
        key="reward_risk_ratio_1",
        title="目标1盈亏比",
        formula="reward_risk_ratio_1",
        width=14,
        number_format="0.00",
    ),
    Field(
        key="reward_risk_ratio_2",
        title="目标2盈亏比",
        formula="reward_risk_ratio_2",
        width=14,
        number_format="0.00",
    ),
    Field(
        key="account_capital",
        title="账户资金",
        type="number",
        required=True,
        width=14,
        number_format="#,##0.00",
    ),
    Field(
        key="risk_ratio",
        title="单笔风险比例",
        enum="risk_ratio",
        required=True,
        width=14,
    ),
    Field(
        key="max_loss_per_trade",
        title="单笔允许亏损",
        formula="max_loss_per_trade",
        width=14,
        number_format="#,##0.00",
    ),
    Field(
        key="planned_shares",
        title="计划买入股数",
        formula="planned_shares",
        width=14,
        number_format="0",
    ),
    Field(
        key="planned_amount",
        title="计划买入金额",
        formula="planned_amount",
        width=16,
        number_format="#,##0.00",
    ),
    Field(
        key="planned_position_ratio",
        title="计划仓位比例",
        formula="planned_position_ratio",
        width=14,
        number_format="0.00%",
    ),
    Field(
        key="is_trade_allowed",
        title="是否允许交易",
        formula="is_trade_allowed",
        width=14,
    ),
    Field(
        key="buy_reason",
        title="买入理由",
        type="text",
        required=True,
        width=40,
    ),
    Field(
        key="failure_condition",
        title="失败条件",
        type="text",
        required=True,
        width=30,
    ),
    Field(
        key="no_buy_condition",
        title="不买条件",
        type="text",
        required=True,
        width=30,
    ),
    Field(
        key="actual_buy_date",
        title="实际买入日期",
        type="date",
        width=14,
        number_format="yyyy-mm-dd",
    ),
    Field(
        key="actual_buy_price",
        title="实际买入价",
        type="number",
        width=14,
        number_format="0.00",
    ),
    Field(
        key="actual_buy_qty",
        title="实际买入数量",
        type="number",
        width=14,
        number_format="0",
    ),
    Field(
        key="actual_sell_date",
        title="实际卖出日期",
        type="date",
        width=14,
        number_format="yyyy-mm-dd",
    ),
    Field(
        key="actual_sell_price",
        title="实际卖出价",
        type="number",
        width=14,
        number_format="0.00",
    ),
    Field(
        key="actual_sell_qty",
        title="实际卖出数量",
        type="number",
        width=14,
        number_format="0",
    ),
    Field(
        key="fees",
        title="费用",
        type="number",
        width=12,
        number_format="0.00",
    ),
    Field(
        key="actual_profit_loss",
        title="实际盈亏金额",
        formula="actual_profit_loss",
        width=16,
        number_format="#,##0.00",
    ),
    Field(
        key="actual_return_rate",
        title="实际收益率",
        formula="actual_return_rate",
        width=14,
        number_format="0.00%",
    ),
    Field(
        key="initial_risk_amount",
        title="初始风险金额",
        formula="initial_risk_amount",
        width=16,
        number_format="#,##0.00",
    ),
    Field(
        key="actual_r_multiple",
        title="实际R倍数",
        formula="actual_r_multiple",
        width=14,
        number_format="0.00",
    ),
    Field(
        key="trade_result",
        title="交易结果",
        enum="trade_result",
        width=12,
    ),
    Field(
        key="planned_buy_followed",
        title="是否按计划买入",
        enum="yes_no_partial",
        width=14,
    ),
    Field(
        key="planned_stop_loss_followed",
        title="是否按计划止损",
        enum="yes_no_partial",
        width=14,
    ),
    Field(
        key="planned_take_profit_followed",
        title="是否按计划止盈",
        enum="yes_no_partial",
        width=14,
    ),
    Field(
        key="judgment_correct",
        title="判断是否正确",
        enum="yes_no_partial",
        width=14,
    ),
    Field(
        key="execution_correct",
        title="执行是否正确",
        enum="yes_no_partial",
        width=14,
    ),
    Field(
        key="main_error_type",
        title="主要错误类型",
        enum="error_type",
        width=14,
    ),
    Field(
        key="review_conclusion",
        title="复盘结论",
        type="text",
        width=40,
    ),
    Field(
        key="strategy_adjustment",
        title="策略修正建议",
        type="text",
        width=40,
    ),
    Field(
        key="include_in_stats",
        title="是否纳入统计",
        enum="include_in_stats",
        width=14,
    ),
]


# ---------------------------------------------------------------------------
# Sheet：枚举配置
# ---------------------------------------------------------------------------

ENUM_CONFIG_FIELDS: List[Field] = [
    Field(key="enum_group_1", title="枚举组1", width=16),
    Field(key="enum_group_2", title="枚举组2", width=16),
    Field(key="enum_group_3", title="枚举组3", width=16),
    Field(key="enum_group_4", title="枚举组4", width=16),
    Field(key="enum_group_5", title="枚举组5", width=16),
    Field(key="enum_group_6", title="枚举组6", width=16),
    Field(key="enum_group_7", title="枚举组7", width=16),
    Field(key="enum_group_8", title="枚举组8", width=16),
    Field(key="enum_group_9", title="枚举组9", width=16),
    Field(key="enum_group_10", title="枚举组10", width=16),
    Field(key="enum_group_11", title="枚举组11", width=16),
    Field(key="enum_group_12", title="枚举组12", width=16),
    Field(key="enum_group_13", title="枚举组13", width=16),
]

# 将枚举注册表按顺序分配到枚举配置 sheet 的列
ENUM_GROUPS_ORDER = [
    "trading_cycle",
    "b_point_type",
    "current_stage",
    "market_status",
    "sector_strength",
    "planned_action",
    "risk_ratio",
    "trade_result",
    "yes_no_partial",
    "error_type",
    "include_in_stats",
    "strategy_status",
    "strategy_version",
]


# ---------------------------------------------------------------------------
# Sheet：策略版本
# ---------------------------------------------------------------------------

STRATEGY_VERSION_FIELDS: List[Field] = [
    Field(key="strategy_version", title="策略版本", required=True, width=16),
    Field(
        key="effective_date",
        title="生效日期",
        type="date",
        width=14,
        number_format="yyyy-mm-dd",
    ),
    Field(
        key="status",
        title="状态",
        enum="strategy_status",
        width=12,
    ),
    Field(key="core_buy_points", title="核心买点", width=40),
    Field(key="hard_thresholds", title="硬门槛", width=50),
    Field(
        key="max_risk_per_trade",
        title="单笔风险上限",
        type="percent",
        width=14,
        number_format="0.00%",
    ),
    Field(key="changes", title="修改内容", width=40),
    Field(key="change_reason", title="修改原因", width=40),
    Field(
        key="sample_target",
        title="验证样本目标",
        type="number",
        width=14,
        number_format="0",
    ),
    Field(key="notes", title="备注", width=40),
]

STRATEGY_VERSION_DEFAULT_ROW = {
    "strategy_version": "A股波段-v0.2",
    "status": "使用中",
    "core_buy_points": "B1突破 / B2回踩 / B3趋势延续 / B4区间低吸",
    "hard_thresholds": "市场非红、板块非弱、B点明确、止损明确、目标1盈亏比>=2",
    "max_risk_per_trade": 0.005,
    "sample_target": 20,
}


# ---------------------------------------------------------------------------
# Sheet：统计面板
# ---------------------------------------------------------------------------

STATS_METRICS: List[StatMetric] = [
    StatMetric(label="总计划数", value='=COUNTA(交易计划记录!A:A)-1', number_format="0"),
    StatMetric(label="实际交易数", value='=COUNTA(交易计划记录!AF:AF)-1', number_format="0"),
    StatMetric(label="纳入统计交易数", value='=COUNTIF(交易计划记录!AZ:AZ,"是")', number_format="0"),
    StatMetric(
        label="胜率",
        value='=IFERROR(COUNTIFS(交易计划记录!AZ:AZ,"是",交易计划记录!AQ:AQ,"盈利")/B3,"")',
        number_format="0.00%",
    ),
    StatMetric(
        label="平均盈利R",
        value='=IFERROR(AVERAGEIFS(交易计划记录!AP:AP,交易计划记录!AQ:AQ,"盈利",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00",
    ),
    StatMetric(
        label="平均亏损R",
        value='=IFERROR(AVERAGEIFS(交易计划记录!AP:AP,交易计划记录!AQ:AQ,"亏损",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00",
    ),
    StatMetric(
        label="平均R",
        value='=IFERROR(AVERAGEIFS(交易计划记录!AP:AP,交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00",
    ),
    StatMetric(
        label="期望值R",
        value='=IFERROR(B4*B5-(1-B4)*ABS(B6),"")',
        number_format="0.00",
    ),
    StatMetric(
        label="最大单笔盈利R",
        value='=IFERROR(MAXIFS(交易计划记录!AP:AP,交易计划记录!AQ:AQ,"盈利",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00",
    ),
    StatMetric(
        label="最大单笔亏损R",
        value='=IFERROR(MINIFS(交易计划记录!AP:AP,交易计划记录!AQ:AQ,"亏损",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00",
    ),
    StatMetric(
        label="B1胜率",
        value='=IFERROR(COUNTIFS(交易计划记录!H:H,"B1突破",交易计划记录!AQ:AQ,"盈利",交易计划记录!AZ:AZ,"是")/COUNTIFS(交易计划记录!H:H,"B1突破",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00%",
    ),
    StatMetric(
        label="B2胜率",
        value='=IFERROR(COUNTIFS(交易计划记录!H:H,"B2回踩",交易计划记录!AQ:AQ,"盈利",交易计划记录!AZ:AZ,"是")/COUNTIFS(交易计划记录!H:H,"B2回踩",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00%",
    ),
    StatMetric(
        label="B3胜率",
        value='=IFERROR(COUNTIFS(交易计划记录!H:H,"B3趋势延续",交易计划记录!AQ:AQ,"盈利",交易计划记录!AZ:AZ,"是")/COUNTIFS(交易计划记录!H:H,"B3趋势延续",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00%",
    ),
    StatMetric(
        label="B4胜率",
        value='=IFERROR(COUNTIFS(交易计划记录!H:H,"B4区间低吸",交易计划记录!AQ:AQ,"盈利",交易计划记录!AZ:AZ,"是")/COUNTIFS(交易计划记录!H:H,"B4区间低吸",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00%",
    ),
    StatMetric(
        label="按计划交易平均R",
        value='=IFERROR(AVERAGEIFS(交易计划记录!AP:AP,交易计划记录!AV:AV,"是",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00",
    ),
    StatMetric(
        label="非计划交易平均R",
        value='=IFERROR(AVERAGEIFS(交易计划记录!AP:AP,交易计划记录!AV:AV,"否",交易计划记录!AZ:AZ,"是"),"")',
        number_format="0.00",
    ),
    StatMetric(label="当前策略结论", value="", number_format=None),
]


# ---------------------------------------------------------------------------
# 组装 WorkbookSchema
# ---------------------------------------------------------------------------

WORKBOOK_SCHEMA = WorkbookSchema(
    version="0.1.0",
    filename=OUTPUT_FILENAME,
    sheets=[
        Sheet(
            key="trade_plan",
            name="交易计划记录",
            fields=PLAN_FIELDS,
        ),
        Sheet(
            key="enum_config",
            name="枚举配置",
            fields=ENUM_CONFIG_FIELDS,
            is_enum_source=True,
        ),
        Sheet(
            key="strategy_version",
            name="策略版本",
            fields=STRATEGY_VERSION_FIELDS,
            default_rows=[STRATEGY_VERSION_DEFAULT_ROW],
        ),
        Sheet(
            key="stats",
            name="统计面板",
            stat_metrics=STATS_METRICS,
        ),
    ],
)


# ---------------------------------------------------------------------------
# 便捷访问函数
# ---------------------------------------------------------------------------


def get_schema() -> WorkbookSchema:
    """返回当前工作簿 schema。"""
    return WORKBOOK_SCHEMA


def get_sheet_by_key(key: str) -> Sheet:
    """通过 key 获取 sheet 定义。"""
    for sheet in WORKBOOK_SCHEMA.sheets:
        if sheet.key == key:
            return sheet
    raise KeyError(f"未定义的 sheet key: {key}")


def get_field_by_key(sheet_key: str, field_key: str) -> Field:
    """通过 sheet key 和 field key 获取字段定义。"""
    sheet = get_sheet_by_key(sheet_key)
    for field in sheet.fields:
        if field.key == field_key:
            return field
    raise KeyError(f"未定义的字段: {sheet_key}.{field_key}")


