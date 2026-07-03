"""Excel 公式生成器。

所有公式均通过字段 key（如 ``plan_buy_price``）引用，生成器会根据 schema
将 key 解析为 Excel 列字母后，再写入单元格。

公式统一使用 ``IFERROR`` 包裹，避免空值或除零时出现 ``#DIV/0!`` 等错误。
"""

from typing import Callable, Dict


# ---------------------------------------------------------------------------
# 工具函数
# ---------------------------------------------------------------------------


def col_letter(index: int) -> str:
    """将 1-based 列索引转换为 Excel 列字母（A, B, ..., Z, AA, ...）。"""
    result = ""
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def build_col_map(fields) -> Dict[str, str]:
    """根据字段列表构建 ``{field_key: col_letter}`` 映射。

    ``fields`` 可以是 schema 中的 ``Field`` 对象列表，也可以是包含 ``key`` 的字典列表。
    """
    result = {}
    for idx, field in enumerate(fields):
        if hasattr(field, "key"):
            key = field.key
        else:
            key = field["key"]
        result[key] = col_letter(idx + 1)
    return result


# ---------------------------------------------------------------------------
# 公式模板
# ---------------------------------------------------------------------------


def _risk_per_share(row: int, cm: Dict[str, str]) -> str:
    return f"=IFERROR({cm['plan_buy_price']}{row}-{cm['stop_loss']}{row},\"\")"


def _reward_risk_ratio_1(row: int, cm: Dict[str, str]) -> str:
    return (
        f"=IFERROR(({cm['target_price_1']}{row}-{cm['plan_buy_price']}{row})"
        f"/{cm['risk_per_share']}{row},\"\")"
    )


def _reward_risk_ratio_2(row: int, cm: Dict[str, str]) -> str:
    return (
        f"=IFERROR(({cm['target_price_2']}{row}-{cm['plan_buy_price']}{row})"
        f"/{cm['risk_per_share']}{row},\"\")"
    )


def _max_loss_per_trade(row: int, cm: Dict[str, str]) -> str:
    # 单笔风险比例存储为文本 "0.3%"，需先转换为数值
    risk_ratio = (
        f"SUBSTITUTE({cm['risk_ratio']}{row},\"%\",\"\")/100"
    )
    return f"=IFERROR({cm['account_capital']}{row}*{risk_ratio},\"\")"


def _planned_shares(row: int, cm: Dict[str, str]) -> str:
    # A 股以 100 股为 1 手，向下取整到 100 的倍数
    return (
        f"=IFERROR(IF({cm['risk_per_share']}{row}<=0,\"\","
        f"FLOOR({cm['max_loss_per_trade']}{row}/{cm['risk_per_share']}{row},100)),\"\")"
    )


def _planned_amount(row: int, cm: Dict[str, str]) -> str:
    return (
        f"=IFERROR({cm['planned_shares']}{row}*{cm['plan_buy_price']}{row},\"\")"
    )


def _planned_position_ratio(row: int, cm: Dict[str, str]) -> str:
    return (
        f"=IFERROR({cm['planned_amount']}{row}/{cm['account_capital']}{row},\"\")"
    )


def _is_trade_allowed(row: int, cm: Dict[str, str]) -> str:
    # 硬门槛：市场非红、板块非弱、B点明确、止损已填、每股风险>0、目标1盈亏比>=2
    return (
        f"=IFERROR(IF(AND("
        f"{cm['market_status']}{row}<>\"红\","
        f"{cm['sector_strength']}{row}<>\"弱\","
        f"{cm['b_point_type']}{row}<>\"暂无B点\","
        f"{cm['stop_loss']}{row}<>\"\","
        f"{cm['risk_per_share']}{row}>0,"
        f"{cm['reward_risk_ratio_1']}{row}>=2),\"是\",\"否\"),\"否\")"
    )


def _actual_profit_loss(row: int, cm: Dict[str, str]) -> str:
    return (
        f"=IFERROR({cm['actual_sell_price']}{row}*{cm['actual_sell_qty']}{row}"
        f"-{cm['actual_buy_price']}{row}*{cm['actual_buy_qty']}{row}"
        f"-{cm['fees']}{row},\"\")"
    )


def _actual_return_rate(row: int, cm: Dict[str, str]) -> str:
    return (
        f"=IFERROR({cm['actual_profit_loss']}{row}"
        f"/({cm['actual_buy_price']}{row}*{cm['actual_buy_qty']}{row}),\"\")"
    )


def _initial_risk_amount(row: int, cm: Dict[str, str]) -> str:
    return (
        f"=IFERROR(({cm['actual_buy_price']}{row}-{cm['stop_loss']}{row})"
        f"*{cm['actual_buy_qty']}{row},\"\")"
    )


def _actual_r_multiple(row: int, cm: Dict[str, str]) -> str:
    return (
        f"=IFERROR({cm['actual_profit_loss']}{row}"
        f"/{cm['initial_risk_amount']}{row},\"\")"
    )


# ---------------------------------------------------------------------------
# 公式注册表
# ---------------------------------------------------------------------------

FormulaBuilder = Callable[[int, Dict[str, str]], str]

FORMULAS: Dict[str, FormulaBuilder] = {
    "risk_per_share": _risk_per_share,
    "reward_risk_ratio_1": _reward_risk_ratio_1,
    "reward_risk_ratio_2": _reward_risk_ratio_2,
    "max_loss_per_trade": _max_loss_per_trade,
    "planned_shares": _planned_shares,
    "planned_amount": _planned_amount,
    "planned_position_ratio": _planned_position_ratio,
    "is_trade_allowed": _is_trade_allowed,
    "actual_profit_loss": _actual_profit_loss,
    "actual_return_rate": _actual_return_rate,
    "initial_risk_amount": _initial_risk_amount,
    "actual_r_multiple": _actual_r_multiple,
}


def get_formula(key: str) -> FormulaBuilder:
    """通过 key 获取公式构建函数。"""
    try:
        return FORMULAS[key]
    except KeyError as exc:
        raise KeyError(f"未注册的公式 key: {key}") from exc
