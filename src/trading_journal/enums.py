"""枚举定义。

所有面向 Excel 的枚举值使用中文，与 schema 中的 title 保持一致。
"""

from dataclasses import dataclass
from typing import List


@dataclass(frozen=True)
class EnumGroup:
    """一组 Excel 下拉选项。"""

    key: str
    title: str
    values: List[str]

    def __iter__(self):
        return iter(self.values)


# ---------------------------------------------------------------------------
# 枚举分组
# ---------------------------------------------------------------------------

TRADING_CYCLE = EnumGroup(
    key="trading_cycle",
    title="交易周期",
    values=["短线", "中短波段", "中期波段"],
)

B_POINT_TYPE = EnumGroup(
    key="b_point_type",
    title="B点类型",
    values=["B1突破", "B2回踩", "B3趋势延续", "B4区间低吸", "暂无B点"],
)

CURRENT_STAGE = EnumGroup(
    key="current_stage",
    title="当前阶段",
    values=[
        "上升趋势",
        "震荡平台",
        "突破确认",
        "回踩确认",
        "趋势加速",
        "高位分歧",
        "下跌反抽",
        "破位下跌",
    ],
)

MARKET_STATUS = EnumGroup(
    key="market_status",
    title="市场状态",
    values=["绿", "黄", "红"],
)

SECTOR_STRENGTH = EnumGroup(
    key="sector_strength",
    title="板块强度",
    values=["强", "中", "弱"],
)

PLANNED_ACTION = EnumGroup(
    key="planned_action",
    title="计划动作",
    values=["买入", "观察", "放弃"],
)

RISK_RATIO = EnumGroup(
    key="risk_ratio",
    title="单笔风险比例",
    values=["0.3%", "0.5%", "1%"],
)

TRADE_RESULT = EnumGroup(
    key="trade_result",
    title="交易结果",
    values=["盈利", "亏损", "平手", "未触发"],
)

YES_NO_PARTIAL = EnumGroup(
    key="yes_no_partial",
    title="是否类",
    values=["是", "否", "部分", "未触发"],
)

ERROR_TYPE = EnumGroup(
    key="error_type",
    title="主要错误类型",
    values=[
        "无",
        "追高",
        "买早",
        "卖早",
        "止损晚",
        "止盈早",
        "仓位过大",
        "计划外交易",
        "情绪交易",
        "误判市场",
        "误判板块",
        "误判消息",
    ],
)

INCLUDE_IN_STATS = EnumGroup(
    key="include_in_stats",
    title="是否纳入统计",
    values=["是", "否"],
)

STRATEGY_STATUS = EnumGroup(
    key="strategy_status",
    title="策略状态",
    values=["使用中", "暂停", "淘汰"],
)

STRATEGY_VERSION = EnumGroup(
    key="strategy_version",
    title="策略版本",
    values=["A股波段-v0.2"],
)

# ---------------------------------------------------------------------------
# 统一注册表：用于生成“枚举配置” sheet 和供 schema 引用
# ---------------------------------------------------------------------------

ENUM_REGISTRY: dict[str, EnumGroup] = {
    TRADING_CYCLE.key: TRADING_CYCLE,
    B_POINT_TYPE.key: B_POINT_TYPE,
    CURRENT_STAGE.key: CURRENT_STAGE,
    MARKET_STATUS.key: MARKET_STATUS,
    SECTOR_STRENGTH.key: SECTOR_STRENGTH,
    PLANNED_ACTION.key: PLANNED_ACTION,
    RISK_RATIO.key: RISK_RATIO,
    TRADE_RESULT.key: TRADE_RESULT,
    YES_NO_PARTIAL.key: YES_NO_PARTIAL,
    ERROR_TYPE.key: ERROR_TYPE,
    INCLUDE_IN_STATS.key: INCLUDE_IN_STATS,
    STRATEGY_STATUS.key: STRATEGY_STATUS,
    STRATEGY_VERSION.key: STRATEGY_VERSION,
}


def get_enum(key: str) -> EnumGroup:
    """通过 key 获取枚举组，若不存在则抛出 KeyError。"""
    try:
        return ENUM_REGISTRY[key]
    except KeyError as exc:
        raise KeyError(f"未注册的枚举 key: {key}") from exc
