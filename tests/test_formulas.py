"""公式生成器测试。"""

import pytest

from trading_journal.formulas import (
    FORMULAS,
    build_col_map,
    col_letter,
    get_formula,
)
from trading_journal.schema import PLAN_FIELDS


class TestColLetter:
    @pytest.mark.parametrize(
        "index,expected",
        [
            (1, "A"),
            (26, "Z"),
            (27, "AA"),
            (52, "AZ"),
            (53, "BA"),
            (702, "ZZ"),
            (703, "AAA"),
        ],
    )
    def test_col_letter_conversion(self, index, expected):
        assert col_letter(index) == expected


class TestBuildColMap:
    def test_build_col_map_for_plan_fields(self):
        col_map = build_col_map(PLAN_FIELDS)
        assert col_map["plan_id"] == "A"
        assert col_map["b_point_type"] == "H"
        assert col_map["stop_loss"] == "P"
        assert col_map["risk_per_share"] == "S"
        assert col_map["planned_position_ratio"] == "AA"
        assert col_map["actual_buy_date"] == "AF"
        assert col_map["actual_r_multiple"] == "AP"
        assert col_map["include_in_stats"] == "AZ"


class TestFormulaBuilders:
    def test_all_formula_keys_registered(self):
        expected_keys = {
            "risk_per_share",
            "reward_risk_ratio_1",
            "reward_risk_ratio_2",
            "max_loss_per_trade",
            "planned_shares",
            "planned_amount",
            "planned_position_ratio",
            "is_trade_allowed",
            "actual_profit_loss",
            "actual_return_rate",
            "initial_risk_amount",
            "actual_r_multiple",
        }
        assert set(FORMULAS.keys()) == expected_keys

    @pytest.mark.parametrize("key", list(FORMULAS.keys()))
    def test_formula_starts_with_equals(self, key):
        builder = get_formula(key)
        col_map = build_col_map(PLAN_FIELDS)
        formula = builder(2, col_map)
        assert isinstance(formula, str)
        assert formula.startswith("=")

    @pytest.mark.parametrize("key", list(FORMULAS.keys()))
    def test_formula_uses_iferror(self, key):
        builder = get_formula(key)
        col_map = build_col_map(PLAN_FIELDS)
        formula = builder(2, col_map)
        assert "IFERROR" in formula

    def test_risk_per_share_formula(self):
        col_map = build_col_map(PLAN_FIELDS)
        formula = get_formula("risk_per_share")(2, col_map)
        assert formula == "=IFERROR(M2-P2,\"\")"

    def test_is_trade_allowed_formula(self):
        col_map = build_col_map(PLAN_FIELDS)
        formula = get_formula("is_trade_allowed")(2, col_map)
        assert "市场状态" in formula or "J2" in formula
        assert "板块强度" in formula or "K2" in formula
        assert "暂无B点" in formula
        assert ">=2" in formula

    def test_planned_shares_uses_floor_to_100(self):
        col_map = build_col_map(PLAN_FIELDS)
        formula = get_formula("planned_shares")(2, col_map)
        assert "FLOOR" in formula
        assert "100" in formula

    def test_get_formula_unknown_key_raises(self):
        with pytest.raises(KeyError):
            get_formula("nonexistent_formula")
