"""Schema 结构校验测试。"""

import pytest

from trading_journal.schema import (
    ENUM_GROUPS_ORDER,
    PLAN_FIELDS,
    WORKBOOK_SCHEMA,
    Field,
    Sheet,
    WorkbookSchema,
    get_schema,
    get_sheet_by_key,
)
from trading_journal.validation import SchemaValidationError, validate_workbook_schema


class TestSchemaBasics:
    def test_get_schema_returns_workbook_schema(self):
        schema = get_schema()
        assert isinstance(schema, WorkbookSchema)
        assert schema.version == "0.1.0"

    def test_four_sheets_defined(self):
        sheet_names = [sheet.name for sheet in WORKBOOK_SCHEMA.sheets]
        assert sheet_names == ["交易计划记录", "枚举配置", "策略版本", "统计面板"]

    def test_trade_plan_sheet_has_all_required_fields(self):
        sheet = get_sheet_by_key("trade_plan")
        titles = [field.title for field in sheet.fields]
        required_titles = [
            "计划ID",
            "策略版本",
            "计划日期",
            "股票代码",
            "股票名称",
            "交易周期",
            "B点类型",
            "当前阶段",
            "市场状态",
            "板块强度",
            "计划动作",
            "计划买入价",
            "买入区间下限",
            "买入区间上限",
            "止损价",
            "目标价1",
            "目标价2",
            "每股风险",
            "目标1盈亏比",
            "目标2盈亏比",
            "账户资金",
            "单笔风险比例",
            "单笔允许亏损",
            "计划买入股数",
            "计划买入金额",
            "计划仓位比例",
            "是否允许交易",
            "买入理由",
            "失败条件",
            "不买条件",
            "实际买入日期",
            "实际买入价",
            "实际买入数量",
            "实际卖出日期",
            "实际卖出价",
            "实际卖出数量",
            "费用",
            "实际盈亏金额",
            "实际收益率",
            "初始风险金额",
            "实际R倍数",
            "交易结果",
            "是否按计划买入",
            "是否按计划止损",
            "是否按计划止盈",
            "判断是否正确",
            "执行是否正确",
            "主要错误类型",
            "复盘结论",
            "策略修正建议",
            "是否纳入统计",
        ]
        for title in required_titles:
            assert title in titles, f"缺少字段: {title}"


class TestSchemaUniqueness:
    def test_sheet_keys_unique(self):
        keys = [sheet.key for sheet in WORKBOOK_SCHEMA.sheets]
        assert len(keys) == len(set(keys))

    def test_sheet_names_unique(self):
        names = [sheet.name for sheet in WORKBOOK_SCHEMA.sheets]
        assert len(names) == len(set(names))

    def test_field_keys_unique_per_sheet(self):
        for sheet in WORKBOOK_SCHEMA.sheets:
            if not sheet.fields:
                continue
            keys = [field.key for field in sheet.fields]
            assert len(keys) == len(set(keys)), f"Sheet {sheet.key} 字段 key 重复"

    def test_field_titles_unique_per_sheet(self):
        for sheet in WORKBOOK_SCHEMA.sheets:
            if not sheet.fields:
                continue
            titles = [field.title for field in sheet.fields]
            assert len(titles) == len(set(titles)), f"Sheet {sheet.key} 字段标题重复"


class TestSchemaReferences:
    def test_enum_fields_reference_valid_enum(self):
        from trading_journal.enums import ENUM_REGISTRY

        for sheet in WORKBOOK_SCHEMA.sheets:
            for field in sheet.fields or []:
                if field.enum:
                    assert field.enum in ENUM_REGISTRY, (
                        f"{sheet.key}.{field.key} 引用了未注册枚举 {field.enum}"
                    )

    def test_formula_fields_reference_valid_formula(self):
        from trading_journal.formulas import FORMULAS

        for sheet in WORKBOOK_SCHEMA.sheets:
            for field in sheet.fields or []:
                if field.formula:
                    assert field.formula in FORMULAS, (
                        f"{sheet.key}.{field.key} 引用了未注册公式 {field.formula}"
                    )

    def test_required_fields_exist(self):
        for sheet in WORKBOOK_SCHEMA.sheets:
            keys = {field.key for field in sheet.fields or []}
            for field in sheet.fields or []:
                if field.required:
                    assert field.key in keys

    def test_all_enum_groups_have_source_column(self):
        from trading_journal.schema import ENUM_CONFIG_FIELDS

        assert len(ENUM_GROUPS_ORDER) <= len(ENUM_CONFIG_FIELDS), (
            "枚举配置 sheet 列数不足以容纳所有枚举组"
        )


class TestSchemaValidation:
    def test_validate_passes_on_default_schema(self):
        validate_workbook_schema(WORKBOOK_SCHEMA)

    def test_validate_fails_on_duplicate_sheet_key(self):
        sheets = list(WORKBOOK_SCHEMA.sheets)
        sheets.append(Sheet(key="trade_plan", name="重复"))
        bad_schema = WorkbookSchema(
            version="test", filename="test.xlsx", sheets=sheets
        )
        with pytest.raises(SchemaValidationError):
            validate_workbook_schema(bad_schema)

    def test_validate_fails_on_duplicate_field_key(self):
        bad_field = Field(key="plan_id", title="重复ID")
        bad_fields = list(PLAN_FIELDS) + [bad_field]
        bad_sheet = Sheet(key="trade_plan", name="交易计划记录", fields=bad_fields)
        bad_schema = WorkbookSchema(
            version="test",
            filename="test.xlsx",
            sheets=[bad_sheet],
        )
        with pytest.raises(SchemaValidationError):
            validate_workbook_schema(bad_schema)
