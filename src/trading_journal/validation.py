"""Schema 与生成器前置校验。"""

from typing import Optional

from trading_journal.enums import ENUM_REGISTRY
from trading_journal.formulas import FORMULAS, build_col_map
from trading_journal.schema import WORKBOOK_SCHEMA, Field, Sheet, WorkbookSchema


class SchemaValidationError(ValueError):
    """Schema 校验失败时抛出。"""


# ---------------------------------------------------------------------------
# 基础校验
# ---------------------------------------------------------------------------


def validate_workbook_schema(schema: Optional[WorkbookSchema] = None) -> None:
    """校验 workbook schema 的内部一致性。"""
    schema = schema or WORKBOOK_SCHEMA

    _validate_sheet_uniqueness(schema)

    for sheet in schema.sheets:
        _validate_sheet_fields(sheet)
        _validate_sheet_formulas(sheet)


def _validate_sheet_uniqueness(schema: WorkbookSchema) -> None:
    sheet_keys = set()
    sheet_names = set()
    for sheet in schema.sheets:
        if sheet.key in sheet_keys:
            raise SchemaValidationError(f"重复的 sheet key: {sheet.key}")
        if sheet.name in sheet_names:
            raise SchemaValidationError(f"重复的 sheet 名称: {sheet.name}")
        sheet_keys.add(sheet.key)
        sheet_names.add(sheet.name)


def _validate_sheet_fields(sheet: Sheet) -> None:
    if not sheet.fields:
        # 统计面板等无 fields 的 sheet 跳过字段级校验
        return

    field_keys = set()
    field_titles = set()
    required_keys = set()

    for field in sheet.fields:
        if field.key in field_keys:
            raise SchemaValidationError(
                f"Sheet '{sheet.key}' 中字段 key 重复: {field.key}"
            )
        if field.title in field_titles:
            raise SchemaValidationError(
                f"Sheet '{sheet.key}' 中字段标题重复: {field.title}"
            )
        field_keys.add(field.key)
        field_titles.add(field.title)

        if field.required:
            required_keys.add(field.key)

        if field.enum and field.enum not in ENUM_REGISTRY:
            raise SchemaValidationError(
                f"字段 '{sheet.key}.{field.key}' 引用了未注册枚举: {field.enum}"
            )

        if field.formula and field.formula not in FORMULAS:
            raise SchemaValidationError(
                f"字段 '{sheet.key}.{field.key}' 引用了未注册公式: {field.formula}"
            )

    # 必填字段必须真实存在（防御 schema 编写时手误）
    for required_key in required_keys:
        if required_key not in field_keys:
            raise SchemaValidationError(
                f"Sheet '{sheet.key}' 声明的必填字段不存在: {required_key}"
            )


def _validate_sheet_formulas(sheet: Sheet) -> None:
    """尝试为每个公式字段构造一行公式，确保引用的字段 key 都存在。"""
    if not sheet.fields:
        return

    col_map = build_col_map(sheet.fields)
    for field in sheet.fields:
        if not field.formula:
            continue
        builder = FORMULAS[field.formula]
        try:
            builder(2, col_map)
        except KeyError as exc:
            raise SchemaValidationError(
                f"字段 '{sheet.key}.{field.key}' 的公式引用了不存在的字段: {exc.args[0]}"
            ) from exc
