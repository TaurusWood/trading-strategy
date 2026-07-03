"""Excel 工作簿生成器。

读取 ``trading_journal.schema.WORKBOOK_SCHEMA`` 生成结构化的 ``.xlsx`` 文件。
所有字段、样式、公式、枚举下拉均由 schema 驱动，避免在生成器内硬编码业务字段。
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Dict, List

from openpyxl import Workbook
from openpyxl.styles import NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from trading_journal.enums import ENUM_REGISTRY, EnumGroup
from trading_journal.formulas import FORMULAS, build_col_map, col_letter
from trading_journal.schema import (
    ENUM_GROUPS_ORDER,
    OUTPUT_FILENAME,
    WORKBOOK_SCHEMA,
    Field,
    Sheet,
    StatMetric,
    WorkbookSchema,
)
from trading_journal.styles import (
    formula_cell_style,
    header_style,
    manual_cell_style,
    stat_label_style,
    stat_value_style,
)
from trading_journal.validation import validate_workbook_schema


# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

DATA_ROW_COUNT = 1000  # 交易计划记录默认写入公式的行数


# ---------------------------------------------------------------------------
# 样式注册
# ---------------------------------------------------------------------------


def _register_styles(wb: Workbook) -> Dict[str, NamedStyle]:
    """向 workbook 注册样式并返回样式名映射。"""
    styles = {}
    for name, kwargs in [
        ("header", header_style(required=False)),
        ("header_required", header_style(required=True)),
        ("manual_cell", manual_cell_style()),
        ("formula_cell", formula_cell_style()),
        ("stat_label", stat_label_style()),
        ("stat_value", stat_value_style()),
    ]:
        style = NamedStyle(name=name)
        for key, value in kwargs.items():
            setattr(style, key, value)
        wb.add_named_style(style)
        styles[name] = style
    return styles


# ---------------------------------------------------------------------------
# 枚举配置 sheet
# ---------------------------------------------------------------------------


def _build_enum_source(ws, sheet: Sheet) -> Dict[str, str]:
    """写入枚举配置 sheet，返回 ``{enum_key: column_letter}`` 映射。"""
    enum_to_col: Dict[str, str] = {}

    for col_idx, enum_key in enumerate(ENUM_GROUPS_ORDER, start=1):
        enum_group: EnumGroup = ENUM_REGISTRY[enum_key]
        col_letter = get_column_letter(col_idx)
        enum_to_col[enum_key] = col_letter

        # 表头写入枚举组中文名
        cell = ws.cell(row=1, column=col_idx, value=enum_group.title)
        cell.style = "header"

        # 写入枚举值
        for row_idx, value in enumerate(enum_group.values, start=2):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.style = "manual_cell"

    # 设置列宽
    for idx, field in enumerate(sheet.fields, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = field.width

    ws.freeze_panes = "A2"
    return enum_to_col


# ---------------------------------------------------------------------------
# 字段型 sheet 写入（交易计划记录 / 策略版本）
# ---------------------------------------------------------------------------


def _write_field_sheet(ws, sheet: Sheet, enum_to_col: Dict[str, str]) -> None:
    """写入含字段定义的 sheet：表头、数据验证、公式、默认行、冻结窗格、筛选。"""
    fields = sheet.fields
    col_map = build_col_map(fields)

    # 表头
    for col_idx, field in enumerate(fields, start=1):
        style_name = "header_required" if field.required else "header"
        cell = ws.cell(row=1, column=col_idx, value=field.title)
        cell.style = style_name

    # 数据行样式与公式
    if sheet.key == "trade_plan":
        _write_trade_plan_data(ws, fields, col_map, enum_to_col)
    elif sheet.default_rows:
        _write_default_rows(ws, fields, sheet.default_rows)

    # 列宽与数字格式
    for col_idx, field in enumerate(fields, start=1):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = field.width
        if field.number_format:
            for row_idx in range(2, DATA_ROW_COUNT + 2):
                ws.cell(row=row_idx, column=col_idx).number_format = field.number_format

    # 枚举下拉
    if sheet.key == "trade_plan":
        for col_idx, field in enumerate(fields, start=1):
            if field.enum and field.enum in enum_to_col:
                _add_enum_validation(ws, col_idx, field.enum, enum_to_col[field.enum])

    # 冻结首行与自动筛选
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def _write_trade_plan_data(
    ws,
    fields: List[Field],
    col_map: Dict[str, str],
    enum_to_col: Dict[str, str],
) -> None:
    """为交易计划记录写入多行公式模板。"""
    for row_idx in range(2, DATA_ROW_COUNT + 2):
        for col_idx, field in enumerate(fields, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if field.formula:
                builder = FORMULAS[field.formula]
                cell.value = builder(row_idx, col_map)
                cell.style = "formula_cell"
            else:
                cell.style = "manual_cell"


def _write_default_rows(ws, fields: List[Field], rows: List[dict]) -> None:
    """写入默认数据行（如策略版本初始版本）。"""
    for row_idx, row_data in enumerate(rows, start=2):
        for col_idx, field in enumerate(fields, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.value = row_data.get(field.key, "")
            cell.style = "manual_cell"


def _add_enum_validation(ws, col_idx: int, enum_key: str, source_col: str) -> None:
    """为指定列添加枚举下拉验证。"""
    enum_group = ENUM_REGISTRY[enum_key]
    max_row = len(enum_group.values) + 1  # 含表头
    source_range = f"'枚举配置'!${source_col}$2:${source_col}${max_row}"

    dv = DataValidation(
        type="list",
        formula1=source_range,
        allow_blank=True,
    )
    dv.error = "请从下拉列表中选择"
    dv.errorTitle = "输入无效"
    dv.prompt = "请选择"
    dv.promptTitle = "下拉选项"

    ws.add_data_validation(dv)
    # 应用到数据行（不含表头）
    col_letter = get_column_letter(col_idx)
    dv.add(f"{col_letter}2:{col_letter}{DATA_ROW_COUNT + 1}")


# ---------------------------------------------------------------------------
# 统计面板 sheet
# ---------------------------------------------------------------------------


def _write_stats_sheet(ws, metrics: List[StatMetric]) -> None:
    """写入统计面板：指标名 + 公式/值。"""
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 18

    for row_idx, metric in enumerate(metrics, start=1):
        label_cell = ws.cell(row=row_idx, column=1, value=metric.label)
        label_cell.style = "stat_label"

        value_cell = ws.cell(row=row_idx, column=2)
        if metric.is_formula or isinstance(metric.value, str) and metric.value.startswith("="):
            value_cell.value = metric.value
        else:
            value_cell.value = metric.value
        value_cell.style = "stat_value"

        if metric.number_format:
            value_cell.number_format = metric.number_format


# ---------------------------------------------------------------------------
# 主生成函数
# ---------------------------------------------------------------------------


def generate_excel(
    output_dir: str | os.PathLike = "dist",
    filename: str | None = None,
    schema: WorkbookSchema | None = None,
) -> Path:
    """根据 schema 生成 Excel 工作簿并返回保存路径。"""
    schema = schema or WORKBOOK_SCHEMA
    filename = filename or schema.filename or OUTPUT_FILENAME

    # 前置校验
    validate_workbook_schema(schema)

    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)
    file_path = output_path / filename

    wb = Workbook()
    wb.remove(wb.active)

    _register_styles(wb)

    enum_to_col: Dict[str, str] = {}

    for sheet in schema.sheets:
        ws = wb.create_sheet(title=sheet.name)

        if sheet.is_enum_source:
            enum_to_col = _build_enum_source(ws, sheet)
        elif sheet.stat_metrics:
            _write_stats_sheet(ws, sheet.stat_metrics)
        else:
            _write_field_sheet(ws, sheet, enum_to_col)

    wb.save(file_path)
    return file_path
