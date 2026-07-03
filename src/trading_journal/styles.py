"""Excel 单元格样式定义。

保持样式简洁，不过度设计。核心目标：
- 表头清晰可辨
- 公式列与手动输入列有视觉区分
- 必填列有轻微标记
"""

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


# ---------------------------------------------------------------------------
# 基础元素
# ---------------------------------------------------------------------------

THIN_SIDE = Side(style="thin", color="CCCCCC")
THIN_BORDER = Border(
    left=THIN_SIDE,
    right=THIN_SIDE,
    top=THIN_SIDE,
    bottom=THIN_SIDE,
)

CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=True)


# ---------------------------------------------------------------------------
# 表头样式
# ---------------------------------------------------------------------------

HEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
REQUIRED_HEADER_FILL = PatternFill(
    start_color="C6E0B4", end_color="C6E0B4", fill_type="solid"
)

HEADER_FONT = Font(name="Microsoft YaHei", bold=True, size=11, color="000000")


def header_style(required: bool = False):
    """返回表头样式；必填列使用不同填充色以作区分。"""
    fill = REQUIRED_HEADER_FILL if required else HEADER_FILL
    return {
        "font": HEADER_FONT,
        "fill": fill,
        "alignment": CENTER_ALIGN,
        "border": THIN_BORDER,
    }


# ---------------------------------------------------------------------------
# 数据行样式
# ---------------------------------------------------------------------------

MANUAL_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
FORMULA_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

DATA_FONT = Font(name="Microsoft YaHei", size=10, color="000000")


def manual_cell_style():
    """手动输入列的数据行样式。"""
    return {
        "font": DATA_FONT,
        "fill": MANUAL_FILL,
        "alignment": LEFT_ALIGN,
        "border": THIN_BORDER,
    }


def formula_cell_style():
    """公式列的数据行样式。"""
    return {
        "font": DATA_FONT,
        "fill": FORMULA_FILL,
        "alignment": LEFT_ALIGN,
        "border": THIN_BORDER,
    }


# ---------------------------------------------------------------------------
# 统计面板样式
# ---------------------------------------------------------------------------

STAT_LABEL_FILL = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
STAT_VALUE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")


def stat_label_style():
    return {
        "font": Font(name="Microsoft YaHei", bold=True, size=10),
        "fill": STAT_LABEL_FILL,
        "alignment": LEFT_ALIGN,
        "border": THIN_BORDER,
    }


def stat_value_style():
    return {
        "font": DATA_FONT,
        "fill": STAT_VALUE_FILL,
        "alignment": LEFT_ALIGN,
        "border": THIN_BORDER,
    }
