"""Excel 文件生成测试。"""

import tempfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

from trading_journal.excel_generator import generate_excel
from trading_journal.schema import WORKBOOK_SCHEMA


@pytest.fixture
def generated_path():
    with tempfile.TemporaryDirectory() as tmpdir:
        yield generate_excel(output_dir=tmpdir, filename="test.xlsx")


class TestExcelGeneration:
    def test_file_exists(self, generated_path):
        assert generated_path.exists()
        assert generated_path.suffix == ".xlsx"

    def test_file_can_be_opened(self, generated_path):
        wb = load_workbook(generated_path)
        assert wb is not None
        wb.close()

    def test_four_sheets_exist(self, generated_path):
        wb = load_workbook(generated_path)
        sheet_names = wb.sheetnames
        assert "交易计划记录" in sheet_names
        assert "枚举配置" in sheet_names
        assert "策略版本" in sheet_names
        assert "统计面板" in sheet_names
        assert len(sheet_names) == 4
        wb.close()

    def test_trade_plan_headers(self, generated_path):
        wb = load_workbook(generated_path)
        ws = wb["交易计划记录"]
        headers = [ws.cell(row=1, column=c).value for c in range(1, 53)]
        assert "计划ID" in headers
        assert "策略版本" in headers
        assert "B点类型" in headers
        assert "每股风险" in headers
        assert "是否允许交易" in headers
        assert "实际R倍数" in headers
        wb.close()

    def test_trade_plan_formulas_written(self, generated_path):
        wb = load_workbook(generated_path)
        ws = wb["交易计划记录"]
        # 每股风险列 (S)
        assert ws["S2"].value is not None
        assert str(ws["S2"].value).startswith("=")
        # 是否允许交易列 (AB)
        assert ws["AB2"].value is not None
        assert str(ws["AB2"].value).startswith("=")
        wb.close()

    def test_enum_config_values(self, generated_path):
        wb = load_workbook(generated_path)
        ws = wb["枚举配置"]
        # 交易周期列 (A)
        values = [ws.cell(row=r, column=1).value for r in range(2, 5)]
        assert "短线" in values
        assert "中短波段" in values
        wb.close()

    def test_strategy_version_default_row(self, generated_path):
        wb = load_workbook(generated_path)
        ws = wb["策略版本"]
        assert ws["A2"].value == "A股波段-v0.2"
        assert ws["C2"].value == "使用中"
        assert ws["F2"].value == 0.005
        wb.close()

    def test_stats_panel_metrics(self, generated_path):
        wb = load_workbook(generated_path)
        ws = wb["统计面板"]
        labels = [ws.cell(row=r, column=1).value for r in range(1, 18)]
        assert "总计划数" in labels
        assert "胜率" in labels
        assert "平均R" in labels
        assert "期望值R" in labels
        wb.close()

    def test_default_generation_path(self):
        path = generate_excel()
        assert path.name == WORKBOOK_SCHEMA.filename
        assert path.parent.name == "dist"
