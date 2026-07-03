#!/usr/bin/env python3
"""生成 A 股波段交易日志 Excel 模板入口脚本。"""

import sys
from pathlib import Path

# 将 src 目录加入模块搜索路径，支持直接运行脚本
PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from trading_journal.excel_generator import generate_excel


def main() -> None:
    output_path = generate_excel()
    print(f"生成成功: {output_path}")


if __name__ == "__main__":
    main()
