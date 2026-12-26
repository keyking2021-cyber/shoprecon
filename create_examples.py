#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成明确标注为虚构的演示订单与收款工作簿。"""

from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

ROOT = Path(__file__).resolve().parent


def save_sheet(path: Path, title: str, headers: list[str], rows: list[list[object]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    for cell in sheet[1]:
        cell.font = Font(name="微软雅黑", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for column in sheet.columns:
        letter = column[0].column_letter
        sheet.column_dimensions[letter].width = max(14, max(len(str(cell.value or "")) for cell in column) + 3)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def main() -> None:
    orders = [
        ["A1001", "2026-12-20", 100.00, "演示店铺"],
        ["A1002", "2026-12-20", 200.00, "演示店铺"],
        ["A1003", "2026-12-21", 150.00, "演示店铺"],
        ["A1004", "2026-12-21", 80.00, "演示店铺"],
        ["A1005", "2026-12-22", 300.00, "演示店铺"],
        ["A1006", "2026-12-22", 120.00, "演示店铺"],
        ["A1006", "2026-12-22", 120.00, "演示店铺"],
        ["A1007", "2026-12-23", 60.00, "演示店铺"],
        ["A1008", "2026-12-23", 99.00, "演示店铺"],
        ["A1009", "2026-12-24", "无效金额", "演示店铺"],
        ["A1010", "2026-12-24", 200.00, "演示店铺"],
    ]
    payments = [
        ["P1001", "A1001", "2026-12-20", 100.00],
        ["P1002A", "A1002", "2026-12-20", 90.00],
        ["P1002B", "A1002", "2026-12-20", 110.00],
        ["P1004", "A1004", "2026-12-21", 70.00],
        ["P1005", "A1005", "2026-12-22", 350.00],
        ["P1006", "A1006", "2026-12-22", 120.00],
        ["P1007", "A1007", "2026-12-23", 60.00],
        ["P1008", "A1008", "2026-12-23", 99.00],
        ["P9000", "A9999", "2026-12-24", 45.00],
        ["P1010", "A1010", "2026-12-24", 200.00],
    ]
    save_sheet(ROOT / "examples" / "orders" / "虚构订单示例.xlsx", "订单", ["订单号", "订单日期", "订单金额", "店铺"], orders)
    save_sheet(ROOT / "examples" / "payments" / "虚构收款示例.xlsx", "收款", ["收款单号", "订单号", "收款日期", "收款金额"], payments)
    print("虚构示例工作簿已生成")


if __name__ == "__main__":
    main()
