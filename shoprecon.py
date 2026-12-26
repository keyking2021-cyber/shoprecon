#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""商对账：读取订单表与收款表，生成 Excel 对账报告。"""

from __future__ import annotations

import argparse
import csv
import json
import sys
from collections import OrderedDict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Side, Border
from openpyxl.utils import get_column_letter

VERSION = "0.1.0"
SUPPORTED_EXTENSIONS = {".xlsx", ".csv"}

DEFAULT_ALIASES = {
    "order_id": ["订单号", "订单编号", "商户订单号", "order_id", "order id"],
    "order_amount": ["订单金额", "应收金额", "应付金额", "金额", "amount", "order amount"],
    "order_date": ["订单日期", "下单日期", "下单时间", "日期", "date", "order_date"],
    "payment_order_id": ["订单号", "订单编号", "商户订单号", "order_id", "order id"],
    "payment_amount": ["收款金额", "实收金额", "支付金额", "金额", "amount", "payment amount"],
    "payment_date": ["收款日期", "支付日期", "支付时间", "交易时间", "日期", "date", "payment_date"],
    "payment_id": ["收款单号", "支付单号", "流水号", "交易号", "payment_id", "payment id"],
}


class ReconError(Exception):
    """可向使用者直接展示的业务错误。"""


@dataclass
class Record:
    order_id: str
    amount: Decimal
    record_date: str
    source_file: str
    source_row: int
    payment_id: str = ""


@dataclass
class Issue:
    category: str
    source_file: str
    source_row: int
    order_id: str
    detail: str


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def parse_amount(value: Any) -> Decimal:
    if isinstance(value, bool) or value is None:
        raise ValueError("金额为空或类型无效")
    if isinstance(value, Decimal):
        result = value
    elif isinstance(value, (int, float)):
        result = Decimal(str(value))
    else:
        text = clean_text(value).replace("¥", "").replace("￥", "").replace(",", "")
        if text.startswith("(") and text.endswith(")"):
            text = "-" + text[1:-1]
        if not text:
            raise ValueError("金额为空")
        try:
            result = Decimal(text)
        except InvalidOperation as exc:
            raise ValueError("金额格式无效") from exc
    if not result.is_finite():
        raise ValueError("金额必须为有限数字")
    return result.quantize(Decimal("0.01"))


def parse_date(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    text = clean_text(value)
    for fmt in (
        "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d",
        "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S",
        "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M",
    ):
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return text


def read_csv(path: Path) -> tuple[list[str], list[list[Any]]]:
    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "gb18030"):
        try:
            with path.open("r", encoding=encoding, newline="") as handle:
                rows = list(csv.reader(handle))
            if not rows:
                raise ReconError(f"文件为空：{path.name}")
            return [clean_text(v) for v in rows[0]], rows[1:]
        except UnicodeDecodeError as exc:
            last_error = exc
    raise ReconError(f"无法识别 CSV 编码：{path.name}；{last_error}")


def read_xlsx(path: Path) -> tuple[list[str], list[list[Any]]]:
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
        sheet = workbook.active
        rows = list(sheet.iter_rows(values_only=True))
        workbook.close()
    except Exception as exc:
        raise ReconError(f"无法读取 Excel 文件 {path.name}：{exc}") from exc
    if not rows:
        raise ReconError(f"文件为空：{path.name}")
    return [clean_text(v) for v in rows[0]], [list(row) for row in rows[1:]]


def read_table(path: Path) -> tuple[list[str], list[list[Any]]]:
    if path.suffix.lower() == ".csv":
        return read_csv(path)
    if path.suffix.lower() == ".xlsx":
        return read_xlsx(path)
    raise ReconError(f"不支持的文件类型：{path.name}")


def collect_files(input_path: Path) -> list[Path]:
    if input_path.is_file():
        files = [input_path]
    elif input_path.is_dir():
        files = sorted(
            p for p in input_path.iterdir()
            if p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS and not p.name.startswith("~$")
        )
    else:
        raise ReconError(f"路径不存在：{input_path}")
    if not files:
        raise ReconError(f"未找到 Excel 或 CSV 文件：{input_path}")
    for path in files:
        if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            raise ReconError(f"不支持的文件类型：{path.name}")
    return files


def find_column(headers: list[str], configured: str | None, aliases: list[str], label: str, source: str) -> int:
    if configured:
        candidates = [configured]
    else:
        candidates = aliases
    lookup = {header.strip().lower(): index for index, header in enumerate(headers)}
    for candidate in candidates:
        index = lookup.get(candidate.strip().lower())
        if index is not None:
            return index
    raise ReconError(f"{source} 缺少“{label}”列；现有列：{'、'.join(headers)}")


def value_at(row: list[Any], index: int | None) -> Any:
    if index is None or index >= len(row):
        return None
    return row[index]


def normalize_files(
    paths: list[Path], kind: str, config: dict[str, Any]
) -> tuple[list[Record], list[Issue]]:
    records: list[Record] = []
    issues: list[Issue] = []
    config_key = "orders" if kind == "order" else "payments"
    column_config = config.get(config_key, {})
    for path in paths:
        headers, rows = read_table(path)
        if kind == "order":
            id_index = find_column(headers, column_config.get("order_id"), DEFAULT_ALIASES["order_id"], "订单号", path.name)
            amount_index = find_column(headers, column_config.get("amount"), DEFAULT_ALIASES["order_amount"], "订单金额", path.name)
            date_index = find_column(headers, column_config.get("date"), DEFAULT_ALIASES["order_date"], "订单日期", path.name)
            payment_id_index = None
        else:
            id_index = find_column(headers, column_config.get("order_id"), DEFAULT_ALIASES["payment_order_id"], "订单号", path.name)
            amount_index = find_column(headers, column_config.get("amount"), DEFAULT_ALIASES["payment_amount"], "收款金额", path.name)
            date_index = find_column(headers, column_config.get("date"), DEFAULT_ALIASES["payment_date"], "收款日期", path.name)
            payment_id_text = column_config.get("payment_id")
            try:
                payment_id_index = find_column(headers, payment_id_text, DEFAULT_ALIASES["payment_id"], "收款单号", path.name)
            except ReconError:
                if payment_id_text:
                    raise
                payment_id_index = None
        for row_number, row in enumerate(rows, start=2):
            if not any(clean_text(value) for value in row):
                continue
            order_id = clean_text(value_at(row, id_index))
            raw_amount = value_at(row, amount_index)
            try:
                if not order_id:
                    raise ValueError("订单号为空")
                amount = parse_amount(raw_amount)
            except (ValueError, InvalidOperation) as exc:
                issues.append(Issue("无效数据", path.name, row_number, order_id, str(exc)))
                continue
            records.append(Record(
                order_id=order_id,
                amount=amount,
                record_date=parse_date(value_at(row, date_index)),
                source_file=path.name,
                source_row=row_number,
                payment_id=clean_text(value_at(row, payment_id_index)),
            ))
    return records, issues


def group_records(records: Iterable[Record]) -> OrderedDict[str, list[Record]]:
    grouped: OrderedDict[str, list[Record]] = OrderedDict()
    for record in records:
        grouped.setdefault(record.order_id, []).append(record)
    return grouped


def reconcile(orders: list[Record], payments: list[Record]) -> list[dict[str, Any]]:
    payment_groups = group_records(payments)
    results: list[dict[str, Any]] = []
    for order_id, order_rows in group_records(orders).items():
        payment_rows = payment_groups.get(order_id, [])
        expected = order_rows[0].amount
        paid = sum((row.amount for row in payment_rows), Decimal("0.00"))
        difference = (paid - expected).quantize(Decimal("0.01"))
        if len(order_rows) > 1:
            status = "重复订单"
        elif not payment_rows:
            status = "未收到付款"
        elif abs(difference) < Decimal("0.005"):
            status = "已匹配"
        else:
            status = "金额不符"
        results.append({
            "order_id": order_id,
            "order_date": order_rows[0].record_date,
            "expected": expected,
            "paid": paid,
            "difference": difference,
            "order_count": len(order_rows),
            "payment_count": len(payment_rows),
            "status": status,
            "source_file": order_rows[0].source_file,
        })
    return results


def unmatched_payments(orders: list[Record], payments: list[Record]) -> list[Record]:
    order_ids = set(group_records(orders))
    return [payment for payment in payments if payment.order_id not in order_ids]


def daily_results(results: list[dict[str, Any]]) -> list[dict[str, Any]]:
    grouped: OrderedDict[str, dict[str, Decimal]] = OrderedDict()
    for result in results:
        day = result["order_date"] or "未填写日期"
        bucket = grouped.setdefault(day, {"expected": Decimal("0.00"), "paid": Decimal("0.00")})
        bucket["expected"] += result["expected"]
        bucket["paid"] += result["paid"]
    output = []
    for day in sorted(grouped):
        expected = grouped[day]["expected"].quantize(Decimal("0.01"))
        paid = grouped[day]["paid"].quantize(Decimal("0.01"))
        output.append({"date": day, "expected": expected, "paid": paid, "difference": paid - expected})
    return output


def summarize(results: list[dict[str, Any]], unmatched: list[Record], issues: list[Issue]) -> dict[str, Any]:
    return {
        "orders": len(results),
        "expected": sum((r["expected"] for r in results), Decimal("0.00")).quantize(Decimal("0.01")),
        "paid": sum((r["paid"] for r in results), Decimal("0.00")).quantize(Decimal("0.01")),
        "difference": sum((r["difference"] for r in results), Decimal("0.00")).quantize(Decimal("0.01")),
        "matched": sum(r["status"] == "已匹配" for r in results),
        "unpaid": sum(r["status"] == "未收到付款" for r in results),
        "mismatch": sum(r["status"] == "金额不符" for r in results),
        "duplicates": sum(r["status"] == "重复订单" for r in results),
        "unmatched_payments": len(unmatched),
        "unmatched_amount": sum((p.amount for p in unmatched), Decimal("0.00")).quantize(Decimal("0.01")),
        "issues": len(issues),
    }


ACCENT = "1F4E78"
LIGHT_ACCENT = "D9EAF7"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"
MONEY_FORMAT = '¥#,##0.00;[Red]-¥#,##0.00'


def style_title(sheet, cell_range: str, title: str, subtitle: str | None = None) -> None:
    sheet.merge_cells(cell_range)
    cell = sheet[cell_range.split(":")[0]]
    cell.value = title
    cell.font = Font(name="微软雅黑", size=18, bold=True, color=ACCENT)
    cell.alignment = Alignment(vertical="center")
    sheet.row_dimensions[cell.row].height = 34
    if subtitle:
        subtitle_cell = sheet.cell(row=cell.row + 1, column=cell.column, value=subtitle)
        subtitle_cell.font = Font(name="微软雅黑", size=10, color="666666")


def style_header(sheet, row: int, start_col: int, end_col: int) -> None:
    for col in range(start_col, end_col + 1):
        cell = sheet.cell(row=row, column=col)
        cell.fill = PatternFill("solid", fgColor=ACCENT)
        cell.font = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=Side(style="thin", color=ACCENT))
    sheet.row_dimensions[row].height = 24


def finish_sheet(sheet, widths: dict[int, float], freeze: str = "B5", filter_range: str | None = None) -> None:
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = freeze
    for col, width in widths.items():
        sheet.column_dimensions[get_column_letter(col)].width = width
    if filter_range:
        sheet.auto_filter.ref = filter_range
    for row in sheet.iter_rows():
        for cell in row:
            if cell.row > 2 and cell.font.name != "微软雅黑":
                cell.font = Font(name="微软雅黑", size=10, bold=cell.font.bold, color=cell.font.color)
            cell.alignment = Alignment(vertical="center", wrap_text=False)


def money_cells(sheet, columns: Iterable[int], start: int, end: int) -> None:
    for col in columns:
        for row in range(start, end + 1):
            sheet.cell(row=row, column=col).number_format = MONEY_FORMAT


def add_raw_sheet(workbook: Workbook, title: str, headers: list[str], records: list[Record]) -> None:
    sheet = workbook.create_sheet(title)
    style_title(sheet, "B2:G2", title, "由输入文件规范化生成，用于报告公式追溯")
    for offset, header in enumerate(headers, start=2):
        sheet.cell(row=4, column=offset, value=header)
    style_header(sheet, 4, 2, 1 + len(headers))
    for row_index, record in enumerate(records, start=5):
        values = [record.order_id, record.amount, record.record_date, record.source_file, record.source_row]
        if title == "原始收款":
            values = [record.order_id, record.amount, record.record_date, record.payment_id, record.source_file, record.source_row]
        for col_index, value in enumerate(values, start=2):
            sheet.cell(row=row_index, column=col_index, value=value)
    money_cells(sheet, [3], 5, max(5, len(records) + 4))
    finish_sheet(sheet, {2: 20, 3: 16, 4: 16, 5: 22, 6: 24, 7: 12})
    sheet.sheet_state = "hidden"


def create_report(
    output_path: Path,
    orders: list[Record],
    payments: list[Record],
    issues: list[Issue],
) -> dict[str, Any]:
    results = reconcile(orders, payments)
    unmatched = unmatched_payments(orders, payments)
    summary = summarize(results, unmatched, issues)
    daily = daily_results(results)

    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "对账摘要"
    detail_sheet = workbook.create_sheet("订单明细")
    unmatched_sheet = workbook.create_sheet("无订单收款")
    daily_sheet = workbook.create_sheet("每日汇总")
    issue_sheet = workbook.create_sheet("数据问题")
    add_raw_sheet(workbook, "原始订单", ["订单号", "订单金额", "订单日期", "来源文件", "源行号"], orders)
    add_raw_sheet(workbook, "原始收款", ["订单号", "收款金额", "收款日期", "收款单号", "来源文件", "源行号"], payments)

    # 订单明细：订单号来自输入，所有派生金额与状态均使用 Excel 公式。
    style_title(detail_sheet, "B2:J2", "订单对账明细", "差额＝实收金额－应收金额；重复订单需回查原始订单表")
    detail_headers = ["订单号", "订单日期", "应收金额", "实收金额", "差额", "订单记录数", "收款记录数", "对账状态", "来源文件"]
    for offset, header in enumerate(detail_headers, start=2):
        detail_sheet.cell(row=4, column=offset, value=header)
    style_header(detail_sheet, 4, 2, 10)
    raw_order_last = len(orders) + 4
    raw_payment_last = len(payments) + 4
    for row_index, result in enumerate(results, start=5):
        detail_sheet.cell(row=row_index, column=2, value=result["order_id"])
        detail_sheet.cell(row=row_index, column=3, value=result["order_date"])
        detail_sheet.cell(row=row_index, column=4, value=f'=IFERROR(INDEX(原始订单!$C$5:$C${raw_order_last},MATCH($B{row_index},原始订单!$B$5:$B${raw_order_last},0)),0)')
        detail_sheet.cell(row=row_index, column=5, value=f'=SUMIF(原始收款!$B$5:$B${raw_payment_last},$B{row_index},原始收款!$C$5:$C${raw_payment_last})')
        detail_sheet.cell(row=row_index, column=6, value=f'=E{row_index}-D{row_index}')
        detail_sheet.cell(row=row_index, column=7, value=f'=COUNTIF(原始订单!$B$5:$B${raw_order_last},$B{row_index})')
        detail_sheet.cell(row=row_index, column=8, value=f'=COUNTIF(原始收款!$B$5:$B${raw_payment_last},$B{row_index})')
        detail_sheet.cell(row=row_index, column=9, value=f'=IF(G{row_index}>1,"重复订单",IF(H{row_index}=0,"未收到付款",IF(ABS(F{row_index})<0.005,"已匹配","金额不符")))')
        detail_sheet.cell(row=row_index, column=10, value=result["source_file"])
    detail_last = max(5, len(results) + 4)
    money_cells(detail_sheet, [4, 5, 6], 5, detail_last)
    finish_sheet(detail_sheet, {2: 20, 3: 15, 4: 16, 5: 16, 6: 16, 7: 14, 8: 14, 9: 16, 10: 24}, filter_range=f"B4:J{detail_last}")

    # 无订单收款：保留输入记录以便客户原路核查。
    style_title(unmatched_sheet, "B2:G2", "无订单收款", "这些收款记录找不到对应订单号，不等同于已确认损失")
    unmatched_headers = ["订单号", "收款金额", "收款日期", "收款单号", "来源文件", "源行号"]
    for offset, header in enumerate(unmatched_headers, start=2):
        unmatched_sheet.cell(row=4, column=offset, value=header)
    style_header(unmatched_sheet, 4, 2, 7)
    for row_index, payment in enumerate(unmatched, start=5):
        values = [payment.order_id, payment.amount, payment.record_date, payment.payment_id, payment.source_file, payment.source_row]
        for col_index, value in enumerate(values, start=2):
            unmatched_sheet.cell(row=row_index, column=col_index, value=value)
    unmatched_last = max(5, len(unmatched) + 4)
    money_cells(unmatched_sheet, [3], 5, unmatched_last)
    finish_sheet(unmatched_sheet, {2: 20, 3: 16, 4: 16, 5: 22, 6: 24, 7: 12}, filter_range=f"B4:G{unmatched_last}")

    # 每日汇总。
    style_title(daily_sheet, "B2:E2", "每日对账汇总", "按订单日期汇总；无订单收款不计入本表实收金额")
    for offset, header in enumerate(["订单日期", "应收金额", "订单关联收款", "差额"], start=2):
        daily_sheet.cell(row=4, column=offset, value=header)
    style_header(daily_sheet, 4, 2, 5)
    for row_index, day in enumerate(daily, start=5):
        daily_sheet.cell(row=row_index, column=2, value=day["date"])
        date_criterion = '""' if day["date"] == "未填写日期" else f'$B{row_index}'
        daily_sheet.cell(row=row_index, column=3, value=f'=SUMIF(订单明细!$C$5:$C${detail_last},{date_criterion},订单明细!$D$5:$D${detail_last})')
        daily_sheet.cell(row=row_index, column=4, value=f'=SUMIF(订单明细!$C$5:$C${detail_last},{date_criterion},订单明细!$E$5:$E${detail_last})')
        daily_sheet.cell(row=row_index, column=5, value=f'=D{row_index}-C{row_index}')
    daily_last = max(5, len(daily) + 4)
    money_cells(daily_sheet, [3, 4, 5], 5, daily_last)
    finish_sheet(daily_sheet, {2: 18, 3: 18, 4: 20, 5: 18}, filter_range=f"B4:E{daily_last}")

    # 数据问题。
    style_title(issue_sheet, "B2:F2", "输入数据问题", "无效行未计入对账，请修正源表后重新运行")
    for offset, header in enumerate(["问题类型", "来源文件", "源行号", "订单号", "说明"], start=2):
        issue_sheet.cell(row=4, column=offset, value=header)
    style_header(issue_sheet, 4, 2, 6)
    for row_index, issue in enumerate(issues, start=5):
        for col_index, value in enumerate([issue.category, issue.source_file, issue.source_row, issue.order_id, issue.detail], start=2):
            issue_sheet.cell(row=row_index, column=col_index, value=value)
    issue_last = max(5, len(issues) + 4)
    finish_sheet(issue_sheet, {2: 16, 3: 24, 4: 12, 5: 20, 6: 42}, filter_range=f"B4:F{issue_last}")

    # 摘要公式引用明细，避免把 Python 计算结果硬编码为报告结论。
    style_title(summary_sheet, "B2:F2", "商对账｜自动对账报告", "输入为商家订单表与收款表；本示例数据均为虚构，仅用于功能演示")
    summary_sheet["B4"] = "指标"
    summary_sheet["C4"] = "结果"
    style_header(summary_sheet, 4, 2, 3)
    detail_ids = f"订单明细!$B$5:$B${detail_last}"
    metrics = [
        ("有效订单数", f"=COUNTA({detail_ids})"),
        ("应收总额", f"=SUM(订单明细!$D$5:$D${detail_last})"),
        ("订单关联收款", f"=SUM(订单明细!$E$5:$E${detail_last})"),
        ("订单净差额", f"=SUM(订单明细!$F$5:$F${detail_last})"),
        ("已匹配订单", f'=COUNTIF(订单明细!$I$5:$I${detail_last},"已匹配")'),
        ("未收到付款订单", f'=COUNTIF(订单明细!$I$5:$I${detail_last},"未收到付款")'),
        ("金额不符订单", f'=COUNTIF(订单明细!$I$5:$I${detail_last},"金额不符")'),
        ("重复订单", f'=COUNTIF(订单明细!$I$5:$I${detail_last},"重复订单")'),
        ("无订单收款笔数", f"=COUNTA(无订单收款!$B$5:$B${unmatched_last})"),
        ("无订单收款金额", f"=SUM(无订单收款!$C$5:$C${unmatched_last})"),
        ("输入数据问题数", f"=COUNTA(数据问题!$B$5:$B${issue_last})"),
    ]
    for row_index, (label, formula) in enumerate(metrics, start=5):
        summary_sheet.cell(row=row_index, column=2, value=label)
        summary_sheet.cell(row=row_index, column=3, value=formula)
        if row_index % 2:
            summary_sheet.cell(row=row_index, column=2).fill = PatternFill("solid", fgColor=LIGHT_GREY)
            summary_sheet.cell(row=row_index, column=3).fill = PatternFill("solid", fgColor=LIGHT_GREY)
    for row_index in (6, 7, 8, 14):
        summary_sheet.cell(row=row_index, column=3).number_format = MONEY_FORMAT
    summary_sheet["B18"] = "工作表"
    summary_sheet["C18"] = "用途"
    style_header(summary_sheet, 18, 2, 3)
    sheet_guide = [
        ("订单明细", "逐单查看应收、实收、差额与状态"),
        ("无订单收款", "核查找不到订单号的收款"),
        ("每日汇总", "按订单日期查看应收与收款"),
        ("数据问题", "定位未参与对账的无效输入行"),
        ("原始订单／原始收款", "隐藏工作表，保留公式追溯依据"),
    ]
    for row_index, values in enumerate(sheet_guide, start=19):
        summary_sheet.cell(row=row_index, column=2, value=values[0])
        summary_sheet.cell(row=row_index, column=3, value=values[1])
    summary_sheet["B26"] = "注意"
    summary_sheet["C26"] = "本报告是数据核对工具，不替代银行流水、支付平台账单或专业财务审计。"
    summary_sheet.merge_cells("C26:F27")
    summary_sheet["C26"].alignment = Alignment(wrap_text=True, vertical="top")
    finish_sheet(summary_sheet, {2: 24, 3: 44, 4: 14, 5: 14, 6: 14}, freeze="B5")

    # 空表不留下会被 COUNTA 误判的假记录。
    if not results:
        detail_sheet.delete_rows(5, 1)
    if not unmatched:
        unmatched_sheet.delete_rows(5, 1)
    if not daily:
        daily_sheet.delete_rows(5, 1)
    if not issues:
        issue_sheet.delete_rows(5, 1)

    workbook.active = 0
    try:
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        workbook.calculation.calcMode = "auto"
    except AttributeError:
        pass
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return {"results": results, "unmatched": unmatched, "daily": daily, "summary": summary}


def load_config(path: Path | None) -> dict[str, Any]:
    if path is None:
        return {}
    try:
        with path.open("r", encoding="utf-8") as handle:
            return json.load(handle)
    except (OSError, json.JSONDecodeError) as exc:
        raise ReconError(f"无法读取配置文件：{exc}") from exc


def run(orders_path: Path, payments_path: Path, output_path: Path, config_path: Path | None = None) -> dict[str, Any]:
    config = load_config(config_path)
    orders, order_issues = normalize_files(collect_files(orders_path), "order", config)
    payments, payment_issues = normalize_files(collect_files(payments_path), "payment", config)
    return create_report(output_path, orders, payments, order_issues + payment_issues)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="商对账：订单与收款自动对账")
    parser.add_argument("--orders", required=True, type=Path, help="订单 Excel／CSV 文件或所在文件夹")
    parser.add_argument("--payments", required=True, type=Path, help="收款 Excel／CSV 文件或所在文件夹")
    parser.add_argument("--output", required=True, type=Path, help="输出报告 .xlsx 路径")
    parser.add_argument("--config", type=Path, help="可选：列名映射 JSON")
    parser.add_argument("--version", action="version", version=VERSION)
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if args.output.suffix.lower() != ".xlsx":
        print("错误：输出文件必须使用 .xlsx 扩展名", file=sys.stderr)
        return 2
    try:
        report = run(args.orders, args.payments, args.output, args.config)
    except ReconError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    summary = report["summary"]
    print(f"报告已生成：{args.output.resolve()}")
    print(f"有效订单：{summary['orders']}；应收：{summary['expected']}；订单关联收款：{summary['paid']}；净差额：{summary['difference']}")
    print(f"已匹配：{summary['matched']}；未付款：{summary['unpaid']}；金额不符：{summary['mismatch']}；重复订单：{summary['duplicates']}")
    print(f"无订单收款：{summary['unmatched_payments']} 笔／{summary['unmatched_amount']}；输入问题：{summary['issues']} 条")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
