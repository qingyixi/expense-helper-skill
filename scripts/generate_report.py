#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
报销助手 - 报表生成脚本

用途：
    接收AI从发票/收据中提取出的结构化数据（JSON），
    用代码完成金额汇总、排序、格式化，生成标准Excel报销表。

    之所以把"算总额、排序、写Excel"这部分交给确定性代码而不是AI，
    是因为金额计算错一分都不行——AI口算不可靠，代码计算才可靠。

输入格式 (JSON，见 examples/sample_input.json)：
    [
      {
        "date": "2026-11-20",
        "merchant": "北京烤鸭店",
        "amount": 238.00,
        "category": "餐饮",
        "invoice_no": "INV20261120001",
        "note": ""
      },
      ...
    ]

    amount 字段无法确定时，使用 null，脚本会在 Excel 里标红并在备注写"待核对"。

用法：
    python generate_report.py <输入json路径> [输出xlsx路径]

    不传输出路径时，默认生成 报销汇总_YYYYMMDD.xlsx （当天日期）
"""

import sys
import json
import datetime
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("缺少依赖，请先运行: pip install openpyxl")
    sys.exit(1)

HEADER = ["序号", "日期", "商户名称", "费用类目", "金额（元）", "发票号码", "备注"]
NEED_REVIEW_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TOTAL_FONT = Font(bold=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def load_records(json_path: str):
    with open(json_path, "r", encoding="utf-8") as f:
        records = json.load(f)
    if not isinstance(records, list):
        raise ValueError("输入JSON必须是一个数组，每个元素是一张发票的提取结果")
    return records


def sort_key(record):
    date = record.get("date") or ""
    return date


def build_workbook(records):
    records = sorted(records, key=sort_key)

    wb = Workbook()
    ws = wb.active
    ws.title = "报销汇总"

    # 表头
    for col_idx, title in enumerate(HEADER, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    total = 0.0
    review_count = 0
    row_idx = 2
    for i, rec in enumerate(records, start=1):
        amount = rec.get("amount")
        note = rec.get("note") or ""
        needs_review = amount is None

        if needs_review:
            review_count += 1
            if "待核对" not in note:
                note = (note + " 待核对（金额无法确认）").strip()
            display_amount = "待核对"
        else:
            total += float(amount)
            display_amount = round(float(amount), 2)

        row_values = [
            i,
            rec.get("date") or "待核对",
            rec.get("merchant") or "待核对",
            rec.get("category") or "其他",
            display_amount,
            rec.get("invoice_no") or "",
            note,
        ]
        for col_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = THIN_BORDER
            if needs_review:
                cell.fill = NEED_REVIEW_FILL
        row_idx += 1

    # 合计行
    total_row = row_idx
    ws.cell(row=total_row, column=1, value="合计").font = TOTAL_FONT
    ws.cell(row=total_row, column=1).border = THIN_BORDER
    for col in range(2, 5):
        ws.cell(row=total_row, column=col).border = THIN_BORDER
    total_cell = ws.cell(row=total_row, column=5, value=round(total, 2))
    total_cell.font = TOTAL_FONT
    total_cell.border = THIN_BORDER
    for col in range(6, 8):
        ws.cell(row=total_row, column=col).border = THIN_BORDER

    # 列宽
    widths = [6, 12, 22, 10, 12, 20, 28]
    for col_idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    return wb, total, review_count, len(records)


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    input_path = sys.argv[1]
    if len(sys.argv) >= 3:
        output_path = sys.argv[2]
    else:
        today = datetime.date.today().strftime("%Y%m%d")
        output_path = f"报销汇总_{today}.xlsx"

    records = load_records(input_path)
    wb, total, review_count, count = build_workbook(records)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

    print(f"✓ 已生成报销汇总表: {output_path}")
    print(f"  共处理 {count} 条记录，合计金额 ¥{total:.2f}")
    if review_count:
        print(f"  ⚠ 其中 {review_count} 条标记为\"待核对\"，请在提交前人工复核（表格中黄色底色行）")


if __name__ == "__main__":
    main()
