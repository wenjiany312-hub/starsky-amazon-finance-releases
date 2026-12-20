# -*- coding: utf-8 -*-
"""把《财务外包数据汇总表》source.json 写成多工作表 xlsx（openpyxl 版）。

取代 build_outsourcing_workbook.mjs（依赖 @oai/artifact-tool）。
表结构一致：总览 / 站点月度汇总 / 亚马逊交易明细 / 国内流水明细 / 信用卡扣款 /
万里汇流水 / 未分类待确认 / 来源与校验。

用法（在技能包根目录运行）：
    python 工具脚本/build_outsourcing_workbook.py
找不到 source.json 时打印 [SKIP] 正常退出（不报错，供 generate_all 链路调用）。
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
REPORT_ROOT = ROOT / "生成报表"
MONEY_FORMAT = "¥#,##0.00;[Red](¥#,##0.00);-"
NUM_FORMAT = "#,##0.00;[Red](#,##0.00);-"
HEADER_FILL = PatternFill("solid", fgColor="EEF2FF")
HEADER_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="312E81")
BODY_FONT = Font(name="Microsoft YaHei", size=10)
THIN = Side(style="thin", color="CBD5E1")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def read_config() -> dict:
    path = ROOT / "config.yaml"
    return yaml.safe_load(path.read_text(encoding="utf-8")) or {}


def locate_source(config: dict) -> Path | None:
    period_key = None
    match = re.match(r"(\d{4})\s*Q\s*([1-4])", str(config.get("period", "")), re.I)
    if match:
        period_key = f"{match.group(1)}Q{match.group(2)}"
    for directory in ([REPORT_ROOT / period_key] if period_key else []) + [REPORT_ROOT]:
        if directory.exists():
            found = sorted(directory.glob("*财务外包数据汇总表.source.json"))
            if found:
                return found[-1]
    return None


def style_table(ws, money_cols=(), num_cols=(), wrap_cols=()) -> None:
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = BORDER
        cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=(cell.column in wrap_cols))
            if cell.column in money_cols:
                cell.number_format = MONEY_FORMAT
            elif cell.column in num_cols:
                cell.number_format = NUM_FORMAT
    ws.freeze_panes = "A2"


def autosize(ws, max_width: int = 40) -> None:
    for col in range(1, ws.max_column + 1):
        width = 10
        for row in range(1, ws.max_row + 1):
            value = ws.cell(row, col).value
            if value is not None:
                width = max(width, min(len(str(value)) + 4, max_width))
        ws.column_dimensions[get_column_letter(col)].width = width * 1.15


def add_table(wb, name: str, headers: list[str], rows: list[list], **style_kwargs) -> None:
    ws = wb.create_sheet(name)
    ws.append(headers)
    for row in rows:
        ws.append(["" if v is None else v for v in row])
    style_table(ws, **style_kwargs)
    autosize(ws)


def main() -> None:
    config = read_config()
    source_path = locate_source(config)
    if source_path is None:
        print("[SKIP] 本期未找到财务外包数据汇总表 source.json，已跳过 xlsx 构建")
        return
    data = json.loads(source_path.read_text(encoding="utf-8"))
    out_path = source_path.parent / data["xlsx_name"]

    wb = Workbook()
    summary = wb.active
    summary.title = "总览"
    summary.merge_cells("A1:H1")
    summary["A1"] = f"{data['period_label']} 财务外包数据汇总表"
    summary["A1"].font = Font(name="Microsoft YaHei", bold=True, size=16)
    summary.merge_cells("A2:H2")
    summary["A2"] = f"生成时间：{data['generated_at']}；金额单位：人民币元；原币数据详见各明细页。"
    summary["A2"].font = Font(name="Microsoft YaHei", size=10, color="64748B")

    def section(cell_ref: str, title: str) -> None:
        summary[cell_ref] = title
        summary[cell_ref].font = Font(name="Microsoft YaHei", bold=True, color="4F46E5", size=13)

    def summary_table(start_row: int, start_col: int, headers: list[str], rows: list[list], money_cols=()) -> None:
        for offset, header in enumerate(headers):
            cell = summary.cell(start_row, start_col + offset)
            cell.value = header
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.border = BORDER
        for r_offset, row in enumerate(rows, start=1):
            for c_offset, value in enumerate(row):
                cell = summary.cell(start_row + r_offset, start_col + c_offset)
                cell.value = "" if value is None else value
                cell.font = BODY_FONT
                cell.border = BORDER
                if (c_offset + 1) in money_cols:
                    cell.number_format = MONEY_FORMAT

    section("A4", "一、站点经营汇总")
    site_rows = [[r.get("site"), r.get("currency"), r.get("income_rmb"), r.get("ad_rmb"), r.get("platform_fee_rmb"),
                  r.get("profit_rmb"), r.get("transfers_rmb")] for r in data.get("site_totals", [])]
    summary_table(5, 1, ["站点", "币种", "销售收入RMB", "广告费RMB", "平台费RMB", "净利润RMB", "万里汇转款RMB"], site_rows, money_cols={3, 4, 5, 6, 7})

    domestic_start = 5 + len(site_rows) + 3
    section(f"A{domestic_start}", "二、国内资金与附加费用")
    domestic_rows = [
        ["国内对公流水总流出", round(sum(float(r.get("amount_rmb") or 0) for r in data.get("bank_rows", [])), 2)],
        ["信用卡 Amazon 扣款", data.get("credit_card_total")],
        ["万里汇服务费", data.get("worldfirst_fee_rmb")],
        ["银行未分类支出", round(sum(float(r.get("amount_rmb") or 0) for r in data.get("unclassified_bank_rows", [])), 2)],
    ]
    summary_table(domestic_start + 1, 1, ["项目", "金额RMB"], domestic_rows, money_cols={2})

    review_start = domestic_start
    section(f"D{review_start}", "三、财务待确认")
    review_rows = [[r.get("date"), r.get("payee"), r.get("amount_rmb"), r.get("description")]
                   for r in data.get("unclassified_bank_rows", [])]
    summary_table(review_start + 1, 4, ["日期", "收款方", "金额RMB", "摘要"], review_rows, money_cols={3})
    summary.freeze_panes = "A6"
    autosize(summary)

    add_table(wb, "站点月度汇总",
              ["站点", "月份", "币种", "汇率", "收入原币", "总支出原币", "广告费原币", "平台费原币", "利润原币", "转款原币",
               "收入RMB", "广告费RMB", "平台费RMB", "利润RMB", "转款RMB"],
              [[r.get("site"), r.get("month"), r.get("currency"), r.get("rate"), r.get("income_original"),
                r.get("expenses_original"), r.get("ad_original"), r.get("platform_fee_original"), r.get("profit_original"),
                r.get("transfers_original"), r.get("income_rmb"), r.get("ad_rmb"), r.get("platform_fee_rmb"),
                r.get("profit_rmb"), r.get("transfers_rmb")] for r in data.get("site_monthly", [])],
              num_cols={4, 5, 6, 7, 8, 9, 10}, money_cols={11, 12, 13, 14, 15})
    add_table(wb, "亚马逊交易明细",
              ["站点", "月份", "日期", "类型", "描述", "总额原币", "收入项", "费用项", "转款项", "广告项", "来源文件"],
              [[r.get("site"), r.get("month"), r.get("date"), r.get("type"), r.get("description"), r.get("total_original"),
                r.get("income_component"), r.get("expense_component"), r.get("transfer_component"), r.get("ad_component"),
                r.get("source_file")] for r in data.get("amazon_transactions", [])],
              num_cols={6, 7, 8, 9, 10}, wrap_cols={5})
    add_table(wb, "国内流水明细",
              ["日期", "收款方", "分类", "摘要", "金额RMB", "来源文件"],
              [[r.get("date"), r.get("payee"), r.get("category"), r.get("description"), r.get("amount_rmb"), r.get("source_file")]
               for r in data.get("bank_rows", [])],
              money_cols={5})
    add_table(wb, "信用卡扣款",
              ["账单月", "交易日", "记账日", "商户摘要", "外币金额", "币种", "汇率", "金额RMB", "卡尾号", "原流水"],
              [[r.get("bill_month"), r.get("transaction_date"), r.get("posting_date"), r.get("description"),
                r.get("foreign_amount"), r.get("currency"), r.get("rate"), r.get("amount_rmb"), r.get("card_tail"),
                r.get("raw_line")] for r in data.get("credit_card_rows", [])],
              num_cols={5, 6, 7}, money_cols={8})
    add_table(wb, "万里汇流水",
              ["日期", "类型", "描述", "币种", "借记", "贷记", "汇率", "转入RMB", "收款人", "来源文件"],
              [[r.get("date"), r.get("type"), r.get("description"), r.get("currency"), r.get("debit"), r.get("credit"),
                r.get("rate"), r.get("amount_rmb"), r.get("payee"), r.get("source_file")]
               for r in data.get("worldfirst_rows", [])],
              num_cols={5, 6, 7, 8}, wrap_cols={3})
    add_table(wb, "未分类待确认",
              ["日期", "收款方", "当前分类", "摘要", "金额RMB", "建议动作"],
              [[r.get("date"), r.get("payee"), r.get("category"), r.get("description"), r.get("amount_rmb"),
                "请确认归属并写回 config.yaml/domestic_rules"] for r in data.get("unclassified_bank_rows", [])],
              money_cols={5})

    source_sheet = wb.create_sheet("来源与校验")
    source_sheet.append(["区域", "项目", "文件数/行数", "路径"])
    for r in data.get("source_files", []):
        source_sheet.append([r.get("area"), r.get("item"), r.get("files"), r.get("path")])
    source_sheet.append([])
    source_sheet.append(["检查项", "状态", "说明"])
    checks_header_row = source_sheet.max_row
    for r in data.get("checks", []):
        source_sheet.append([r.get("check"), r.get("status"), r.get("detail")])
    style_table(source_sheet)
    for cell in source_sheet[checks_header_row]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    autosize(source_sheet)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(out_path)
    except PermissionError:
        out_path = out_path.with_name(out_path.stem + "_另存.xlsx")
        wb.save(out_path)
        print(f"[WARN] 原工作簿被占用，已另存为 {out_path.name}")
    print(f"[DONE] {out_path}")
    print(f"[CHECK] site_totals={len(data.get('site_totals', []))} bank_rows={len(data.get('bank_rows', []))} checks={len(data.get('checks', []))}")


if __name__ == "__main__":
    main()
