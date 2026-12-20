# -*- coding: utf-8 -*-
"""把《亚马逊推送数据核对》source.json 写成多工作表 xlsx（openpyxl 版）。

取代 build_amazon_push_reconciliation_workbook.mjs（依赖 @oai/artifact-tool）。
表结构与 mjs 版一致：核对总览 / 官方总表 / 官方明细复核 / 收入明细汇总 / 费用明细汇总。

用法（在技能包根目录运行）：
    python 工具脚本/build_amazon_push_reconciliation_workbook.py
找不到 source.json 时打印 [SKIP] 正常退出（不报错，供 generate_all 链路调用）。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import datetime
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
REPORT_ROOT = ROOT / "生成报表"
MONEY_FORMAT = "#,##0.00;[Red]-#,##0.00;-"
HEADER_FILL = PatternFill("solid", fgColor="EEF2FF")
HEADER_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="312E81")
BODY_FONT = Font(name="Microsoft YaHei", size=10)
THIN = Side(style="thin", color="D9E2EC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

MONEY_COLUMNS = {
    "核对总览": set(range(3, 14)),          # C..M
    "官方总表": set(range(5, 9)),            # E..H
    "官方明细复核": set(range(2, 14)),        # B..M
    "收入明细汇总": {3, 4},                  # C,D
    "费用明细汇总": {4, 5},                  # D,E
}


def read_config() -> dict:
    path = ROOT / "config.yaml"
    return yaml.safe_load(path.read_text(encoding="utf-8")) or {}


def locate_source(config: dict, period_override: str | None = None) -> Path | None:
    period_key = period_override
    if not period_key:
        match = re.match(r"(\d{4})\s*Q\s*([1-4])", str(config.get("period", "")), re.I)
        if match:
            period_key = f"{match.group(1)}Q{match.group(2)}"
    for directory in ([REPORT_ROOT / period_key] if period_key else []) + [REPORT_ROOT]:
        if directory.exists():
            found = sorted(directory.glob("*亚马逊推送数据核对.source.json"))
            if found:
                return found[-1]
    return None


def write_table(ws, headers: list[str], rows: list[list]) -> None:
    ws.append(headers)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = BORDER
        cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
    for row in rows:
        ws.append(["" if v is None else v for v in row])
    money_cols = MONEY_COLUMNS.get(ws.title, set())
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center")
            if cell.column in money_cols:
                cell.number_format = MONEY_FORMAT
    ws.freeze_panes = "A2"
    for col in range(1, len(headers) + 1):
        width = max(len(str(headers[col - 1])), *(len(str(ws.cell(r, col).value or "")) for r in range(2, ws.max_row + 1))) + 4
        ws.column_dimensions[get_column_letter(col)].width = min(max(width * 1.6, 10), 34)


def main() -> None:
    parser = argparse.ArgumentParser(description="生成亚马逊推送数据核对 Excel")
    parser.add_argument("--period", help="指定季度如 2026Q2")
    args = parser.parse_args()

    config = read_config()
    period_override = args.period.strip().upper() if args.period else None
    source_path = locate_source(config, period_override)
    if source_path is None:
        print("[SKIP] 本期未找到正式亚马逊推送数据，已跳过推送核对")
        return
    data = json.loads(source_path.read_text(encoding="utf-8"))
    out_path = source_path.parent / (data.get("outputs") or {}).get("xlsx", f"{data['period_label']}亚马逊推送数据核对.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "核对总览"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
    ws["A1"] = f"{data['period_label']} 亚马逊推送数据核对"
    ws["A1"].font = Font(name="Microsoft YaHei", bold=True, size=16)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=15)
    ws["A2"] = f"生成时间：{data.get('generated_at')}；数据目录：{data.get('push_dir')}"
    ws["A2"].font = Font(name="Microsoft YaHei", size=10, color="64748B")
    write_table(
        ws,
        ["Marketplace", "站点", "官方收入总额", "官方收入净额", "系统自算收入", "净额差异", "财务外包表收入",
         "总额差异", "官方佣金/服务费", "系统费用", "费用差异", "外包表广告+平台费", "费用差异", "状态", "说明"],
        [[
            r.get("marketplace"), r.get("site_name"), r.get("official_total_revenue"), r.get("official_net_income"),
            r.get("self_income", ""), r.get("diff_official_net_vs_self_income", ""), r.get("accountant_income", ""),
            r.get("diff_official_total_vs_accountant_income", ""), r.get("official_platform_fees"), r.get("self_fee_total", ""),
            r.get("diff_official_fee_vs_self_fee", ""), r.get("accountant_fee_total", ""), r.get("diff_official_fee_vs_accountant_fee", ""),
            r.get("status"), r.get("notes"),
        ] for r in data.get("comparisons", [])],
    )

    def sheet(name: str, headers: list[str], rows_fn) -> None:
        table = wb.create_sheet(name)
        write_table(table, headers, rows_fn() if callable(rows_fn) else rows_fn)

    sheet("官方总表",
          ["MCID", "Marketplace", "站点", "季度", "官方收入总额", "官方退款", "官方收入净额", "官方佣金/服务费", "订单数", "来源"],
          lambda: [[r.get("mcid"), r.get("marketplace"), r.get("site_name"), r.get("quarter"), r.get("official_total_revenue"),
                    r.get("official_refund"), r.get("official_net_income"), r.get("official_platform_fees"),
                    r.get("official_orders"), r.get("source_file")] for r in data.get("official_summary", [])])
    sheet("官方明细复核",
          ["Marketplace", "总表收入", "明细销售", "差异", "总表退款", "明细退货", "差异", "总表净额", "明细净额", "差异",
           "总表佣金服务费", "明细费用", "差异", "状态"],
          lambda: [[r.get("marketplace"), r.get("official_total_revenue"), r.get("detail_sales_cny"), r.get("sales_diff"),
                    r.get("official_refund"), r.get("detail_return_abs_cny"), r.get("refund_diff"), r.get("official_net_income"),
                    r.get("detail_net_cny"), r.get("net_diff"), r.get("official_platform_fees"), r.get("detail_fee_total_cny"),
                    r.get("fee_diff"), r.get("status")] for r in data.get("detail_checks", [])])
    sheet("收入明细汇总",
          ["Marketplace", "Activity", "原币金额", "人民币金额", "订单数", "行数", "来源"],
          lambda: [[r.get("marketplace"), r.get("activity"), r.get("amount_original"), r.get("amount_cny"),
                    r.get("order_count"), r.get("row_count"), r.get("source_file")] for r in data.get("revenue_breakdown", [])])
    sheet("费用明细汇总",
          ["Marketplace", "费用类型", "中文", "原币金额", "人民币金额", "行数", "来源"],
          lambda: [[r.get("marketplace"), r.get("fee_description"), r.get("fee_description_chinese"),
                    r.get("fee_total_original"), r.get("fee_total_cny"), r.get("row_count"), r.get("source_file")]
                   for r in data.get("fee_breakdown", [])])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(out_path)
    except PermissionError:
        out_path = out_path.with_name(out_path.stem + "_另存.xlsx")
        wb.save(out_path)
        print(f"[WARN] 原工作簿被占用，已另存为 {out_path.name}")
    print(f"[DONE] {out_path}")
    print(f"[CHECK] comparisons={len(data.get('comparisons', []))} detail_checks={len(data.get('detail_checks', []))} 生成时间={datetime.now().strftime('%H:%M')}")


if __name__ == "__main__":
    main()
