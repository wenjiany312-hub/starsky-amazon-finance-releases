# -*- coding: utf-8 -*-
"""把《网店收入数据》source.json 写入 Excel 版式模板，产出真正可交付的 .xlsx。

取代旧的 build_accountant_income_workbook.mjs（依赖 @oai/artifact-tool + 符号链接
node_modules，换机器即失效）。本脚本只用 openpyxl（requirements.txt 既有依赖）。

版式契约（沿用历史模板“数据”工作表）：
  行1/行2   汇率与口径说明
  行3       表头（列数随 config 交付口径变化）
  行4       “净销售金额”等模板自带标注
  行5-7     站点行（站点多于 3 个时自动顺延，多余行清空）
  行8       合计行（收入/广告/平台费列为 SUM 公式，其余为单值）
  行10+     成本确认口径说明（source_notes）
利润列（最后一列）与收入列按公式写入，口径透明可审。

用法（在技能包根目录运行）：
    python 工具脚本/build_accountant_income_workbook.py
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import yaml
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
REPORT_ROOT = ROOT / "生成报表"
SHEET_NAME = "数据"
FIRST_SITE_ROW = 5
TOTAL_ROW = 8
NOTES_HEADER_ROW = 10

# 合计行按“站点求和”处理的固定列：E/F/G（三个月）、H（收入）、J（广告）、K（平台费）
SUM_COLUMNS = [5, 6, 7, 8, 10, 11]


def read_config() -> dict:
    path = ROOT / "config.yaml"
    return yaml.safe_load(path.read_text(encoding="utf-8")) or {}


def current_period_key(config: dict) -> str | None:
    match = re.match(r"(\d{4})\s*Q\s*([1-4])", str(config.get("period", "")), re.I)
    return f"{match.group(1)}Q{match.group(2)}" if match else None


def expected_source_name(config: dict) -> str | None:
    """与 accountant 脚本一致的交付文件名（vat_enabled 决定是否带“含VAT”）。"""
    period_label = str(config.get("period_label") or "").strip()
    if not period_label:
        return None
    deliverable = config.get("deliverable") or {}
    show_vat = bool(deliverable.get("show_vat", config.get("vat_enabled", True)))
    return f"{period_label}网店收入数据_{'终版含VAT' if show_vat else '终版'}.source.json"


def locate_source_json(config: dict) -> Path:
    period_key = current_period_key(config)
    search_dirs = [REPORT_ROOT / period_key] if period_key else []
    search_dirs.append(REPORT_ROOT)
    expected = expected_source_name(config)
    for directory in search_dirs:
        if not directory.exists():
            continue
        if expected and (directory / expected).exists():
            return directory / expected
        candidates = sorted(directory.glob("*网店收入数据_终版*.source.json"))
        if candidates:
            return candidates[-1]
    raise FileNotFoundError(
        "未找到《网店收入数据》source.json——请先运行 generate_accountant_income_data.py"
    )


def locate_template(config: dict) -> Path:
    deliverable = config.get("deliverable") or {}
    configured = str(deliverable.get("template_path") or "").strip()
    candidates = []
    if configured:
        candidates.append(ROOT / configured)
    candidates += [
        ROOT / "测试数据" / "网店收入数据模板.xlsx",
        ROOT / "测试数据" / "网店收入数据Q1_终版含VAT.xlsx",
    ]
    for path in candidates:
        if path.exists():
            return path
    raise FileNotFoundError(
        "未找到 Excel 版式模板（测试数据/网店收入数据模板.xlsx）——"
        "可把模板放到该路径，或在 config.yaml deliverable.template_path 指定"
    )


def col_letter(index: int) -> str:
    return get_column_letter(index)


def merged_non_topleft_cells(ws) -> set[tuple[int, int]]:
    """合并区域里除左上角以外的坐标——这些单元格只读，不可直接赋值。"""
    protected: set[tuple[int, int]] = set()
    for rng in ws.merged_cells.ranges:
        for row in range(rng.min_row, rng.max_row + 1):
            for col in range(rng.min_col, rng.max_col + 1):
                if (row, col) != (rng.min_row, rng.min_col):
                    protected.add((row, col))
    return protected


def _numeric(value):
    if value is None:
        return None
    text = str(value).replace(",", "").strip()
    if text in {"", "-", "None"}:
        return None
    try:
        number = float(text)
    except ValueError:
        return text
    return int(number) if number == int(number) else round(number, 2)


def build_workbook(source: dict, template_path: Path, output_path: Path) -> dict:
    headers: list[str] = source["headers"]
    site_rows: list[list[str]] = source.get("xlsx_rows") or []
    total_row_values: list[str] = source.get("xlsx_total_row") or []
    if not site_rows or not total_row_values:
        raise ValueError("source.json 缺少 xlsx_rows / xlsx_total_row——请升级 generate_accountant_income_data.py 后重新生成")
    last_col = len(headers)
    profit_col = last_col
    income_col = 8
    cost_col_start = 9
    cost_col_end = last_col - 1

    wb = load_workbook(template_path)
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(f"模板缺少工作表“{SHEET_NAME}”：{template_path.name}")
    ws = wb[SHEET_NAME]
    protected = merged_non_topleft_cells(ws)

    def set_cell(row: int, col: int, value) -> None:
        if (row, col) in protected:
            return
        ws.cell(row, col).value = value

    # 行1/行2 说明 + 行3 表头
    notes = source.get("notes") or {}
    set_cell(1, 1, notes.get("line1", ""))
    set_cell(2, 1, notes.get("line2", ""))
    for col, header in enumerate(headers, start=1):
        set_cell(3, col, header)
    for col in range(last_col + 1, last_col + 4):  # 清掉模板里多余的旧表头列
        set_cell(3, col, None)

    # 站点行（行5起；站点数超过模板槽位时顺延，多余槽位清空）
    n_sites = len(site_rows)
    last_site_row = FIRST_SITE_ROW + n_sites - 1
    for row in range(FIRST_SITE_ROW, max(TOTAL_ROW - 1, last_site_row) + 1):
        values = site_rows[row - FIRST_SITE_ROW] if row - FIRST_SITE_ROW < n_sites else []
        for col in range(1, last_col + 1):
            value = values[col - 1] if col - 1 < len(values) else None
            if col == income_col or col == profit_col:
                continue  # 收入列与利润列统一写公式
            set_cell(row, col, _numeric(value) if value not in (None, "") else None)
        # 清掉模板在交付列之外的残留数据（如 15 列口径下的 P 列旧 VAT 数据）
        for col in range(last_col + 1, last_col + 4):
            set_cell(row, col, None)
        if values:
            ws.cell(row, income_col).value = f"=SUM(E{row}:G{row})"
            parts = [f"{col_letter(c)}{row}" for c in range(cost_col_start, cost_col_end + 1)]
            ws.cell(row, profit_col).value = f"=H{row}-" + "-".join(parts)
        else:
            # 空槽位也要清收入列与利润列——模板样例行（如英国站 59,839.98/VAT 993.23）
            # 若不清，会被合计行 SUM 公式吞进去，合计收入/利润直接错一个量级
            set_cell(row, income_col, None)
            set_cell(row, profit_col, None)

    # 合计行（A8:D8 合并只写左上角“合计”；收入/广告/平台费列为 SUM 公式，其余单值）
    for col in range(1, last_col + 1):
        if col in SUM_COLUMNS or col == profit_col:
            continue
        value = total_row_values[col - 1] if col - 1 < len(total_row_values) else None
        set_cell(TOTAL_ROW, col, _numeric(value) if value not in (None, "") else None)
    for col in SUM_COLUMNS:
        if col > last_col:
            continue
        ws.cell(TOTAL_ROW, col).value = f"=SUM({col_letter(col)}{FIRST_SITE_ROW}:{col_letter(col)}{TOTAL_ROW - 1})"
    parts = [f"{col_letter(c)}{TOTAL_ROW}" for c in range(cost_col_start, cost_col_end + 1)]
    ws.cell(TOTAL_ROW, profit_col).value = f"=H{TOTAL_ROW}-" + "-".join(parts)
    for col in range(last_col + 1, last_col + 4):  # 合计行交付列之外的旧公式/残留
        set_cell(TOTAL_ROW, col, None)

    # 成本确认口径说明（先清旧再写新）
    for row in range(NOTES_HEADER_ROW, NOTES_HEADER_ROW + 60):
        set_cell(row, 1, None)
    set_cell(NOTES_HEADER_ROW, 1, "成本确认口径说明")
    for offset, note in enumerate(source.get("source_notes") or [], start=1):
        set_cell(NOTES_HEADER_ROW + offset, 1, note)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(output_path)
    except PermissionError:
        fallback = output_path.with_name(output_path.stem + "_另存.xlsx")
        wb.save(fallback)
        print(f"[WARN] 原工作簿被占用，已另存为 {fallback.name}")
        output_path = fallback

    return {
        "output": str(output_path),
        "headers": len(headers),
        "sites": n_sites,
        "last_site_row": last_site_row,
    }


def main() -> None:
    config = read_config()
    source_path = locate_source_json(config)
    source = json.loads(source_path.read_text(encoding="utf-8"))
    template_path = locate_template(config)
    output_path = source_path.with_name(source["outputs"]["xlsx"])
    result = build_workbook(source, template_path, output_path)
    print(f"[DONE] {result['output']}")
    print(f"[CHECK] 模板={template_path.name} 表头列数={result['headers']} 站点行数={result['sites']}")


if __name__ == "__main__":
    main()
