# -*- coding: utf-8 -*-
"""Generate the accountant-facing "网店收入数据" delivery table.

This script prepares the compact data package used by the external accountant:
it reads the already-generated site finance reports, domestic bank cost rules,
WorldFirst fees, credit-card Amazon charges, and VAT confirmation letters, then
writes a source JSON and an HTML preview. The XLSX workbook is authored by the
paired artifact-tool builder.
"""

from __future__ import annotations

import glob
import html
import json
import os
import re
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import yaml

from quarter_close import data_subdir, enabled_sites, report_dir

try:
    import pdfplumber
except Exception:  # pragma: no cover - optional runtime dependency
    pdfplumber = None

try:
    from openpyxl import load_workbook
except Exception:  # pragma: no cover - used only for reading template defaults
    load_workbook = None


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
REPORT_DIR = report_dir(ROOT)
TEMPLATE_PATH = ROOT / "测试数据" / "参考文档" / "网店收入数据Q1.xlsx"
REFERENCE_FINAL_PATH = ROOT / "测试数据" / "网店收入数据Q1_终版含VAT.xlsx"

SITE_ORDER = [
    ("US", "美国站"),
    ("UK", "英国站"),
    ("DE", "德国站"),
]


def configured_site_order(config: dict[str, Any]) -> list[tuple[str, str]]:
    sites = []
    for site in enabled_sites(config):
        code = str(site.get("code") or "").strip().upper()
        if not code:
            continue
        name = str(site.get("name") or dict(SITE_ORDER).get(code) or code).strip()
        sites.append((code, name))
    return sites or SITE_ORDER


def platform_for_site(site_name: str) -> str:
    return f"亚马逊({site_name})"


# ---------- 交付列口径（config.yaml deliverable 驱动，兼容两家历史口径） ----------
# 成本块固定顺序：采购/物流 → 广告发票 → 后台平台费 → 人工 → deliverable.extras（各公司自定）→ 利润
# extras 支持的 key：worldfirst_fee / creditcard_fee / vat / reimbursement_fee / amazon_support_fee
# vat 列只在 vat_enabled=true 时出现（only_if_show_vat: true）。
LEGACY_PURCHASE_LABEL = "采购/物流发票价税合计"          # 归并两列口径
LEGACY_EXTRAS_MERGED = [                                  # 归并两列口径：万里汇/信用卡/VAT 归并为两列
    {"key": "reimbursement_fee", "label": "公司报销费用(元)"},
    {"key": "amazon_support_fee", "label": "亚马逊业务支持费用(元)"},
]
DEFAULT_PURCHASE_LABEL = "汇总进货成本（汇总不出来可暂不填写）"   # 标准三列口径
LEGACY_EXTRAS_DEFAULT = [                                 # 标准三列口径：原始列
    {"key": "worldfirst_fee", "label": "万里汇手续费提现(元)"},
    {"key": "creditcard_fee", "label": "亚马逊信用卡扣费(非广告)(元)"},
    {"key": "vat", "label": "VAT申报(人民币)", "only_if_show_vat": True},
]

FIXED_LEAD_HEADERS = ["序号", "平台", "店铺", "绑定的执照名称"]
FIXED_AD_LABEL = "平台广告费发票{month_range}累计（人民币)（没有可不填写）"
FIXED_PLATFORM_LABEL = "后台平台费用支出[佣金物流费杂费等](人民币)（没有可不填写）"
FIXED_LABOR_LABEL = "{month_range}人工汇总（需要提供工资表申报）"


def show_vat_for(config: dict[str, Any]) -> bool:
    deliverable = config.get("deliverable") or {}
    return bool(deliverable.get("show_vat", config.get("vat_enabled", True)))


def deliverable_purchase_label(config: dict[str, Any]) -> str:
    deliverable = config.get("deliverable") or {}
    label = str(deliverable.get("purchase_label") or "").strip()
    if label:
        return label
    manual_costs = config.get("manual_costs") or {}
    if manual_costs.get("reimbursement_reconciliation") is not None or manual_costs.get("purchase_logistics_invoices"):
        return LEGACY_PURCHASE_LABEL
    return DEFAULT_PURCHASE_LABEL


def deliverable_extras(config: dict[str, Any]) -> list[dict[str, Any]]:
    deliverable = config.get("deliverable") or {}
    extras = deliverable.get("extras")
    if isinstance(extras, list) and extras:
        return [dict(item) for item in extras if isinstance(item, dict) and item.get("key")]
    manual_costs = config.get("manual_costs") or {}
    if manual_costs.get("reimbursement_reconciliation") is not None or manual_costs.get("purchase_logistics_invoices"):
        return [dict(item) for item in LEGACY_EXTRAS_MERGED]
    return [dict(item) for item in LEGACY_EXTRAS_DEFAULT]


def headers_for_period(config: dict[str, Any]) -> list[str]:
    months = period_month_numbers(config)
    month_range = f"{months[0]}-{months[-1]}月"
    show_vat = show_vat_for(config)
    headers = list(FIXED_LEAD_HEADERS)
    headers += [f"{months[0]}月（人民币）", f"{months[1]}月（人民币）", f"{months[2]}月（人民币）", f"{month_range}汇总收入"]
    headers.append(f"{month_range}{deliverable_purchase_label(config)}")
    headers.append(FIXED_AD_LABEL.format(month_range=month_range))
    headers.append(FIXED_PLATFORM_LABEL)
    headers.append(FIXED_LABOR_LABEL.format(month_range=month_range))
    for column in deliverable_extras(config):
        if column.get("only_if_show_vat") and not show_vat:
            continue
        headers.append(str(column.get("label") or column["key"]))
    headers.append("利润")
    return headers


def period_month_numbers(config: dict[str, Any]) -> list[int]:
    match = re.match(r"(\d{4})Q([1-4])", str(config.get("period", "")), re.I)
    if not match:
        return [1, 2, 3]
    quarter = int(match.group(2))
    first = (quarter - 1) * 3 + 1
    return [first, first + 1, first + 2]


def rate_note_for_period(config: dict[str, Any]) -> str:
    months = period_month_numbers(config)
    year_match = re.match(r"(\d{4})Q[1-4]", str(config.get("period", "")), re.I)
    year = year_match.group(1) if year_match else "2026"
    labels = {"USD": "美元", "GBP": "英镑", "EUR": "欧元", "AUD": "澳元"}
    monthly = (config.get("rates") or {}).get("monthly") or {}
    chunks = []
    for currency in ["USD", "GBP", "EUR", "AUD"]:
        rates = monthly.get(currency)
        if not isinstance(rates, dict):
            continue
        parts = []
        for month in months:
            key = f"{year}-{month:02d}"
            if key in rates:
                parts.append(f"{month}月{float(rates[key]):.4f}")
        if parts:
            chunks.append(f"{labels.get(currency, currency)} " + "、".join(parts))
    return "跨境结算汇算（月均人民币汇率中间价）：" + "；".join(chunks)


def money(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    text = str(value)
    text = text.replace(",", "").replace("￥", "").replace("¥", "")
    text = text.replace("$", "").replace("£", "").replace("€", "").strip()
    if text in {"-", "None", "nan"}:
        return 0.0
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    try:
        return round(float(text), 2)
    except ValueError:
        return 0.0


def fmt(value: Any) -> str:
    if value is None or value == "":
        return ""
    return f"{float(value):,.2f}"


def read_config() -> dict[str, Any]:
    path = ROOT / "config.yaml"
    with path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def read_template_defaults() -> dict[str, str]:
    defaults = {
        "store": "",
        "company": "",
        "note1": "跨境结算美元汇算（按当月1号汇率中间价）",
        "note2": "国家外汇管理局人民币汇率中间价网址：https://www.safe.gov.cn/safe/rmbhlzjj/index.html",
    }
    if not TEMPLATE_PATH.exists() or load_workbook is None:
        return defaults

    wb = load_workbook(TEMPLATE_PATH, data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    defaults["note1"] = str(ws["A1"].value or defaults["note1"])
    defaults["note2"] = str(ws["A2"].value or defaults["note2"])
    defaults["store"] = str(ws["C5"].value or defaults["store"])
    defaults["company"] = str(ws["D5"].value or defaults["company"])
    return defaults


def site_code_from_platform(platform: Any) -> str | None:
    text = str(platform or "")
    if "美国" in text:
        return "US"
    if "英国" in text:
        return "UK"
    if "德国" in text:
        return "DE"
    return None


def read_template_site_rows(defaults: dict[str, str]) -> tuple[dict[str, dict[str, Any]], dict[str, float]]:
    """Read the accountant template as the primary delivery口径."""
    rows: dict[str, dict[str, Any]] = {}
    totals = {"purchase_cost": 0.0, "labor": 0.0}
    if not TEMPLATE_PATH.exists() or load_workbook is None:
        return rows, totals

    wb = load_workbook(TEMPLATE_PATH, data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    totals["purchase_cost"] = money(ws["I8"].value)
    totals["labor"] = money(ws["L8"].value)

    for excel_row in range(5, 8):
        code = site_code_from_platform(ws.cell(excel_row, 2).value)
        income = money(ws.cell(excel_row, 8).value)
        if not code or income <= 0:
            continue
        rows[code] = {
            "seq": int(money(ws.cell(excel_row, 1).value)) or len(rows) + 1,
            "site_code": code,
            "platform": str(ws.cell(excel_row, 2).value or platform_for_site(str(dict(SITE_ORDER).get(code) or code))),
            "store": str(ws.cell(excel_row, 3).value or defaults["store"]),
            "company": str(ws.cell(excel_row, 4).value or defaults["company"]),
            "jan": money(ws.cell(excel_row, 5).value),
            "feb": money(ws.cell(excel_row, 6).value),
            "mar": money(ws.cell(excel_row, 7).value),
            "income": income,
            "purchase_cost": None,
            "ad_fee": money(ws.cell(excel_row, 10).value),
            "platform_fee": money(ws.cell(excel_row, 11).value),
            "labor": None,
            "worldfirst_fee": None,
            "creditcard_fee": None,
            "vat": None,
            "profit": money(ws.cell(excel_row, 13).value),
            "source": str(TEMPLATE_PATH.relative_to(ROOT)),
        }
    return rows, totals


def parse_html_table_rows(text: str) -> list[list[str]]:
    tables = re.findall(r"<table[^>]*class=[\"']main-table[\"'][^>]*>(.*?)</table>", text, re.S | re.I)
    if not tables:
        return []
    rows: list[list[str]] = []
    for row_html in re.findall(r"<tr[^>]*>(.*?)</tr>", tables[0], re.S | re.I):
        cells = []
        for cell_html in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", row_html, re.S | re.I):
            cell_html = re.sub(r"<br\s*/?>", " ", cell_html, flags=re.I)
            cell_html = re.sub(r"<[^>]+>", "", cell_html)
            cells.append(html.unescape(cell_html).strip())
        if cells:
            rows.append(cells)
    return rows


def read_site_report(site_code: str, site_name: str, defaults: dict[str, str], seq: int, config: dict[str, Any]) -> dict[str, Any]:
    period_label = str(config.get("period_label") or "2026年Q1")
    # 首选结构化 source.json（由 generate_income_table.py 落盘）；仅当处理
    # 历史季度（无 source.json）时才回退到解析 HTML 的旧路径。
    json_path = REPORT_DIR / f"{period_label}{site_name}财务汇总表.source.json"
    if json_path.exists():
        data = json.loads(json_path.read_text(encoding="utf-8"))
        months = data.get("income_rmb", {})
        month_keys = sorted((k for k in months if k.endswith("月")), key=lambda k: int(k.replace("月", "")))
        month_values = [money(months.get(k, 0)) for k in month_keys[:3]]
        while len(month_values) < 3:
            month_values.append(0.0)
        return {
            "seq": seq,
            "site_code": site_code,
            "platform": platform_for_site(site_name),
            "store": data.get("store") or defaults["store"],
            "company": defaults["company"],
            "jan": month_values[0],
            "feb": month_values[1],
            "mar": month_values[2],
            "income": money(months.get("total")),
            "purchase_cost": None,
            "ad_fee": money(data.get("ad_fee_rmb")),
            "platform_fee": money(data.get("platform_fee_rmb")),
            "labor": None,
            "worldfirst_fee": None,
            "creditcard_fee": None,
            "vat": None,
            "profit": money(data.get("profit_rmb")),
            "source": str(json_path.relative_to(ROOT)),
        }

    path = REPORT_DIR / f"{period_label}{site_name}财务汇总表.html"
    if not path.exists():
        raise FileNotFoundError(
            f"缺少站点数据：{json_path.name}（请先运行 MARKETPLACE={site_code} python 工具脚本/generate_income_table.py）"
        )
    print(f"[WARN] {json_path.name} 不存在，回退为解析旧版 HTML（建议重跑 generate_income_table.py 落盘 source.json）")
    text = path.read_text(encoding="utf-8")
    rows = parse_html_table_rows(text)
    data_row = next((r for r in rows if len(r) >= 13 and r[0] == "1"), None)
    if not data_row:
        raise ValueError(f"无法从 {path.name} 解析站点主表数据")

    return {
        "seq": seq,
        "site_code": site_code,
        "platform": platform_for_site(site_name),
        "store": defaults["store"],
        "company": defaults["company"],
        "jan": money(data_row[4]),
        "feb": money(data_row[5]),
        "mar": money(data_row[6]),
        "income": money(data_row[7]),
        "purchase_cost": None,
        "ad_fee": money(data_row[9]),
        "platform_fee": money(data_row[10]),
        "labor": None,
        "worldfirst_fee": None,
        "creditcard_fee": None,
        "vat": None,
        "profit": money(data_row[12]),
        "source": str(path.relative_to(ROOT)),
    }


def parse_bank_amount(value: Any) -> float:
    if pd.isna(value):
        return 0.0
    text = str(value).replace(",", "").strip()
    if text.startswith("+"):
        return 0.0
    if text.startswith("-"):
        try:
            return float(text.replace("-", ""))
        except ValueError:
            return 0.0
    return 0.0


def parse_signed_bank_amount(value: Any) -> float:
    """借方发生额带符号解析：正=支出，负=银行冲回/退款（参与轧平，禁止 abs）。

    与 generate_bank_html.parse_signed_amount 同口径：同一户名的误汇+冲回
    相加归零，只留真实净支出。此前取 abs 会把冲回行也当支出（如某货代费
    误汇户名退回重付，1,476.80 被算成 4,430.40）。
    """
    if pd.isna(value):
        return 0.0
    text = str(value).replace(",", "").strip()
    if not text:
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def read_bank_statement(path: Path) -> pd.DataFrame:
    preview = pd.read_excel(path, header=None, nrows=10)
    for idx, row in preview.iterrows():
        values = {str(value).strip() for value in row.tolist() if not pd.isna(value)}
        if {"交易时间", "借/贷"}.issubset(values) and ("借方发生额" in values or "借/贷发生额" in values):
            return pd.read_excel(path, header=idx)
    return pd.read_excel(path, header=3)


def domestic_category_totals(config: dict[str, Any]) -> tuple[dict[str, float], int, list[dict[str, Any]]]:
    rules = config.get("domestic_rules", {}).get("categories", {})
    bank_dir = data_subdir(ROOT, "国内数据", "银行流水")
    files = sorted(bank_dir.glob("*.xls")) + sorted(bank_dir.glob("*.xlsx"))
    totals: dict[str, float] = defaultdict(float)
    rows: list[dict[str, Any]] = []

    for file in files:
        df = read_bank_statement(file)
        for _, row in df.iterrows():
            payee = str(row.get("对方户名", row.get("对方单位名称", ""))).strip()
            if not payee or "打印方式" in payee:
                continue
            if "借方发生额" in df.columns:
                amount = parse_signed_bank_amount(row.get("借方发生额"))
            else:
                amount = parse_bank_amount(row.get("借/贷发生额"))
            if amount == 0:
                continue
            category = "未分类支出"
            for cat, keywords in rules.items():
                if any(str(keyword) in payee for keyword in keywords):
                    category = cat
                    break
            date_value = row.get("日期", row.get("交易时间", ""))
            if hasattr(date_value, "strftime"):
                date_str = date_value.strftime("%Y%m%d")
            else:
                date_str = str(date_value).replace(".0", "").replace("-", "")[:8]
            for sp in config.get("domestic_rules", {}).get("special_remarks", []) or []:
                if sp.get("name") == payee and abs(amount - float(sp.get("amount", 0))) < 0.01 \
                        and (not sp.get("date") or str(sp["date"]) == date_str):
                    if sp.get("category"):
                        category = str(sp["category"])
                    break
            totals[category] += amount
            rows.append({
                "date": date_str,
                "payee": payee,
                "category": category,
                "amount": round(amount, 2),
            })

    return {k: round(v, 2) for k, v in totals.items()}, len(files), rows


def period_date_range(config: dict[str, Any]) -> tuple[pd.Timestamp, pd.Timestamp]:
    match = re.match(r"(\d{4})Q([1-4])", str(config.get("period", "")), re.I)
    if not match:
        year, quarter = datetime.now().year, 1
    else:
        year, quarter = int(match.group(1)), int(match.group(2))
    first_month = (quarter - 1) * 3 + 1
    start = pd.Timestamp(year=year, month=first_month, day=1)
    end = start + pd.offsets.QuarterEnd(startingMonth=first_month + 2)
    return start.normalize(), end.normalize()


def parse_invoice_date(value: Any) -> pd.Timestamp | None:
    if value is None or pd.isna(value):
        return None
    if hasattr(value, "strftime"):
        return pd.Timestamp(value).normalize()
    text = str(value).strip()
    if not text:
        return None
    text = text.replace("年", "-").replace("月", "-").replace("日", "")
    text = re.sub(r"[./]", "-", text)
    for fmt in ("%Y-%m-%d", "%Y%m%d", "%Y-%m"):
        try:
            return pd.Timestamp(datetime.strptime(text[:10] if fmt == "%Y-%m-%d" else text, fmt)).normalize()
        except ValueError:
            continue
    parsed = pd.to_datetime(text, errors="coerce")
    if pd.isna(parsed):
        return None
    return pd.Timestamp(parsed).normalize()


def parse_invoice_amount(value: Any) -> float:
    if value is None or pd.isna(value):
        return 0.0
    text = str(value).strip()
    if not text:
        return 0.0
    text = text.replace(",", "").replace("￥", "").replace("¥", "").replace("元", "")
    text = re.sub(r"[^0-9.\-]", "", text)
    try:
        return abs(float(text))
    except ValueError:
        return 0.0


def first_matching_column(columns: list[str], keywords: list[str]) -> str | None:
    normalized = [(col, re.sub(r"\s+", "", str(col)).lower()) for col in columns]
    for keyword in keywords:
        key = re.sub(r"\s+", "", keyword).lower()
        for original, compact in normalized:
            if key in compact:
                return original
    return None


def classify_purchase_invoice(row_text: str, config: dict[str, Any]) -> str:
    rules = ((config.get("domestic_rules") or {}).get("categories") or {})
    # 采购关键词优先：货物发票常带一行小额"运费"，不能因运费词把整张采购票归入物流
    purchase_keywords = [str(k) for k in rules.get("进货成本", [])]
    if any(keyword and keyword in row_text for keyword in purchase_keywords):
        return "进货成本"
    logistics_keywords = [str(k) for k in rules.get("物流成本", [])] + ["物流", "运费", "货运", "快递", "运输"]
    if any(keyword and keyword in row_text for keyword in logistics_keywords):
        return "物流成本"
    return "进货成本"


def read_purchase_invoice_table(path: Path) -> pd.DataFrame:
    if path.suffix.lower() in {".csv", ".txt"}:
        for encoding in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                return pd.read_csv(path, encoding=encoding)
            except Exception:
                continue
        return pd.read_csv(path)

    preview = pd.read_excel(path, header=None, nrows=12)
    header_idx = 0
    header_keywords = ("开票日期", "发票日期", "价税合计", "含税金额", "发票金额")
    for idx, row in preview.iterrows():
        text = " ".join(str(v) for v in row.tolist() if not pd.isna(v))
        if any(keyword in text for keyword in header_keywords):
            header_idx = int(idx)
            break
    return pd.read_excel(path, header=header_idx)


def parse_purchase_invoice_pdf(path: Path, config: dict[str, Any], start: pd.Timestamp, end: pd.Timestamp) -> list[dict[str, Any]]:
    if pdfplumber is None:
        return []
    try:
        with pdfplumber.open(path) as pdf:
            text = "\n".join(page.extract_text() or "" for page in pdf.pages)
    except Exception:
        return []
    # 数电票标准版式为"价税合计（大写）…圆整 （小写）¥ 5400.00"，优先取（小写）后的数字；
    # 部分版式（如浙江数电票）开票日期行渲染为空，日期随监制章出现，取"国家税务总局 日期"兜底
    date_match = re.search(r"(?:开票日期|发票日期)[:：]?\s*(\d{4}[年./-]\d{1,2}[月./-]\d{1,2}日?)", text)
    if not date_match:
        date_match = re.search(r"国家税务总局\s*(\d{4}[年./-]\d{1,2}[月./-]\d{1,2}日?)", text)
    amount_match = re.search(r"[（(]小写[)）]\s*[¥￥]?\s*([0-9,]+(?:\.\d{1,2})?)", text)
    if not amount_match:
        amount_match = re.search(r"(?:价税合计|小写|合计)[:：\s]*(?:¥|￥)?\s*([0-9,]+(?:\.\d{1,2})?)", text)
    invoice_date = parse_invoice_date(date_match.group(1)) if date_match else None
    amount = parse_invoice_amount(amount_match.group(1)) if amount_match else 0.0
    if invoice_date is None or amount <= 0 or not (start <= invoice_date <= end):
        return []
    no_match = re.search(r"发票号码[:：]?\s*([0-9]{8,24})", text)
    invoice_no = no_match.group(1) if no_match else ""
    seller_match = re.search(r"销\s*售?\s*方.*?名称[:：]?\s*([^\s\n]+)", text)
    seller = seller_match.group(1).strip() if seller_match else ""
    if not seller:
        name_parts = path.stem.split("-")
        if len(name_parts) >= 3 and re.fullmatch(r"\d{8}", name_parts[0]):
            seller = name_parts[1]
    category = classify_purchase_invoice(text, config)
    return [{
        "invoice_date": invoice_date.strftime("%Y-%m-%d"),
        "category": category,
        "amount": round(amount, 2),
        "seller": seller,
        "invoice_no": invoice_no,
        "description": "PDF发票解析",
        "source_file": path.name,
    }]


def purchase_logistics_invoice_totals(config: dict[str, Any]) -> tuple[dict[str, float], int, list[dict[str, Any]]]:
    invoice_dir = data_subdir(ROOT, "国内数据", "采购物流发票")
    start, end = period_date_range(config)
    files = sorted(
        list(invoice_dir.glob("*.xls"))
        + list(invoice_dir.glob("*.xlsx"))
        + list(invoice_dir.glob("*.csv"))
        + list(invoice_dir.glob("*.pdf"))
    )
    totals: dict[str, float] = defaultdict(float)
    rows: list[dict[str, Any]] = []
    date_keywords = ["开票日期", "发票日期", "日期", "invoice date"]
    amount_keywords = ["价税合计", "含税金额", "发票金额", "合计金额", "总金额", "金额", "amount"]
    seller_keywords = ["销售方名称", "销方名称", "销售方", "供应商", "收款方", "seller"]
    description_keywords = ["费用类型", "成本类型", "分类", "货物或应税劳务名称", "商品名称", "项目", "备注", "摘要", "description"]

    for file in files:
        if file.suffix.lower() == ".pdf":
            parsed_rows = parse_purchase_invoice_pdf(file, config, start, end)
            for item in parsed_rows:
                totals[item["category"]] += item["amount"]
                rows.append(item)
            continue

        try:
            df = read_purchase_invoice_table(file).fillna("")
        except Exception:
            continue
        columns = [str(col).strip() for col in df.columns]
        df.columns = columns
        date_col = first_matching_column(columns, date_keywords)
        amount_col = first_matching_column(columns, amount_keywords)
        seller_col = first_matching_column(columns, seller_keywords)
        desc_col = first_matching_column(columns, description_keywords)
        if not date_col or not amount_col:
            continue

        for _, row in df.iterrows():
            invoice_date = parse_invoice_date(row.get(date_col))
            amount = parse_invoice_amount(row.get(amount_col))
            if invoice_date is None or amount <= 0 or not (start <= invoice_date <= end):
                continue
            row_text = " ".join(str(v) for v in row.tolist() if str(v).strip())
            category = classify_purchase_invoice(row_text, config)
            item = {
                "invoice_date": invoice_date.strftime("%Y-%m-%d"),
                "category": category,
                "amount": round(amount, 2),
                "seller": str(row.get(seller_col, "")).strip() if seller_col else "",
                "description": str(row.get(desc_col, "")).strip() if desc_col else "",
                "source_file": file.name,
            }
            totals[category] += amount
            rows.append(item)

    rows.sort(key=lambda r: (r["invoice_date"], r["source_file"]))
    return {k: round(v, 2) for k, v in totals.items()}, len(files), rows


def config_purchase_invoice_rows(config: dict[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """读取 config manual_costs.purchase_logistics_invoices 里人工登记的发票清单（发票登记口径）。

    返回 (本期有效行, 跳过行)。分类统一映射为 进货成本/物流成本，与文件夹解析口径一致。
    """
    manual_costs = config.get("manual_costs") or {}
    invoice_config = manual_costs.get("purchase_logistics_invoices") or {}
    raw_invoices = invoice_config.get("invoices") or []

    start, end = period_date_range(config)
    rows: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []

    def normalized_category(value: Any) -> str:
        text = str(value or "").strip()
        if "物流" in text or "货运" in text:
            return "物流成本"
        if "采购" in text or "进货" in text:
            return "进货成本"
        return text or "进货成本"

    for invoice in raw_invoices:
        if not isinstance(invoice, dict):
            skipped.append({"invoice": invoice, "reason": "发票记录不是键值结构"})
            continue
        parsed_date = parse_invoice_date(invoice.get("invoice_date"))
        if parsed_date is None:
            skipped.append({"invoice": invoice, "reason": "invoice_date 无法解析"})
            continue
        amount = parse_invoice_amount(invoice.get("amount_tax_included"))
        if amount <= 0:
            skipped.append({"invoice": invoice, "reason": "金额无法解析"})
            continue
        normalized = {
            "invoice_date": parsed_date.strftime("%Y-%m-%d"),
            "category": normalized_category(invoice.get("category")),
            "amount": round(amount, 2),
            "seller": str(invoice.get("vendor", "")).strip(),
            "description": "config人工登记",
            "source_file": "config.yaml manual_costs",
            "invoice_no": str(invoice.get("invoice_no", "")).strip(),
        }
        if not (start <= parsed_date <= end):
            skipped.append({**normalized, "reason": "不属于当前季度开票日期"})
            continue
        rows.append(normalized)
    rows.sort(key=lambda r: (r["invoice_date"], r.get("invoice_no") or r["seller"]))
    return rows, skipped


def merge_invoice_sources(
    config: dict[str, Any],
) -> tuple[dict[str, float], int, list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    """合并两个发票来源：config 人工登记 + 国内数据/采购物流发票/ 文件夹自动解析。

    以 invoice_no 去重（config 登记优先）。返回 (分类合计, 文件数, 合并行, 跳过行, 说明)。
    """
    config_rows, config_skipped = config_purchase_invoice_rows(config)
    folder_totals, file_count, folder_rows = purchase_logistics_invoice_totals(config)

    seen_invoice_no = {row["invoice_no"] for row in config_rows if row.get("invoice_no")}
    deduped_folder_rows = []
    folder_skipped: list[dict[str, Any]] = []
    for row in folder_rows:
        invoice_no = str(row.get("invoice_no") or "").strip()
        if invoice_no and invoice_no in seen_invoice_no:
            folder_skipped.append({**row, "reason": "与 config 登记发票号重复，已去重"})
            continue
        if invoice_no:
            seen_invoice_no.add(invoice_no)
        deduped_folder_rows.append(row)

    merged_rows = config_rows + deduped_folder_rows
    merged_rows.sort(key=lambda r: (r["invoice_date"], r["source_file"]))
    totals: dict[str, float] = defaultdict(float)
    for row in merged_rows:
        totals[row["category"]] = round(totals.get(row["category"], 0.0) + float(row["amount"]), 2)
    totals = {k: round(v, 2) for k, v in totals.items()}

    notes = []
    if config_rows:
        notes.append(f"config 人工登记发票 {len(config_rows)} 张")
    if config_skipped:
        notes.append(f"config 跳过 {len(config_skipped)} 条（不属于本期/无法解析）")
    if deduped_folder_rows:
        notes.append(f"发票文件夹解析 {len(deduped_folder_rows)} 张/行（{file_count} 个文件）")
    if folder_skipped:
        notes.append(f"文件夹发票去重 {len(folder_skipped)} 条")
    return totals, file_count, merged_rows, config_skipped + folder_skipped, notes


def reimbursement_reconciliation_summary(
    config: dict[str, Any],
    domestic_totals: dict[str, float],
) -> dict[str, Any]:
    """报销/备用金核对（config manual_costs.reimbursement_reconciliation，归并两列口径）。

    config 未配置该段时返回 None，交付表自动省略相关列与卡片。
    """
    manual_costs = config.get("manual_costs") or {}
    reconciliation = manual_costs.get("reimbursement_reconciliation")
    if reconciliation is None:
        return None
    reconciliation = reconciliation or {}
    bank_payments = reconciliation.get("bank_payments") or []
    expense_invoices = reconciliation.get("expense_invoices") or []

    configured_by_category: dict[str, float] = defaultdict(float)
    normalized_rows: list[dict[str, Any]] = []
    for payment in bank_payments:
        if not isinstance(payment, dict):
            continue
        category = str(payment.get("category") or "未分类").strip()
        amount = money(payment.get("amount"))
        normalized_rows.append({
            "date": str(payment.get("date") or "").strip(),
            "payee": str(payment.get("payee") or "").strip(),
            "category": category,
            "amount": amount,
            "source": str(payment.get("source") or "").strip(),
        })
        configured_by_category[category] += amount

    bank_reimbursement = round(domestic_totals.get("报销费用", 0.0), 2)
    bank_advance = round(domestic_totals.get("备用金", 0.0), 2)
    configured_reimbursement = round(configured_by_category.get("报销费用", 0.0), 2)
    configured_advance = round(configured_by_category.get("备用金", 0.0), 2)

    invoice_rows: list[dict[str, Any]] = []
    unpaid_invoice_total = 0.0
    for invoice in expense_invoices:
        if not isinstance(invoice, dict):
            continue
        amount = money(invoice.get("amount_tax_included"))
        payment_status = str(invoice.get("payment_status") or "").strip()
        invoice_rows.append({
            "invoice_date": str(invoice.get("invoice_date") or "").strip(),
            "category": str(invoice.get("category") or "").strip(),
            "vendor": str(invoice.get("vendor") or "").strip(),
            "invoice_no": str(invoice.get("invoice_no") or "").strip(),
            "amount_tax_included": amount,
            "payment_status": payment_status,
        })
        if payment_status in {"未报销", "未支付", "未付款", "应付款"}:
            unpaid_invoice_total += amount

    unpaid_invoice_total = round(unpaid_invoice_total, 2)
    expense_total = round(bank_reimbursement + unpaid_invoice_total, 2)

    return {
        "note": str(reconciliation.get("note") or ""),
        "bank_reimbursement": bank_reimbursement,
        "bank_advance": bank_advance,
        "unpaid_invoice_total": unpaid_invoice_total,
        "expense_total": expense_total,
        "configured_reimbursement": configured_reimbursement,
        "configured_advance": configured_advance,
        "reimbursement_difference": round(bank_reimbursement - configured_reimbursement, 2),
        "advance_difference": round(bank_advance - configured_advance, 2),
        "bank_payments": normalized_rows,
        "expense_invoices": invoice_rows,
        "invoice_notes": [str(note) for note in reconciliation.get("invoice_notes") or []],
    }


def payroll_accrual_summary(config: dict[str, Any], domestic_totals: dict[str, float]) -> dict[str, Any]:
    payroll = (config.get("domestic_rules") or {}).get("payroll_accrual") or {}
    months = payroll.get("months") or []
    if not months:
        year_match = re.match(r"(\d{4})Q[1-4]", str(config.get("period", "")), re.I)
        year = int(year_match.group(1)) if year_match else datetime.now().year
        months = [f"{year}-{m:02d}" for m in period_month_numbers(config)]

    employees = payroll.get("employees") or []
    details = []
    accrued_total = 0.0
    for employee in employees:
        monthly_salary = money(employee.get("monthly_salary"))
        monthly_social = money(employee.get("monthly_social_security"))
        monthly_tax = money(employee.get("monthly_individual_income_tax"))
        monthly_total = monthly_salary + monthly_social + monthly_tax
        accrued = round(monthly_total * len(months), 2)
        details.append({
            "name": employee.get("name", ""),
            "monthly_salary": monthly_salary,
            "monthly_social_security": monthly_social,
            "monthly_individual_income_tax": monthly_tax,
            "monthly_total": round(monthly_total, 2),
            "months": len(months),
            "accrued": accrued,
        })
        accrued_total += accrued

    actual_paid = round(
        domestic_totals.get("工资", 0.0)
        + domestic_totals.get("社保", 0.0)
        + domestic_totals.get("个人所得税", 0.0),
        2,
    )
    accrued_total = round(accrued_total, 2)
    return {
        "months": months,
        "details": details,
        "accrued_total": accrued_total,
        "actual_paid": actual_paid,
        "unpaid": round(accrued_total - actual_paid, 2),
    }


def read_creditcard_total(config: dict[str, Any] | None = None) -> float:
    path = REPORT_DIR / "信用卡亚马逊专项扣款明细.xlsx"
    excel_total = 0.0
    if path.exists():
        df = pd.read_excel(path)
        if "账单月份" in df.columns and "入账人民币(总计)" in df.columns:
            total_rows = df[df["账单月份"].astype(str) == "本期总计"]
            if not total_rows.empty:
                excel_total = round(float(total_rows.iloc[0]["入账人民币(总计)"]), 2)
            else:
                excel_total = round(float(df["入账人民币(总计)"].fillna(0).sum()), 2)
    if excel_total > 0:
        return excel_total
    # 无 PDF 账单解析结果或结果为 0 时（如凭证只有截图），回退 config 手工登记值（人工读图统计口径）
    if config is not None:
        return round(money((config.get("manual_costs") or {}).get("creditcard_amazon_rmb")), 2)
    return 0.0


def read_worldfirst_fee() -> float:
    wf_dir = data_subdir(ROOT, "国内数据", "万里汇")
    files = sorted(wf_dir.glob("*.xlsx"))
    total = 0.0

    def number(value: Any) -> float:
        try:
            return float(str(value).replace(",", "").strip())
        except ValueError:
            return 0.0

    for file in files:
        df = pd.read_excel(file).fillna("")
        for _, row in df.iterrows():
            if str(row.get("动账类型", "")).strip() != "服务费":
                continue
            debit = number(row.get("借记金额", 0))
            credit = number(row.get("贷记金额", 0))
            amount = credit if credit > 0 else debit
            rate = number(row.get("汇率", 1)) or 1
            total += amount * rate
    return round(total, 2)


def extract_pdf_text(path: Path) -> str:
    if pdfplumber is None:
        return ""
    try:
        text = ""
        with pdfplumber.open(str(path)) as pdf:
            for page in pdf.pages:
                text += (page.extract_text() or "") + "\n"
        return text
    except Exception:
        return ""


def manual_vat_from_config(config: dict[str, Any]) -> tuple[dict[str, float], dict[str, Any]]:
    vat: dict[str, float] = {"UK": 0.0, "DE": 0.0}
    details: dict[str, Any] = {}
    manual_vat = (((config.get("manual_costs") or {}).get("vat")) or {})
    monthly_rates = ((config.get("rates") or {}).get("monthly") or {})

    def rate_number(value: Any) -> float:
        if value is None or value == "":
            return 0.0
        try:
            return float(str(value).replace(",", "").strip())
        except ValueError:
            return 0.0

    for code in ["UK", "DE"]:
        entry = manual_vat.get(code) or {}
        if not isinstance(entry, dict):
            continue
        original = money(entry.get("amount"))
        if not original:
            continue
        currency = str(entry.get("currency") or ("GBP" if code == "UK" else "EUR")).strip().upper()
        month = str(entry.get("month") or "").strip()
        if currency in {"CNY", "RMB", "人民币"}:
            rate = 1.0
        else:
            rate_table = monthly_rates.get(currency) or {}
            rate = rate_number(rate_table.get(month)) if month else 0.0
            if not rate:
                # No explicit VAT month was provided; fall back to the first configured
                # rate for that currency so the source JSON still shows the exact rate used.
                for _, raw_rate in sorted(rate_table.items()):
                    rate = rate_number(raw_rate)
                    if rate:
                        break
        if not rate:
            continue
        vat[code] = round(original * rate, 2)
        details[code] = {
            "source": entry.get("source") or "config.yaml manual_costs.vat",
            "original_amount": original,
            "currency": currency,
            "month": month,
            "rate": rate,
            "amount_rmb": vat[code],
        }
    return vat, details


def read_vat_amounts(config: dict[str, Any]) -> tuple[dict[str, float], dict[str, Any]]:
    vat: dict[str, float] = {"UK": 0.0, "DE": 0.0}
    details: dict[str, Any] = {}
    manual_vat, manual_details = manual_vat_from_config(config)
    vat.update(manual_vat)
    details.update(manual_details)

    uk_root = data_subdir(ROOT, "站点数据", "英国")
    de_root = data_subdir(ROOT, "站点数据", "德国")
    uk_candidates = list(uk_root.glob("*VAT*/*.pdf"))
    de_candidates = list(de_root.glob("*VAT*/*.pdf"))

    for code, candidates, rate in [("UK", uk_candidates, 9.2), ("DE", de_candidates, 8.0)]:
        if vat.get(code):
            continue
        if not candidates:
            continue
        text = extract_pdf_text(candidates[0])
        match = re.search(r"付款总额\((?:£|€)\)：?\s*([0-9,]+(?:\.[0-9]+)?)", text)
        if not match:
            match = re.search(r"付款总额\s*([0-9,]+(?:\.[0-9]+)?)", text)
        original = money(match.group(1)) if match else 0.0
        if code == "UK":
            vat[code] = round(original * rate, 2)
        else:
            vat[code] = round(original * rate, 2)
        details[code] = {
            "source": str(candidates[0].relative_to(ROOT)),
            "original_amount": original,
            "rate": rate,
            "amount_rmb": vat[code],
        }

    return vat, details


def fallback_final_values(rows: list[dict[str, Any]], vat: dict[str, float]) -> None:
    """Use the user-provided prior final as a last resort for missing add-ons."""
    if not REFERENCE_FINAL_PATH.exists() or load_workbook is None:
        return
    wb = load_workbook(REFERENCE_FINAL_PATH, data_only=True, read_only=True)
    ws = wb["数据"]

    for row in rows:
        excel_row = 4 + row["seq"]
        if not row.get("profit"):
            row["profit"] = money(ws[f"P{excel_row}"].value)


def row_values_for_headers(config: dict[str, Any], row: dict[str, Any], is_total: bool) -> list[Any]:
    """按交付列口径把行数据展开成与 headers 一一对应的值序列。"""
    show_vat = show_vat_for(config)
    values: list[Any] = [
        row.get("label", row.get("seq")),
        "" if is_total else row.get("platform"),
        "" if is_total else row.get("store"),
        "" if is_total else row.get("company"),
        row.get("jan"),
        row.get("feb"),
        row.get("mar"),
        row.get("income"),
        row.get("purchase_cost"),
        row.get("ad_fee"),
        row.get("platform_fee"),
        row.get("labor"),
    ]
    for column in deliverable_extras(config):
        if column.get("only_if_show_vat") and not show_vat:
            continue
        values.append(row.get(column["key"]))
    values.append(row.get("profit"))
    return values


def audit_grid_html(data: dict[str, Any]) -> str:
    reconciliation = data.get("reimbursement_reconciliation")
    if not reconciliation:
        return ""
    purchase_invoice = money((data.get("computed_costs") or {}).get("purchase_cost_from_invoice"))
    purchase_bank = money((data.get("computed_costs") or {}).get("purchase_payment_from_bank_check"))
    purchase_diff = round(purchase_bank - purchase_invoice, 2)
    return f"""
  <div class="audit-grid">
    <div class="audit-card"><span>采购/物流发票确认</span><b>{fmt(purchase_invoice)}</b><small>计入本季成本</small></div>
    <div class="audit-card"><span>银行付款核对</span><b>{fmt(purchase_bank)}</b><small>仅核对付款，不决定成本归属</small></div>
    <div class="audit-card warn"><span>待补发票/付款差异</span><b>{fmt(purchase_diff)}</b><small>补齐发票后再确认成本</small></div>
    <div class="audit-card"><span>公司报销费用</span><b>{fmt(money(reconciliation.get('expense_total')))}</b><small>已报销 {fmt(reconciliation.get('bank_reimbursement'))} + 未报销发票 {fmt(reconciliation.get('unpaid_invoice_total'))}</small></div>
    <div class="audit-card"><span>备用金付款核对</span><b>{fmt(reconciliation.get('bank_advance'))}</b><small>备用金不作为当期费用</small></div>
  </div>"""


def build_html(config: dict[str, Any], data: dict[str, Any], path: Path) -> None:
    rows = data["rows"]
    total = data["total"]
    table_rows = rows + [total]
    report_title = str((config.get("deliverable") or {}).get("title") or "网店收入数据")

    def td(value: Any, cls: str = "") -> str:
        css = f' class="{cls}"' if cls else ""
        if isinstance(value, (int, float)):
            value = fmt(value)
        if value is None:
            value = ""
        return f"<td{css}>{html.escape(str(value))}</td>"

    headers = data.get("headers") or headers_for_period(config)
    last_col = len(headers)
    body = ""
    for row in table_rows:
        is_total = row.get("label") == "合计"
        values = row_values_for_headers(config, row, is_total)
        cls = ' class="total-row"' if is_total else ""
        body += f"<tr{cls}>" + "".join(td(v, "num" if i >= 4 else "") for i, v in enumerate(values)) + "</tr>\n"

    heads = "".join(f"<th>{html.escape(h)}</th>" for h in headers)
    source_items = "".join(
        f"<li>{html.escape(item)}</li>" for item in data["source_notes"]
    )
    css = """
    body{font-family:"Microsoft YaHei",system-ui,sans-serif;background:#f6f7fb;color:#111827;margin:0;padding:32px}
    .wrap{max-width:1480px;margin:0 auto}.title{margin-bottom:18px}.title h1{font-size:24px;margin:0 0 6px}
    .title p{margin:0;color:#64748b;font-size:13px}.table-wrap{background:#fff;border:1px solid #d1d5db;border-radius:8px;overflow:auto}
    table{width:100%;border-collapse:collapse;min-width:1380px;font-size:12px}th,td{border:1px solid #9ca3af;padding:8px 10px;vertical-align:middle}
    th{background:#f8fafc;font-weight:700;text-align:center;line-height:1.35}td{text-align:center}.num{text-align:right;font-variant-numeric:tabular-nums}
    tbody tr:nth-child(even){background:#fbfdff}.total-row{background:#f3f4f6!important;font-weight:700}
    tbody td:nth-child(8){color:#2563eb;font-weight:700}tbody td:nth-child(10),tbody td:nth-child(11){color:#ef4444}
    tbody tr:not(.total-row) td:nth-child(last){color:#22c55e;font-weight:700}.total-row td:nth-child(last){color:#111827}
    .audit-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;margin:16px 0}
    .audit-card{background:#fff;border:1px solid #d8dee8;border-radius:8px;padding:12px 14px}
    .audit-card span{display:block;color:#64748b;font-size:12px;margin-bottom:5px}.audit-card b{display:block;font-size:20px;color:#111827}
    .audit-card small{display:block;color:#64748b;margin-top:4px}.audit-card.warn b{color:#b45309}
    .notes{margin-top:16px;background:#fff;border:1px solid #e5e7eb;border-radius:8px;padding:14px 18px;color:#475569;font-size:12px}
    .notes h2{font-size:14px;margin:0 0 8px;color:#334155}.notes ul{margin:0;padding-left:18px}
    """.replace("nth-child(last)", f"nth-child({last_col})")
    html_text = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{data['period_label']}{report_title}</title>
<style>{css}</style>
</head>
<body>
<div class="wrap">
  <div class="title">
    <h1>{data['period_label']} {report_title}（发给外包财务）</h1>
    <p>生成时间：{data['generated_at']} · 金额单位：人民币元</p>
  </div>
  {audit_grid_html(data)}
  <div class="table-wrap">
    <table>
      <thead><tr>{heads}</tr></thead>
      <tbody>{body}</tbody>
    </table>
  </div>
  <div class="notes"><h2>数据来源</h2><ul>{source_items}</ul></div>
</div>
</body>
</html>"""
    path.write_text(html_text, encoding="utf-8")


def main() -> None:
    config = read_config()
    period_label = config.get("period_label", "2026年Q1")
    show_vat = show_vat_for(config)
    defaults = read_template_defaults()
    if config.get("store_name"):
        defaults["store"] = str(config["store_name"])
    elif config.get("company"):
        defaults["store"] = str(config["company"])
    # 交付表“执照名称”列优先用法定全名（config company_legal），否则用公司简称
    defaults["company"] = str(config.get("company_legal") or config.get("company") or "")
    defaults["note1"] = rate_note_for_period(config)
    defaults["note2"] = "汇率来源：国内数据/汇率资料/本季度人民币汇率中间价文件（CFETS/央行中间价口径）"

    rows = []
    for idx, (code, site_name) in enumerate(configured_site_order(config), start=1):
        row = read_site_report(code, site_name, defaults, idx, config)
        rows.append(row)

    domestic_totals, bank_file_count, bank_rows = domestic_category_totals(config)
    invoice_totals, invoice_file_count, invoice_rows, invoice_skipped, invoice_notes = merge_invoice_sources(config)
    bank_payment_purchase_check = round(max(
        domestic_totals.get("进货成本", 0.0) + domestic_totals.get("物流成本", 0.0), 0.0), 2)
    computed_purchase_cost = round(invoice_totals.get("进货成本", 0.0) + invoice_totals.get("物流成本", 0.0), 2)
    payroll_summary = payroll_accrual_summary(config, domestic_totals)
    computed_labor = payroll_summary["accrued_total"] or round(
        domestic_totals.get("工资", 0.0)
        + domestic_totals.get("社保", 0.0)
        + domestic_totals.get("个人所得税", 0.0),
        2,
    )
    purchase_cost = computed_purchase_cost
    labor = computed_labor
    worldfirst_fee = read_worldfirst_fee()
    creditcard_fee = read_creditcard_total(config)
    vat, vat_details = read_vat_amounts(config)
    fallback_final_values(rows, vat)

    # ---- 附加成本列的派生口径（归并两列：报销/业务支持；标准三列：原始列） ----
    reimbursement_summary = reimbursement_reconciliation_summary(config, domestic_totals)
    vat_total = round(sum(vat.values()), 2)
    derived: dict[str, Any] = {}
    if reimbursement_summary is not None:
        include_creditcard = bool((config.get("deliverable") or {}).get("reimbursement_include_creditcard", True))
        legal_person_advance_fee = creditcard_fee if include_creditcard else 0.0
        derived["reimbursement_fee"] = round(reimbursement_summary["expense_total"] + legal_person_advance_fee, 2)
        derived["amazon_support_fee"] = round(worldfirst_fee + vat_total, 2)

    for row in rows:
        if row["site_code"] == "UK":
            row["vat"] = vat.get("UK", 0.0)
            row["profit"] = round(row["income"] - row["ad_fee"] - row["platform_fee"] - row["vat"], 2)
        elif row["site_code"] == "DE":
            row["vat"] = vat.get("DE", 0.0)
            row["profit"] = round(row["income"] - row["ad_fee"] - row["platform_fee"] - row["vat"], 2)

    extras_keys = []
    for column in deliverable_extras(config):
        if column.get("only_if_show_vat") and not show_vat:
            continue
        extras_keys.append(column["key"])

    total = {
        "label": "合计",
        "jan": round(sum(r["jan"] for r in rows), 2),
        "feb": round(sum(r["feb"] for r in rows), 2),
        "mar": round(sum(r["mar"] for r in rows), 2),
        "income": round(sum(r["income"] for r in rows), 2),
        "purchase_cost": purchase_cost,
        "ad_fee": round(sum(r["ad_fee"] for r in rows), 2),
        "platform_fee": round(sum(r["platform_fee"] for r in rows), 2),
        "labor": labor,
        "worldfirst_fee": worldfirst_fee,
        "creditcard_fee": creditcard_fee,
        "vat": vat_total,
    }
    total.update(derived)

    total["profit"] = round(
        total["income"]
        - total["purchase_cost"]
        - total["ad_fee"]
        - total["platform_fee"]
        - total["labor"]
        - sum(money(total.get(key)) for key in extras_keys),
        2,
    )

    if len(rows) == 1:
        row = rows[0]
        for key in ["purchase_cost", "labor", "worldfirst_fee", "creditcard_fee", "profit"]:
            row[key] = total[key]
        for key in extras_keys:
            row[key] = total.get(key)

    title_suffix = "终版含VAT" if show_vat else "终版"
    template_note = "Excel 版式模板：测试数据中的历史网店收入模板（仅沿用版式，不沿用历史经营数字和旧税务口径）"
    source_notes = [
        f"站点收入、广告费、平台费用：生成报表/{config.get('period')}/{period_label}各站点财务汇总表.html",
        template_note,
        f"采购/物流成本：按本季度开票日期的发票价税合计确认，进货+物流 {computed_purchase_cost:,.2f}（{len(invoice_rows)} 张/行发票）",
        f"银行付款核对：本期银行流水中进货+物流付款 {bank_payment_purchase_check:,.2f}（{bank_file_count} 个银行文件，{len(bank_rows)} 笔支出）；仅用于付款核对，不决定季度成本归属",
        f"人工汇总：按应发/应承担口径确认 {computed_labor:,.2f}；银行实付工资+社保+个税 {payroll_summary['actual_paid']:,.2f}，未付/应付款 {payroll_summary['unpaid']:,.2f}",
        "信用卡 Amazon 扣款：生成报表/信用卡亚马逊专项扣款明细.xlsx；AMZProductAd 广告发票付款已排除，避免和广告费重复扣除",
        "万里汇手续费：国内数据/万里汇/*.xlsx 的服务费折人民币",
    ]
    for note in invoice_notes:
        source_notes.append(f"采购/物流发票明细：{note}")
    for category, amount in invoice_totals.items():
        source_notes.append(f"采购/物流发票明细：{category} 发票价税合计 {amount:,.2f}")
    for row in invoice_skipped:
        reason = row.get("reason", "")
        source_notes.append(f"采购/物流发票跳过：{row.get('invoice_no') or row.get('seller') or row.get('invoice_date') or '未识别'}（{reason}）")
    if not invoice_rows:
        source_notes.append("采购/物流发票明细：本期未找到当前季度开票日期的采购/物流发票，本期采购/物流成本按 0.00 确认。")
    if reimbursement_summary is not None:
        source_notes.append(
            f"报销/备用金核对：银行流水报销费用 {reimbursement_summary['bank_reimbursement']:,.2f}，截图/配置报销合计 {reimbursement_summary['configured_reimbursement']:,.2f}，差异 {reimbursement_summary['reimbursement_difference']:,.2f}；已开票未报销 {reimbursement_summary['unpaid_invoice_total']:,.2f}；银行流水备用金 {reimbursement_summary['bank_advance']:,.2f}，截图/配置备用金 {reimbursement_summary['configured_advance']:,.2f}，差异 {reimbursement_summary['advance_difference']:,.2f}"
        )
        if derived.get("reimbursement_fee") is not None:
            source_notes.append(
                f"公司报销费用：已报销付款 {reimbursement_summary['bank_reimbursement']:,.2f} + 已开票未报销 {reimbursement_summary['unpaid_invoice_total']:,.2f}"
                + (f" + 法人垫付店铺租金/信用卡扣款 {creditcard_fee:,.2f}" if (config.get('deliverable') or {}).get('reimbursement_include_creditcard', True) else "")
                + f" = {derived['reimbursement_fee']:,.2f}；备用金 {reimbursement_summary['bank_advance']:,.2f} 只作为往来/备用金核对，不计入当期费用"
            )
        if derived.get("amazon_support_fee") is not None:
            source_notes.append(
                f"亚马逊业务支持费用：万里汇手续费 {worldfirst_fee:,.2f} + VAT {vat_total:,.2f} = {derived['amazon_support_fee']:,.2f}"
                + ("" if (config.get('deliverable') or {}).get('reimbursement_include_creditcard', True) else f"；信用卡扣款 {creditcard_fee:,.2f} 单列")
            )
        if reimbursement_summary["note"]:
            source_notes.append(reimbursement_summary["note"])
        for note in reimbursement_summary["invoice_notes"]:
            source_notes.append(note)
    for detail in payroll_summary["details"]:
        source_notes.append(
            f"人工明细：{detail['name']} 月应计 {detail['monthly_total']:,.2f} × {detail['months']} 个月 = {detail['accrued']:,.2f}"
        )
    payroll_note = (config.get("domestic_rules") or {}).get("payroll_note")
    if payroll_note:
        source_notes.append(str(payroll_note))
    if show_vat:
        for code, detail in vat_details.items():
            currency = detail.get("currency", "")
            month = f"，月份 {detail['month']}" if detail.get("month") else ""
            source_notes.append(
                f"{code} VAT：{detail['source']}，原币 {detail['original_amount']:,.2f} {currency}{month}，折算汇率 {detail['rate']}"
            )
    elif "vat" not in extras_keys:
        source_notes.append("本期交付口径不含 VAT 列（config deliverable/vat_enabled 控制）。")

    # 成本构成组：供季度结账状态页/年度看板按同一交付口径展示
    cost_summary_groups = [
        ["采购/物流", total["purchase_cost"]],
        ["广告", total["ad_fee"]],
        ["平台费", total["platform_fee"]],
        ["人工", total["labor"]],
    ]
    cost_labels = {column["key"]: str(column.get("label") or column["key"]) for column in deliverable_extras(config)}
    for key in extras_keys:
        cost_summary_groups.append([cost_labels.get(key, key), money(total.get(key))])

    # xlsx 行矩阵：与 headers 一一对应，build 脚本直接写入
    xlsx_rows = [[str(v if v is not None else "") for v in row_values_for_headers(config, row, False)] for row in rows]
    xlsx_total_row = [str(v if v is not None else "") for v in row_values_for_headers(config, total, True)]

    data = {
        "period_label": period_label,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "template_path": str(TEMPLATE_PATH.relative_to(ROOT)),
        "headers": headers_for_period(config),
        "show_vat": show_vat,
        "notes": {"line1": defaults["note1"], "line2": defaults["note2"]},
        "rows": rows,
        "total": total,
        "cost_summary_groups": cost_summary_groups,
        "xlsx_rows": xlsx_rows,
        "xlsx_total_row": xlsx_total_row,
        "domestic_totals": domestic_totals,
        "purchase_invoice_totals": invoice_totals,
        "purchase_invoice_rows": invoice_rows,
        "reimbursement_reconciliation": reimbursement_summary,
        "computed_costs": {
            "purchase_cost_from_invoice": computed_purchase_cost,
            "purchase_payment_from_bank_check": bank_payment_purchase_check,
            "purchase_cost_from_bank": bank_payment_purchase_check,
            "labor_from_bank": payroll_summary["actual_paid"],
            "labor_accrued": payroll_summary["accrued_total"],
            "labor_unpaid": payroll_summary["unpaid"],
            "payroll_accrual": payroll_summary,
            "purchase_cost_used": purchase_cost,
            "labor_used": labor,
            "worldfirst_fee": worldfirst_fee,
            "creditcard_fee": creditcard_fee,
            "vat_total": vat_total,
            **derived,
        },
        "source_notes": source_notes,
        "outputs": {
            "xlsx": f"{period_label}网店收入数据_{title_suffix}.xlsx",
            "html": f"{period_label}网店收入数据_{title_suffix}.html",
        },
    }

    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    json_path = REPORT_DIR / f"{period_label}网店收入数据_{title_suffix}.source.json"
    html_path = REPORT_DIR / data["outputs"]["html"]
    json_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    build_html(config, data, html_path)

    print(f"[DONE] {json_path}")
    print(f"[DONE] {html_path}")
    check_parts = [f"进货+物流={purchase_cost:,.2f}", f"人工+工资={labor:,.2f}", f"万里汇={worldfirst_fee:,.2f}", f"信用卡={creditcard_fee:,.2f}"]
    if show_vat:
        check_parts.append(f"VAT={total['vat']:,.2f}")
    for key in extras_keys:
        check_parts.append(f"{key}={money(total.get(key)):,.2f}")
    print("[CHECK] " + " ".join(check_parts))


if __name__ == "__main__":
    main()
