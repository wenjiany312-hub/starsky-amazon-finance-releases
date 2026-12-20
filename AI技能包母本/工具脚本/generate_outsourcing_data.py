# -*- coding: utf-8 -*-
"""Generate the accounting-outsourcing data package used by the XLSX builder.

The script intentionally reuses the same Amazon Summary-style rules as the
site report scripts, then writes:
  - 生成报表/2026年Q1财务外包数据汇总表.source.json
  - 生成报表/2026年Q1财务外包数据汇总表.html
"""

import csv
import glob
import html
import json
import os
import re
from collections import defaultdict
from datetime import datetime

import pandas as pd
import yaml
from pathlib import Path

from quarter_close import QUARTER_MONTHS, data_subdir, enabled_sites, parse_period, report_dir


ROOT = os.getcwd()
REPORT_DIR = str(report_dir(Path(ROOT)))
os.makedirs(REPORT_DIR, exist_ok=True)

MONTH_MAP = {
    "Jan": "1", "Feb": "2", "Mar": "3", "Apr": "4", "May": "5", "Jun": "6",
    "Jul": "7", "Aug": "8", "Sep": "9", "Oct": "10", "Nov": "11", "Dec": "12",
}
MONTH_NAMES = {str(i): f"{i}月" for i in range(1, 13)}

SITE_CONFIG = {
    "US": {
        "site": "美国站",
        "folder": "美国",
        "currency": "USD",
        "symbol": "$",
        "decimal": "us",
        "ad_source": "transaction",
        "ad_country_filter": "",
        "ad_encoding": "latin-1",
        "ad_amount_col": 14,
    },
    "UK": {
        "site": "英国站",
        "folder": "英国",
        "currency": "GBP",
        "symbol": "£",
        "decimal": "us",
        "ad_source": "statement",
        "ad_country_filter": "英国",
        "ad_encoding": "gb18030",
        "ad_amount_col": 13,
    },
    "DE": {
        "site": "德国站",
        "folder": "德国",
        "currency": "EUR",
        "symbol": "€",
        "decimal": "eu",
        "ad_source": "statement",
        "ad_country_filter": "德国",
        "ad_encoding": "gb18030",
        "ad_amount_col": 13,
    },
}


def load_config():
    with open(os.path.join(ROOT, "config.yaml"), "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def configured_period(config):
    parsed = parse_period(config)
    if not parsed:
        return 2026, 1, QUARTER_MONTHS[1]
    year, quarter = parsed
    return year, quarter, QUARTER_MONTHS[quarter]


def sf(val, decimal_format="us"):
    try:
        s = str(val).strip().strip('"')
        if decimal_format == "eu":
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
        return float(s)
    except Exception:
        return 0.0


def read_csv_rows(path):
    for enc in ("utf-8-sig", "gb18030", "latin-1"):
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                return list(csv.reader(f)), enc
        except UnicodeDecodeError:
            continue
    with open(path, "r", encoding="utf-8", errors="replace", newline="") as f:
        return list(csv.reader(f)), "utf-8-replace"


def detect_month(dt):
    dt = str(dt).strip('"')
    parts = dt.split()
    mname = parts[1] if len(parts) > 1 and parts[0].isdigit() else parts[0] if parts else ""
    month = MONTH_MAP.get(mname, "")
    if not month:
        match = re.search(r"\b\d{4}[-/](\d{1,2})[-/]\d{1,2}\b", dt)
        if match:
            month = str(int(match.group(1)))
    if not month and len(dt) >= 10 and dt[2] == "." and dt[5] == ".":
        month = str(int(dt[3:5]))
    return month


def parse_ad_statement(site_cfg, year, month_keys):
    ad_dir = str(data_subdir(Path(ROOT), "站点数据", site_cfg["folder"], "广告费账单"))
    monthly = {m: 0.0 for m in month_keys}
    files = 0
    if not os.path.isdir(ad_dir):
        return monthly, files

    for path in sorted(glob.glob(os.path.join(ad_dir, "*.csv"))):
        files += 1
        with open(path, "r", encoding=site_cfg["ad_encoding"], errors="replace", newline="") as f:
            reader = csv.reader(f)
            next(reader, None)
            headers = next(reader, None)
            if not headers:
                continue
            for row in reader:
                if len(row) <= site_cfg["ad_amount_col"]:
                    continue
                country = row[0].strip()
                if site_cfg["ad_country_filter"] and site_cfg["ad_country_filter"] not in country:
                    continue
                date_str = row[9].strip() if len(row) > 9 else ""
                amt_str = row[site_cfg["ad_amount_col"]].strip()
                clean = "".join(c for c in amt_str.replace(",", ".") if c.isdigit() or c in ".-")
                if not clean:
                    continue
                amt = float(clean)
                for m in month_keys:
                    en = next((name for name, num in MONTH_MAP.items() if num == m), "")
                    if (
                        f"{year}年{int(m)}" in date_str
                        or f"{year}-{int(m):02d}" in date_str
                        or f"{en} {year}" in date_str
                    ):
                        monthly[m] += amt
                        break
    return monthly, files


def parse_site_transactions(code, year, month_keys):
    cfg = SITE_CONFIG[code]
    tx_dir = str(data_subdir(Path(ROOT), "站点数据", cfg["folder"], "交易明细表"))
    monthly = {
        m: {"income": 0.0, "expenses": 0.0, "transfers": 0.0, "ad_cost": 0.0, "rows": 0}
        for m in month_keys
    }
    tx_rows = []
    skipped = []
    files = 0

    for path in sorted(glob.glob(os.path.join(tx_dir, "*.csv"))):
        files += 1
        rows, enc = read_csv_rows(path)
        headers = None
        for row_no, row in enumerate(rows, 1):
            if not headers:
                low = [c.strip().lower() for c in row]
                if "date/time" in low or "datum/uhrzeit" in low:
                    headers = low
                continue
            if len(row) < len(headers):
                skipped.append({"file": os.path.basename(path), "row": row_no, "reason": "column_count"})
                continue

            data = dict(zip(headers, [c.strip() for c in row]))
            def gv(en, de):
                return data.get(en, data.get(de, "0"))

            dt = gv("date/time", "datum/uhrzeit")
            month = detect_month(dt)
            if month not in monthly:
                continue

            tx_type = gv("type", "typ")
            desc = gv("description", "beschreibung")
            total = sf(gv("total", "gesamt"), cfg["decimal"])
            ps = sf(gv("product sales", "umsätze"), cfg["decimal"])
            sc = sf(gv("shipping credits", "gutschrift für versandkosten"), cfg["decimal"])
            gw = sf(gv("gift wrap credits", "gutschrift für geschenkverpackung"), cfg["decimal"])
            pr = sf(gv("promotional rebates", "rabatte aus werbeaktionen"), cfg["decimal"])
            s_fee = sf(gv("selling fees", "verkaufsgebühren"), cfg["decimal"])
            f_fee = sf(gv("fba fees", "gebühren zu versand durch amazon"), cfg["decimal"])
            o_fee = sf(gv("other transaction fees", "andere transaktionsgebühren"), cfg["decimal"])
            other = sf(gv("other", "andere"), cfg["decimal"])

            income_part = ps + sc + gw + pr
            expense_part = s_fee + f_fee + o_fee
            transfer_part = 0.0
            md = monthly[month]
            md["rows"] += 1

            if tx_type in ("Transfer", "Übertrag"):
                transfer_part += total
                md["transfers"] += total
            else:
                md["income"] += income_part
                md["expenses"] += expense_part
                if other != 0:
                    if tx_type in ("Order", "Refund", "Liquidations", "Bestellung", "Erstattung"):
                        income_part += other
                        md["income"] += other
                    elif tx_type in (
                        "Service Fee", "FBA Inventory Fee", "Amazon Fees", "FBA Transaction fees",
                        "Servicegebühr", "Versand durch Amazon Lagergebühr", "Amazon-Gebühren",
                    ):
                        expense_part += other
                        md["expenses"] += other
                    elif tx_type in ("Adjustment", "Ausgleich", "Korrektur"):
                        if other > 0:
                            income_part += other
                            md["income"] += other
                        else:
                            expense_part += other
                            md["expenses"] += other
                    elif tx_type in ("Debt", "Verbindlichkeit"):
                        transfer_part += other
                        md["transfers"] += other
                    else:
                        if other > 0:
                            income_part += other
                            md["income"] += other
                        else:
                            expense_part += other
                            md["expenses"] += other

            ad_part = 0.0
            if cfg["ad_source"] == "transaction" and tx_type in ("Service Fee", "Servicegebühr") \
                    and ("Cost of Advertising" in desc or "Werbekosten" in desc):
                ad_part = abs(total)
                md["ad_cost"] += ad_part

            tx_rows.append({
                "site_code": code,
                "site": cfg["site"],
                "month": MONTH_NAMES[month],
                "date": dt,
                "type": tx_type,
                "description": desc,
                "total_original": total,
                "income_component": income_part,
                "expense_component": expense_part,
                "transfer_component": transfer_part,
                "ad_component": ad_part,
                "source_file": os.path.basename(path),
                "encoding": enc,
            })

    if cfg["ad_source"] == "statement":
        ad_monthly, _ = parse_ad_statement(cfg, year, month_keys)
        for m, amt in ad_monthly.items():
            monthly[m]["ad_cost"] = amt

    return monthly, tx_rows, files, skipped


def parse_report_number(value):
    text = html.unescape(str(value))
    text = re.sub(r"<[^>]+>", "", text)
    text = (
        text.replace(",", "")
        .replace("$", "")
        .replace("£", "")
        .replace("€", "")
        .replace("¥", "")
        .replace("￥", "")
        .strip()
    )
    if text in {"", "-"}:
        return 0.0
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    try:
        return float(text)
    except ValueError:
        return 0.0


def read_site_report_monthly(period_label, code, cfg, month_keys):
    path = Path(REPORT_DIR) / f"{period_label}{cfg['site']}财务汇总表.html"
    if not path.exists():
        return None
    text = path.read_text(encoding="utf-8")
    rows = {}
    for month, row_html in re.findall(
        r'<tr>\s*<td style="text-align:left; font-weight:600;">(\d+)月</td>(.*?)</tr>',
        text,
        flags=re.S,
    ):
        if month not in month_keys:
            continue
        cells = re.findall(r"<td[^>]*>(.*?)</td>", row_html, flags=re.S)
        if len(cells) < 10:
            continue
        income = parse_report_number(cells[0])
        expenses_abs = abs(parse_report_number(cells[1]))
        ad = parse_report_number(cells[2])
        platform = parse_report_number(cells[3])
        transfers = parse_report_number(cells[4])
        rate = parse_report_number(cells[5])
        income_rmb = parse_report_number(cells[6])
        ad_rmb = parse_report_number(cells[7])
        platform_rmb = parse_report_number(cells[8])
        transfers_rmb = parse_report_number(cells[9])
        rows[month] = {
            "site_code": code,
            "site": cfg["site"],
            "month": MONTH_NAMES[month],
            "currency": cfg["currency"],
            "rate": rate,
            "income_original": round(income, 2),
            "expenses_original": round(expenses_abs, 2),
            "ad_original": round(ad, 2),
            "platform_fee_original": round(platform, 2),
            "profit_original": round(income - ad - platform, 2),
            "transfers_original": round(transfers, 2),
            "income_rmb": round(income_rmb, 2),
            "ad_rmb": round(ad_rmb, 2),
            "platform_fee_rmb": round(platform_rmb, 2),
            "profit_rmb": round(income_rmb - ad_rmb - platform_rmb, 2),
            "transfers_rmb": round(transfers_rmb, 2),
        }
    if not rows:
        return None
    return rows


def read_site_report_total(period_label, cfg):
    path = Path(REPORT_DIR) / f"{period_label}{cfg['site']}财务汇总表.html"
    if not path.exists():
        return None
    text = path.read_text(encoding="utf-8")
    match = re.search(
        r'<tr class="total-row">\s*<td[^>]*>Q\d合计</td>(.*?)</tr>',
        text,
        flags=re.S,
    )
    if not match:
        return None
    cells = re.findall(r"<td[^>]*>(.*?)</td>", match.group(1), flags=re.S)
    if len(cells) < 10:
        return None
    income_rmb = parse_report_number(cells[6])
    ad_rmb = parse_report_number(cells[7])
    platform_rmb = parse_report_number(cells[8])
    transfers_rmb = parse_report_number(cells[9])
    return {
        "income_original": round(parse_report_number(cells[0]), 2),
        "expenses_original": abs(round(parse_report_number(cells[1]), 2)),
        "ad_original": round(parse_report_number(cells[2]), 2),
        "platform_fee_original": round(parse_report_number(cells[3]), 2),
        "profit_original": round(
            parse_report_number(cells[0]) - parse_report_number(cells[2]) - parse_report_number(cells[3]),
            2,
        ),
        "transfers_original": round(parse_report_number(cells[4]), 2),
        "income_rmb": round(income_rmb, 2),
        "ad_rmb": round(ad_rmb, 2),
        "platform_fee_rmb": round(platform_rmb, 2),
        "profit_rmb": round(income_rmb - ad_rmb - platform_rmb, 2),
        "transfers_rmb": round(transfers_rmb, 2),
    }


def read_bank_dataframe(path):
    """自适应表头：工行 historydetail 表头在第 2 行，建行等旧格式默认第 4 行。"""
    preview = pd.read_excel(path, header=None, nrows=10)
    for idx, row in preview.iterrows():
        values = {str(v).strip() for v in row.tolist() if not pd.isna(v)}
        if {"交易时间", "借/贷"}.issubset(values) and "借方发生额" in values:
            return pd.read_excel(path, header=idx)
    return pd.read_excel(path, header=3)


def clean_cell(row, *keys):
    for k in keys:
        if k in row.index:
            v = row[k]
            if not pd.isna(v):
                s = str(v).strip()
                if s:
                    return s
    return ""


def parse_bank(config, root=None):
    rules = config.get("domestic_rules", {}).get("categories", {})
    base = Path(root) if root else Path(ROOT)
    bank_dir = str(data_subdir(base, "国内数据", "银行流水"))
    files = sorted(glob.glob(os.path.join(bank_dir, "*.xls"))
                   + glob.glob(os.path.join(bank_dir, "*.xlsx")))

    def parse_amount(val):
        if pd.isna(val):
            return 0.0
        s = str(val).replace(",", "").strip()
        if s.startswith("+"):
            return 0.0
        if s.startswith("-"):
            try:
                return float(s.replace("-", ""))
            except Exception:
                return 0.0
        return 0.0

    rows = []
    totals = defaultdict(float)
    for path in files:
        df = read_bank_dataframe(path)
        has_debit_col = "借方发生额" in df.columns
        for _, row in df.iterrows():
            name = clean_cell(row, "对方户名", "对方单位名称")
            if "打印方式" in name:
                continue
            if not name:
                name = clean_cell(row, "摘要") or "（无户名）"
            if has_debit_col:
                # 工行 historydetail：借方发生额带符号，正=支出，负=冲回（轧平）
                raw = row.get("借方发生额")
                try:
                    amount = 0.0 if pd.isna(raw) else float(str(raw).replace(",", ""))
                except (TypeError, ValueError):
                    amount = 0.0
            else:
                amount = parse_amount(row.get("借/贷发生额"))
            if amount == 0:
                continue
            category = "未分类支出"
            for cat, kws in rules.items():
                if any(str(k) in name for k in kws):
                    category = cat
                    break
            date_value = row.get("日期", row.get("交易时间", ""))
            if hasattr(date_value, "strftime"):
                date_str = date_value.strftime("%Y%m%d")
            else:
                date_str = str(date_value).replace(".0", "").replace("-", "")[:8]
            desc = clean_cell(row, "摘要")
            if amount < 0:
                desc = (desc + "，" if desc else "") + "银行冲回/退款（负数，与对应误付行轧平）"
            rows.append({
                "date": date_str,
                "payee": name,
                "category": category,
                "description": desc,
                "amount_rmb": amount,
                "source_file": os.path.basename(path),
            })
            totals[category] += amount
    rows.sort(key=lambda r: r["date"])
    return rows, dict(totals), len(files)


def parse_credit_card():
    path = os.path.join(REPORT_DIR, "信用卡亚马逊专项扣款明细.xlsx")
    if not os.path.exists(path):
        return [], 0.0, 0
    df = pd.read_excel(path)
    rows = []
    total = 0.0
    for _, row in df.iterrows():
        if str(row.get("账单月份", "")) == "本期总计":
            total = float(row.get("入账人民币(总计)", 0) or 0)
            continue
        rows.append({
            "bill_month": row.get("账单月份", ""),
            "transaction_date": row.get("交易日", ""),
            "posting_date": row.get("记账日", ""),
            "description": row.get("扣款摘要", ""),
            "foreign_amount": row.get("外币金额", ""),
            "currency": row.get("清算币种(卡组织)", ""),
            "rate": row.get("结算汇率", ""),
            "amount_rmb": float(row.get("入账人民币(总计)", 0) or 0),
            "card_tail": row.get("扣款卡尾号", ""),
            "raw_line": row.get("原流水记录", ""),
        })
    return rows, total, 1


def parse_worldfirst():
    wf_dir = str(data_subdir(Path(ROOT), "国内数据", "万里汇"))
    files = sorted(glob.glob(os.path.join(wf_dir, "*.xlsx")))
    rows = []
    type_currency_totals = defaultdict(float)
    payee_totals = defaultdict(float)
    fee_rmb = 0.0

    def num(val):
        try:
            return float(str(val).replace(",", "").strip())
        except Exception:
            return 0.0

    for path in files:
        df = pd.read_excel(path).fillna("")
        for _, row in df.iterrows():
            tx_type = str(row.get("动账类型", "")).strip()
            desc = str(row.get("描述", "")).strip()
            currency = str(row.get("币种", "")).strip()
            debit = num(row.get("借记金额", 0))
            credit = num(row.get("贷记金额", 0))
            rate = num(row.get("汇率", 1))
            rmb_amount = num(row.get("转入金额", 0))
            payee = str(row.get("收款人名称", "")).strip()
            amount = credit if credit > 0 else debit
            type_currency_totals[(tx_type, currency)] += amount
            if tx_type == "服务费":
                fee_rmb += amount * rate
            if tx_type in ("转账", "提款", "支付"):
                key = payee or "未知收款人"
                payee_totals[key] += rmb_amount if rmb_amount else debit
            rows.append({
                "date": str(row.get("交易创建时间", "")),
                "type": tx_type,
                "description": desc,
                "currency": currency,
                "debit": debit,
                "credit": credit,
                "rate": rate,
                "amount_rmb": rmb_amount,
                "payee": payee,
                "source_file": os.path.basename(path),
            })
    return rows, type_currency_totals, payee_totals, fee_rmb, len(files)


def build_html(data, out_path):
    def money(v):
        return f"{float(v):,.2f}"

    def table(headers, rows, keys, limit=None):
        use_rows = rows if limit is None else rows[:limit]
        head = "".join(f"<th>{h}</th>" for h in headers)
        body = ""
        for row in use_rows:
            body += "<tr>" + "".join(f"<td>{row.get(k, '')}</td>" for k in keys) + "</tr>"
        note = "" if limit is None or len(rows) <= limit else f"<p class='note'>仅预览前 {limit} 行，完整数据见 Excel。</p>"
        return f"{note}<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>"

    site_summary_rows = []
    for s in data["site_totals"]:
        site_summary_rows.append({
            "site": s["site"],
            "income": money(s["income_rmb"]),
            "ad": money(s["ad_rmb"]),
            "platform": money(s["platform_fee_rmb"]),
            "profit": money(s["profit_rmb"]),
            "transfer": money(s["transfers_rmb"]),
        })

    css = """
    body{font-family:'Segoe UI','Microsoft YaHei',sans-serif;background:#f5f6fa;color:#1e293b;margin:0;padding:36px}
    .wrap{max-width:1180px;margin:0 auto}.hero{margin-bottom:26px}.hero h1{font-size:30px;margin:0 0 8px}
    .hero p,.note{color:#64748b}.card{background:#fff;border:1px solid #dbe3ef;border-radius:16px;padding:22px;margin:18px 0}
    h2{font-size:20px;color:#4f46e5;margin:0 0 14px}table{width:100%;border-collapse:collapse;font-size:13px}
    th{background:#eef2ff;color:#312e81;text-align:left}th,td{padding:9px 10px;border-bottom:1px solid #e5e7eb;vertical-align:top}
    td:nth-child(n+2){white-space:nowrap}.pill{display:inline-block;background:#e0e7ff;color:#3730a3;border-radius:999px;padding:3px 9px;font-size:12px}
    a{color:#4f46e5;text-decoration:none;font-weight:600}details{margin:14px 0}summary{cursor:pointer;font-weight:700;color:#334155}
    """
    html = f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>{data['period_label']}财务外包数据汇总表</title><style>{css}</style></head>
<body><div class="wrap"><div class="hero"><h1>{data['period_label']} 财务外包数据汇总表</h1>
<p>生成时间：{data['generated_at']} · Excel 交付文件：<a href="{data['xlsx_name']}">{data['xlsx_name']}</a></p></div>
<div class="card"><h2>站点经营总览</h2>{table(['站点','收入RMB','广告费RMB','平台费RMB','利润RMB','万里汇转款RMB'], site_summary_rows, ['site','income','ad','platform','profit','transfer'])}</div>
<div class="card"><h2>国内费用总览</h2>{table(['分类','金额RMB'], [{'category':k,'amount':money(v)} for k,v in data['domestic_totals'].items()], ['category','amount'])}</div>
<div class="card"><h2>待财务确认事项</h2>{table(['日期','收款方','金额RMB','摘要'], data['unclassified_bank_rows'], ['date','payee','amount_rmb','description'])}</div>
<div class="card"><details open><summary>站点月度汇总（{len(data['site_monthly'])} 行）</summary>{table(['站点','月份','收入','费用','广告费','平台费','利润','转款','汇率'], data['site_monthly'], ['site','month','income_original','expenses_original','ad_original','platform_fee_original','profit_original','transfers_original','rate'])}</details>
<details><summary>亚马逊交易明细抽取（{len(data['amazon_transactions'])} 行，HTML 预览前 200 行）</summary>{table(['站点','月份','日期','类型','描述','总额','收入项','费用项','转款项','来源'], data['amazon_transactions'], ['site','month','date','type','description','total_original','income_component','expense_component','transfer_component','source_file'], 200)}</details>
<details open><summary>国内银行流水（{len(data['bank_rows'])} 行）</summary>{table(['日期','收款方','分类','摘要','金额RMB','来源'], data['bank_rows'], ['date','payee','category','description','amount_rmb','source_file'])}</details>
<details open><summary>信用卡 Amazon 扣款（{len(data['credit_card_rows'])} 行）</summary>{table(['账单月','交易日','商户','原币金额','币种','汇率','人民币','原流水'], data['credit_card_rows'], ['bill_month','transaction_date','description','foreign_amount','currency','rate','amount_rmb','raw_line'])}</details>
<details><summary>万里汇流水（{len(data['worldfirst_rows'])} 行）</summary>{table(['日期','类型','描述','币种','借记','贷记','汇率','人民币','收款人'], data['worldfirst_rows'], ['date','type','description','currency','debit','credit','rate','amount_rmb','payee'])}</details></div>
</div></body></html>"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)


def main():
    config = load_config()
    period_label = config.get("period_label", "2026年Q1")
    monthly_rates = config.get("rates", {}).get("monthly", {})
    year, _quarter, months = configured_period(config)
    month_keys = [str(m) for m in months]

    site_monthly = []
    site_totals = []
    amazon_transactions = []
    checks = []
    source_files = []

    # 只结算 config 启用的站点（enabled: false 或未列出的不进月度汇总，避免英国/德国零行）；
    # config 未配 sites 时回退全量（与交付表 configured_site_order 的回退口径一致）
    enabled_codes = {str(s.get("code") or "").strip().upper() for s in enabled_sites(config)}
    active_site_config = [
        (code, cfg) for code, cfg in SITE_CONFIG.items() if code in enabled_codes
    ] or list(SITE_CONFIG.items())

    for code, cfg in active_site_config:
        rates = monthly_rates.get(cfg["currency"], {})
        monthly, tx_rows, file_count, skipped = parse_site_transactions(code, year, month_keys)
        amazon_transactions.extend(tx_rows)
        source_files.append({
            "area": "站点数据",
            "item": f"{cfg['site']}交易明细表",
            "files": file_count,
            "path": os.path.join("站点数据", cfg["folder"], "交易明细表"),
        })
        checks.append({
            "check": f"{cfg['site']}交易明细解析",
            "status": "PASS",
            "detail": f"读取 {file_count} 个文件，成功 {sum(m['rows'] for m in monthly.values())} 行，跳过 {len(skipped)} 行",
        })

        report_rows = read_site_report_monthly(period_label, code, cfg, month_keys)
        if report_rows:
            checks.append({
                "check": f"{cfg['site']}外包汇总取数",
                "status": "PASS",
                "detail": f"站点经营总览/月度汇总取自 {period_label}{cfg['site']}财务汇总表.html",
            })

        totals = defaultdict(float)
        for m in month_keys:
            if report_rows and m in report_rows:
                row = report_rows[m]
            else:
                d = monthly[m]
                rate = float(rates.get(f"{year}-{int(m):02d}", 0))
                income = d["income"]
                expenses_abs = abs(d["expenses"])
                ad = d["ad_cost"]
                platform = expenses_abs - ad
                profit = income - ad - platform
                transfers = abs(d["transfers"])
                row = {
                    "site_code": code,
                    "site": cfg["site"],
                    "month": MONTH_NAMES[m],
                    "currency": cfg["currency"],
                    "rate": rate,
                    "income_original": round(income, 2),
                    "expenses_original": round(expenses_abs, 2),
                    "ad_original": round(ad, 2),
                    "platform_fee_original": round(platform, 2),
                    "profit_original": round(profit, 2),
                    "transfers_original": round(transfers, 2),
                    "income_rmb": round(income * rate, 2),
                    "ad_rmb": round(ad * rate, 2),
                    "platform_fee_rmb": round(platform * rate, 2),
                    "profit_rmb": round(profit * rate, 2),
                    "transfers_rmb": round(transfers * rate, 2),
                }
            site_monthly.append(row)
            for k in ("income_rmb", "ad_rmb", "platform_fee_rmb", "profit_rmb", "transfers_rmb"):
                totals[k] += row[k]
            for k in ("income_original", "expenses_original", "ad_original", "platform_fee_original", "profit_original", "transfers_original"):
                totals[k] += row[k]
        total_values = {k: round(v, 2) for k, v in totals.items()}
        report_total = read_site_report_total(period_label, cfg)
        if report_total:
            total_values.update(report_total)
        site_totals.append({
            "site_code": code,
            "site": cfg["site"],
            "currency": cfg["currency"],
            **total_values,
        })

    bank_rows, domestic_totals, bank_files = parse_bank(config)
    cc_rows, cc_total, _ = parse_credit_card()
    wf_rows, wf_type_totals, wf_payee_totals, wf_fee_rmb, wf_files = parse_worldfirst()

    source_files.extend([
        {"area": "国内数据", "item": "银行流水", "files": bank_files, "path": os.path.join("国内数据", "银行流水")},
        {"area": "国内数据", "item": "信用卡账单解析结果", "files": len(cc_rows), "path": os.path.join(os.path.relpath(REPORT_DIR, ROOT), "信用卡亚马逊专项扣款明细.xlsx")},
        {"area": "国内数据", "item": "万里汇流水", "files": wf_files, "path": os.path.join("国内数据", "万里汇")},
    ])
    checks.extend([
        {"check": "银行流水支出合计", "status": "PASS", "detail": f"{len(bank_rows)} 笔支出，合计 RMB {sum(domestic_totals.values()):,.2f}"},
        {"check": "信用卡 Amazon 扣款", "status": "PASS", "detail": f"{len(cc_rows)} 笔，合计 RMB {cc_total:,.2f}"},
        {"check": "万里汇服务费", "status": "PASS", "detail": f"{len(wf_rows)} 行流水，服务费约 RMB {wf_fee_rmb:,.2f}"},
    ])

    unclassified = [r for r in bank_rows if r["category"] == "未分类支出"]
    if unclassified:
        checks.append({
            "check": "银行流水未分类",
            "status": "NEEDS REVIEW",
            "detail": f"{len(unclassified)} 笔未分类，需财务/运营确认后写回 config.yaml",
        })

    xlsx_name = f"{period_label}财务外包数据汇总表.xlsx"
    data = {
        "period_label": period_label,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "xlsx_name": xlsx_name,
        "site_monthly": site_monthly,
        "site_totals": site_totals,
        "amazon_transactions": amazon_transactions,
        "bank_rows": bank_rows,
        "domestic_totals": dict(domestic_totals),
        "unclassified_bank_rows": unclassified,
        "credit_card_rows": cc_rows,
        "credit_card_total": round(cc_total, 2),
        "worldfirst_rows": wf_rows,
        "worldfirst_type_totals": [
            {"type": k[0], "currency": k[1], "amount": round(v, 2)}
            for k, v in sorted(wf_type_totals.items())
        ],
        "worldfirst_payee_totals": [
            {"payee": k, "amount": round(v, 2)}
            for k, v in sorted(wf_payee_totals.items(), key=lambda kv: kv[1], reverse=True)
        ],
        "worldfirst_fee_rmb": round(wf_fee_rmb, 2),
        "source_files": source_files,
        "checks": checks,
    }

    json_path = os.path.join(REPORT_DIR, f"{period_label}财务外包数据汇总表.source.json")
    html_path = os.path.join(REPORT_DIR, f"{period_label}财务外包数据汇总表.html")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    build_html(data, html_path)
    print(f"[DONE] {json_path}")
    print(f"[DONE] {html_path}")


if __name__ == "__main__":
    main()
