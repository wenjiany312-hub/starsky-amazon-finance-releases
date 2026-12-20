# -*- coding: utf-8 -*-
"""
2026年Q1季度税务报送 - 多站点财务汇总表（通用版）
严格按照 Amazon Summary Report 分类逻辑提取数据
支持 US / UK / DE 等多站点切换

使用方式：修改下方 MARKETPLACE 变量即可切换站点
"""

import csv
import calendar
import json
import os
import re
import sys
from collections import defaultdict
from datetime import datetime, timedelta

if sys.stdout.encoding.lower() != 'utf-8':
    sys.stdout.reconfigure(encoding='utf-8')

# ╔══════════════════════════════════════════════════════════════╗
# ║   切换站点只需修改这一个变量：US / UK / DE                 ║
# ╚══════════════════════════════════════════════════════════════╝
MARKETPLACE = os.environ.get("MARKETPLACE", "US")  # 可改这里，或用环境变量 MARKETPLACE 覆盖

# ========================
# 多站点配置（货币、汇率、路径）
# ========================
MARKETPLACE_CONFIG = {
    "US": {
        "name": "美国站",
        "currency": "USD",
        "currency_symbol": "$",
        "rate_name": "美元/人民币",
        "folder": "美国",
        "decimal_format": "us",
        "ad_cost_source": "statement",
        "ad_country_filter": "",
        "monthly_rate": {
            "1": 7.0016,
            "2": 6.9462,
            "3": 6.9037
        },
        "daily_rates": {},
    },
    "UK": {
        "name": "英国站",
        "currency": "GBP",
        "currency_symbol": "£",
        "rate_name": "英镑/人民币",
        "folder": "英国",
        "decimal_format": "us",
        "ad_cost_source": "statement",
        "ad_country_filter": "英国",
        "monthly_rate": {
            "1": 8.85,
            "2": 8.82,
            "3": 8.79
        },
        "daily_rates": {},
    },
    "DE": {
        "name": "德国站",
        "currency": "EUR",
        "currency_symbol": "€",
        "rate_name": "欧元/人民币",
        "folder": "德国",
        "decimal_format": "eu",
        "ad_cost_source": "statement",
        "ad_country_filter": "德国",
        "monthly_rate": {
            "1": 8.19,
            "2": 8.2082,
            "3": 7.9831
        },
        "daily_rates": {},
    },
    "AU": {
        "name": "澳洲站",
        "currency": "AUD",
        "currency_symbol": "A$",
        "rate_name": "澳元/人民币",
        "folder": "澳洲",
        "decimal_format": "us",
        "ad_cost_source": "transaction",
        "ad_country_filter": "",
        "monthly_rate": {
            "1": 4.45,
            "2": 4.42,
            "3": 4.39
        },
        "daily_rates": {}
    }
}

# ========================
# 根据 MARKETPLACE 自动加载配置（支持全球预设站点 + config.yaml 自建站点）
# ========================
ROOT_DIR = os.getcwd()  # 必须在技能包根目录下运行
try:
    from pathlib import Path as _InitPath
    from quarter_close import resolve_marketplace_config as _resolve_marketplace_config
    CFG = _resolve_marketplace_config(_InitPath(ROOT_DIR), MARKETPLACE, MARKETPLACE_CONFIG.get(MARKETPLACE))
except Exception:
    CFG = MARKETPLACE_CONFIG[MARKETPLACE]

SITE_NAME = CFG["name"]
CURRENCY = CFG["currency"]
CURRENCY_SYMBOL = CFG["currency_symbol"]
RATE_NAME = CFG["rate_name"]
DECIMAL_FORMAT = CFG.get("decimal_format", "us")
AD_COST_SOURCE = CFG.get("ad_cost_source", "transaction")
AD_COUNTRY_FILTER = CFG.get("ad_country_filter", "")

# ── 期间与月均汇率：优先取 config.yaml（唯一权威来源），取不到再用本文件内置默认 ──
# 这样汇率/期间只在 config.yaml 维护一份，本脚本与 generate_q1_summary.py 不再各存副本。
PERIOD_LABEL = "2026年Q1"           # config 无 period_label 时的兜底
MONTHLY_RATE = CFG["monthly_rate"]  # config 无本季度完整汇率时的兜底
STORE_NAME = ""                     # 店铺名来自 config.yaml 的 store_name（勿在脚本内写死）
try:
    from pathlib import Path as _Path
    import yaml as _yaml
    from quarter_close import config_overrides as _config_overrides
    from quarter_close import current_period_key as _current_period_key
    from quarter_close import data_subdir as _data_subdir
    from quarter_close import report_dir as _report_dir
    _period_label, _monthly_rate = _config_overrides(_Path(ROOT_DIR), CURRENCY)
    if _period_label:
        PERIOD_LABEL = _period_label
    if _monthly_rate:
        MONTHLY_RATE = _monthly_rate
    _cfg_path = _Path(ROOT_DIR) / "config.yaml"
    if _cfg_path.exists():
        _cfg = _yaml.safe_load(_cfg_path.read_text(encoding="utf-8")) or {}
        STORE_NAME = str(_cfg.get("store_name") or STORE_NAME)
        # 按站点覆盖口径（config.yaml site_settings.<站点代码>，如广告费来源）
        _site_cfg = (_cfg.get("site_settings") or {}).get(MARKETPLACE) or {}
        if _site_cfg.get("ad_cost_source"):
            AD_COST_SOURCE = str(_site_cfg["ad_cost_source"])
except Exception:
    _Path = None
    _current_period_key = None
    _data_subdir = None
    _report_dir = None

BASE_DIR = os.path.join(ROOT_DIR, "站点数据", CFG["folder"])
if _data_subdir:
    TRANSACTION_DIR = str(_data_subdir(_Path(ROOT_DIR), "站点数据", CFG["folder"], "交易明细表"))
else:
    TRANSACTION_DIR = os.path.join(BASE_DIR, "交易明细表")
OUTPUT_DIR = str(_report_dir(_Path(ROOT_DIR))) if _report_dir else os.path.join(ROOT_DIR, "生成报表")
os.makedirs(OUTPUT_DIR, exist_ok=True)
OUTPUT_FILE = os.path.join(OUTPUT_DIR, f"{PERIOD_LABEL}{SITE_NAME}财务汇总表.html")

MONTH_MAP = {
    "Jan": "1", "Feb": "2", "Mar": "3",
    "Apr": "4", "May": "5", "Jun": "6",
    "Jul": "7", "Aug": "8", "Sep": "9",
    "Oct": "10", "Nov": "11", "Dec": "12",
}


def _sorted_month_keys(rate_table):
    return sorted((str(m) for m in rate_table), key=lambda x: int(x))


MONTHS = _sorted_month_keys(MONTHLY_RATE)
# 月均汇率必须构成完整季度；导入期只记录，主流程（main）再硬报错。
_quarter_of = lambda m: (int(m) - 1) // 3 + 1  # noqa: E731
MONTHLY_RATE_ERROR = ""
if len(MONTHS) != 3 or _quarter_of(MONTHS[0]) != _quarter_of(MONTHS[2]):
    MONTHLY_RATE_ERROR = (
        f"[ERROR] 月均汇率覆盖的月份 {MONTHS} 不构成完整季度——"
        "请在 config.yaml 的 rates.monthly 填全本季度三个月的央行中间价。"
    )
MONTH_NAMES = {m: f"{int(m)}月" for m in MONTHS}
MONTH_ABBR_BY_NUM = {v: k for k, v in MONTH_MAP.items()}


def _period_year():
    match = re.search(r"(\d{4})", PERIOD_LABEL)
    return int(match.group(1)) if match else 2026


PERIOD_YEAR = _period_year()
FIRST_MONTH = int(MONTHS[0])
LAST_MONTH = int(MONTHS[-1])
QUARTER_SHORT = f"Q{((FIRST_MONTH - 1) // 3) + 1}"
PERIOD_RANGE_TEXT = (
    f"{PERIOD_YEAR}年{FIRST_MONTH}月1日 - "
    f"{PERIOD_YEAR}年{LAST_MONTH}月{calendar.monthrange(PERIOD_YEAR, LAST_MONTH)[1]}日"
)
PERIOD_MONTH_RANGE_TEXT = f"{PERIOD_YEAR}年{FIRST_MONTH}月 - {LAST_MONTH}月"
PERIOD_TOTAL_LABEL = f"{FIRST_MONTH}-{LAST_MONTH}月"


def _load_daily_rates_from_exchange_file():
    """Read current-quarter CFETS daily rates from 国内数据/汇率资料/<period> when present."""
    if not _Path or not _current_period_key:
        return {}
    period_key = _current_period_key(_Path(ROOT_DIR))
    if not period_key:
        return {}
    rate_dir = _Path(ROOT_DIR) / "国内数据" / "汇率资料" / period_key
    if not rate_dir.exists():
        return {}
    tokens_by_currency = {
        "USD": ("美元", "USD"),
        "EUR": ("欧元", "EUR"),
        "GBP": ("英镑", "GBP"),
        "AUD": ("澳元", "澳大利亚元", "AUD"),
        "CAD": ("加元", "加拿大元", "CAD"),
        "JPY": ("100日元", "日元", "JPY"),
    }
    tokens = tokens_by_currency.get(CURRENCY, (CURRENCY,))
    try:
        import pandas as pd
    except Exception:
        return {}
    for path in sorted(list(rate_dir.glob("*.xls")) + list(rate_dir.glob("*.xlsx"))):
        if path.name.startswith("~$"):
            continue
        try:
            excel = pd.ExcelFile(path)
            if not excel.sheet_names:
                continue
            target_sheet = "Sheet0" if "Sheet0" in excel.sheet_names else excel.sheet_names[0]
            df = pd.read_excel(path, sheet_name=target_sheet)
            matched_col = next(
                (col for col in df.columns if any(tok in str(col).strip() for tok in tokens)),
                None,
            )
            if matched_col is None:
                continue
            date_col = next((c for c in df.columns if "日期" in str(c) or "date" in str(c).lower()), df.columns[0])
            df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
            df = df.dropna(subset=[date_col, matched_col])
            rates_out = {}
            for _, row in df.iterrows():
                val = float(row[matched_col])
                if CURRENCY != "JPY" and val > 20:
                    val = val / 100.0
                elif CURRENCY == "JPY" and val > 1:
                    val = val / 100.0
                rates_out[row[date_col].strftime("%Y-%m-%d")] = val
            if rates_out:
                return rates_out
        except Exception:
            continue
    return {}


# 逐日汇率只从 国内数据/汇率资料/<period>/ 加载；缺失不静默回退（防错账）。
# 导入期只记录，主流程（main）再硬报错——保证测试/被 import 时不炸。
DAILY_RATES = _load_daily_rates_from_exchange_file()
DAILY_RATES_ERROR = ""
if not DAILY_RATES:
    _column_hint = {"USD": "美元", "EUR": "欧元", "GBP": "英镑", "AUD": "澳元"}.get(CURRENCY, CURRENCY)
    _period_hint = _current_period_key(_Path(ROOT_DIR)) if (_Path and _current_period_key) else "本期"
    DAILY_RATES_ERROR = (
        f"[ERROR] 未找到 {CURRENCY} 逐日汇率：请把本季度《人民币汇率中间价》Excel "
        f"（Sheet0，含日期列与“{_column_hint}”列）放到 国内数据/汇率资料/{_period_hint}/ 后重试。"
    )


def sf(val):
    try:
        val = str(val).strip('"').strip()
        if DECIMAL_FORMAT == "eu":
            val = val.replace(".", "").replace(",", ".")
        else:
            val = val.replace(",", "")
        return float(val)
    except:
        return 0.0


def _add_ad_pdf_invoices(ad_dir, monthly):
    try:
        import pdfplumber
    except Exception:
        return monthly

    seen_invoice_numbers = set()
    for fname in os.listdir(ad_dir):
        if not fname.lower().endswith(".pdf"):
            continue
        fpath = os.path.join(ad_dir, fname)
        try:
            with pdfplumber.open(fpath) as pdf:
                text = "\n".join(page.extract_text() or "" for page in pdf.pages)
        except Exception:
            continue

        invoice_match = re.search(r"Invoice Number\s+([A-Z0-9]+)", text)
        invoice_number = invoice_match.group(1) if invoice_match else fname
        if invoice_number in seen_invoice_numbers:
            continue
        seen_invoice_numbers.add(invoice_number)

        date_match = re.search(r"Invoice Date\s+(\d{1,2})-([A-Za-z]{3,4})-(\d{4})", text)
        amount_match = re.search(r"Total Amount Due\s+([0-9,]+\.\d{2})\s+USD", text)
        promo_match = re.search(r"Total Promotions\s+(-?[0-9,]+\.\d{2})\s+USD", text)
        if not date_match or not amount_match:
            continue

        year = int(date_match.group(3))
        month = MONTH_MAP.get("Sep" if date_match.group(2) == "Sept" else date_match.group(2), "")
        if year != PERIOD_YEAR or month not in monthly:
            continue

        try:
            amount = float(amount_match.group(1).replace(",", ""))
            monthly[month] += amount
        except ValueError:
            continue
    return monthly


def parse_ad_statement():
    import csv, os
    if _data_subdir:
        ad_dir = str(_data_subdir(_Path(ROOT_DIR), "站点数据", CFG["folder"], "广告费账单"))
    else:
        ad_dir = os.path.join(BASE_DIR, "广告费账单")
    monthly = {m: 0 for m in MONTHS}

    if not os.path.isdir(ad_dir):
        return monthly

    _add_ad_pdf_invoices(ad_dir, monthly)

    for fname in os.listdir(ad_dir):
        if not fname.endswith(".csv"):
            continue
        fpath = os.path.join(ad_dir, fname)
        with open(fpath, "r", encoding="gb18030", errors="replace") as f:
            reader = csv.reader(f)
            next(reader, None)
            headers = next(reader, None)
            if not headers:
                continue
            for row in reader:
                if len(row) < 15:
                    continue
                country = row[0].strip()
                if AD_COUNTRY_FILTER and AD_COUNTRY_FILTER not in country:
                    continue
                
                eur_str = row[13].strip()
                date_str = row[9].strip()
                
                try:
                    clean_str = ''.join(c for c in eur_str.replace(',', '.') if c.isdigit() or c in '.-')
                    amt = float(clean_str)
                except Exception:
                    continue
                
                for m in MONTHS:
                    month_num = int(m)
                    month_abbr = MONTH_ABBR_BY_NUM.get(m, "")
                    if (
                        f"{PERIOD_YEAR}年{month_num}" in date_str
                        or f"{PERIOD_YEAR}-{month_num:02d}" in date_str
                        or f"{month_abbr} {PERIOD_YEAR}" in date_str
                    ):
                        monthly[m] += amt
                        break
    return monthly


def platform_fee_amount(expenses, ad_cost):
    if AD_COST_SOURCE == "transaction":
        return abs(expenses) - ad_cost
    return abs(expenses)


def extract_amazon_summary():
    """
    严格按照 Amazon Summary Report 分类提取月度数据。
    已通过1月截图验证：
      Income=15,191.76   Expenses=-12,495.88   Transfers=-2,141.95
    """
    monthly = {}
    for m in MONTHS:
        monthly[m] = {
            "income": 0,
            "expenses": 0,
            "transfers": 0,
            "ad_cost": 0,
            "debt": 0,
        }

    for fname in sorted(os.listdir(TRANSACTION_DIR)):
        if not fname.endswith(".csv"):
            continue
        fpath = os.path.join(TRANSACTION_DIR, fname)
        with open(fpath, "r", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            headers = None
            for i, row in enumerate(reader):
                if not headers:
                    if len(row) > 0 and ("date/time" in [c.strip().lower() for c in row] or "datum/uhrzeit" in [c.strip().lower() for c in row]):
                        headers = [c.strip().lower() for c in row]
                    continue
                if len(row) < len(headers):
                    continue
                d = dict(zip(headers, [c.strip() for c in row]))
                def gv(en, de): return d.get(en, d.get(de, "0"))
                dt = gv("date/time", "datum/uhrzeit").strip('"')
                if not dt:
                    continue
                parts = dt.split()
                mname = parts[1] if len(parts) > 1 and parts[0].isdigit() else parts[0]
                if mname == "Sept":
                    mname = "Sep"  # 亚马逊英国站 9 月日期用四字母缩写（如 "1 Sept 2026"）
                m = MONTH_MAP.get(mname, "")
                if not m and len(dt) >= 10 and dt[2] == "." and dt[5] == ".":
                    m = str(int(dt[3:5]))
                if m not in MONTHS:
                    continue

                tx_type = gv("type", "typ")
                desc = gv("description", "beschreibung")
                total = sf(gv("total", "gesamt"))

                ps = sf(gv("product sales", "umsätze"))
                sc = sf(gv("shipping credits", "gutschrift für versandkosten"))
                gw = sf(gv("gift wrap credits", "gutschrift für geschenkverpackung"))
                pr = sf(gv("promotional rebates", "rabatte aus werbeaktionen"))
                s_fee = sf(gv("selling fees", "verkaufsgebühren"))
                f_fee = sf(gv("fba fees", "gebühren zu versand durch amazon"))
                o_fee = sf(gv("other transaction fees", "andere transaktionsgebühren"))
                other = sf(gv("other", "andere"))

                md = monthly[m]

                # ---- Transfer ----
                if tx_type in ("Transfer", "Übertrag"):
                    md["transfers"] += total
                    continue

                # ---- Income 部分 ----
                md["income"] += ps + sc + gw + pr

                # ---- Expenses 部分 ----
                md["expenses"] += s_fee + f_fee + o_fee

                # ---- other 列按 tx_type 分类 ----
                if other != 0:
                    if tx_type in ("Order", "Refund", "Liquidations", "Bestellung", "Erstattung"):
                        md["income"] += other
                    elif tx_type in ("Service Fee", "FBA Inventory Fee",
                                     "Amazon Fees", "FBA Transaction fees",
                                     "Servicegebühr", "Versand durch Amazon Lagergebühr", "Amazon-Gebühren"):
                        md["expenses"] += other
                    elif tx_type in ("Adjustment", "Ausgleich", "Korrektur"):
                        if other > 0:
                            md["income"] += other
                        else:
                            md["expenses"] += other
                    elif tx_type in ("Debt", "Verbindlichkeit"):
                        md["transfers"] += other  # Debt 计入转款（对齐 Amazon Summary 截图验证口径）
                    elif tx_type == "Transfer":
                        md["transfers"] += other
                    else:
                        if other > 0:
                            md["income"] += other
                        else:
                            md["expenses"] += other

                # ---- 广告费：交易明细派生；若广告账单 CSV 有金额，后面再用账单口径覆盖。----
                if tx_type in ("Service Fee", "Servicegebühr") \
                        and ("Cost of Advertising" in desc or "Werbekosten" in desc):
                    md["ad_cost"] += abs(total)

    # ---- 广告费：广告账单派生 + 跨区剥离（ad_cost_source=statement，如英/德站）----
    if AD_COST_SOURCE == "statement":
        ad_costs = parse_ad_statement()
        if sum(ad_costs.values()) > 0:
            for m in MONTHS:
                monthly[m]["ad_cost"] = ad_costs[m]

    return monthly


def generate_html(monthly):
    """生成当前季度财务汇总表（多站点通用）"""
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    cs = CURRENCY_SYMBOL  # 货币符号快捷引用

    # 口径说明文字随 ad_cost_source 联动
    if AD_COST_SOURCE == "statement":
        ad_fee_source_desc = "Amazon 广告发票/结算单(Cost of Advertising)扣款汇总"
        platform_fee_desc = "交易明细 Expenses 中的佣金、FBA、仓储、其他交易费；广告发票是外部扣款，不冲减该项"
    else:
        ad_fee_source_desc = "交易明细 Expenses 中拆出的广告扣款（Amazon Cost of Advertising）"
        platform_fee_desc = "交易明细 Expenses 减去广告费后的佣金、FBA、仓储、其他交易费"

    # 各月换算
    m1, m2, m3 = MONTHS
    jan = monthly[m1]
    feb = monthly[m2]
    mar = monthly[m3]

    # NOTE: 净销售金额 = Amazon Summary 的 Income 值
    jan_sales_rmb = jan["income"] * MONTHLY_RATE[m1]
    feb_sales_rmb = feb["income"] * MONTHLY_RATE[m2]
    mar_sales_rmb = mar["income"] * MONTHLY_RATE[m3]
    total_sales_rmb = jan_sales_rmb + feb_sales_rmb + mar_sales_rmb

    # NOTE: 广告费（从 Expenses 中单独拆出）
    ad_rmb_1 = jan["ad_cost"] * MONTHLY_RATE[m1]
    ad_rmb_2 = feb["ad_cost"] * MONTHLY_RATE[m2]
    ad_rmb_3 = mar["ad_cost"] * MONTHLY_RATE[m3]
    total_ad_rmb = ad_rmb_1 + ad_rmb_2 + ad_rmb_3

    # NOTE: 交易明细内广告费需从 Expenses 拆出；PDF/statement 广告发票是外部口径，不冲减 Expenses。
    pf_1 = platform_fee_amount(jan["expenses"], jan["ad_cost"])
    pf_2 = platform_fee_amount(feb["expenses"], feb["ad_cost"])
    pf_3 = platform_fee_amount(mar["expenses"], mar["ad_cost"])
    pf_rmb_1 = pf_1 * MONTHLY_RATE[m1]
    pf_rmb_2 = pf_2 * MONTHLY_RATE[m2]
    pf_rmb_3 = pf_3 * MONTHLY_RATE[m3]
    total_pf_rmb = pf_rmb_1 + pf_rmb_2 + pf_rmb_3

    # 利润 = 总收入 - 广告费 - 平台费用
    profit_rmb = total_sales_rmb - total_ad_rmb - total_pf_rmb

    # Transfers（万里汇到账金额）
    jan_tf = abs(jan["transfers"])
    feb_tf = abs(feb["transfers"])
    mar_tf = abs(mar["transfers"])
    total_tf = jan_tf + feb_tf + mar_tf
    jan_tf_rmb = jan_tf * MONTHLY_RATE[m1]
    feb_tf_rmb = feb_tf * MONTHLY_RATE[m2]
    mar_tf_rmb = mar_tf * MONTHLY_RATE[m3]
    total_tf_rmb = jan_tf_rmb + feb_tf_rmb + mar_tf_rmb

    # 打印关键数据
    print(f"\n  Amazon Summary Data ({CURRENCY}):")
    for m in MONTHS:
        name = MONTH_NAMES[m]
        d = monthly[m]
        print(f"    {name}: Income={d['income']:>10,.2f}  Expenses={d['expenses']:>11,.2f}  "
              f"Transfers={d['transfers']:>10,.2f}  Ad={d['ad_cost']:>8,.2f}")
    print(f"\n  RMB Conversion ({RATE_NAME}):")
    for m, d in [(m1, jan), (m2, feb), (m3, mar)]:
        print(f"    {MONTH_NAMES[m]} 净销售: {cs}{d['income']:,.2f} x {MONTHLY_RATE[m]} = RMB {d['income'] * MONTHLY_RATE[m]:,.2f}")
    print(f"    {QUARTER_SHORT} 总收入 RMB:    {total_sales_rmb:>12,.2f}")
    print(f"    {QUARTER_SHORT} 广告费 RMB:    {total_ad_rmb:>12,.2f}")
    print(f"    {QUARTER_SHORT} 平台费 RMB:    {total_pf_rmb:>12,.2f}")
    print(f"    {QUARTER_SHORT} 利润 RMB:      {profit_rmb:>12,.2f}")
    print(f"    {QUARTER_SHORT} 万里汇 RMB:    {total_tf_rmb:>12,.2f}")

    # 汇率数据按自然日补齐展示；非公布日沿用前一个公布日，折算月均仍以 config 为准。
    rate_months = {f"{int(m):02d}": [] for m in MONTHS}
    rate_lookup = {
        datetime.strptime(ds, "%Y-%m-%d").date(): rv
        for ds, rv in DAILY_RATES.items()
    }
    known_dates = sorted(rate_lookup)
    for m in MONTHS:
        month_num = int(m)
        mm = f"{month_num:02d}"
        last_day = calendar.monthrange(PERIOD_YEAR, month_num)[1]
        previous_rate = None
        for known in known_dates:
            if known <= datetime(PERIOD_YEAR, month_num, 1).date():
                previous_rate = rate_lookup[known]
            else:
                break
        for day in range(1, last_day + 1):
            d = datetime(PERIOD_YEAR, month_num, day)
            date_key = d.date()
            is_filled = date_key not in rate_lookup
            if is_filled:
                if previous_rate is None:
                    next_known = next((rate_lookup[k] for k in known_dates if k > date_key), MONTHLY_RATE[m])
                    rv = next_known
                else:
                    rv = previous_rate
            else:
                rv = rate_lookup[date_key]
                previous_rate = rv
            wd = d.weekday()
            rate_months[mm].append({
                "date": d.strftime("%Y-%m-%d"), "day": d.strftime("%d"),
                "weekday": ["一","二","三","四","五","六","日"][wd],
                "rate": rv, "is_filled": is_filled,
            })

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{PERIOD_LABEL}{SITE_NAME}财务汇总表</title>
<style>
    * {{ margin:0; padding:0; box-sizing:border-box; }}
    body {{
        font-family: "Microsoft YaHei", "PingFang SC", -apple-system, sans-serif;
        background: #f5f7fa;
        color: #333;
        line-height: 1.6;
        padding: 30px;
    }}
    .page-title {{ text-align:center; font-size:22px; font-weight:700; color:#1a1a2e; margin-bottom:6px; }}
    .page-sub {{ text-align:center; font-size:13px; color:#888; margin-bottom:24px; }}

    .main-table-wrap {{
        background:#fff; border:1px solid #d0d5dd; border-radius:6px;
        overflow-x:auto; box-shadow:0 1px 4px rgba(0,0,0,0.06); margin-bottom:32px;
    }}
    .main-table-wrap h3 {{ padding:12px 16px; background:#eef2f7; border-bottom:1px solid #d0d5dd; font-size:14px; color:#1a1a2e; }}
    .main-table {{ width:100%; border-collapse:collapse; font-size:12.5px; white-space:nowrap; }}
    .main-table thead th {{
        background:#f0f4f8; color:#555; font-weight:600; font-size:11.5px;
        padding:10px 12px; text-align:center; border:1px solid #d0d5dd; line-height:1.4;
    }}
    .main-table thead th.sub {{ background:#f7f9fc; font-weight:500; color:#777; font-size:10.5px; }}
    .main-table tbody td {{
        padding:8px 12px; border:1px solid #d0d5dd; text-align:right;
    }}
    .main-table tbody td:nth-child(1) {{ text-align:center; }}
    .main-table tbody td:nth-child(2), .main-table tbody td:nth-child(3),
    .main-table tbody td:nth-child(4) {{ text-align:left; }}
    .main-table tbody tr:hover {{ background:#fafbfd; }}
    .main-table .total-row td {{ font-weight:700; background:#f0f4f8; border-top:2px solid #3b82f6; }}
    .hint {{ color:#999; font-size:10px; }}
    .num {{ font-family:"Consolas","SF Mono",monospace; }}
    .green {{ color:#16a34a; }} .red {{ color:#dc2626; }} .blue {{ color:#2563eb; }}

    .verify-box {{
        background:#fffbeb; border:1px solid #f59e0b; border-radius:8px;
        padding:16px 20px; margin-bottom:24px;
    }}
    .verify-box h4 {{ color:#92400e; font-size:13px; margin-bottom:8px; }}
    .verify-box table {{ font-size:12px; }}
    .verify-box td {{ padding:3px 12px; }}
    .verify-ok {{ color:#16a34a; font-weight:600; }}

    .rate-section-title {{
        font-size:16px; font-weight:700; color:#1a1a2e; margin:32px 0 8px;
        padding-left:12px; border-left:4px solid #f59e0b;
    }}
    .rate-section-desc {{ font-size:12px; color:#888; margin-bottom:16px; }}
    .rate-grid {{ display:grid; grid-template-columns:repeat(3,1fr); gap:16px; margin-bottom:24px; }}
    @media (max-width:900px) {{ .rate-grid {{ grid-template-columns:1fr; }} }}
    .rate-card {{ background:#fff; border:1px solid #d0d5dd; border-radius:6px; overflow:hidden; box-shadow:0 1px 3px rgba(0,0,0,0.04); }}
    .rate-card h4 {{ padding:8px 14px; background:#fef3c7; border-bottom:1px solid #d0d5dd; font-size:12.5px; color:#92400e; }}
    .rate-tbl {{ width:100%; border-collapse:collapse; font-size:11.5px; }}
    .rate-tbl th {{ background:#fafbfc; padding:6px 10px; font-size:10.5px; color:#666; border-bottom:1px solid #e5e7eb; text-align:center; }}
    .rate-tbl td {{ padding:5px 10px; text-align:center; border-bottom:1px solid #f0f0f0; font-family:"Consolas",monospace; }}
    .rate-tbl tr:hover {{ background:#fef9ee; }}
    .weekend-row {{ color:#9ca3af; font-style:italic; }}
    .weekend-badge {{ display:inline-block; font-size:9px; color:#f59e0b; background:#fef3c7; border-radius:3px; padding:0 4px; margin-left:4px; font-style:normal; }}
    .rate-avg {{ padding:8px 14px; background:#ecfdf5; border-top:2px solid #16a34a; font-size:12px; font-weight:600; text-align:center; color:#16a34a; }}
    .footer {{ text-align:center; margin-top:32px; font-size:11px; color:#aaa; }}
</style>
</head>
<body>

<div class="page-title">{PERIOD_LABEL}{SITE_NAME}财务汇总表</div>
<div class="page-sub">统计周期: {PERIOD_RANGE_TEXT} &nbsp;|&nbsp; 生成时间: {now_str}</div>


<!-- ====== 主表格 ====== -->
<div class="main-table-wrap">
<h3>{PERIOD_LABEL}{SITE_NAME}财务汇总表</h3>
<table class="main-table">
    <thead>
        <tr>
            <th rowspan="2" style="width:40px;">序号</th>
            <th rowspan="2" style="width:90px;">平台</th>
            <th rowspan="2" style="width:80px;">店铺</th>
            <th rowspan="2" style="width:120px;">绑定的执照名称</th>
            <th>{MONTH_NAMES[m1]}（人民币）</th>
            <th>{MONTH_NAMES[m2]}（人民币）</th>
            <th>{MONTH_NAMES[m3]}（人民币）</th>
            <th rowspan="2">{PERIOD_TOTAL_LABEL}总<br>收入</th>
            <th rowspan="2">{PERIOD_TOTAL_LABEL}汇总进货成<br>本<span class="hint">（注意不出来<br>可暂时不填写）</span></th>
            <th rowspan="2">平台广告发票<br>{PERIOD_TOTAL_LABEL}累计<br>（人民币）<span class="hint">（没有<br>可暂时不填写）</span></th>
            <th rowspan="2">后台平台费用支出<br>[佣金物流<br>佣金费用]（人民币）<span class="hint"><br>（没有可暂时不填写）</span></th>
            <th rowspan="2">{PERIOD_TOTAL_LABEL}人工汇<br>总<span class="hint">（需要提供<br>工资表申报）</span></th>
            <th rowspan="2" style="width:100px;">利润</th>
        </tr>
        <tr>
            <th class="sub">净销售金额</th>
            <th class="sub">净销售金额</th>
            <th class="sub">净销售金额</th>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td>1</td>
            <td>亚马逊({SITE_NAME})</td>
            <td>{STORE_NAME}</td>
            <td></td>
            <td class="num">{jan_sales_rmb:,.2f}</td>
            <td class="num">{feb_sales_rmb:,.2f}</td>
            <td class="num">{mar_sales_rmb:,.2f}</td>
            <td class="num blue">{total_sales_rmb:,.2f}</td>
            <td class="hint" style="text-align:center;"></td>
            <td class="num red">{total_ad_rmb:,.2f}</td>
            <td class="num red">{total_pf_rmb:,.2f}</td>
            <td class="hint" style="text-align:center;"></td>
            <td class="num green">{profit_rmb:,.2f}</td>
        </tr>
        <tr><td>2</td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
        <tr><td>3</td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>
        <tr class="total-row">
            <td>0</td><td></td>
            <td colspan="2" style="text-align:center; font-weight:700;">合计</td>
            <td class="num">{jan_sales_rmb:,.2f}</td>
            <td class="num">{feb_sales_rmb:,.2f}</td>
            <td class="num">{mar_sales_rmb:,.2f}</td>
            <td class="num blue">{total_sales_rmb:,.2f}</td>
            <td class="num">0</td>
            <td class="num">{total_ad_rmb:,.2f}</td>
            <td class="num">{total_pf_rmb:,.2f}</td>
            <td class="num">0</td>
            <td class="num green">{profit_rmb:,.2f}</td>
        </tr>
    </tbody>
</table>
</div>

<!-- ====== USD 明细 ====== -->
<div class="main-table-wrap">
<h3>{SITE_NAME} {QUARTER_SHORT} 月度明细（Amazon Summary 口径 · {CURRENCY} 原始值 + RMB 换算）</h3>
<table class="main-table">
    <thead><tr>
        <th>月份</th>
        <th>Income<br>(净销售·{CURRENCY})</th>
        <th>Expenses<br>(总费用·{CURRENCY})</th>
        <th>其中:广告费<br>({CURRENCY})</th>
        <th>平台费=|Expenses|-广告<br>({CURRENCY})</th>
        <th>Transfers 万里汇<br>({CURRENCY})</th>
        <th>月均汇率<br>({RATE_NAME})</th>
        <th>净销售额<br>(RMB)</th>
        <th>广告费<br>(RMB)</th>
        <th>平台费<br>(RMB)</th>
        <th>万里汇到账<br>(RMB)</th>
    </tr></thead>
    <tbody>"""

    for m in MONTHS:
        name = MONTH_NAMES[m]
        d = monthly[m]
        r = MONTHLY_RATE[m]
        pf = platform_fee_amount(d["expenses"], d["ad_cost"])
        tf = abs(d["transfers"])
        html += f"""
        <tr>
            <td style="text-align:left; font-weight:600;">{name}</td>
            <td class="num">{cs}{d['income']:,.2f}</td>
            <td class="num red">-{cs}{abs(d['expenses']):,.2f}</td>
            <td class="num">{cs}{d['ad_cost']:,.2f}</td>
            <td class="num">{cs}{pf:,.2f}</td>
            <td class="num blue">{cs}{tf:,.2f}</td>
            <td class="num">{r:.4f}</td>
            <td class="num">&yen;{d['income']*r:,.2f}</td>
            <td class="num red">&yen;{d['ad_cost']*r:,.2f}</td>
            <td class="num red">&yen;{pf*r:,.2f}</td>
            <td class="num blue">&yen;{tf*r:,.2f}</td>
        </tr>"""

    q1_inc = sum(monthly[m]["income"] for m in MONTHS)
    q1_exp = sum(monthly[m]["expenses"] for m in MONTHS)
    q1_ad = sum(monthly[m]["ad_cost"] for m in MONTHS)
    q1_pf = sum(platform_fee_amount(monthly[m]["expenses"], monthly[m]["ad_cost"]) for m in MONTHS)
    q1_tf = sum(abs(monthly[m]["transfers"]) for m in MONTHS)

    html += f"""
        <tr class="total-row">
            <td style="text-align:left;">{QUARTER_SHORT}合计</td>
            <td class="num">{cs}{q1_inc:,.2f}</td>
            <td class="num red">-{cs}{abs(q1_exp):,.2f}</td>
            <td class="num">{cs}{q1_ad:,.2f}</td>
            <td class="num">{cs}{q1_pf:,.2f}</td>
            <td class="num blue">{cs}{q1_tf:,.2f}</td>
            <td class="num">-</td>
            <td class="num blue">&yen;{total_sales_rmb:,.2f}</td>
            <td class="num red">&yen;{total_ad_rmb:,.2f}</td>
            <td class="num red">&yen;{total_pf_rmb:,.2f}</td>
            <td class="num blue">&yen;{total_tf_rmb:,.2f}</td>
        </tr>
    </tbody>
</table>
</div>

<!-- ====== 汇率中间价 ====== -->
<div class="rate-section-title">人民币汇率中间价（{RATE_NAME} {CURRENCY}/CNY）</div>
<div class="rate-section-desc">数据来源: 中国外汇交易中心(CFETS) &nbsp;|&nbsp; 周末及节假日等非公布日已用前一公布日数据补齐（标注<span class="weekend-badge">补</span>）</div>
<div class="rate-grid">"""

    month_labels = {f"{int(m):02d}": f"{PERIOD_YEAR}年{int(m)}月" for m in MONTHS}
    for mm in sorted(rate_months.keys()):
        rates = rate_months[mm]
        avg = MONTHLY_RATE[str(int(mm))]
        html += f"""
    <div class="rate-card">
        <h4>{month_labels[mm]} {RATE_NAME}中间价</h4>
        <table class="rate-tbl">
            <thead><tr><th>日期</th><th>星期</th><th>中间价</th></tr></thead>
            <tbody>"""
        for r in rates:
            cls = ' class="weekend-row"' if r["is_filled"] else ""
            badge = '<span class="weekend-badge">补</span>' if r["is_filled"] else ""
            html += f"""<tr{cls}><td>{r['date']}</td><td>周{r['weekday']}{badge}</td><td>{r['rate']:.4f}</td></tr>"""
        html += f"""
            </tbody>
        </table>
        <div class="rate-avg">月度平均: {avg:.4f}</div>
    </div>"""

    html += f"""
</div>

<div style="margin:24px 0; padding:16px 20px; background:#f0f7ff; border:1px solid #3b82f6; border-radius:8px;">
    <h4 style="color:#1e40af; font-size:13px; margin-bottom:8px;">字段说明</h4>
    <div style="display:grid; grid-template-columns:1fr 1fr; gap:6px; color:#555; font-size:12px;">
        <div><b>净销售金额</b> = Amazon Summary "Income"（产品销售+运费+退款+促销折扣净额）</div>
        <div><b>平台广告发票</b> = {ad_fee_source_desc}</div>
        <div><b>后台平台费用</b> = {platform_fee_desc}</div>
        <div><b>Transfers/万里汇</b> = 当月实际划转至万里汇(WorldFirst)的金额</div>
        <div><b>利润</b> = 总收入(RMB) - 广告费(RMB) - 平台费用(RMB)</div>
        <div><b>汇率</b> = CFETS 人民币汇率中间价月度平均值</div>
    </div>
</div>

<div class="footer">
    <p>本表数据基于 Amazon Seller Central 交易明细自动汇总生成。</p>
    <p>汇率来源: 中国外汇交易中心(CFETS) | {now_str}</p>
</div>
</body></html>"""

    # 结构化数据：供交付表/年度看板等下游脚本直接读取，避免回解析 HTML
    source_data = {
        "site": MARKETPLACE,
        "site_name": SITE_NAME,
        "store": STORE_NAME,
        "period_label": PERIOD_LABEL,
        "currency": CURRENCY,
        "months": list(MONTHS),
        "monthly": {
            m: {
                "income": monthly[m]["income"],
                "expenses": monthly[m]["expenses"],
                "ad_cost": monthly[m]["ad_cost"],
                "platform_fee": platform_fee_amount(monthly[m]["expenses"], monthly[m]["ad_cost"]),
                "transfers": abs(monthly[m]["transfers"]),
                "rate": MONTHLY_RATE[m],
            }
            for m in MONTHS
        },
        "income_rmb": {"1月": round(jan_sales_rmb, 2), "2月": round(feb_sales_rmb, 2), "3月": round(mar_sales_rmb, 2),
                       "total": round(total_sales_rmb, 2)},
        "ad_fee_rmb": round(total_ad_rmb, 2),
        "platform_fee_rmb": round(total_pf_rmb, 2),
        "transfers_rmb": round(sum(abs(monthly[m]["transfers"]) * MONTHLY_RATE[m] for m in MONTHS), 2),
        "profit_rmb": round(profit_rmb, 2),
        "ad_cost_source": AD_COST_SOURCE,
        "generated_at": now_str,
    }
    return html, source_data


def main():
    if MONTHLY_RATE_ERROR:
        raise SystemExit(MONTHLY_RATE_ERROR)
    if DAILY_RATES_ERROR:
        raise SystemExit(DAILY_RATES_ERROR)
    print("[1/3] Extracting monthly data (Amazon Summary logic)...")
    monthly = extract_amazon_summary()

    print("[2/3] Generating HTML table...")
    html, source_data = generate_html(monthly)

    print("[3/3] Writing output...")
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        f.write(html)
    source_file = os.path.splitext(OUTPUT_FILE)[0] + ".source.json"
    with open(source_file, "w", encoding="utf-8") as f:
        json.dump(source_data, f, ensure_ascii=False, indent=2)
    print(f"[DONE] {OUTPUT_FILE}")
    print(f"[DONE] {source_file}")


if __name__ == "__main__":
    main()
