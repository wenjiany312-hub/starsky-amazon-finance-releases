# -*- coding: utf-8 -*-
"""
2026年Q1季度税务报送 - 分项费用汇总表
从各报告文件夹中提取每月费用数据，生成按费用项目分列的汇总表。

数据来源:
  1. 交易明细表 → Income / Expenses / Transfers / 广告费
  2. 广告费账单 → 广告费发票金额（PDF对应的statement CSV）
  3. 入库配置服务费报告 → FBA入库配置费
  4. 长期仓储费报告 → 长期仓储附加费
  5. 月度仓储费报告 → 月度仓储费（目录为空时按0处理）
  6. 库存分类账报告 → 库存流转汇总（数量维度）
"""

import sys
import os
import csv
import calendar
import re
from datetime import datetime

if sys.stdout.encoding.lower() != 'utf-8':
    sys.stdout.reconfigure(encoding='utf-8')

# ╔══════════════════════════════════════════════════════════════╗
# ║   站点配置（与 generate_income_table.py 保持一致）         ║
# ╚══════════════════════════════════════════════════════════════╝
MARKETPLACE = os.environ.get("MARKETPLACE", "US")  # 可改这里，或用环境变量 MARKETPLACE 覆盖

MARKETPLACE_CONFIG = {
    "US": {
        "name": "美国站",
        "currency": "USD",
        "symbol": "$",
        "rate_name": "美元/人民币",
        "folder": "美国",
        "decimal_format": "us",
        "ad_cost_source": "statement",
        "ad_country_filter": "",
        "ad_stmt_encoding": "latin-1",
        "ad_stmt_amount_col": 14,
        "ad_stmt_currency_marker": "US$",
        "monthly_rate": {
            "1": 7.0016,
            "2": 6.9462,
            "3": 6.9037
        }
    },
    "UK": {
        "name": "英国站",
        "currency": "GBP",
        "symbol": "£",
        "rate_name": "英镑/人民币",
        "folder": "英国",
        "decimal_format": "us",
        "ad_country_filter": "英国",
        "ad_stmt_encoding": "gb18030",
        "ad_stmt_amount_col": 13,
        "ad_stmt_currency_marker": "",
        "monthly_rate": {
            "1": 8.85,
            "2": 8.82,
            "3": 8.79
        }
    },
    "DE": {
        "name": "德国站",
        "currency": "EUR",
        "symbol": "€",
        "rate_name": "欧元/人民币",
        "folder": "德国",
        "decimal_format": "eu",
        "ad_country_filter": "德国",
        "ad_stmt_encoding": "gb18030",
        "ad_stmt_amount_col": 13,
        "ad_stmt_currency_marker": "",
        "monthly_rate": {
            "1": 8.19,
            "2": 8.2082,
            "3": 7.9831
        }
    },
    "AU": {
        "name": "澳洲站",
        "currency": "AUD",
        "symbol": "A$",
        "rate_name": "澳元/人民币",
        "folder": "澳洲",
        "decimal_format": "us",
        "ad_country_filter": "",
        "ad_stmt_encoding": "latin-1",
        "ad_stmt_amount_col": 14,
        "ad_stmt_currency_marker": "US$",
        "monthly_rate": {
            "1": 4.45,
            "2": 4.42,
            "3": 4.39
        }
    }
}

ROOT_DIR = os.getcwd()  # 必须在技能包根目录下运行
try:
    from pathlib import Path as _InitPath
    from quarter_close import resolve_marketplace_config as _resolve_marketplace_config
    CFG = _resolve_marketplace_config(_InitPath(ROOT_DIR), MARKETPLACE, MARKETPLACE_CONFIG.get(MARKETPLACE))
except Exception:
    CFG = MARKETPLACE_CONFIG[MARKETPLACE]

SITE_NAME = CFG["name"]
CS = CFG["symbol"]
RATE = CFG["monthly_rate"]
DECIMAL_FORMAT = CFG.get("decimal_format", "us")
AD_COUNTRY_FILTER = CFG.get("ad_country_filter", "")
AD_STMT_ENCODING = CFG.get("ad_stmt_encoding", "gb18030")
AD_STMT_COL = CFG.get("ad_stmt_amount_col", 13)
AD_STMT_MARKER = CFG.get("ad_stmt_currency_marker", "")

# ── 期间与月均汇率：优先取 config.yaml（唯一权威来源），取不到再用本文件内置默认 ──
# 与 generate_income_table.py 共用同一份 config，两脚本汇率天然一致，无需人工同步。
PERIOD_LABEL = "2026年Q1"  # config 无 period_label 时的兜底
_config_period = None
try:
    from pathlib import Path as _Path
    import yaml as _yaml
    from quarter_close import config_overrides as _config_overrides
    from quarter_close import data_subdir as _data_subdir
    from quarter_close import report_dir as _report_dir
    _period_label, _monthly_rate = _config_overrides(_Path(ROOT_DIR), CFG["currency"])
    if _period_label:
        PERIOD_LABEL = _period_label
    if _monthly_rate:
        RATE = _monthly_rate
    # 按站点覆盖口径（config.yaml site_settings.<站点代码>，与 income_table 同一配置）
    _cfg_path = _Path(ROOT_DIR) / "config.yaml"
    if _cfg_path.exists():
        _cfg = _yaml.safe_load(_cfg_path.read_text(encoding="utf-8")) or {}
        _config_period = str(_cfg.get("period") or "")
        _site_cfg = (_cfg.get("site_settings") or {}).get(MARKETPLACE) or {}
        if _site_cfg.get("ad_cost_source"):
            CFG["ad_cost_source"] = str(_site_cfg["ad_cost_source"])
except Exception:
    _Path = None
    _data_subdir = None
    _report_dir = None

BASE_DIR = os.path.join(ROOT_DIR, "站点数据", CFG["folder"])
OUTPUT_DIR = str(_report_dir(_Path(ROOT_DIR))) if _report_dir else os.path.join(ROOT_DIR, "生成报表")
os.makedirs(OUTPUT_DIR, exist_ok=True)
OUTPUT_FILE = os.path.join(OUTPUT_DIR, f"{PERIOD_LABEL}{SITE_NAME}分项费用汇总表.html")

MONTH_MAP = {
    "Jan": "1", "Feb": "2", "Mar": "3", "Apr": "4", "May": "5", "Jun": "6",
    "Jul": "7", "Aug": "8", "Sep": "9", "Oct": "10", "Nov": "11", "Dec": "12",
}

def _sorted_month_keys(rate_table):
    return sorted((str(m) for m in rate_table), key=lambda x: int(x))


MONTHS = _sorted_month_keys(RATE)
# 月均汇率必须与 config 期间所属季度一致；导入期只记录，主流程（main）再硬报错。
_quarter_of = lambda m: (int(m) - 1) // 3 + 1  # noqa: E731
RATE_ERROR = ""
if len(MONTHS) != 3 or _quarter_of(MONTHS[0]) != _quarter_of(MONTHS[2]):
    RATE_ERROR = (
        f"[ERROR] 月均汇率覆盖的月份 {MONTHS} 不构成完整季度——"
        "请在 config.yaml 的 rates.monthly 填全本季度三个月的央行中间价。"
    )
elif _config_period:
    _cfg_q = re.match(r"\d{4}Q([1-4])", _config_period, re.I)
    if _cfg_q and _quarter_of(MONTHS[0]) != int(_cfg_q.group(1)):
        RATE_ERROR = (
            f"[ERROR] config 期间为 {_config_period}（Q{_cfg_q.group(1)}），"
            f"但 rates.monthly 提供的是 Q{_quarter_of(MONTHS[0])} 的汇率——请修正 config.yaml。"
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
PERIOD_MONTH_RANGE_TEXT = f"{PERIOD_YEAR}年{FIRST_MONTH}月 - {LAST_MONTH}月"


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


# ========================
# 1. 交易明细表 → Income / Expenses / Transfers / 广告费
# ========================
def parse_transactions():
    """从交易明细表提取 Amazon Summary 口径的月度数据"""
    if _data_subdir:
        tx_dir = str(_data_subdir(_Path(ROOT_DIR), "站点数据", CFG["folder"], "交易明细表"))
    else:
        tx_dir = os.path.join(BASE_DIR, "交易明细表")
    monthly = {m: {"income": 0, "expenses": 0, "transfers": 0, "ad_cost": 0, "debt": 0} for m in MONTHS}

    if not os.path.isdir(tx_dir):
        print(f"  [SKIP] 交易明细表目录不存在: {tx_dir}")
        return monthly

    for fname in os.listdir(tx_dir):
        if not fname.lower().endswith(".csv"):  # 交易明细表目录内只放交易 CSV（US=MonthlyUnifiedTransaction, UK/DE=MonthlyTransaction 等）
            continue

        with open(os.path.join(tx_dir, fname), "r", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            headers = None
            for row in reader:
                if not row:
                    continue

                # 找到表头行
                if 'type' in [c.lower().strip() for c in row] or 'typ' in [c.lower().strip() for c in row]:
                    headers = [c.lower().strip() for c in row]
                    continue
                
                if not headers:
                    continue
                
                # 开始解析数据行
                d = dict(zip(headers, [c.strip() for c in row]))
                def gv(en, de): return d.get(en, d.get(de, "0"))
                
                dt = gv("date/time", "datum/uhrzeit").strip('"')

                if not dt and not gv("description", "beschreibung"):  # skip empty
                    continue

                m = ""
                for m_name, m_num in MONTH_MAP.items():
                    if m_name in dt:
                        m = m_num
                        break
                if not m and len(dt) >= 10 and dt[2] == "." and dt[5] == ".":
                    m = str(int(dt[3:5]))
                if m not in MONTHS:
                    continue
                
                tx_type = gv("type", "typ")
                desc = gv("description", "beschreibung")
                total = sf(gv("total", "gesamt"))
                other = sf(gv("other", "andere"))

                ps = sf(gv("product sales", "umsätze"))
                sc = sf(gv("shipping credits", "gutschrift für versandkosten"))
                gw = sf(gv("gift wrap credits", "gutschrift für geschenkverpackung"))
                pr = sf(gv("promotional rebates", "rabatte aus werbeaktionen"))
                income = ps + sc + gw + pr
                
                f_fee = sf(gv("fba fees", "gebühren zu versand durch amazon"))
                s_fee = sf(gv("selling fees", "verkaufsgebühren"))
                o_fee = sf(gv("other transaction fees", "andere transaktionsgebühren"))
                expenses = f_fee + s_fee + o_fee

                md = monthly[m]

                if tx_type in ("Transfer", "Übertrag"):
                    md["transfers"] += total
                    continue

                md["income"] += income
                md["expenses"] += expenses

                if other != 0:
                    if tx_type in ("Order", "Refund", "Liquidations", "Bestellung", "Erstattung"):
                        md["income"] += other
                    elif tx_type in ("Service Fee", "FBA Inventory Fee", "Amazon Fees", "FBA Transaction fees", "Servicegebühr", "Versand durch Amazon Lagergebühr", "Amazon-Gebühren"):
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

                if tx_type in ("Service Fee", "Servicegebühr") and ("Cost of Advertising" in desc or "Werbekosten" in desc):
                    monthly[m]["ad_cost"] += abs(total)

    return monthly


# ========================
# 2. 广告费账单 CSV
# ========================
def _clean_ad_amount(s):
    """按站点数字格式清洗广告费金额字符串。"""
    s = s.replace("US$", "").replace("￡", "").replace("£", "").replace("€", "").replace("$", "").replace(" ", "").strip()
    if DECIMAL_FORMAT == "eu":
        s = ''.join(c for c in s.replace(',', '.') if c.isdigit() or c in '.-')
    else:
        s = s.replace(",", "")
    return float(s)


def _ad_month(date_str):
    """从广告账单日期列提取月份。latin-1 编码用字节标记，其余用可读匹配。"""
    if AD_STMT_ENCODING == "latin-1":
        for m in MONTHS:
            if f"{PERIOD_YEAR}\xc4\xea{int(m)}\xd4\xc2" in date_str:
                return m
        return ""
    for m in MONTHS:
        month_num = int(m)
        month_abbr = MONTH_ABBR_BY_NUM.get(m, "")
        if (
            f"{PERIOD_YEAR}年{month_num}月" in date_str
            or f"{PERIOD_YEAR}-{month_num:02d}" in date_str
            or (month_abbr and f"{month_abbr} {PERIOD_YEAR}" in date_str)
        ):
            return m
    return ""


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

        date_match = re.search(r"Invoice Date\s+(\d{1,2})-([A-Za-z]{3})-(\d{4})", text)
        amount_match = re.search(r"Total Amount Due\s+([0-9,]+\.\d{2})\s+USD", text)
        promo_match = re.search(r"Total Promotions\s+(-?[0-9,]+\.\d{2})\s+USD", text)
        if not date_match or not amount_match:
            continue

        year = int(date_match.group(3))
        month = MONTH_MAP.get(date_match.group(2), "")
        if year != PERIOD_YEAR or month not in monthly:
            continue
        try:
            amount = float(amount_match.group(1).replace(",", ""))
            monthly[month] += amount
        except ValueError:
            continue
    return monthly


def parse_ad_statement():
    """解析广告费 statement CSV，提取每月广告费发票金额（站点差异由 config 驱动）。
    US: latin-1 / 第14列(USD, 需含US$) / 不按国家过滤；
    UK/DE: gb18030 / 第13列 / 按 ad_country_filter 剥离本站花销。"""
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
        with open(fpath, "r", encoding=AD_STMT_ENCODING, errors="replace") as f:
            reader = csv.reader(f)
            next(reader, None)
            headers = next(reader, None)
            if not headers:
                continue
            for row in reader:
                if len(row) < 15:
                    continue
                if AD_COUNTRY_FILTER and AD_COUNTRY_FILTER not in row[0].strip():
                    continue
                amt_str = row[AD_STMT_COL].strip()
                if AD_STMT_MARKER and AD_STMT_MARKER not in amt_str:
                    continue
                try:
                    amt = _clean_ad_amount(amt_str)
                except Exception:
                    continue
                m = _ad_month(row[9].strip())
                if m:
                    monthly[m] += amt

    return monthly


def platform_fee_amount(expenses, ad_cost):
    if CFG.get("ad_cost_source", "transaction") == "transaction":
        return abs(expenses) - ad_cost
    return abs(expenses)

# ========================
# 3. 入库配置服务费
# ========================
def parse_inbound_fees():
    """解析入库配置服务费报告"""
    if _data_subdir:
        fee_dir = str(_data_subdir(_Path(ROOT_DIR), "站点数据", CFG["folder"], "入库配置服务费报告"))
    else:
        fee_dir = os.path.join(BASE_DIR, "入库配置服务费报告")
    monthly = {m: 0 for m in MONTHS}

    if not os.path.isdir(fee_dir):
        return monthly

    for fname in sorted(os.listdir(fee_dir)):
        if not fname.endswith(".csv"):
            continue
        with open(os.path.join(fee_dir, fname), "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                dt = row.get("交易日期", "")
                fee = sf(row.get("总费用", "0"))
                m = dt[5:7].lstrip("0") if len(dt) > 7 else ""
                if m in monthly:
                    monthly[m] += fee

    return monthly


# ========================
# 4. 长期仓储费
# ========================
def parse_long_term_storage():
    """解析长期仓储费报告"""
    if _data_subdir:
        st_dir = str(_data_subdir(_Path(ROOT_DIR), "站点数据", CFG["folder"], "长期仓储费报告"))
    else:
        st_dir = os.path.join(BASE_DIR, "长期仓储费报告")
    monthly = {m: 0 for m in MONTHS}

    if not os.path.isdir(st_dir):
        return monthly

    for fname in sorted(os.listdir(st_dir)):
        if not fname.endswith(".csv"):
            continue
        with open(os.path.join(st_dir, fname), "r", encoding="utf-8", errors="replace") as f:
            reader = csv.DictReader(f)
            for row in reader:
                dt = row.get("snapshot-date", "")
                amt = sf(row.get("amount-charged", "0"))
                m = dt[5:7].lstrip("0") if len(dt) > 7 else ""
                if m in monthly:
                    monthly[m] += amt

    return monthly


# ========================
# 4.5. 月度仓储费
# ========================
def parse_monthly_storage_fees():
    """解析月度仓储费报告"""
    if _data_subdir:
        st_dir = str(_data_subdir(_Path(ROOT_DIR), "站点数据", CFG["folder"], "月度仓储费报告"))
    else:
        st_dir = os.path.join(BASE_DIR, "月度仓储费报告")
    monthly = {m: 0 for m in MONTHS}


    if not os.path.isdir(st_dir):
        return monthly

    for fname in sorted(os.listdir(st_dir)):
        if not fname.endswith(".csv"):
            continue
        with open(os.path.join(st_dir, fname), "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                # 只有涉及到对应站点的仓储费才计算
                if MARKETPLACE == "DE" and row.get("country_code") not in (None, "", "DE"):
                    continue
                if MARKETPLACE == "UK" and row.get("country_code") not in (None, "", "GB", "UK"):
                    continue

                month_str = row.get("month_of_charge", "")
                
                try:
                    fee = float(row.get("estimated_monthly_storage_fee", "0"))
                except:
                    fee = 0.0
                    
                if "-" in month_str:
                    m = month_str.split("-")[1].lstrip("0")
                    if m in monthly:
                        monthly[m] += fee

    return monthly


# ========================
# 5. 库存分类账 → 汇总库存变动数量
# ========================
def parse_inventory_ledger():
    """从库存分类账提取按月进出库汇总"""
    if _data_subdir:
        inv_dir = str(_data_subdir(_Path(ROOT_DIR), "站点数据", CFG["folder"], "库存分类账报告"))
    else:
        inv_dir = os.path.join(BASE_DIR, "库存分类账报告")
    monthly = {m: {"receipts": 0, "shipments": 0, "returns": 0, "ending": 0} for m in MONTHS}
    # 期末库存按 (月 -> 日期 -> 余额合计) 收集，最后取当月最后一天：
    # 分类账每行是 天×仓库×SKU 的余额快照，逐行累加会把同一批库存重复计几十遍。
    ending_by_date = {}

    if not os.path.isdir(inv_dir):
        return monthly

    for fname in sorted(os.listdir(inv_dir)):
        if not fname.endswith(".csv"):
            continue
        with open(os.path.join(inv_dir, fname), "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                dt = row.get("Date", "")
                # 日期格式: MM/DD/YYYY
                m = dt.split("/")[0].lstrip("0") if "/" in dt else ""
                if m not in monthly:
                    continue
                md = monthly[m]
                md["receipts"] += abs(sf(row.get("Receipts", "0")))
                md["shipments"] += abs(sf(row.get("Customer Shipments", "0")))
                md["returns"] += abs(sf(row.get("Customer Returns", "0")))
                parts = dt.split("/")
                if len(parts) == 3 and all(p.isdigit() for p in parts):
                    by_date = ending_by_date.setdefault(m, {})
                    by_date[dt] = by_date.get(dt, 0) + sf(row.get("Ending Warehouse Balance", "0"))

    for m, by_date in ending_by_date.items():
        last_dt = max(by_date, key=lambda d: tuple(int(x) for x in d.split("/")))
        monthly[m]["ending"] = by_date[last_dt]

    return monthly


# ========================
# 生成 HTML
# ========================
def generate_html(tx_data, ad_stmt, inbound_fees, lt_storage, mo_storage, inventory):
    """生成分项费用汇总表 HTML"""
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    m1, m2, m3 = MONTHS

    # 构建费用汇总数据
    items = []

    # ---- 交易明细表相关 ----
    items.append({
        "category": " 交易明细表",
        "name": "Income (总收入)",
        "data": {m: tx_data[m]["income"] for m in MONTHS},
        "positive": True,
    })
    items.append({
        "category": "",
        "name": "Expenses (总支出)",
        "data": {m: abs(tx_data[m]["expenses"]) for m in MONTHS},
        "positive": False,
    })
    items.append({
        "category": "",
        "name": "　├ 其中: 广告费 (Cost of Advertising)",
        "data": {m: tx_data[m]["ad_cost"] for m in MONTHS},
        "positive": False,
        "sub": True,
    })
    # 交易明细内广告费需从 Expenses 拆出；PDF/statement 广告发票是外部口径，不冲减 Expenses。
    items.append({
        "category": "",
        "name": "　└ 其中: 平台费 (佣金+FBA+仓储+其他)",
        "data": {m: platform_fee_amount(tx_data[m]["expenses"], tx_data[m]["ad_cost"]) for m in MONTHS},
        "positive": False,
        "sub": True,
    })
    items.append({
        "category": "",
        "name": "Transfers (实际转款到万里汇)",
        "data": {m: abs(tx_data[m]["transfers"]) for m in MONTHS},
        "positive": True,
    })
    items.append({
        "category": "",
        "name": "信用卡补头程/扣费 (Credit Card Charges)",
        "data": {m: abs(tx_data[m]["debt"]) for m in MONTHS},
        "positive": False,
    })
    # 净利润 = Income - 平台费 - 广告费
    items.append({
        "category": "",
        "name": "Net Profit (净利润 = Income - 平台费 - 广告费)",
        "data": {m: tx_data[m]["income"] - platform_fee_amount(tx_data[m]["expenses"], tx_data[m]["ad_cost"]) - tx_data[m]["ad_cost"] for m in MONTHS},
        "positive": None,
    })

    # ---- 广告费账单 ----
    items.append({
        "category": " 广告费账单",
        "name": "广告费发票金额 (Statement CSV)",
        "data": ad_stmt,
        "positive": False,
    })

    # Optional categories: Only add them if their data is non-zero
    if sum(inbound_fees.values()) != 0:
        items.append({
            "category": " 入库配置服务费报告",
            "name": "FBA 入库配置服务费",
            "data": inbound_fees,
            "positive": False,
        })
        
    if sum(lt_storage.values()) != 0:
        items.append({
            "category": " 长期仓储费报告",
            "name": "长期仓储附加费",
            "data": lt_storage,
            "positive": False,
        })
        
    if sum(mo_storage.values()) != 0:
        items.append({
            "category": " 月度仓储费报告",
            "name": "月度仓储费 (Estimated Total)",
            "data": mo_storage,
            "positive": False,
        })
    
    q1_receipts = sum(inventory[m]["receipts"] for m in MONTHS)
    q1_shipments = sum(inventory[m]["shipments"] for m in MONTHS)
    q1_returns = sum(inventory[m]["returns"] for m in MONTHS)
    
    if q1_receipts != 0 or q1_shipments != 0 or q1_returns != 0:
        items.append({
            "category": " 库存分类账报告",
            "name": "入库数量 (Receipts)",
            "data": {m: inventory[m]["receipts"] for m in MONTHS},
            "positive": True,
            "unit": "件",
        })
        items.append({
            "category": "",
            "name": "发货数量 (Customer Shipments)",
            "data": {m: inventory[m]["shipments"] for m in MONTHS},
            "positive": True,
            "unit": "件",
        })
        items.append({
            "category": "",
            "name": "退货数量 (Customer Returns)",
            "data": {m: inventory[m]["returns"] for m in MONTHS},
            "positive": False,
            "unit": "件",
        })

    # 生成 HTML
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{PERIOD_LABEL}{SITE_NAME}分项费用汇总表</title>
<style>
    * {{ margin:0; padding:0; box-sizing:border-box; }}
    body {{
        font-family: "Microsoft YaHei", "PingFang SC", -apple-system, sans-serif;
        background: #f5f7fa; color: #333; line-height: 1.6; padding: 30px;
    }}
    .page-title {{ text-align:center; font-size:22px; font-weight:700; color:#1a1a2e; margin-bottom:6px; }}
    .page-sub {{ text-align:center; font-size:13px; color:#888; margin-bottom:24px; }}
    .table-wrap {{
        background:#fff; border:1px solid #d0d5dd; border-radius:8px;
        overflow-x:auto; box-shadow:0 2px 6px rgba(0,0,0,0.06); margin-bottom:24px;
    }}
    .table-wrap h3 {{
        padding:14px 18px; background:#eef2f7; border-bottom:1px solid #d0d5dd;
        font-size:15px; color:#1a1a2e;
    }}
    table {{ width:100%; border-collapse:collapse; font-size:13px; }}
    th {{
        background:#f0f4f8; color:#555; font-weight:600; font-size:12px;
        padding:10px 14px; text-align:center; border:1px solid #d0d5dd;
    }}
    td {{
        padding:9px 14px; border:1px solid #d0d5dd; text-align:right;
        font-family:"Consolas","SF Mono",monospace;
    }}
    td:first-child, td:nth-child(2) {{ text-align:left; font-family:inherit; }}
    .cat-row td {{ background:#f8fafc; font-weight:700; color:#1a1a2e; font-size:13px; }}
    .sub-row td {{ color:#666; font-size:12px; }}
    .total-row td {{ font-weight:700; background:#eef2f7; border-top:2px solid #3b82f6; }}
    .green {{ color:#16a34a; }}
    .red {{ color:#dc2626; }}
    .blue {{ color:#2563eb; }}
    .rmb-col {{ background:#fffbeb; }}
    .footer {{ text-align:center; margin-top:20px; font-size:11px; color:#aaa; }}
</style>
</head>
<body>

<div class="page-title">{PERIOD_LABEL}{SITE_NAME}分项费用汇总表</div>
<div class="page-sub">统计周期: {PERIOD_MONTH_RANGE_TEXT} &nbsp;|&nbsp; 货币: {CFG['currency']} → RMB ({CFG['rate_name']}) &nbsp;|&nbsp; 生成时间: {now_str}</div>

<div class="table-wrap">
<h3> {QUARTER_SHORT} 各项目月度明细 + RMB 换算</h3>
<table>
    <thead>
        <tr>
            <th style="width:120px">报告来源</th>
            <th style="width:280px">费用项目</th>
            <th>{MONTH_NAMES[m1]} ({CS})</th>
            <th class="rmb-col">{MONTH_NAMES[m1]} (¥)</th>
            <th>{MONTH_NAMES[m2]} ({CS})</th>
            <th class="rmb-col">{MONTH_NAMES[m2]} (¥)</th>
            <th>{MONTH_NAMES[m3]} ({CS})</th>
            <th class="rmb-col">{MONTH_NAMES[m3]} (¥)</th>
            <th>{QUARTER_SHORT}合计 ({CS})</th>
            <th class="rmb-col">{QUARTER_SHORT}合计 (¥)</th>
        </tr>
    </thead>
    <tbody>"""

    for item in items:
        is_unit = item.get("unit")
        is_sub = item.get("sub", False)
        is_positive = item.get("positive")
        row_class = "sub-row" if is_sub else ""

        q1_total = sum(item["data"].get(m, 0) for m in MONTHS)
        q1_rmb = sum(item["data"].get(m, 0) * RATE[m] for m in MONTHS) if not is_unit else 0

        # 颜色
        def color_cls(val, positive):
            if positive is None:
                return "green" if val >= 0 else "red"
            return "green" if positive else "red"

        cls = color_cls(q1_total, is_positive)

        html += f'\n        <tr class="{row_class}">'
        html += f'<td>{item["category"]}</td>'
        html += f'<td>{item["name"]}</td>'

        is_rmb_only = item.get("is_rmb_only", False)

        for m in MONTHS:
            v = item["data"].get(m, 0)
            r = RATE[m]
            if is_unit:
                html += f'<td class="{cls}">{v:,.0f}</td>'
                html += f'<td class="rmb-col" style="color:#999">-</td>'
            elif is_rmb_only:
                html += f'<td style="color:#999">-</td>'
                html += f'<td class="rmb-col {cls}">&yen;{v:,.2f}</td>'
            else:
                html += f'<td class="{cls}">{CS}{v:,.2f}</td>'
                html += f'<td class="rmb-col {cls}">&yen;{v*r:,.2f}</td>'

        if is_unit:
            html += f'<td class="blue" style="font-weight:700">{q1_total:,.0f}</td>'
            html += f'<td class="rmb-col" style="color:#999">-</td>'
        elif is_rmb_only:
            html += f'<td style="color:#999">-</td>'
            html += f'<td class="rmb-col blue" style="font-weight:700">&yen;{q1_total:,.2f}</td>'
        else:
            html += f'<td class="blue" style="font-weight:700">{CS}{q1_total:,.2f}</td>'
            html += f'<td class="rmb-col blue" style="font-weight:700">&yen;{q1_rmb:,.2f}</td>'

        html += '</tr>'

    html += f"""
    </tbody>
</table>
</div>

<div class="table-wrap">
<h3> {QUARTER_SHORT} 费用结构速览</h3>
<table>
    <thead>
        <tr>
            <th>指标</th>
            <th>{QUARTER_SHORT} 金额 ({CS})</th>
            <th>{QUARTER_SHORT} 金额 (¥)</th>
            <th>备注</th>
        </tr>
    </thead>
    <tbody>"""

    # 速览汇总数据
    q1_income = sum(tx_data[m]["income"] for m in MONTHS)
    q1_expenses = sum(abs(tx_data[m]["expenses"]) for m in MONTHS)
    q1_ad = sum(tx_data[m]["ad_cost"] for m in MONTHS)
    q1_platform = sum(platform_fee_amount(tx_data[m]["expenses"], tx_data[m]["ad_cost"]) for m in MONTHS)
    q1_transfers = sum(abs(tx_data[m]["transfers"]) for m in MONTHS)
    q1_debt = sum(abs(tx_data[m]["debt"]) for m in MONTHS)
    q1_inbound = sum(inbound_fees[m] for m in MONTHS)
    q1_lt_storage = sum(lt_storage[m] for m in MONTHS)
    q1_mo_storage = sum(mo_storage[m] for m in MONTHS)
    q1_net = q1_income - q1_platform - q1_ad

    # RMB
    def rmb_sum(data_dict):
        return sum(data_dict[m] * RATE[m] for m in MONTHS)

    q1_income_rmb = rmb_sum({m: tx_data[m]["income"] for m in MONTHS})
    q1_expenses_rmb = rmb_sum({m: abs(tx_data[m]["expenses"]) for m in MONTHS})
    q1_ad_rmb = rmb_sum({m: tx_data[m]["ad_cost"] for m in MONTHS})
    q1_platform_rmb = rmb_sum({m: platform_fee_amount(tx_data[m]["expenses"], tx_data[m]["ad_cost"]) for m in MONTHS})
    q1_transfers_rmb = rmb_sum({m: abs(tx_data[m]["transfers"]) for m in MONTHS})
    q1_debt_rmb = rmb_sum({m: abs(tx_data[m]["debt"]) for m in MONTHS})
    q1_inbound_rmb = rmb_sum(inbound_fees)
    q1_lt_storage_rmb = rmb_sum(lt_storage)
    q1_mo_storage_rmb = rmb_sum(mo_storage)
    q1_net_rmb = q1_income_rmb - q1_platform_rmb - q1_ad_rmb

    overview = [
        ("总收入 Income", q1_income, q1_income_rmb, "green", "产品销售+运费+礼品包装+促销净额"),
        ("总支出 Expenses", q1_expenses, q1_expenses_rmb, "red", "佣金+FBA+广告+仓储+其他"),
        ("　├ 广告费", q1_ad, q1_ad_rmb, "red", "Cost of Advertising"),
        ("　└ 平台费", q1_platform, q1_platform_rmb, "red", "佣金+FBA物流+仓储+交易费"),
        ("实际转款 Transfers", q1_transfers, q1_transfers_rmb, "blue", "实际划转至万里汇金额 (不含信用卡扣费)"),
        ("信用卡扣费 Debt", q1_debt, q1_debt_rmb, "red", "信用卡头程扣费等"),
    ]

    # NOTE: 按需动态展示——只有非零值才会显示在速览表中
    if q1_inbound > 0:
        overview.append(("入库配置服务费", q1_inbound, q1_inbound_rmb, "red", "FBA Inbound Placement 额外费用"))
    if q1_lt_storage > 0:
        overview.append(("长期仓储附加费", q1_lt_storage, q1_lt_storage_rmb, "red", "超龄库存附加费"))
    if q1_mo_storage > 0:
        overview.append(("月度仓储费", q1_mo_storage, q1_mo_storage_rmb, "red", "Monthly Storage Fee"))

    overview.append(
        ("最终净利润", q1_net, q1_net_rmb, "green" if q1_net_rmb >= 0 else "red", "Income - Expenses")
    )

    for name, usd, rmb, cls, note in overview:
        usd_str = f"{CS}{usd:,.2f}" if usd != 0.0 else "-"
        html += f"""
        <tr>
            <td style="font-weight:600">{name}</td>
            <td class="{cls}">{usd_str}</td>
            <td class="rmb-col {cls}">&yen;{rmb:,.2f}</td>
            <td style="color:#888; font-size:11px">{note}</td>
        </tr>"""

    html += f"""
    </tbody>
</table>
</div>

<div class="footer">
    <p>数据来源: Amazon Seller Central 各报告 | 汇率来源: CFETS {CFG['rate_name']}中间价 | {now_str}</p>
</div>
</body></html>"""

    return html


def main():
    if RATE_ERROR:
        raise SystemExit(RATE_ERROR)
    print(f"[1/6] 解析交易明细表...")
    tx_data = parse_transactions()
    for m in MONTHS:
        d = tx_data[m]
        print(f"  {MONTH_NAMES[m]}: Income={d['income']:>10,.2f}  Expenses={d['expenses']:>11,.2f}  "
              f"Transfers={d['transfers']:>10,.2f}  Ad={d['ad_cost']:>8,.2f}")

    print(f"[2/6] 解析广告费账单...")
    ad_stmt = parse_ad_statement()
    if sum(ad_stmt.values()) > 0:
        for m in MONTHS:
            tx_data[m]["ad_cost"] = ad_stmt[m]
    for m in MONTHS:
        print(f"  {MONTH_NAMES[m]}: {CS}{ad_stmt[m]:,.2f}")

    inbound = {m: 0 for m in MONTHS}
    lt_storage = {m: 0 for m in MONTHS}
    mo_storage = {m: 0 for m in MONTHS}
    inventory = {m: {"receipts": 0, "shipments": 0, "returns": 0, "ending": 0} for m in MONTHS}

    print(f"[3/6] 解析入库配置服务费...")
    inbound = parse_inbound_fees()
    for m in MONTHS:
        print(f"  {MONTH_NAMES[m]}: {CS}{inbound[m]:,.2f}")

    print(f"[4/6] 解析长期仓储费...")
    lt_storage = parse_long_term_storage()
    for m in MONTHS:
        print(f"  {MONTH_NAMES[m]}: {CS}{lt_storage[m]:,.2f}")

    print(f"[5/6] 解析月度仓储费...")
    mo_storage = parse_monthly_storage_fees()
    for m in MONTHS:
        print(f"  {MONTH_NAMES[m]}: {CS}{mo_storage[m]:,.2f}")

    print(f"[6/6] 解析库存分类账...")
    inventory = parse_inventory_ledger()
    for m in MONTHS:
        d = inventory[m]
        print(f"  {MONTH_NAMES[m]}: 入库={d['receipts']:,.0f}  出库={d['shipments']:,.0f}  "
              f"退货={d['returns']:,.0f}  期末={d['ending']:,.0f}")

    print(f"[7/7] 生成 HTML...")
    html = generate_html(tx_data, ad_stmt, inbound, lt_storage, mo_storage, inventory)
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[DONE] {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
