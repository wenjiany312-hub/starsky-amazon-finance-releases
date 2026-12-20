# -*- coding: utf-8 -*-
"""Generate an Amazon-pushed-data reconciliation report.

The Amazon quarterly push package can arrive later than normal Seller Central
exports. This script reads it when present (supporting both legacy
*quarterly_report*.xlsx and 2026Q3+ UUID .csv bundles with SHA-256 dedupe),
reconciles the official summary with official detail files, then compares
the official numbers against the system's self-calculated reports and the
accountant-facing final workbook.

用法（技能包根目录）：
    python 工具脚本/generate_amazon_push_reconciliation.py
    python 工具脚本/generate_amazon_push_reconciliation.py --period 2026Q2
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import html
import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import yaml

from quarter_close import parse_period, report_dir


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
REPORT_DIR = report_dir(ROOT)


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        while chunk := f.read(65536):
            h.update(chunk)
    return h.hexdigest()


def _dedupe_files(files: list[Path]) -> list[Path]:
    seen: set[str] = set()
    unique: list[Path] = []
    for path in sorted(files):
        if path.name.startswith("~$") or not path.is_file():
            continue
        digest = _sha256(path)
        if digest in seen:
            print(f"[INFO] 跳过内容重复推送文件：{path.name}")
            continue
        seen.add(digest)
        unique.append(path)
    return unique


def _csv_kind(path: Path) -> str | None:
    """根据 CSV 表头识别官方推送文件类型（summary / revenue / fees）。"""
    try:
        with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
            row = next(csv.reader(f), None)
    except Exception:
        return None
    if not row:
        return None
    joined = " | ".join(str(c).replace("\n", " ") for c in row)
    if "MCID" in joined and "Market Place" in joined:
        return "summary"
    if "activity" in row and "total_cny" in row:
        return "revenue"
    if "fee_total_in_cny" in row:
        return "fees"
    return None


def has_push_files(path: Path) -> bool:
    if not path.exists():
        return False
    if list(path.glob("*quarterly_report*.xlsx")):
        return True
    return any(_csv_kind(p) == "summary" for p in path.rglob("*.csv"))


def _period_subdir(root: Path, period_key: str | None, *parts: str) -> Path:
    base = root.joinpath(*parts)
    if period_key and (base / period_key).exists():
        return base / period_key
    return base


def configured_push_dir(period_key: str | None = None) -> Path | None:
    env_dir = os.environ.get("AMAZON_PUSH_DIR")
    if env_dir:
        path = Path(env_dir).resolve()
        return path if has_push_files(path) else None
    candidates: list[Path] = []
    for parts in [
        ("站点数据", "亚马逊官方推送"),
        ("国内数据", "亚马逊推送报告"),
        ("国内数据", "亚马逊推送"),
        ("站点数据", "亚马逊推送报告"),
        ("站点数据", "亚马逊推送"),
        ("站点数据", "亚马逊邮件税务数据"),
    ]:
        candidates.append(_period_subdir(ROOT, period_key, *parts))
    if period_key:
        m = re.match(r"(\d{4})Q([1-4])", period_key, re.I)
        if m:
            candidates.append(ROOT / "年度数据" / period_key / f"Q{m.group(2)}官方推送")
    for path in candidates:
        if has_push_files(path):
            return path
    return None


PUSH_DIR = configured_push_dir()

MARKETPLACE_SITE = {
    "amazon.com": ("US", "美国站"),
    "amazon.co.uk": ("UK", "英国站"),
    "amazon.de": ("DE", "德国站"),
    "amazon.ca": ("CA", "加拿大站"),
    "amazon.com.mx": ("MX", "墨西哥站"),
    "amazon.com.br": ("BR", "巴西站"),
    "amazon.com.au": ("AU", "澳洲站"),
    "amazon.co.jp": ("JP", "日本站"),
    "amazon.fr": ("FR", "法国站"),
    "amazon.it": ("IT", "意大利站"),
    "amazon.es": ("ES", "西班牙站"),
    "amazon.nl": ("NL", "荷兰站"),
    "amazon.se": ("SE", "瑞典站"),
    "amazon.pl": ("PL", "波兰站"),
    "amazon.com.be": ("BE", "比利时站"),
    "amazon.com.tr": ("TR", "土耳其站"),
    "amazon.sg": ("SG", "新加坡站"),
    "amazon.ae": ("AE", "阿联酋站"),
    "amazon.sa": ("SA", "沙特站"),
    "amazon.in": ("IN", "印度站"),
}


def load_period_label(period_key: str | None = None) -> str:
    if period_key:
        parsed = parse_period({"period": period_key})
        if parsed:
            return f"{parsed[0]}年Q{parsed[1]}"
    cfg = ROOT / "config.yaml"
    if cfg.exists():
        with cfg.open("r", encoding="utf-8") as f:
            return yaml.safe_load(f).get("period_label", "2026年Q1")
    return "2026年Q1"


def money(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    text = str(value)
    text = text.replace(",", "").replace("￥", "").replace("¥", "").strip()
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


def status_for(diff: float, tolerance: float = 1.0) -> str:
    return "PASS" if abs(diff) <= tolerance else "REVIEW"


def find_col(df: pd.DataFrame, *tokens: str) -> str:
    for col in df.columns:
        text = str(col)
        if all(token in text for token in tokens):
            return col
    raise KeyError(f"Missing column containing: {tokens}")


def read_official_summary(push_dir: Path) -> list[dict[str, Any]]:
    xlsx_files = _dedupe_files(list(push_dir.glob("*quarterly_report*.xlsx")))
    csv_files = _dedupe_files([p for p in push_dir.rglob("*.csv") if _csv_kind(p) == "summary"])
    rows: list[dict[str, Any]] = []
    seen_markets: set[tuple[str, str, str]] = set()

    for file in (xlsx_files[:1] if xlsx_files else []) + csv_files:
        df = pd.read_excel(file) if file.suffix.lower() == ".xlsx" else pd.read_csv(file, encoding="utf-8-sig")
        cols = {
            "mcid": find_col(df, "MCID"),
            "marketplace": find_col(df, "Market Place"),
            "quarter": find_col(df, "Quarter"),
            "company": find_col(df, "Company name"),
            "revenue": find_col(df, "Total Revenue"),
            "refund": find_col(df, "Refund Amount"),
            "net_income": find_col(df, "Net Income"),
            "platform_fees": find_col(df, "commission and service fees"),
            "orders": find_col(df, "Number of Transactions"),
        }
        for _, row in df.iterrows():
            mcid = str(row[cols["mcid"]]).strip()
            market = str(row[cols["marketplace"]]).strip()
            quarter = str(row[cols["quarter"]]).replace("\n", " / ").strip()
            key = (mcid, market, quarter)
            if key in seen_markets:
                continue
            seen_markets.add(key)
            site_code, site_name = MARKETPLACE_SITE.get(market, ("", "未映射站点"))
            rows.append({
                "mcid": mcid,
                "marketplace": market,
                "site_code": site_code,
                "site_name": site_name,
                "quarter": quarter,
                "company": str(row[cols["company"]]).strip(),
                "official_total_revenue": money(row[cols["revenue"]]),
                "official_refund": money(row[cols["refund"]]),
                "official_net_income": money(row[cols["net_income"]]),
                "official_platform_fees": money(row[cols["platform_fees"]]),
                "official_orders": int(money(row[cols["orders"]])),
                "source_file": str(file.relative_to(ROOT)),
            })
    return rows


def read_official_revenue_details(push_dir: Path) -> tuple[list[dict[str, Any]], dict[str, dict[str, Any]]]:
    rows: list[dict[str, Any]] = []
    by_market: dict[str, dict[str, Any]] = {}
    files = _dedupe_files(list(push_dir.rglob("revenue_*.xlsx")) + [p for p in push_dir.rglob("*.csv") if _csv_kind(p) == "revenue"])
    for file in files:
        df = pd.read_excel(file) if file.suffix.lower() == ".xlsx" else pd.read_csv(file, encoding="utf-8-sig")
        if df.empty:
            continue
        for (market, activity), group in df.groupby(["marketplace_name", "activity"], dropna=False):
            amount_original = money(group["total_in_original_currency"].sum())
            amount_cny = money(group["total_cny"].sum())
            order_count = int(group["order_id"].nunique())
            row = {
                "marketplace": str(market),
                "activity": str(activity),
                "amount_original": amount_original,
                "amount_cny": amount_cny,
                "order_count": order_count,
                "row_count": int(len(group)),
                "source_file": str(file.relative_to(ROOT)),
            }
            rows.append(row)
            rec = by_market.setdefault(str(market), {"sales_cny": 0.0, "return_cny": 0.0, "net_cny": 0.0, "order_count": 0, "row_count": 0})
            if str(activity).upper() == "SALES":
                rec["sales_cny"] += amount_cny
            elif str(activity).upper() in {"RETURN", "RETURNS", "REFUND"}:
                rec["return_cny"] += amount_cny
            rec["net_cny"] += amount_cny
            rec["order_count"] += order_count
            rec["row_count"] += len(group)
    for rec in by_market.values():
        for key in ("sales_cny", "return_cny", "net_cny"):
            rec[key] = round(float(rec[key]), 2)
    return rows, by_market


def read_official_fee_details(push_dir: Path) -> tuple[list[dict[str, Any]], dict[str, dict[str, Any]]]:
    rows: list[dict[str, Any]] = []
    by_market: dict[str, dict[str, Any]] = {}
    files = _dedupe_files(list(push_dir.rglob("fees_*.xlsx")) + [p for p in push_dir.rglob("*.csv") if _csv_kind(p) == "fees"])
    for file in files:
        df = pd.read_excel(file) if file.suffix.lower() == ".xlsx" else pd.read_csv(file, encoding="utf-8-sig")
        if df.empty:
            continue
        # 费用类型列两种命名：fee_description(推送包A口径) / fee_type(北美统账户推送包B口径)
        desc_col = "fee_description" if "fee_description" in df.columns else "fee_type"
        desc_cn_col = "fee_description_chinese" if "fee_description_chinese" in df.columns else "fee_type_cn"
        for keys, group in df.groupby(["marketplace_name", desc_col, desc_cn_col], dropna=False):
            market, desc, desc_cn = [str(v) for v in keys]
            total_original = money(group["fee_total_in_original_currency"].sum())
            total_cny = money(group["fee_total_in_cny"].sum())
            rows.append({
                "marketplace": market,
                "fee_description": desc,
                "fee_description_chinese": desc_cn,
                "fee_total_original": total_original,
                "fee_total_cny": total_cny,
                "row_count": int(len(group)),
                "source_file": str(file.relative_to(ROOT)),
            })
            rec = by_market.setdefault(market, {"fee_total_cny": 0.0, "ad_fee_cny": 0.0, "non_ad_fee_cny": 0.0, "row_count": 0})
            rec["fee_total_cny"] += total_cny
            if "AD" in desc.upper() or "广告" in desc_cn:
                rec["ad_fee_cny"] += total_cny
            else:
                rec["non_ad_fee_cny"] += total_cny
            rec["row_count"] += len(group)
    for rec in by_market.values():
        for key in ("fee_total_cny", "ad_fee_cny", "non_ad_fee_cny"):
            rec[key] = round(float(rec[key]), 2)
    return rows, by_market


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


def read_site_self_summary(period_label: str, site_name: str) -> dict[str, float] | None:
    path = REPORT_DIR / f"{period_label}{site_name}财务汇总表.html"
    if not path.exists():
        return None
    rows = parse_html_table_rows(path.read_text(encoding="utf-8"))
    data = next((r for r in rows if len(r) >= 13 and r[0] == "1"), None)
    if not data:
        return None
    return {
        "income": money(data[7]),
        "ad_fee": money(data[9]),
        "platform_fee": money(data[10]),
        "fee_total": round(money(data[9]) + money(data[10]), 2),
        "profit": money(data[12]),
        "source_file": str(path.relative_to(ROOT)),
    }


def read_accountant_rows(period_label: str, report_dir_path: Path | None = None) -> dict[str, dict[str, float]]:
    base = report_dir_path or REPORT_DIR
    candidates = sorted(base.glob(f"{period_label}网店收入数据_终版*.source.json"))
    if not candidates:
        return {}
    source = candidates[0]
    data = json.loads(source.read_text(encoding="utf-8"))
    result: dict[str, dict[str, float]] = {}
    for row in data.get("rows", []):
        result[row["site_code"]] = {
            "income": money(row.get("income")),
            "ad_fee": money(row.get("ad_fee")),
            "platform_fee": money(row.get("platform_fee")),
            "fee_total": round(money(row.get("ad_fee")) + money(row.get("platform_fee")), 2),
            "profit": money(row.get("profit")),
            "source_file": row.get("source", ""),
        }
    return result


def build_checks(
    official_rows: list[dict[str, Any]],
    revenue_by_market: dict[str, dict[str, Any]],
    fee_by_market: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    checks = []
    for row in official_rows:
        market = row["marketplace"]
        revenue = revenue_by_market.get(market, {})
        fees = fee_by_market.get(market, {})
        sales_diff = round(row["official_total_revenue"] - money(revenue.get("sales_cny")), 2)
        refund_diff = round(row["official_refund"] - abs(money(revenue.get("return_cny"))), 2)
        net_diff = round(row["official_net_income"] - money(revenue.get("net_cny")), 2)
        fee_diff = round(row["official_platform_fees"] - money(fees.get("fee_total_cny")), 2)
        checks.append({
            "marketplace": market,
            "official_total_revenue": row["official_total_revenue"],
            "detail_sales_cny": money(revenue.get("sales_cny")),
            "sales_diff": sales_diff,
            "official_refund": row["official_refund"],
            "detail_return_abs_cny": abs(money(revenue.get("return_cny"))),
            "refund_diff": refund_diff,
            "official_net_income": row["official_net_income"],
            "detail_net_cny": money(revenue.get("net_cny")),
            "net_diff": net_diff,
            "official_platform_fees": row["official_platform_fees"],
            "detail_fee_total_cny": money(fees.get("fee_total_cny")),
            "fee_diff": fee_diff,
            "status": "PASS" if all(status_for(d, 1.0) == "PASS" for d in (sales_diff, refund_diff, net_diff, fee_diff)) else "REVIEW",
        })
    return checks


def build_comparisons(period_label: str, official_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    accountant = read_accountant_rows(period_label)
    comparisons: list[dict[str, Any]] = []
    for row in official_rows:
        market = row["marketplace"]
        site_code = row["site_code"]
        site_name = row["site_name"]
        self_summary = read_site_self_summary(period_label, site_name) if site_code else None
        acct = accountant.get(site_code, {})
        self_income = money((self_summary or {}).get("income"))
        self_fee = money((self_summary or {}).get("fee_total"))
        acct_income = money(acct.get("income"))
        acct_fee = money(acct.get("fee_total"))

        official_net = row["official_net_income"]
        official_total = row["official_total_revenue"]
        official_fee = row["official_platform_fees"]
        diff_self_income = round(official_net - self_income, 2) if self_summary else None
        diff_acct_income = round(official_total - acct_income, 2) if acct else None
        diff_self_fee = round(official_fee - self_fee, 2) if self_summary else None
        diff_acct_fee = round(official_fee - acct_fee, 2) if acct else None

        notes: list[str] = []
        if not site_code:
            notes.append("该 marketplace 暂未映射到现有站点")
        if self_summary and abs(diff_self_income or 0) > 1:
            notes.append("官方收入净额与系统自算收入存在差异")
        if acct and abs(diff_acct_income or 0) > 1:
            notes.append("官方收入总额与财务外包表收入存在差异")
        if self_summary and abs(diff_self_fee or 0) > 1:
            notes.append("官方佣金服务费与系统自算费用口径差异较大")
        if acct and abs(diff_acct_fee or 0) > 1:
            notes.append("官方佣金服务费与财务外包表广告+平台费差异较大")
        if not notes:
            notes.append("无明显差异")

        comparisons.append({
            "marketplace": market,
            "site_name": site_name,
            "official_total_revenue": official_total,
            "official_refund": row["official_refund"],
            "official_net_income": official_net,
            "official_platform_fees": official_fee,
            "official_orders": row["official_orders"],
            "self_income": self_income if self_summary else None,
            "self_fee_total": self_fee if self_summary else None,
            "diff_official_net_vs_self_income": diff_self_income,
            "diff_official_fee_vs_self_fee": diff_self_fee,
            "accountant_income": acct_income if acct else None,
            "accountant_fee_total": acct_fee if acct else None,
            "diff_official_total_vs_accountant_income": diff_acct_income,
            "diff_official_fee_vs_accountant_fee": diff_acct_fee,
            "status": "PASS" if notes == ["无明显差异"] else "REVIEW",
            "notes": "；".join(notes),
        })
    return comparisons


def render_html(data: dict[str, Any], path: Path) -> None:
    def badge(status: str) -> str:
        cls = "ok" if status == "PASS" else "warn" if status == "REVIEW" else "muted"
        text = "通过" if status == "PASS" else "需复核" if status == "REVIEW" else status
        return f'<span class="badge {cls}">{text}</span>'

    def num(value: Any) -> str:
        if value is None:
            return ""
        return fmt(value)

    def table(headers: list[str], rows: list[dict[str, Any]], keys: list[str], status_key: str | None = None) -> str:
        head = "".join(f"<th>{html.escape(h)}</th>" for h in headers)
        body = ""
        for row in rows:
            tds = ""
            for key in keys:
                val = row.get(key)
                if key == status_key:
                    tds += f"<td>{badge(str(val))}</td>"
                elif isinstance(val, (int, float)):
                    cls = "num neg" if float(val) < 0 else "num"
                    tds += f'<td class="{cls}">{num(val)}</td>'
                else:
                    tds += f"<td>{html.escape(str(val or ''))}</td>"
            body += f"<tr>{tds}</tr>\n"
        return f"<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>"

    if data["status"] == "missing":
        content = f"""
        <section class="panel">
          <h2>尚未收到亚马逊推送数据</h2>
          <p class="muted">默认查找目录：{html.escape(data['push_dir'])}</p>
        </section>
        """
    else:
        summary_rows = data["official_summary"]
        comparison_rows = data["comparisons"]
        detail_checks = data["detail_checks"]
        revenue_rows = data["revenue_breakdown"]
        fee_rows = data["fee_breakdown"]
        content = f"""
        <section class="kpis">
          <div><span>推送 marketplace</span><b>{len(summary_rows)}</b></div>
          <div><span>需复核项</span><b>{sum(1 for r in comparison_rows if r['status'] == 'REVIEW')}</b></div>
          <div><span>官方明细校验</span><b>{sum(1 for r in detail_checks if r['status'] == 'PASS')}/{len(detail_checks)}</b></div>
        </section>
        <section class="panel">
          <h2>官方推送总表</h2>
          {table(
            ['Marketplace','站点','官方收入总额','官方退款','官方收入净额','官方佣金/服务费','订单数'],
            summary_rows,
            ['marketplace','site_name','official_total_revenue','official_refund','official_net_income','official_platform_fees','official_orders'],
          )}
        </section>
        <section class="panel">
          <h2>与系统自算 / 财务外包表核对</h2>
          {table(
            ['Marketplace','站点','官方收入总额','官方收入净额','系统自算收入','净额差异','财务外包表收入','总额差异','官方佣金/服务费','系统费用','费用差异','外包表广告+平台费','费用差异','状态','说明'],
            comparison_rows,
            ['marketplace','site_name','official_total_revenue','official_net_income','self_income','diff_official_net_vs_self_income','accountant_income','diff_official_total_vs_accountant_income','official_platform_fees','self_fee_total','diff_official_fee_vs_self_fee','accountant_fee_total','diff_official_fee_vs_accountant_fee','status','notes'],
            'status',
          )}
        </section>
        <section class="panel">
          <h2>官方总表 vs 官方明细复核</h2>
          {table(
            ['Marketplace','总表收入','明细销售','差异','总表退款','明细退货','差异','总表净额','明细净额','差异','总表佣金服务费','明细费用','差异','状态'],
            detail_checks,
            ['marketplace','official_total_revenue','detail_sales_cny','sales_diff','official_refund','detail_return_abs_cny','refund_diff','official_net_income','detail_net_cny','net_diff','official_platform_fees','detail_fee_total_cny','fee_diff','status'],
            'status',
          )}
        </section>
        <section class="panel">
          <h2>收入明细汇总</h2>
          {table(
            ['Marketplace','Activity','原币金额','人民币金额','订单数','行数','来源'],
            revenue_rows,
            ['marketplace','activity','amount_original','amount_cny','order_count','row_count','source_file'],
          )}
        </section>
        <section class="panel">
          <h2>费用明细汇总</h2>
          {table(
            ['Marketplace','费用类型','中文','原币金额','人民币金额','行数','来源'],
            fee_rows,
            ['marketplace','fee_description','fee_description_chinese','fee_total_original','fee_total_cny','row_count','source_file'],
          )}
        </section>
        """

    css = """
    body{font-family:"Microsoft YaHei",system-ui,sans-serif;background:#f6f7fb;color:#111827;margin:0;padding:32px}
    .wrap{max-width:1500px;margin:0 auto}.hero{margin-bottom:24px}.hero h1{font-size:26px;margin:0 0 8px}.muted{color:#64748b}
    .kpis{display:grid;grid-template-columns:repeat(3,minmax(180px,1fr));gap:14px;margin-bottom:18px}
    .kpis div{background:#fff;border:1px solid #e5e7eb;border-radius:8px;padding:16px}.kpis span{display:block;color:#64748b;font-size:13px}.kpis b{font-size:26px}
    .panel{background:#fff;border:1px solid #dbe3ef;border-radius:8px;padding:18px;margin:16px 0;overflow:auto}
    h2{font-size:17px;margin:0 0 12px;color:#1f2937}table{width:100%;border-collapse:collapse;font-size:12px;min-width:1100px}
    th,td{border-bottom:1px solid #e5e7eb;padding:9px 10px;text-align:left;vertical-align:top}th{background:#f8fafc;color:#475569;font-weight:700;white-space:nowrap}
    .num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}.neg{color:#dc2626}.badge{display:inline-block;border-radius:999px;padding:3px 9px;font-size:12px;font-weight:700}
    .ok{background:#dcfce7;color:#166534}.warn{background:#fef3c7;color:#92400e}.source{font-size:12px;color:#64748b;margin-top:10px}
    """
    html_text = f"""<!doctype html>
<html lang="zh-CN">
<head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{data['period_label']}亚马逊推送数据核对</title><style>{css}</style></head>
<body><div class="wrap">
  <div class="hero">
    <h1>{data['period_label']} 亚马逊推送数据核对</h1>
    <p class="muted">生成时间：{html.escape(data['generated_at'])} · 数据目录：{html.escape(data['push_dir'])}</p>
  </div>
  {content}
</div></body></html>"""
    path.write_text(html_text, encoding="utf-8")


def main() -> None:
    global REPORT_DIR, PUSH_DIR
    parser = argparse.ArgumentParser(description="亚马逊官方推送数据核对")
    parser.add_argument("--period", help="指定季度如 2026Q2；不填则读取 config.yaml")
    args = parser.parse_args()

    period_key = args.period.strip().upper() if args.period else None
    if period_key:
        REPORT_DIR = ROOT / "生成报表" / period_key
        PUSH_DIR = configured_push_dir(period_key)
    else:
        cfg_file = ROOT / "config.yaml"
        cfg_period = None
        if cfg_file.exists():
            cfg_period = (yaml.safe_load(cfg_file.read_text(encoding="utf-8")) or {}).get("period")
        PUSH_DIR = configured_push_dir(str(cfg_period).strip().upper() if cfg_period else None)

    period_label = load_period_label(period_key)
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    basename = f"{period_label}亚马逊推送数据核对"

    if PUSH_DIR is None:
        for path in REPORT_DIR.glob(f"{basename}*"):
            if path.is_file():
                path.unlink()
        print("[SKIP] 本期未找到正式亚马逊推送数据，已跳过推送核对")
        return

    official = read_official_summary(PUSH_DIR)
    revenue_rows, revenue_by_market = read_official_revenue_details(PUSH_DIR)
    fee_rows, fee_by_market = read_official_fee_details(PUSH_DIR)
    data = {
        "period_label": period_label,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "push_dir": str(PUSH_DIR.relative_to(ROOT) if PUSH_DIR.is_relative_to(ROOT) else PUSH_DIR),
        "status": "ready",
        "official_summary": official,
        "detail_checks": build_checks(official, revenue_by_market, fee_by_market),
        "comparisons": build_comparisons(period_label, official),
        "revenue_breakdown": revenue_rows,
        "fee_breakdown": fee_rows,
        "outputs": {"html": f"{basename}.html", "xlsx": f"{basename}.xlsx"},
    }

    json_path = REPORT_DIR / f"{basename}.source.json"
    html_path = REPORT_DIR / data["outputs"]["html"]
    json_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    render_html(data, html_path)
    print(f"[DONE] {json_path}")
    print(f"[DONE] {html_path}")
    print(f"[CHECK] push_status={data['status']} marketplaces={len(data['official_summary'])} review={sum(1 for r in data['comparisons'] if r.get('status') == 'REVIEW')}")


if __name__ == "__main__":
    main()
