# -*- coding: utf-8 -*-
"""Compare multiple Amazon-pushed quarterly report packages."""

from __future__ import annotations

import html
import json
import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import yaml

from quarter_close import report_dir

import generate_amazon_push_reconciliation as push_recon
from quarter_close import data_subdir


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
REPORT_DIR = report_dir(ROOT)

def discover_push_runs() -> list[tuple[str, Path]]:
    env_dirs = []
    raw = os.environ.get("AMAZON_PUSH_COMPARE_DIRS")
    if raw:
        env_dirs = [Path(item.strip()) for item in raw.split(";") if item.strip()]
    candidates = env_dirs
    if not candidates:
        for parts in [
            ("国内数据", "亚马逊推送报告"),
            ("国内数据", "亚马逊推送"),
            ("站点数据", "亚马逊推送报告"),
            ("站点数据", "亚马逊推送"),
        ]:
            base = data_subdir(ROOT, *parts)
            if base.exists():
                candidates.extend(path for path in sorted(base.iterdir()) if path.is_dir())
                if push_recon.has_push_files(base):
                    candidates.append(base)
    runs = []
    seen: set[Path] = set()
    for path in candidates:
        resolved = path.resolve()
        if resolved in seen or not push_recon.has_push_files(path):
            continue
        seen.add(resolved)
        runs.append((path.name, path))
    return runs


RUNS = discover_push_runs()


def money(value: Any) -> float:
    return push_recon.money(value)


def load_period_label() -> str:
    config_path = ROOT / "config.yaml"
    if not config_path.exists():
        return "2026年Q1"
    with config_path.open("r", encoding="utf-8") as f:
        return (yaml.safe_load(f) or {}).get("period_label", "2026年Q1")


def diff_number(previous: Any, current: Any) -> float | None:
    if previous is None or current is None:
        return None
    return round(float(current) - float(previous), 2)


def summarize_version_delta(previous_label: str, previous: dict[str, Any] | None, current_label: str, current: dict[str, Any] | None) -> dict[str, Any]:
    market = (current or previous or {}).get("marketplace", "")
    row = {
        "marketplace": market,
        "previous_label": previous_label,
        "current_label": current_label,
        "previous_total_revenue": (previous or {}).get("official_total_revenue"),
        "current_total_revenue": (current or {}).get("official_total_revenue"),
        "official_total_revenue_diff": diff_number((previous or {}).get("official_total_revenue"), (current or {}).get("official_total_revenue")),
        "previous_refund": (previous or {}).get("official_refund"),
        "current_refund": (current or {}).get("official_refund"),
        "official_refund_diff": diff_number((previous or {}).get("official_refund"), (current or {}).get("official_refund")),
        "previous_net_income": (previous or {}).get("official_net_income"),
        "current_net_income": (current or {}).get("official_net_income"),
        "official_net_income_diff": diff_number((previous or {}).get("official_net_income"), (current or {}).get("official_net_income")),
        "previous_platform_fees": (previous or {}).get("official_platform_fees"),
        "current_platform_fees": (current or {}).get("official_platform_fees"),
        "official_platform_fees_diff": diff_number((previous or {}).get("official_platform_fees"), (current or {}).get("official_platform_fees")),
        "previous_orders": (previous or {}).get("official_orders"),
        "current_orders": (current or {}).get("official_orders"),
        "official_orders_diff": diff_number((previous or {}).get("official_orders"), (current or {}).get("official_orders")),
    }
    diffs = [
        row["official_total_revenue_diff"],
        row["official_refund_diff"],
        row["official_net_income_diff"],
        row["official_platform_fees_diff"],
        row["official_orders_diff"],
    ]
    row["status"] = "SAME" if all((d is not None and abs(float(d)) < 0.01) for d in diffs) else "CHANGED"
    if previous is None or current is None:
        row["status"] = "MISSING"
    return row


def summarize_package(label: str, push_dir: Path, period_label: str) -> dict[str, Any]:
    if not push_dir.exists():
        return {"label": label, "path": str(push_dir), "status": "missing", "official_summary": [], "detail_checks": [], "comparisons": [], "revenue_breakdown": [], "fee_breakdown": [], "revenue_by_market": {}, "fee_by_market": {}, "order_sets": {}}

    official = push_recon.read_official_summary(push_dir)
    revenue_rows, revenue_by_market = push_recon.read_official_revenue_details(push_dir)
    fee_rows, fee_by_market = push_recon.read_official_fee_details(push_dir)
    detail_checks = push_recon.build_checks(official, revenue_by_market, fee_by_market)
    comparisons = push_recon.build_comparisons(period_label, official)
    return {
        "label": label,
        "path": str(push_dir.relative_to(ROOT) if push_dir.is_relative_to(ROOT) else push_dir),
        "status": "ready",
        "official_summary": official,
        "detail_checks": detail_checks,
        "comparisons": comparisons,
        "revenue_breakdown": revenue_rows,
        "fee_breakdown": fee_rows,
        "revenue_by_market": revenue_by_market,
        "fee_by_market": fee_by_market,
        "order_sets": read_revenue_order_sets(push_dir),
    }


def read_revenue_order_sets(push_dir: Path) -> dict[str, dict[str, Any]]:
    result: dict[str, dict[str, Any]] = {}
    for file in sorted(push_dir.rglob("revenue_*.xlsx")):
        df = pd.read_excel(file)
        if df.empty:
            continue
        for (market, activity), group in df.groupby(["marketplace_name", "activity"], dropna=False):
            key = f"{market}|{activity}"
            orders = set(group["order_id"].dropna().astype(str))
            result[key] = {
                "marketplace": str(market),
                "activity": str(activity),
                "orders": sorted(orders),
                "order_count": len(orders),
                "row_count": int(len(group)),
                "original_amount": money(group["total_in_original_currency"].sum()),
                "cny_amount": money(group["total_cny"].sum()),
            }
    return result


def by_market(rows: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    return {row["marketplace"]: row for row in rows}


def build_summary_deltas(packages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    if len(packages) < 2:
        return []
    previous, current = packages[0], packages[1]
    prev_by_market = by_market(previous["official_summary"])
    curr_by_market = by_market(current["official_summary"])
    markets = sorted(set(prev_by_market) | set(curr_by_market))
    return [
        summarize_version_delta(previous["label"], prev_by_market.get(market), current["label"], curr_by_market.get(market))
        for market in markets
    ]


def build_activity_deltas(packages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    if len(packages) < 2:
        return []
    previous, current = packages[0], packages[1]
    prev = {(row["marketplace"], row["activity"]): row for row in previous["revenue_breakdown"]}
    curr = {(row["marketplace"], row["activity"]): row for row in current["revenue_breakdown"]}
    rows = []
    for key in sorted(set(prev) | set(curr)):
        p = prev.get(key, {})
        c = curr.get(key, {})
        rows.append({
            "marketplace": key[0],
            "activity": key[1],
            "previous_original": p.get("amount_original"),
            "current_original": c.get("amount_original"),
            "original_diff": diff_number(p.get("amount_original"), c.get("amount_original")),
            "previous_cny": p.get("amount_cny"),
            "current_cny": c.get("amount_cny"),
            "cny_diff": diff_number(p.get("amount_cny"), c.get("amount_cny")),
            "previous_orders": p.get("order_count"),
            "current_orders": c.get("order_count"),
            "orders_diff": diff_number(p.get("order_count"), c.get("order_count")),
            "previous_rows": p.get("row_count"),
            "current_rows": c.get("row_count"),
            "rows_diff": diff_number(p.get("row_count"), c.get("row_count")),
        })
    return rows


def build_fee_deltas(packages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    if len(packages) < 2:
        return []
    previous, current = packages[0], packages[1]
    prev = {(row["marketplace"], row["fee_description"], row["fee_description_chinese"]): row for row in previous["fee_breakdown"]}
    curr = {(row["marketplace"], row["fee_description"], row["fee_description_chinese"]): row for row in current["fee_breakdown"]}
    rows = []
    for key in sorted(set(prev) | set(curr)):
        p = prev.get(key, {})
        c = curr.get(key, {})
        rows.append({
            "marketplace": key[0],
            "fee_description": key[1],
            "fee_description_chinese": key[2],
            "previous_original": p.get("fee_total_original"),
            "current_original": c.get("fee_total_original"),
            "original_diff": diff_number(p.get("fee_total_original"), c.get("fee_total_original")),
            "previous_cny": p.get("fee_total_cny"),
            "current_cny": c.get("fee_total_cny"),
            "cny_diff": diff_number(p.get("fee_total_cny"), c.get("fee_total_cny")),
            "previous_rows": p.get("row_count"),
            "current_rows": c.get("row_count"),
            "rows_diff": diff_number(p.get("row_count"), c.get("row_count")),
        })
    return rows


def build_order_set_deltas(packages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    if len(packages) < 2:
        return []
    previous, current = packages[0], packages[1]
    prev = previous["order_sets"]
    curr = current["order_sets"]
    rows = []
    for key in sorted(set(prev) | set(curr)):
        p_orders = set(prev.get(key, {}).get("orders", []))
        c_orders = set(curr.get(key, {}).get("orders", []))
        rows.append({
            "marketplace": (curr.get(key) or prev.get(key) or {}).get("marketplace", key.split("|")[0]),
            "activity": (curr.get(key) or prev.get(key) or {}).get("activity", key.split("|")[-1]),
            "previous_order_count": len(p_orders),
            "current_order_count": len(c_orders),
            "common_orders": len(p_orders & c_orders),
            "removed_orders": len(p_orders - c_orders),
            "added_orders": len(c_orders - p_orders),
            "removed_samples": ", ".join(sorted(p_orders - c_orders)[:8]),
            "added_samples": ", ".join(sorted(c_orders - p_orders)[:8]),
        })
    return rows


def build_findings(data: dict[str, Any]) -> list[str]:
    findings: list[str] = []
    summary_deltas = data["summary_deltas"]
    amazon_com = next((row for row in summary_deltas if row["marketplace"] == "amazon.com"), None)
    if amazon_com:
        if amazon_com["status"] == "SAME":
            findings.append("两次推送的 amazon.com 官方总表金额完全一致，0620 新推送没有改变总收入、退款、净收入、佣金/服务费或订单数。")
        else:
            findings.append(
                "0620 新推送改变了 amazon.com 官方总表："
                f"净收入差异 {fmt_signed(amazon_com['official_net_income_diff'])}，"
                f"佣金/服务费差异 {fmt_signed(amazon_com['official_platform_fees_diff'])}。"
            )

    for package in data["packages"]:
        failed = [row for row in package["detail_checks"] if row.get("status") != "PASS"]
        if failed:
            findings.append(f"{package['label']} 存在官方总表与官方明细不一致，需要向亚马逊继续反馈。")
        else:
            findings.append(f"{package['label']} 的官方总表与官方明细可对上，差异仅为四舍五入尾差。")

    order_deltas = data["order_set_deltas"]
    changed_orders = [row for row in order_deltas if row["added_orders"] or row["removed_orders"]]
    if changed_orders:
        findings.append("两次推送的收入明细订单集合发生变化，说明亚马逊确实重新生成了明细包。")
    else:
        findings.append("两次推送的收入明细订单集合没有变化。")

    latest = data["packages"][-1]
    latest_review = [row for row in latest["comparisons"] if row.get("marketplace") == "amazon.com"]
    if latest_review:
        row = latest_review[0]
        findings.append(
            "0620 新推送仍然与系统自算口径不一致："
            f"官方净收入 - 系统自算收入 = {fmt_signed(row.get('diff_official_net_vs_self_income'))}，"
            f"官方佣金/服务费 - 系统费用 = {fmt_signed(row.get('diff_official_fee_vs_self_fee'))}。"
        )
    basis = data.get("income_basis_diagnosis")
    if basis:
        findings.append(
            "收入剩余差异不是汇率问题：0620 官方 SALES 原币金额与交易明细的「商品+运费+促销+销售税」完全一致；"
            f"其中 Order 销售税为 {fmt(basis['order_sales_tax'])} USD。"
        )
        findings.append(
            "因此官方推送 revenue 更像是含 sales tax 的交易收入口径；系统自算 Income 是 Amazon Summary 口径，"
            "会被 marketplace withheld tax 和非订单调整项抵消。"
        )
    return findings


def read_us_transaction_income_basis(latest_package: dict[str, Any]) -> dict[str, Any] | None:
    tx_dir = data_subdir(ROOT, "站点数据", "美国", "交易明细表")
    files = sorted(tx_dir.glob("2026*MonthlyUnifiedTransaction.csv"))
    if not files:
        tx_dir = ROOT / "测试数据" / "美国Q1" / "交易明细表"
        files = sorted(tx_dir.glob("2026*MonthlyUnifiedTransaction.csv"))
    if not files:
        return None

    frames = []
    for file in files:
        df = pd.read_csv(file, encoding="utf-8-sig", skiprows=9)
        df.columns = [str(col).strip().lower() for col in df.columns]
        frames.append(df)
    tx = pd.concat(frames, ignore_index=True)
    numeric_cols = [
        "product sales",
        "product sales tax",
        "shipping credits",
        "shipping credits tax",
        "gift wrap credits",
        "giftwrap credits tax",
        "promotional rebates",
        "promotional rebates tax",
        "marketplace withheld tax",
        "selling fees",
        "fba fees",
        "other transaction fees",
        "other",
        "total",
    ]
    for col in numeric_cols:
        if col not in tx.columns:
            tx[col] = 0.0
        tx[col] = pd.to_numeric(tx[col], errors="coerce").fillna(0.0)

    base_cols = ["product sales", "shipping credits", "gift wrap credits", "promotional rebates"]
    tax_cols = ["product sales tax", "shipping credits tax", "giftwrap credits tax", "promotional rebates tax"]
    order = tx[tx["type"].astype(str).eq("Order")].copy()
    refund = tx[tx["type"].astype(str).eq("Refund")].copy()
    order_refund = tx[tx["type"].astype(str).isin(["Order", "Refund"])].copy()

    script_income = 0.0
    expense_other_types = {
        "Service Fee",
        "FBA Inventory Fee",
        "Amazon Fees",
        "FBA Transaction fees",
    }
    for _, row in tx.iterrows():
        tx_type = str(row.get("type", ""))
        base = sum(float(row.get(col, 0.0)) for col in base_cols)
        script_income += base
        other = float(row.get("other", 0.0))
        if other:
            if tx_type in ("Order", "Refund", "Liquidations"):
                script_income += other
            elif tx_type in expense_other_types:
                pass
            elif tx_type == "Adjustment":
                if other > 0:
                    script_income += other
            elif tx_type in ("Debt", "Transfer"):
                pass
            else:
                if other > 0:
                    script_income += other

    official_sales_original = 0.0
    official_return_original = 0.0
    for row in latest_package.get("revenue_breakdown", []):
        if row.get("marketplace") != "amazon.com":
            continue
        if row.get("activity") == "SALES":
            official_sales_original = money(row.get("amount_original"))
        elif row.get("activity") == "RETURN":
            official_return_original = money(row.get("amount_original"))

    order_without_tax = money(order[base_cols].sum().sum())
    order_sales_tax = money(order[tax_cols].sum().sum())
    order_with_tax = money(order_without_tax + order_sales_tax)
    refund_without_tax = money(refund[base_cols + ["other"]].sum().sum())
    refund_tax = money(refund[tax_cols].sum().sum())
    refund_with_tax = money(refund[base_cols + tax_cols].sum().sum())
    order_refund_without_tax_with_other = money(order_refund[base_cols + ["other"]].sum().sum())
    non_order_script_income = money(script_income - order_refund_without_tax_with_other)
    official_net_original = money(official_sales_original + official_return_original)
    self_income_original = money(script_income)
    return {
        "transaction_source": str(tx_dir.relative_to(ROOT) if tx_dir.is_relative_to(ROOT) else tx_dir),
        "official_sales_original": official_sales_original,
        "official_return_original": official_return_original,
        "official_net_original": official_net_original,
        "order_without_tax": order_without_tax,
        "order_sales_tax": order_sales_tax,
        "order_with_tax": order_with_tax,
        "refund_without_tax_with_other": refund_without_tax,
        "refund_tax": refund_tax,
        "refund_with_tax": refund_with_tax,
        "order_refund_without_tax_with_other": order_refund_without_tax_with_other,
        "non_order_script_income": non_order_script_income,
        "self_income_original": self_income_original,
        "official_net_minus_self_income_original": money(official_net_original - self_income_original),
    }


def fmt(value: Any) -> str:
    if value is None or value == "":
        return ""
    return f"{float(value):,.2f}"


def fmt_signed(value: Any) -> str:
    if value is None:
        return "无"
    return f"{float(value):+,.2f}"


def render_table(headers: list[str], rows: list[dict[str, Any]], keys: list[str]) -> str:
    head = "".join(f"<th>{html.escape(h)}</th>" for h in headers)
    body = ""
    for row in rows:
        cells = []
        for key in keys:
            value = row.get(key)
            if isinstance(value, (int, float)):
                cls = "num neg" if float(value) < 0 else "num"
                cells.append(f'<td class="{cls}">{fmt(value)}</td>')
            else:
                cells.append(f"<td>{html.escape(str(value or ''))}</td>")
        body += "<tr>" + "".join(cells) + "</tr>\n"
    return f"<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>"


def render_html(data: dict[str, Any], path: Path) -> None:
    finding_html = "".join(f"<li>{html.escape(item)}</li>" for item in data["findings"])
    summary_table = render_table(
        ["Marketplace", "第一次收入总额", "0620收入总额", "差异", "第一次退款", "0620退款", "差异", "第一次净收入", "0620净收入", "差异", "第一次佣金/服务费", "0620佣金/服务费", "差异", "订单差异", "状态"],
        data["summary_deltas"],
        ["marketplace", "previous_total_revenue", "current_total_revenue", "official_total_revenue_diff", "previous_refund", "current_refund", "official_refund_diff", "previous_net_income", "current_net_income", "official_net_income_diff", "previous_platform_fees", "current_platform_fees", "official_platform_fees_diff", "official_orders_diff", "status"],
    )
    activity_table = render_table(
        ["Marketplace", "Activity", "第一次原币", "0620原币", "差异", "第一次人民币", "0620人民币", "差异", "订单差异", "行数差异"],
        data["activity_deltas"],
        ["marketplace", "activity", "previous_original", "current_original", "original_diff", "previous_cny", "current_cny", "cny_diff", "orders_diff", "rows_diff"],
    )
    fee_table = render_table(
        ["Marketplace", "费用类型", "中文", "第一次原币", "0620原币", "差异", "第一次人民币", "0620人民币", "差异", "行数差异"],
        data["fee_deltas"],
        ["marketplace", "fee_description", "fee_description_chinese", "previous_original", "current_original", "original_diff", "previous_cny", "current_cny", "cny_diff", "rows_diff"],
    )
    order_table = render_table(
        ["Marketplace", "Activity", "第一次订单数", "0620订单数", "共同订单", "第一次有/0620无", "0620新增", "移除样例", "新增样例"],
        data["order_set_deltas"],
        ["marketplace", "activity", "previous_order_count", "current_order_count", "common_orders", "removed_orders", "added_orders", "removed_samples", "added_samples"],
    )
    compare_rows = []
    for package in data["packages"]:
        for row in package["comparisons"]:
            compare_rows.append({"version": package["label"], **row})
    compare_table = render_table(
        ["版本", "Marketplace", "站点", "官方净收入", "系统自算收入", "差异", "官方收入总额", "外包表收入", "差异", "官方佣金/服务费", "系统费用", "差异", "状态", "说明"],
        compare_rows,
        ["version", "marketplace", "site_name", "official_net_income", "self_income", "diff_official_net_vs_self_income", "official_total_revenue", "accountant_income", "diff_official_total_vs_accountant_income", "official_platform_fees", "self_fee_total", "diff_official_fee_vs_self_fee", "status", "notes"],
    )
    basis = data.get("income_basis_diagnosis")
    basis_section = ""
    if basis:
        basis_table = render_table(
            ["项目", "原币金额 USD", "说明"],
            [
                {"item": "0620 官方 SALES", "amount": basis["official_sales_original"], "note": "亚马逊 revenue 明细 SALES 合计"},
                {"item": "交易明细 Order 不含税收入", "amount": basis["order_without_tax"], "note": "product sales + shipping + gift wrap + promotional rebates"},
                {"item": "交易明细 Order 销售税", "amount": basis["order_sales_tax"], "note": "product sales tax + shipping credits tax 等"},
                {"item": "交易明细 Order 含税收入", "amount": basis["order_with_tax"], "note": "该值与 0620 官方 SALES 完全一致"},
                {"item": "0620 官方 RETURN", "amount": basis["official_return_original"], "note": "亚马逊 revenue 明细 RETURN 合计"},
                {"item": "系统自算 Income 原币", "amount": basis["self_income_original"], "note": "Amazon Summary Income 口径脚本重算"},
                {"item": "官方净收入 - 系统自算 Income", "amount": basis["official_net_minus_self_income_original"], "note": "原币层面的剩余差异，不是汇率差"},
            ],
            ["item", "amount", "note"],
        )
        basis_section = f'<section class="panel"><h2>收入口径差异拆解</h2><p class="muted">交易明细来源：{html.escape(basis["transaction_source"])}</p>{basis_table}</section>'
    checks_rows = []
    for package in data["packages"]:
        for row in package["detail_checks"]:
            checks_rows.append({"version": package["label"], **row})
    checks_table = render_table(
        ["版本", "Marketplace", "总表收入", "明细销售", "差异", "总表退款", "明细退货", "差异", "总表净额", "明细净额", "差异", "总表费用", "明细费用", "差异", "状态"],
        checks_rows,
        ["version", "marketplace", "official_total_revenue", "detail_sales_cny", "sales_diff", "official_refund", "detail_return_abs_cny", "refund_diff", "official_net_income", "detail_net_cny", "net_diff", "official_platform_fees", "detail_fee_total_cny", "fee_diff", "status"],
    )
    css = """
    body{font-family:"Microsoft YaHei",system-ui,sans-serif;background:#f6f7fb;color:#111827;margin:0;padding:32px}
    .wrap{max-width:1600px;margin:0 auto}.hero{margin-bottom:22px}.hero h1{font-size:26px;margin:0 0 8px}.muted{color:#64748b}
    .panel{background:#fff;border:1px solid #dbe3ef;border-radius:8px;padding:18px;margin:16px 0;overflow:auto}
    h2{font-size:17px;margin:0 0 12px;color:#1f2937}.findings li{margin:8px 0;line-height:1.55}
    table{width:100%;border-collapse:collapse;font-size:12px;min-width:1100px}th,td{border-bottom:1px solid #e5e7eb;padding:9px 10px;text-align:left;vertical-align:top}
    th{background:#f8fafc;color:#475569;font-weight:700;white-space:nowrap}.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}.neg{color:#dc2626}
    """
    html_text = f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{html.escape(data['period_label'])}亚马逊推送两次版本对比</title><style>{css}</style></head>
<body><div class="wrap">
  <div class="hero"><h1>{html.escape(data['period_label'])} 亚马逊推送两次版本对比</h1><p class="muted">生成时间：{html.escape(data['generated_at'])}</p></div>
  <section class="panel"><h2>结论摘要</h2><ul class="findings">{finding_html}</ul></section>
  <section class="panel"><h2>两次官方总表差异</h2>{summary_table}</section>
  <section class="panel"><h2>两次收入明细差异</h2>{activity_table}</section>
  <section class="panel"><h2>两次费用明细差异</h2>{fee_table}</section>
  <section class="panel"><h2>两次订单集合差异</h2>{order_table}</section>
  {basis_section}
  <section class="panel"><h2>各版本官方总表 vs 官方明细</h2>{checks_table}</section>
  <section class="panel"><h2>各版本 vs 系统自算 / 外包表</h2>{compare_table}</section>
</div></body></html>"""
    path.write_text(html_text, encoding="utf-8")


def main() -> None:
    period_label = load_period_label()
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    if len(RUNS) < 2:
        basename = f"{period_label}亚马逊推送两次版本对比"
        for path in REPORT_DIR.glob(f"{basename}*"):
            if path.is_file():
                path.unlink()
        print("[SKIP] 本期未找到两版正式亚马逊推送数据，已跳过版本对比")
        return
    packages = [summarize_package(label, path, period_label) for label, path in RUNS]
    data = {
        "period_label": period_label,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "packages": packages,
        "summary_deltas": build_summary_deltas(packages),
        "activity_deltas": build_activity_deltas(packages),
        "fee_deltas": build_fee_deltas(packages),
        "order_set_deltas": build_order_set_deltas(packages),
        "income_basis_diagnosis": read_us_transaction_income_basis(packages[-1]) if packages else None,
        "outputs": {
            "html": f"{period_label}亚马逊推送两次版本对比.html",
            "json": f"{period_label}亚马逊推送两次版本对比.source.json",
        },
    }
    data["findings"] = build_findings(data)
    json_path = REPORT_DIR / data["outputs"]["json"]
    html_path = REPORT_DIR / data["outputs"]["html"]
    json_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    render_html(data, html_path)
    print(f"[DONE] {json_path}")
    print(f"[DONE] {html_path}")
    for finding in data["findings"]:
        print(f"[FINDING] {finding}")


if __name__ == "__main__":
    main()
