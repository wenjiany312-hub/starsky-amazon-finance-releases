# -*- coding: utf-8 -*-
"""Quarter-close status helpers for the Amazon finance report pack."""

from __future__ import annotations

import html
import json
import re
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any

import yaml


STATUS_LABEL = {
    "OK": "已就绪",
    "REVIEW": "需复核",
    "MISSING": "缺失",
}

STATUS_CLASS = {
    "OK": "ok",
    "REVIEW": "warn",
    "MISSING": "bad",
}


def load_config(root: Path) -> dict[str, Any]:
    path = root / "config.yaml"
    if not path.exists():
        return {"period_label": "2026年Q1", "sites": []}
    with path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def enabled_sites(config: dict[str, Any]) -> list[dict[str, Any]]:
    return [site for site in config.get("sites", []) if site.get("enabled", True)]


QUARTER_MONTHS = {
    1: [1, 2, 3],
    2: [4, 5, 6],
    3: [7, 8, 9],
    4: [10, 11, 12],
}


def parse_period(config: dict[str, Any]) -> tuple[int, int] | None:
    """从 config['period']（如 '2026Q1'）解析出 (年份, 季度)，无法解析返回 None。"""
    period = str(config.get("period", "")).strip()
    match = re.match(r"(\d{4})\s*Q\s*([1-4])", period, re.IGNORECASE)
    if not match:
        return None
    return int(match.group(1)), int(match.group(2))


def current_period_key(root: Path) -> str | None:
    """Return the configured period key, for example 2026Q2."""
    try:
        parsed = parse_period(load_config(root))
    except Exception:
        return None
    if not parsed:
        return None
    year, quarter = parsed
    return f"{year}Q{quarter}"


def data_subdir(root: Path, *parts: str) -> Path:
    """Prefer the current quarter subfolder, falling back to the legacy folder.

    Example:
      data_subdir(root, "站点数据", "美国", "交易明细表")
      -> 站点数据/美国/交易明细表/2026Q2 when that folder exists
      -> 站点数据/美国/交易明细表 otherwise
    """
    base = root.joinpath(*parts)
    period_key = current_period_key(root)
    if period_key:
        quarter_dir = base / period_key
        if quarter_dir.exists():
            return quarter_dir
    return base


DATA_FILE_SUFFIXES = {".xls", ".xlsx", ".csv", ".pdf", ".md"}


def data_dir_with_audit(root: Path, *parts: str) -> tuple[Path, list[Path]]:
    """季度隔离取数 + 跨期文件审计。

    返回 (生效目录, 散落文件列表)：
    - 季度子目录存在 → 生效目录=季度子目录；基本目录里同后缀的散落文件
      视为“未归档的跨期文件”返回，调用方应提示用户归档或确认（防混季）。
    - 季度子目录不存在 → 生效目录=基本目录、散落为空；调用方应提示用户
      确认基本目录里的文件都属于本期。
    """
    base = root.joinpath(*parts)
    period_key = current_period_key(root)
    if period_key:
        quarter_dir = base / period_key
        if quarter_dir.exists():
            strays: list[Path] = []
            if base.exists():
                strays = sorted(
                    p for p in base.iterdir()
                    if p.is_file() and p.suffix.lower() in DATA_FILE_SUFFIXES and not p.name.startswith("~$")
                )
            return quarter_dir, strays
    return base, []


def print_data_dir_audit(directory: Path, strays: list[Path], label: str) -> None:
    if strays:
        print(f"[WARN] {label}：以下文件未归入季度子目录，本期已排除——")
        for path in strays:
            print(f"       - {path.name}")
        print(f"       如属于本期请移入 {directory.name}/，过期请移入归档。")
    elif current_period_key(directory.parent) and directory.name == directory.parent.name:
        print(f"[WARN] {label}：未建立季度子目录，正从 {directory} 读取全部文件——请确认都属于本期。")


def monthly_rate_from_config(config: dict[str, Any], currency: str) -> dict[str, str] | None:
    """按 config 期间所属季度，构造 {日历月份字符串: 汇率} 的月均价表。

    键用日历月号（Q1 得 "1"/"2"/"3"，Q2 得 "4"/"5"/"6"），与站点脚本内部口径一致。
    只要 config 缺 period、缺该币种、或该季度任一月份汇率缺失，就返回 None，
    让调用方回退到脚本内置的默认汇率（绝不静默用不完整的汇率算账）。
    """
    parsed = parse_period(config)
    monthly = (((config.get("rates") or {}).get("monthly")) or {}).get(currency)
    if not parsed or not isinstance(monthly, dict):
        return None
    year, quarter = parsed
    result: dict[str, str] = {}
    for month in QUARTER_MONTHS[quarter]:
        key = f"{year}-{month:02d}"
        if key not in monthly or monthly[key] in (None, ""):
            return None
        try:
            result[str(month)] = float(monthly[key])
        except (TypeError, ValueError):
            return None
    return result


def config_overrides(root: Path, currency: str) -> tuple[str | None, dict[str, float] | None]:
    """站点脚本统一入口：返回 (period_label, monthly_rate)，任一取不到则为 None。

    这样汇率与期间只在 config.yaml 维护一份，两个站点脚本不再各存一份副本。
    读取失败（缺文件/缺库/格式异常）时全部返回 None，脚本继续用内置默认值。
    """
    try:
        config = load_config(root)
    except Exception:
        return None, None
    period_label = config.get("period_label")
    period_label = str(period_label) if period_label else None
    rate = monthly_rate_from_config(config, currency)
    return period_label, rate


def report_root(root: Path) -> Path:
    return root / "生成报表"


def report_dir(root: Path) -> Path:
    period_key = current_period_key(root)
    if period_key:
        return report_root(root) / period_key
    return report_root(root)


def href(path: Path) -> str:
    return path.name


def report_link(path: Path, label: str | None = None) -> dict[str, str]:
    return {"name": path.name, "label": label or path.stem, "href": href(path)}


def first_existing(directory: Path, patterns: list[str]) -> Path | None:
    for pattern in patterns:
        found = sorted(directory.glob(pattern))
        if found:
            return found[0]
    return None


def existing_links(directory: Path, patterns: list[str]) -> list[dict[str, str]]:
    links: list[dict[str, str]] = []
    seen: set[Path] = set()
    for pattern in patterns:
        for path in sorted(directory.glob(pattern)):
            if path in seen or ".source." in path.name or ".preview" in path.name:
                continue
            seen.add(path)
            links.append(report_link(path))
    return links


def section_status(missing: list[str], review: bool = False) -> str:
    if missing:
        return "MISSING"
    return "REVIEW" if review else "OK"


def money(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    text = str(value).replace(",", "").replace("¥", "").replace("￥", "").strip()
    if text in {"-", "None", "nan"}:
        return 0.0
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    try:
        return round(float(text), 2)
    except ValueError:
        return 0.0


def fmt_money(value: Any) -> str:
    amount = money(value)
    sign = "-" if amount < 0 else ""
    return f"{sign}¥{abs(amount):,.2f}"


def fmt_pct(value: Any) -> str:
    if value is None:
        return "-"
    return f"{float(value) * 100:.1f}%"


def profit_status(profit: Any) -> str:
    return "盈利" if money(profit) >= 0 else "亏损"


def read_business_summary(root: Path, period_label: str, sites: list[dict[str, Any]], config: dict[str, Any]) -> dict[str, Any]:
    # 兼容“终版含VAT / 终版”两种交付命名（由 config 的 vat_enabled/deliverable 决定）
    candidates = sorted(report_dir(root).glob(f"{period_label}网店收入数据_终版*.source.json"))
    source = candidates[0] if candidates else report_dir(root) / f"{period_label}网店收入数据_终版含VAT.source.json"
    rows: list[dict[str, Any]] = []
    total: dict[str, Any] = {}
    cost_summary_groups: list[list[Any]] = []
    show_vat = bool(config.get("vat_enabled", True))
    if source.exists():
        data = json.loads(source.read_text(encoding="utf-8"))
        rows = data.get("rows", [])
        total = data.get("total", {})
        cost_summary_groups = data.get("cost_summary_groups") or []
        show_vat = bool(data.get("show_vat", show_vat))

    stores = sorted({str(row.get("store", "")).strip() for row in rows if str(row.get("store", "")).strip()})
    company = next((str(row.get("company", "")).strip() for row in rows if str(row.get("company", "")).strip()), "")
    if not company:
        company = str(config.get("company", "") or "")

    site_rows = []
    for row in rows:
        income = money(row.get("income"))
        profit = money(row.get("profit"))
        site_rows.append({
            "site_code": row.get("site_code", ""),
            "platform": row.get("platform", row.get("site_code", "")),
            "store": row.get("store", ""),
            "income": income,
            "ad_fee": money(row.get("ad_fee")),
            "platform_fee": money(row.get("platform_fee")),
            "vat": money(row.get("vat")),
            "profit": profit,
            "profit_status": profit_status(profit),
            "profit_margin": round(profit / income, 4) if income else None,
        })

    total_income = money(total.get("income", sum(row["income"] for row in site_rows)))
    total_profit = money(total.get("profit", sum(row["profit"] for row in site_rows)))
    total_cost = money(total_income - total_profit)
    accountant_total = {
        "income": total_income,
        "purchase_cost": money(total.get("purchase_cost")),
        "ad_fee": money(total.get("ad_fee")),
        "platform_fee": money(total.get("platform_fee")),
        "labor": money(total.get("labor")),
        "reimbursement_fee": money(total.get("reimbursement_fee")),
        "amazon_support_fee": money(total.get("amazon_support_fee")),
        "worldfirst_fee": money(total.get("worldfirst_fee")),
        "creditcard_fee": money(total.get("creditcard_fee")),
        "vat": money(total.get("vat")),
        "cost_total": total_cost,
        "profit": total_profit,
        "profit_status": profit_status(total_profit),
        "profit_margin": round(total_profit / total_income, 4) if total_income else None,
    }

    return {
        "source": source.name if source.exists() else "",
        "company": company,
        "stores": stores,
        "store_stage": str(config.get("store_stage") or ""),
        "show_vat": show_vat,
        "cost_summary_groups": cost_summary_groups,
        "site_count": len(site_rows) if site_rows else len(sites),
        "enabled_site_names": [str(site.get("name") or site.get("code")) for site in sites],
        "site_rows": site_rows,
        "accountant_total": accountant_total,
    }


def build_site_section(
    root: Path,
    period_label: str,
    sites: list[dict[str, Any]],
    suffix: str,
    name: str,
) -> dict[str, Any]:
    directory = report_dir(root)
    links = []
    missing = []
    for site in sites:
        site_name = site.get("name") or site.get("code")
        path = directory / f"{period_label}{site_name}{suffix}.html"
        if path.exists():
            links.append(report_link(path, f"{site_name}{suffix}"))
        else:
            missing.append(str(site_name))
    return {
        "name": name,
        "status": section_status(missing),
        "detail": f"{len(links)}/{len(sites)} 个启用站点已生成" if not missing else f"缺少：{', '.join(missing)}",
        "links": links,
    }


def read_push_summary(root: Path, period_label: str) -> tuple[str, str]:
    source = report_dir(root) / f"{period_label}亚马逊推送数据核对.source.json"
    if not source.exists():
        return "MISSING", "尚未生成亚马逊推送核对源数据"
    data = json.loads(source.read_text(encoding="utf-8"))
    detail_checks = data.get("detail_checks", [])
    comparisons = data.get("comparisons", [])
    pass_count = sum(1 for row in detail_checks if row.get("status") == "PASS")
    review_count = sum(1 for row in comparisons if row.get("status") == "REVIEW")
    status = "REVIEW" if review_count else "OK"
    return status, f"官方明细 {pass_count}/{len(detail_checks)} PASS；REVIEW {review_count} 项"


def read_push_attention(root: Path, period_label: str) -> dict[str, Any]:
    source = report_dir(root) / f"{period_label}亚马逊推送数据核对.source.json"
    if not source.exists():
        return {}
    data = json.loads(source.read_text(encoding="utf-8"))
    amazon_com = next((row for row in data.get("comparisons", []) if row.get("marketplace") == "amazon.com"), None)
    if not amazon_com:
        return {}
    return {
        "push_dir": data.get("push_dir", ""),
        "official_net_vs_self": amazon_com.get("diff_official_net_vs_self_income"),
        "official_fee_vs_self": amazon_com.get("diff_official_fee_vs_self_fee"),
        "status": amazon_com.get("status", ""),
    }


def build_handoff_manifest(root: Path, status: dict[str, Any] | None = None) -> list[dict[str, str]]:
    directory = report_dir(root)
    config = load_config(root) or {}
    patterns = [
        "*网店收入数据_终版*.xlsx",
        "*网店收入数据_终版*.html",
        "*财务外包数据汇总表.xlsx",
        "*国内对公流水总表.html",
        "信用卡亚马逊专项扣款明细.xlsx",
        "信用卡亚马逊专项扣款看板.html",
        "万里汇资金看板.html",
        "*亚马逊推送数据核对.xlsx",
        "*亚马逊推送数据核对.html",
        "*报送税务差异说明.html",
    ]
    # 公司专属交付物可在 config.yaml 的 handoff_patterns_extra 追加
    patterns += [str(item) for item in (config.get("handoff_patterns_extra") or [])]
    manifest = []
    for item in existing_links(directory, patterns):
        manifest.append({"name": item["name"], "path": str(directory / item["name"]), "href": item["href"]})
    return manifest


def build_quarter_close_status(root: str | Path, now: datetime | None = None) -> dict[str, Any]:
    root = Path(root)
    now = now or datetime.now()
    config = load_config(root)
    period_label = config.get("period_label", "2026年Q1")
    sites = enabled_sites(config)
    directory = report_dir(root)
    business_summary = read_business_summary(root, period_label, sites, config)
    push_attention = read_push_attention(root, period_label)
    if push_attention:
        business_summary["push_attention"] = push_attention

    sections: list[dict[str, Any]] = [
        build_site_section(root, period_label, sites, "财务汇总表", "站点财务汇总"),
        build_site_section(root, period_label, sites, "分项费用汇总表", "站点分项费用"),
    ]

    domestic_links = existing_links(
        directory,
        ["*国内对公流水总表.html", "信用卡亚马逊专项扣款看板.html", "信用卡亚马逊专项扣款明细.xlsx", "万里汇资金看板.html"],
    )
    domestic_missing = []
    for label, patterns in {
        "银行流水汇总": ["*国内对公流水总表.html"],
        "信用卡扣款": ["信用卡亚马逊专项扣款看板.html", "信用卡亚马逊专项扣款明细.xlsx"],
        "万里汇资金": ["万里汇资金看板.html"],
    }.items():
        if not any(first_existing(directory, [pattern]) for pattern in patterns):
            domestic_missing.append(label)
    sections.append({
        "name": "国内资金 / 费用",
        "status": section_status(domestic_missing),
        "detail": f"{len(domestic_links)} 个国内资金文件已生成" if not domestic_missing else f"缺少：{', '.join(domestic_missing)}",
        "links": domestic_links,
    })

    show_vat = bool(business_summary.get("show_vat", True))
    accountant_links = existing_links(directory, ["*网店收入数据_终版*.html", "*网店收入数据_终版*.xlsx"])
    accountant_missing = []
    if not first_existing(directory, ["*网店收入数据_终版*.html"]):
        accountant_missing.append("HTML")
    if not first_existing(directory, ["*网店收入数据_终版*.xlsx"]):
        accountant_missing.append("Excel")
    sections.append({
        "name": "发给外包财务的数据",
        "status": section_status(accountant_missing),
        "detail": ("含 VAT 表已生成" if show_vat else "网店收入数据已生成") if not accountant_missing else f"缺少：{', '.join(accountant_missing)}",
        "links": accountant_links,
    })

    push_status, push_detail = read_push_summary(root, period_label)
    push_links = existing_links(directory, ["*亚马逊推送数据核对.html", "*亚马逊推送数据核对.xlsx", "*亚马逊推送两次版本对比.html", "*报送税务差异说明.html"])
    if push_links or push_status != "MISSING":
        sections.append({
            "name": "亚马逊推送数据核对",
            "status": push_status,
            "detail": push_detail,
            "links": push_links,
        })

    handoff_manifest = build_handoff_manifest(root)
    zip_path = directory / f"{period_label}财务外包交付包.zip"
    handoff_links = [report_link(zip_path)] if zip_path.exists() else []
    handoff_missing = [] if handoff_manifest else ["正式交付文件"]
    sections.append({
        "name": "财务外包交付包",
        "status": section_status(handoff_missing),
        "detail": f"可打包 {len(handoff_manifest)} 个正式文件" + ("；ZIP 已生成" if zip_path.exists() else ""),
        "links": handoff_links,
    })

    if any(section["status"] == "MISSING" for section in sections):
        overall_status = "MISSING"
    elif any(section["status"] == "REVIEW" for section in sections):
        overall_status = "REVIEW"
    else:
        overall_status = "OK"

    return {
        "period_label": period_label,
        "generated_at": now.strftime("%Y-%m-%d %H:%M"),
        "overall_status": overall_status,
        "overall_label": STATUS_LABEL[overall_status],
        "business_summary": business_summary,
        "sections": sections,
    }


def status_badge(status: str) -> str:
    return f'<span class="status-badge {STATUS_CLASS.get(status, "warn")}">{STATUS_LABEL.get(status, status)}</span>'


def render_business_summary(summary: dict[str, Any]) -> str:
    total = summary.get("accountant_total", {})
    site_rows = summary.get("site_rows", [])
    company = summary.get("company") or "未填写公司名称"
    stores = "、".join(summary.get("stores", [])) or "未识别店铺名"
    store_stage = str(summary.get("store_stage") or "")
    show_vat = bool(summary.get("show_vat", True))
    site_count = summary.get("site_count", 0)
    site_names = "、".join(summary.get("enabled_site_names", []))
    total_status = total.get("profit_status", profit_status(total.get("profit")))
    site_rows_html = ""
    for row in site_rows:
        vat_cell = f'<td class="num">{fmt_money(row.get("vat"))}</td>' if show_vat else ""
        site_rows_html += f"""
          <tr>
            <td>{html.escape(str(row.get("platform") or row.get("site_code") or ""))}</td>
            <td class="num">{fmt_money(row.get("income"))}</td>
            <td class="num">{fmt_money(row.get("ad_fee"))}</td>
            <td class="num">{fmt_money(row.get("platform_fee"))}</td>
            {vat_cell}
            <td class="num {'neg' if money(row.get('profit')) < 0 else 'pos'}">{fmt_money(row.get("profit"))}</td>
            <td>{html.escape(row.get("profit_status", ""))}</td>
          </tr>"""
    if not site_rows_html:
        site_rows_html = f'<tr><td colspan="{7 if show_vat else 6}">尚未生成外包财务数据，暂无经营汇总。</td></tr>'

    attention = summary.get("push_attention", {})
    attention_html = ""
    if attention:
        attention_html = f"""
        <div class="attention-line">
          <b>亚马逊推送复核：</b>{html.escape(str(attention.get("push_dir", "")))}；
          官方净收入 vs 系统自算 {fmt_money(attention.get("official_net_vs_self"))}；
          官方费用 vs 系统费用 {fmt_money(attention.get("official_fee_vs_self"))}
        </div>"""

    vat_cost = f' · VAT {fmt_money(total.get("vat"))}' if show_vat else ""
    # 成本构成行：优先用交付 source.json 里的 cost_summary_groups（随 config 交付口径变化），
    # 缺失时回退到按字段有无渲染的旧逻辑（兼容历史 source.json）。
    groups = summary.get("cost_summary_groups") or []
    if groups:
        cost_line = " · ".join(f"{html.escape(str(label))} {fmt_money(value)}" for label, value in groups)
    elif total.get("reimbursement_fee") or total.get("amazon_support_fee"):
        cost_line = (
            f"采购/物流 {fmt_money(total.get('purchase_cost'))} · 广告 {fmt_money(total.get('ad_fee'))}"
            f" · 平台费 {fmt_money(total.get('platform_fee'))} · 人工 {fmt_money(total.get('labor'))}"
            f" · 公司报销 {fmt_money(total.get('reimbursement_fee'))} · 亚马逊业务支持 {fmt_money(total.get('amazon_support_fee'))}"
        )
    else:
        cost_line = (
            f"进货 {fmt_money(total.get('purchase_cost'))} · 广告 {fmt_money(total.get('ad_fee'))}"
            f" · 平台费 {fmt_money(total.get('platform_fee'))} · 人工 {fmt_money(total.get('labor'))}{vat_cost}"
            f" · 万里汇/信用卡 {fmt_money(money(total.get('worldfirst_fee')) + money(total.get('creditcard_fee')))}"
        )

    if groups:
        note = "说明：上方“综合净利润”使用发给外包财务的交付口径，公共成本未拆分到单站点；成本构成见上行，各数字口径见交付表数据来源说明。"
    elif show_vat:
        note = "说明：上方“综合净利润”使用发给外包财务的终版含 VAT 口径，包含进货、人工、万里汇、信用卡和 VAT 等公共成本；站点利润只展示各站点直接收入费用，公共成本未拆分到单站点。"
    else:
        note = "说明：上方“综合净利润”使用发给外包财务的数据口径，包含进货、人工、万里汇、信用卡等公共成本；站点利润只展示各站点直接收入费用，公共成本未拆分到单站点。"

    return f"""
      <section class="business-summary">
        <div class="business-head">
          <div>
            <h3>经营总览</h3>
            <p>{html.escape(company)} · {html.escape(stores)} · {site_count} 个站点{f"（{html.escape(site_names)}）" if site_names else ""}{f" · {html.escape(store_stage)}" if store_stage else ""}</p>
          </div>
          <span class="profit-pill {'loss' if money(total.get('profit')) < 0 else 'gain'}">{html.escape(total_status)}</span>
        </div>
        <div class="metric-grid">
          <div class="metric"><span>综合收入</span><b>{fmt_money(total.get("income"))}</b></div>
          <div class="metric"><span>综合成本费用</span><b>{fmt_money(total.get("cost_total"))}</b></div>
          <div class="metric"><span>净利润</span><b class="{'neg' if money(total.get('profit')) < 0 else 'pos'}">{fmt_money(total.get("profit"))}</b></div>
          <div class="metric"><span>净利率</span><b>{fmt_pct(total.get("profit_margin"))}</b></div>
        </div>
        <div class="cost-line">
          {cost_line}
        </div>
        {attention_html}
        <div class="site-table-wrap">
          <table class="site-table">
            <thead><tr><th>站点</th><th>收入</th><th>广告费</th><th>平台费</th>{'<th>VAT</th>' if show_vat else ''}<th>站点利润</th><th>状态</th></tr></thead>
            <tbody>{site_rows_html}</tbody>
          </table>
        </div>
        <p class="summary-note">{note}</p>
      </section>"""


def render_index_status_panel(status: dict[str, Any]) -> str:
    cards = []
    for section in status["sections"]:
        links = "".join(
            f'<a href="{html.escape(link["href"])}">{html.escape(link["label"])}</a>'
            for link in section.get("links", [])
        )
        cards.append(
            f"""
            <article class="status-card">
              <div class="status-card-head"><h3>{html.escape(section["name"])}</h3>{status_badge(section["status"])}</div>
              <p>{html.escape(section["detail"])}</p>
              <div class="status-links">{links}</div>
            </article>"""
        )
    return f"""
    <section class="close-status">
      <div class="close-status-head">
        <div>
          <h2>季度结账状态</h2>
          <p>{html.escape(status["period_label"])} · 生成时间 {html.escape(status["generated_at"])}</p>
        </div>
        {status_badge(status["overall_status"])}
      </div>
      {render_business_summary(status.get("business_summary", {}))}
      <div class="status-grid">{''.join(cards)}</div>
    </section>"""


def render_quarter_close_html(status: dict[str, Any]) -> str:
    panel = render_index_status_panel(status)
    css = """
    :root{--bg:#f5f6fa;--card:#fff;--ink:#1e293b;--muted:#64748b;--line:#e2e8f0;--accent:#4f46e5}
    *{box-sizing:border-box}body{font-family:'Segoe UI','Microsoft YaHei',system-ui,sans-serif;background:var(--bg);color:var(--ink);margin:0;padding:36px 20px}
    .wrap{max-width:1120px;margin:0 auto}.close-status{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:22px;margin-bottom:22px}
    .close-status-head{display:flex;align-items:flex-start;justify-content:space-between;gap:16px;margin-bottom:18px}.close-status h2{font-size:1.35rem;margin:0 0 6px}.close-status p{color:var(--muted);margin:0;line-height:1.55}
    .status-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}.status-card{border:1px solid var(--line);border-radius:8px;padding:14px;background:#fbfdff}.status-card-head{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:8px}
    .status-card h3{font-size:1rem;margin:0}.status-links{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}.status-links a{font-size:.86rem;color:var(--accent);text-decoration:none;border:1px solid #c7d2fe;border-radius:999px;padding:4px 9px;background:#eef2ff}
    .status-badge{display:inline-flex;align-items:center;border-radius:999px;padding:5px 10px;font-size:.82rem;font-weight:700;white-space:nowrap}.status-badge.ok{background:#dcfce7;color:#166534}.status-badge.warn{background:#fef3c7;color:#92400e}.status-badge.bad{background:#fee2e2;color:#991b1b}
    .business-summary{border:1px solid var(--line);border-radius:8px;background:#fff;padding:16px;margin-bottom:18px}.business-head{display:flex;align-items:flex-start;justify-content:space-between;gap:16px;margin-bottom:14px}.business-head h3{font-size:1.08rem;margin:0 0 6px}.profit-pill{display:inline-flex;border-radius:999px;padding:5px 12px;font-weight:700;white-space:nowrap}.profit-pill.gain{background:#dcfce7;color:#166534}.profit-pill.loss{background:#fee2e2;color:#991b1b}.metric-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px}.metric{border:1px solid var(--line);border-radius:8px;background:#fbfdff;padding:12px}.metric span{display:block;color:var(--muted);font-size:.82rem;margin-bottom:6px}.metric b{font-size:1.12rem}.pos{color:#166534}.neg{color:#dc2626}.cost-line,.attention-line,.summary-note{color:var(--muted);font-size:.9rem;line-height:1.55;margin-top:12px}.attention-line{border-left:3px solid #f59e0b;padding-left:10px}.site-table-wrap{overflow:auto;margin-top:14px}.site-table{width:100%;border-collapse:collapse;font-size:.9rem;min-width:760px}.site-table th,.site-table td{border-bottom:1px solid var(--line);padding:9px 10px;text-align:left}.site-table th{background:#f8fafc;color:#475569}.site-table .num{text-align:right;font-variant-numeric:tabular-nums}
    @media(max-width:760px){.status-grid,.metric-grid{grid-template-columns:1fr}.close-status-head,.business-head{display:block}.close-status-head>.status-badge,.business-head>.profit-pill{margin-top:10px}}
    """
    return f"""<!doctype html>
<html lang="zh-CN">
<head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{html.escape(status["period_label"])}季度结账状态总控</title><style>{css}</style></head>
<body><div class="wrap">{panel}</div></body></html>"""


def write_quarter_close_status(root: str | Path) -> dict[str, Any]:
    root = Path(root)
    status = build_quarter_close_status(root)
    directory = report_dir(root)
    directory.mkdir(parents=True, exist_ok=True)
    base = f"{status['period_label']}季度结账状态总控"
    (directory / f"{base}.source.json").write_text(json.dumps(status, ensure_ascii=False, indent=2), encoding="utf-8")
    (directory / f"{base}.html").write_text(render_quarter_close_html(status), encoding="utf-8")
    return status


def create_handoff_zip(root: str | Path, status: dict[str, Any] | None = None) -> Path:
    root = Path(root)
    status = status or build_quarter_close_status(root)
    directory = report_dir(root)
    directory.mkdir(parents=True, exist_ok=True)
    manifest = build_handoff_manifest(root, status)
    zip_path = directory / f"{status['period_label']}财务外包交付包.zip"
    readme_lines = [
        f"{status['period_label']} 财务外包交付包",
        f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}",
        "",
        "包含文件：",
    ]
    for item in manifest:
        readme_lines.append(f"- {item['name']}")
    readme_lines.extend([
        "",
        "说明：本交付包只包含正式报表/表格，不包含 source.json、preview 图片或测试日志。",
    ])

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("README_交付清单.txt", "\n".join(readme_lines))
        for item in manifest:
            path = Path(item["path"])
            if path.name.startswith("~$"):
                continue
            if path.exists():
                zf.write(path, arcname=path.name)
    return zip_path


GLOBAL_MARKETPLACE_PRESETS: dict[str, dict[str, Any]] = {
    "US": {"name": "美国站", "currency": "USD", "symbol": "$", "currency_symbol": "$", "rate_name": "美元/人民币", "folder": "美国", "decimal_format": "us", "ad_cost_source": "statement", "ad_country_filter": "", "ad_stmt_encoding": "latin-1", "ad_stmt_amount_col": 14, "ad_stmt_currency_marker": "US$", "region": "北美"},
    "CA": {"name": "加拿大站", "currency": "CAD", "symbol": "CA$", "currency_symbol": "CA$", "rate_name": "加元/人民币", "folder": "加拿大", "decimal_format": "us", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 14, "ad_stmt_currency_marker": "CA$", "region": "北美"},
    "MX": {"name": "墨西哥站", "currency": "MXN", "symbol": "MX$", "currency_symbol": "MX$", "rate_name": "墨西哥比索/人民币", "folder": "墨西哥", "decimal_format": "us", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 14, "ad_stmt_currency_marker": "MX$", "region": "北美"},
    "BR": {"name": "巴西站", "currency": "BRL", "symbol": "R$", "currency_symbol": "R$", "rate_name": "巴西雷亚尔/人民币", "folder": "巴西", "decimal_format": "eu", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 14, "ad_stmt_currency_marker": "R$", "region": "南美"},
    "UK": {"name": "英国站", "currency": "GBP", "symbol": "£", "currency_symbol": "£", "rate_name": "英镑/人民币", "folder": "英国", "decimal_format": "us", "ad_cost_source": "statement", "ad_country_filter": "英国", "ad_stmt_encoding": "gb18030", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧洲"},
    "DE": {"name": "德国站", "currency": "EUR", "symbol": "€", "currency_symbol": "€", "rate_name": "欧元/人民币", "folder": "德国", "decimal_format": "eu", "ad_cost_source": "statement", "ad_country_filter": "德国", "ad_stmt_encoding": "gb18030", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧洲"},
    "FR": {"name": "法国站", "currency": "EUR", "symbol": "€", "currency_symbol": "€", "rate_name": "欧元/人民币", "folder": "法国", "decimal_format": "eu", "ad_cost_source": "statement", "ad_country_filter": "法国", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧洲"},
    "IT": {"name": "意大利站", "currency": "EUR", "symbol": "€", "currency_symbol": "€", "rate_name": "欧元/人民币", "folder": "意大利", "decimal_format": "eu", "ad_cost_source": "statement", "ad_country_filter": "意大利", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧洲"},
    "ES": {"name": "西班牙站", "currency": "EUR", "symbol": "€", "currency_symbol": "€", "rate_name": "欧元/人民币", "folder": "西班牙", "decimal_format": "eu", "ad_cost_source": "statement", "ad_country_filter": "西班牙", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧洲"},
    "NL": {"name": "荷兰站", "currency": "EUR", "symbol": "€", "currency_symbol": "€", "rate_name": "欧元/人民币", "folder": "荷兰", "decimal_format": "eu", "ad_cost_source": "statement", "ad_country_filter": "荷兰", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧洲"},
    "BE": {"name": "比利时站", "currency": "EUR", "symbol": "€", "currency_symbol": "€", "rate_name": "欧元/人民币", "folder": "比利时", "decimal_format": "eu", "ad_cost_source": "statement", "ad_country_filter": "比利时", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧洲"},
    "PL": {"name": "波兰站", "currency": "PLN", "symbol": "zł", "currency_symbol": "zł", "rate_name": "兹罗提/人民币", "folder": "波兰", "decimal_format": "eu", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧洲"},
    "SE": {"name": "瑞典站", "currency": "SEK", "symbol": "kr", "currency_symbol": "kr", "rate_name": "瑞典克朗/人民币", "folder": "瑞典", "decimal_format": "eu", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧洲"},
    "TR": {"name": "土耳其站", "currency": "TRY", "symbol": "₺", "currency_symbol": "₺", "rate_name": "土耳其里拉/人民币", "folder": "土耳其", "decimal_format": "eu", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "", "region": "欧非中东"},
    "JP": {"name": "日本站", "currency": "JPY", "symbol": "¥", "currency_symbol": "¥", "rate_name": "日元/人民币", "folder": "日本", "decimal_format": "us", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "¥", "region": "亚太"},
    "AU": {"name": "澳洲站", "currency": "AUD", "symbol": "A$", "currency_symbol": "A$", "rate_name": "澳元/人民币", "folder": "澳洲", "decimal_format": "us", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "latin-1", "ad_stmt_amount_col": 14, "ad_stmt_currency_marker": "US$", "region": "亚太"},
    "SG": {"name": "新加坡站", "currency": "SGD", "symbol": "S$", "currency_symbol": "S$", "rate_name": "新加坡元/人民币", "folder": "新加坡", "decimal_format": "us", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "S$", "region": "亚太"},
    "AE": {"name": "阿联酋站", "currency": "AED", "symbol": "AED", "currency_symbol": "AED", "rate_name": "阿联酋迪拉姆/人民币", "folder": "阿联酋", "decimal_format": "us", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "AED", "region": "欧非中东"},
    "SA": {"name": "沙特站", "currency": "SAR", "symbol": "SAR", "currency_symbol": "SAR", "rate_name": "沙特里亚尔/人民币", "folder": "沙特", "decimal_format": "us", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "SAR", "region": "欧非中东"},
    "IN": {"name": "印度站", "currency": "INR", "symbol": "₹", "currency_symbol": "₹", "rate_name": "印度卢比/人民币", "folder": "印度", "decimal_format": "us", "ad_cost_source": "transaction", "ad_country_filter": "", "ad_stmt_encoding": "utf-8-sig", "ad_stmt_amount_col": 13, "ad_stmt_currency_marker": "₹", "region": "亚太"},
}


def resolve_marketplace_config(
    root: str | Path,
    marketplace_code: str,
    fallback: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """解析全球预设站点及用户在 config.yaml 中自建/覆写的自定义站点配置。"""
    code = str(marketplace_code or "US").strip().upper()
    resolved: dict[str, Any] = dict(GLOBAL_MARKETPLACE_PRESETS.get(code) or {})
    if fallback:
        for key, value in fallback.items():
            resolved.setdefault(key, value)
        # 优先保留传统内置站点的精细参数（例如 2026Q1 兼容默认值）
        resolved.update(fallback)

    cfg = load_config(Path(root))
    for site in cfg.get("sites") or []:
        if str(site.get("code") or "").strip().upper() == code:
            for key in (
                "name",
                "currency",
                "symbol",
                "currency_symbol",
                "rate_name",
                "folder",
                "decimal_format",
                "ad_cost_source",
                "ad_country_filter",
                "ad_stmt_encoding",
                "ad_stmt_amount_col",
                "ad_stmt_currency_marker",
                "region",
            ):
                if site.get(key) not in (None, ""):
                    resolved[key] = site[key]
            break

    site_override = (cfg.get("site_settings") or {}).get(code) or {}
    for key, value in site_override.items():
        if value not in (None, ""):
            resolved[key] = value

    if not resolved:
        raise KeyError(f"未在预设站点或 config.yaml 中找到站点配置: {code}")

    sym = resolved.get("currency_symbol") or resolved.get("symbol") or "$"
    resolved.setdefault("currency_symbol", sym)
    resolved.setdefault("symbol", sym)
    resolved.setdefault("rate_name", f"{resolved.get('currency', 'USD')}/人民币")
    resolved.setdefault("folder", resolved.get("name", code).removesuffix("站"))
    resolved.setdefault("decimal_format", "us")
    resolved.setdefault("ad_cost_source", "transaction")
    resolved.setdefault("ad_country_filter", "")
    resolved.setdefault("ad_stmt_encoding", "utf-8-sig")
    resolved.setdefault("ad_stmt_amount_col", 13)
    resolved.setdefault("ad_stmt_currency_marker", "")
    resolved.setdefault("monthly_rate", {"1": 1.0, "2": 1.0, "3": 1.0})
    resolved.setdefault("daily_rates", {})
    return resolved
