# -*- coding: utf-8 -*-
"""Generate a tax-reporting difference explanation for Amazon push data."""

from __future__ import annotations

import html
import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

from quarter_close import load_config, report_dir


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
REPORT_DIR = report_dir(ROOT)
CHINA_TAX_URL = "https://fgk.chinatax.gov.cn/zcfgk/c100012/c5194804/content.html"
AMAZON_MTC_URL = "https://www.amazon.com/gp/help/customer/display.html?nodeId=202211260"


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


def fmt_usd(value: Any) -> str:
    amount = money(value)
    sign = "-" if amount < 0 else ""
    return f"{sign}{abs(amount):,.2f} USD"


def load_json(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def build_note_data(root: str | Path = ROOT) -> dict[str, Any]:
    root = Path(root)
    directory = report_dir(root)
    latest_paths = sorted(directory.glob("*亚马逊推送数据核对.source.json"))
    version_paths = sorted(directory.glob("*亚马逊推送两次版本对比.source.json"))
    latest = load_json(latest_paths[0]) if latest_paths else {}
    version = load_json(version_paths[0]) if version_paths else {}
    period_label = latest.get("period_label") or version.get("period_label") or "本期"

    def site_block(row: dict[str, Any]) -> dict[str, Any]:
        income_impact = money(row.get("diff_official_net_vs_self_income"))
        fee_impact = money(row.get("diff_official_fee_vs_self_fee"))
        profit_impact = money(income_impact - fee_impact)
        self_profit = money(row.get("self_income")) - money(row.get("self_fee_total"))
        official_profit = money(row.get("official_net_income")) - money(row.get("official_platform_fees"))
        return {
            "marketplace": row.get("marketplace", ""),
            "site_name": row.get("site_name", row.get("marketplace", "")),
            "impact_rows": [
                {
                    "item": "收入",
                    "self_value": money(row.get("self_income")),
                    "official_value": money(row.get("official_net_income")),
                    "impact": income_impact,
                    "impact_label": f"多 {fmt_money(income_impact)}",
                },
                {
                    "item": "费用",
                    "self_value": money(row.get("self_fee_total")),
                    "official_value": money(row.get("official_platform_fees")),
                    "impact": fee_impact,
                    "impact_label": f"少 {fmt_money(abs(fee_impact))}" if fee_impact < 0 else f"多 {fmt_money(fee_impact)}",
                },
                {
                    "item": "站点利润",
                    "self_value": self_profit,
                    "official_value": official_profit,
                    "impact": profit_impact,
                    "impact_label": f"多 {fmt_money(profit_impact)}" if profit_impact >= 0 else f"少 {fmt_money(abs(profit_impact))}",
                },
            ],
            "profit_impact": profit_impact,
            "fee_impact": fee_impact,
        }

    site_blocks = [site_block(row) for row in latest.get("comparisons", []) if isinstance(row, dict) and row]
    primary = site_blocks[0] if site_blocks else site_block({})
    return {
        "period_label": period_label,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "push_dir": latest.get("push_dir", ""),
        "marketplace": primary["marketplace"],
        "site_name": primary["site_name"] or "本店",
        "impact_rows": primary["impact_rows"],
        "profit_impact": primary["profit_impact"],
        "fee_impact": primary["fee_impact"],
        "site_blocks": site_blocks,
        "income_basis": version.get("income_basis_diagnosis", {}),
        "sources": [
            {
                "name": "国家税务总局：企业所得税税前扣除凭证管理办法",
                "url": CHINA_TAX_URL,
                "note": "税前扣除凭证遵循真实性、合法性、关联性原则，并要求留存合同、付款凭证等资料备查。",
            },
            {
                "name": "Amazon Marketplace Tax Collection",
                "url": AMAZON_MTC_URL,
                "note": "Amazon 作为 marketplace facilitator，负责计算、收取、缴纳和退还支持的销售税。",
            },
        ],
        "outputs": {"html": f"{period_label}报送税务差异说明.html"},
    }


def render_table(headers: list[str], rows: list[dict[str, Any]], keys: list[str]) -> str:
    head = "".join(f"<th>{html.escape(header)}</th>" for header in headers)
    body = ""
    for row in rows:
        cells = []
        for key in keys:
            value = row.get(key)
            if isinstance(value, (int, float)):
                cls = "num neg" if value < 0 else "num"
                cells.append(f'<td class="{cls}">{fmt_money(value)}</td>')
            else:
                cells.append(f"<td>{html.escape(str(value or ''))}</td>")
        body += "<tr>" + "".join(cells) + "</tr>\n"
    return f"<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>"


def render_site_panel(site: dict[str, Any], impact_table: str) -> str:
    profit_impact = money(site.get("profit_impact"))
    fee_impact = money(site.get("fee_impact"))
    site_name = site.get("site_name") or "本店"
    if profit_impact > 0:
        direction = f"会把{site_name}利润<b>抬高 {fmt_money(profit_impact)}</b>"
    elif profit_impact < 0:
        direction = f"会把{site_name}利润<b>压低 {fmt_money(abs(profit_impact))}</b>"
    else:
        direction = f"对{site_name}利润<b>基本没有影响</b>"
    if fee_impact < 0:
        fee_sentence = f"官方推送确认的平台费用比自算口径<b>少 {fmt_money(abs(fee_impact))}</b>——费用少确认会虚增应税利润，需留存平台费扣款凭证。"
    elif fee_impact > 0:
        fee_sentence = f"官方推送确认的平台费用比自算口径<b>多 {fmt_money(fee_impact)}</b>。"
    else:
        fee_sentence = "官方推送与自算的平台费用口径基本一致。"
    return f"""
  <section class="panel">
    <p class="lead">对统计影响可以直接理解为：<b>如果直接用亚马逊官方推送替换自己下载数据，{direction}。</b></p>
    <p>{html.escape(site_name)}差异如下：</p>
    {impact_table}
    <h2 style="margin-top:18px;">主要原因</h2>
    <ol>
      <li><b>亚马逊推送收入包含 sales tax。</b>官方 SALES 原币与交易明细里的“商品 + 运费 + 促销 + 销售税”一致；自己统计的 Amazon Summary Income 更接近经营收入，不把 marketplace withheld tax 当作自己的收入。</li>
      <li><b>亚马逊推送费用与 Summary / 广告账单口径不完全一致。</b>{fee_sentence}</li>
    </ol>
  </section>"""


def render_html(data: dict[str, Any], path: Path) -> None:
    income_basis = data.get("income_basis", {})
    basis_rows = [
        {"item": "官方推送 SALES 原币", "value": fmt_usd(income_basis.get("official_sales_original")), "note": "亚马逊 revenue 明细 SALES 合计"},
        {"item": "交易明细 Order 不含税收入", "value": fmt_usd(income_basis.get("order_without_tax")), "note": "商品 + 运费 + 促销，不含 sales tax"},
        {"item": "交易明细 Order 销售税", "value": fmt_usd(income_basis.get("order_sales_tax")), "note": "product sales tax + shipping credits tax 等"},
        {"item": "交易明细 Order 含税收入", "value": fmt_usd(income_basis.get("order_with_tax")), "note": "该值与官方推送 SALES 一致"},
    ]
    basis_table = render_table(["拆解项目", "原币金额", "说明"], basis_rows, ["item", "value", "note"])
    site_panels = []
    for site in data.get("site_blocks") or []:
        if not site.get("marketplace") and not site.get("impact_rows"):
            continue
        impact_table = render_table(
            ["项目", "自己下载统计", "亚马逊官方推送", "影响"],
            site["impact_rows"],
            ["item", "self_value", "official_value", "impact_label"],
        )
        site_panels.append(render_site_panel(site, impact_table))
    site_panels_html = "".join(site_panels) or '<section class="panel"><p>暂无站点对比数据。</p></section>'
    source_items = "".join(
        f'<li><a href="{html.escape(item["url"])}">{html.escape(item["name"])}</a>：{html.escape(item["note"])}</li>'
        for item in data["sources"]
    )
    css = """
    body{font-family:"Microsoft YaHei",system-ui,sans-serif;background:#f6f7fb;color:#111827;margin:0;padding:32px}
    .wrap{max-width:1180px;margin:0 auto}.hero{background:#fff;border:1px solid #dbe3ef;border-radius:8px;padding:24px;margin-bottom:16px}
    .hero h1{font-size:26px;margin:0 0 8px}.muted{color:#64748b;line-height:1.6}.panel{background:#fff;border:1px solid #dbe3ef;border-radius:8px;padding:20px;margin:16px 0}
    h2{font-size:18px;margin:0 0 12px}p,li{line-height:1.75}.lead{font-size:17px}.lead b{font-weight:800}
    table{width:100%;border-collapse:collapse;font-size:14px;margin-top:8px}th,td{border-bottom:1px solid #e5e7eb;padding:11px 12px;text-align:left;vertical-align:top}
    th{background:#f8fafc;color:#475569}.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}.neg{color:#dc2626}
    .callout{border-left:4px solid #4f46e5;background:#eef2ff;padding:12px 14px;border-radius:6px}.warn{border-left-color:#f59e0b;background:#fffbeb}
    a{color:#4f46e5;text-decoration:none}
    """
    html_text = f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{html.escape(data['period_label'])}报送税务差异说明</title><style>{css}</style></head>
<body><div class="wrap">
  <section class="hero">
    <h1>{html.escape(data['period_label'])} 报送税务差异说明</h1>
    <p class="muted">生成时间：{html.escape(data['generated_at'])} · 对比对象：自己下载数据 vs {html.escape(data['push_dir'])}</p>
  </section>
  {site_panels_html}
  <section class="panel">
    <h2>收入口径拆解</h2>
    {basis_table}
  </section>
  <section class="panel">
    <h2>报送建议</h2>
    <div class="callout">
      <p><b>建议不要直接用亚马逊推送总收入替换账务收入。</b></p>
      <ul>
        <li><b>收入：</b>以自己下载的交易明细 / Summary 口径为主，剔除 Amazon 代收代缴的 sales tax。</li>
        <li><b>费用：</b>以自己下载的广告账单、平台费用明细、信用卡、万里汇、银行流水等可追溯凭证为主。</li>
        <li><b>亚马逊推送数据：</b>作为辅助核对和留档材料，不作为唯一入账口径。</li>
        <li><b>如财务外包公司或税务要求查看亚马逊推送：</b>同时提供本说明，重点说明官方 revenue 含 sales tax，Amazon 作为 marketplace facilitator 代收代缴。</li>
      </ul>
    </div>
    <p class="muted">本页是口径说明和留档材料，不替代注册税务师或主管税务机关的具体判断。</p>
  </section>
  <section class="panel">
    <h2>依据链接</h2>
    <ul>{source_items}</ul>
    <p class="warn callout">最终原则：账务报送用“经营实质 + 可追溯凭证”的口径；亚马逊推送用于交叉验证，不盲目替代。</p>
  </section>
</div></body></html>"""
    path.write_text(html_text, encoding="utf-8")


def main() -> None:
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    data = build_note_data(ROOT)
    if not data.get("push_dir"):
        period_label = str((load_config(ROOT) or {}).get("period_label") or data.get("period_label") or "本期")
        for path in REPORT_DIR.glob(f"{period_label}报送税务差异说明*"):
            if path.is_file():
                path.unlink()
        print("[SKIP] 本期无亚马逊推送核对结果，已跳过报送税务差异说明")
        return
    out = REPORT_DIR / data["outputs"]["html"]
    render_html(data, out)
    print(f"[DONE] {out}")
    print(f"[CHECK] income_diff={fmt_money(data['impact_rows'][0]['impact'])} fee_diff={fmt_money(data['impact_rows'][1]['impact'])} profit_impact={fmt_money(data['impact_rows'][2]['impact'])}")


if __name__ == "__main__":
    main()
