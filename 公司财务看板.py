# -*- coding: utf-8 -*-
"""统一公司财务看板：聚合两家公司（各站点×各季度）+ 台账管道 → 一份清晰明了的 HTML 看板。

数据来源（全部为脚本确定性产出，看板零手填）：
- 各公司 生成报表/<季度>/<期>网店收入数据_终版*.source.json —— 交付口径的收入/成本/利润
- 各公司 生成报表/<季度>/<期>台账勾稽核对.source.json —— 台账勾稽状态（如有）

看板特点：
- 每个数字旁都标注计算公式（口径透明），点开“数据来源”可溯源到具体文件
- 纯静态 HTML，无外部依赖，双击即看

用法（项目根目录）：
    python 公司财务看板.py [--year 2026]
输出：公司财务看板.html + 公司财务看板.source.json
"""

from __future__ import annotations

import argparse
import html
import json
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path(__file__).resolve().parent


def money(value: Any) -> float:
    text = str(value if value is not None else "").replace(",", "").replace("¥", "").replace("￥", "").strip()
    if text in {"", "-", "None", "nan"}:
        return 0.0
    try:
        return round(float(text), 2)
    except ValueError:
        return 0.0


def fmt(value: Any) -> str:
    return f"{money(value):,.2f}"


def company_dirs() -> list[Path]:
    return sorted(
        d for d in ROOT.iterdir()
        if d.is_dir() and d.name[:2] in {"01", "02", "03", "04", "05"}
        and "店铺财务汇总" in d.name
    )


def load_json(path: Path) -> dict:
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def read_company_config(company: Path) -> dict:
    path = company / "config.yaml"
    if not path.exists():
        return {}
    try:
        import yaml
        return yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except Exception:
        return {}


def company_quarter_data(company: Path, year: int) -> list[dict]:
    """按季度收集一家公司的交付数据。"""
    config = read_company_config(company)
    store_name = str(config.get("store_name") or "")
    period = str(config.get("period") or "")
    quarters = []
    report_root = company / "生成报表"
    vat_enabled = config.get("vat_enabled")
    for quarter in (1, 2, 3, 4):
        period_key = f"{year}Q{quarter}"
        directory = report_root / period_key
        if not directory.exists():
            quarters.append({"period": period_key, "status": "未开始"})
            continue
        if vat_enabled is False:
            sources = sorted(directory.glob(f"{year}年Q{quarter}网店收入数据_终版.source.json")) or sorted(
                directory.glob(f"{year}年Q{quarter}网店收入数据_终版*.source.json")
            )
        else:
            sources = sorted(directory.glob(f"{year}年Q{quarter}网店收入数据_终版含VAT.source.json")) or sorted(
                directory.glob(f"{year}年Q{quarter}网店收入数据_终版*.source.json")
            )
        if not sources:
            quarters.append({"period": period_key, "status": "数据未生成"})
            continue
        data = load_json(sources[0])
        total = data.get("total", {})
        rows = data.get("rows", [])
        site_rows = [
            {
                "site": row.get("platform") or row.get("site_code"),
                "site_code": row.get("site_code") or "",
                "income": money(row.get("income")),
                "ad_fee": money(row.get("ad_fee")),
                "platform_fee": money(row.get("platform_fee")),
                "profit": money(row.get("profit")),
                "vat": money(row.get("vat")),
            }
            for row in rows
        ]
        quarters.append({
            "period": period_key,
            "status": "已结算",
            "period_label": data.get("period_label"),
            "generated_at": data.get("generated_at"),
            "source_file": str(sources[0].relative_to(ROOT)),
            "show_vat": bool(data.get("show_vat", True)),
            "cost_summary_groups": data.get("cost_summary_groups") or [],
            "total": {
                "income": money(total.get("income")),
                "purchase_cost": money(total.get("purchase_cost")),
                "ad_fee": money(total.get("ad_fee")),
                "platform_fee": money(total.get("platform_fee")),
                "labor": money(total.get("labor")),
                "reimbursement_fee": money(total.get("reimbursement_fee")),
                "amazon_support_fee": money(total.get("amazon_support_fee")),
                "worldfirst_fee": money(total.get("worldfirst_fee")),
                "creditcard_fee": money(total.get("creditcard_fee")),
                "vat": money(total.get("vat")),
                "profit": money(total.get("profit")),
                "profit_margin": round(money(total.get("profit")) / money(total.get("income")), 4) if money(total.get("income")) else None,
            },
            "site_rows": site_rows,
            # 国内原始单据口径：银行流水分类合计（generate_accountant_income_data 解析）
            "domestic_totals": data.get("domestic_totals") or {},
            "is_current": period == period_key,
        })
    # 补充公司维度信息
    for entry in quarters:
        if isinstance(entry, dict) and entry.get("status") in {"已结算", "数据未生成"}:
            entry["company"] = str(config.get("company") or company.name)
            entry["store"] = store_name
            entry["store_stage"] = str(config.get("store_stage") or "")
    return quarters


def css_bars(values: list[tuple[str, float, float]], max_abs: float) -> str:
    """双柱（收入/利润）CSS 条形图。"""
    if max_abs <= 0:
        max_abs = 1.0
    rows = []
    for label, income, profit in values:
        income_w = min(abs(income) / max_abs * 100, 100)
        profit_w = min(abs(profit) / max_abs * 100, 100)
        profit_cls = "pos" if profit >= 0 else "neg"
        rows.append(f"""
        <div class="bar-row">
          <div class="bar-label">{html.escape(label)}</div>
          <div class="bars">
            <div class="bar-track"><div class="bar income" style="width:{income_w:.1f}%"></div><span class="bar-val">{fmt(income)}</span></div>
            <div class="bar-track"><div class="bar {profit_cls}" style="width:{profit_w:.1f}%"></div><span class="bar-val">{fmt(profit)}</span></div>
          </div>
        </div>""")
    return "".join(rows)


def build_dashboard(year: int) -> dict:
    companies = []
    for company in company_dirs():
        config = read_company_config(company)
        quarters = company_quarter_data(company, year)
        settled = [q for q in quarters if q.get("status") == "已结算"]
        total_income = sum(q["total"]["income"] for q in settled)
        total_profit = sum(q["total"]["profit"] for q in settled)
        companies.append({
            "dir": company.name,
            "company": str(config.get("company") or company.name),
            "store": str(config.get("store_name") or ""),
            "store_stage": str(config.get("store_stage") or ""),
            "sites": [str(s.get("name") or s.get("code")) for s in (config.get("sites") or []) if s.get("enabled", True)],
            "current_period": str(config.get("period_label") or config.get("period") or ""),
            "quarters": quarters,
            "annual": {
                "income": round(total_income, 2),
                "profit": round(total_profit, 2),
                "profit_margin": round(total_profit / total_income, 4) if total_income else None,
            },
        })

    combined_income = sum(c["annual"]["income"] for c in companies)
    combined_profit = sum(c["annual"]["profit"] for c in companies)
    return {
        "year": year,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "companies": companies,
        "combined": {
            "income": round(combined_income, 2),
            "profit": round(combined_profit, 2),
            "profit_margin": round(combined_profit / combined_income, 4) if combined_income else None,
        },
    }


def formula_line(entry: dict) -> str:
    groups = entry.get("cost_summary_groups") or []
    if groups:
        return "净利润 = 收入 − " + " − ".join(html.escape(str(label)) for label, _ in groups)
    return "净利润 = 收入 − 各项成本费用（口径见交付表）"


def render_html(data: dict, path: Path) -> None:
    year = data["year"]
    combined = data["combined"]

    company_sections = []
    for company in data["companies"]:
        settled = [q for q in company["quarters"] if q.get("status") == "已结算"]
        bars = [(q.get("period_label") or q["period"], q["total"]["income"], q["total"]["profit"]) for q in settled]
        max_abs = max([abs(v) for q in settled for v in (q["total"]["income"], q["total"]["profit"])] or [1.0])

        quarter_tables = ""
        for q in company["quarters"]:
            if q.get("status") != "已结算":
                badge = f'<span class="pill muted-pill">{html.escape(q["status"])}</span>'
                quarter_tables += f"""
                <div class="quarter-card">
                  <div class="quarter-head"><b>{html.escape(q['period'])}</b> {badge}
                  {f'<span class="current-tag">当前结账期</span>' if q.get('is_current') else ''}</div>
                </div>"""
                continue
            recon_html = ""
            groups_html = "".join(
                f"<div class='cost-item'><span>{html.escape(str(label))}</span><b>{fmt(value)}</b></div>"
                for label, value in q.get("cost_summary_groups", [])
            )
            site_rows = "".join(
                f"<tr><td>{html.escape(str(s['site']))}</td><td class='num'>{fmt(s['income'])}</td>"
                f"<td class='num'>{fmt(s['ad_fee'])}</td><td class='num'>{fmt(s['platform_fee'])}</td>"
                f"<td class='num {'neg' if s['profit'] < 0 else 'pos'}'>{fmt(s['profit'])}</td></tr>"
                for s in q.get("site_rows", [])
            )
            quarter_tables += f"""
            <div class="quarter-card">
              <div class="quarter-head"><b>{html.escape(q.get('period_label') or q['period'])}</b>
                <span class="pill ok-pill">{fmt(q['total']['income'])} 收入 · {fmt(q['total']['profit'])} 净利</span>
                {'<span class="current-tag">当前结账期</span>' if q.get('is_current') else ''}</div>
              <div class="cost-grid">{groups_html}</div>
              <p class="formula">{formula_line(q)}</p>
              <table><thead><tr><th>站点</th><th>收入</th><th>广告费</th><th>平台费</th><th>站点利润</th></tr></thead>
              <tbody>{site_rows}</tbody></table>
              <p class="muted small">数据来源：{html.escape(q.get('source_file') or '')} · 生成时间 {html.escape(str(q.get('generated_at') or ''))}</p>
            </div>"""

        # 国内原始单据概览：最新已结算季度的银行流水分类合计（从原始流水解析，非手工台账）
        latest_domestic = next((q.get("domestic_totals") for q in reversed(company["quarters"]) if q.get("domestic_totals")), None)
        domestic_html = ""
        if latest_domestic:
            items = "".join(
                f"<div class='cost-item'><span>{html.escape(str(name))}</span><b>{fmt(amount)}</b></div>"
                for name, amount in sorted(latest_domestic.items(), key=lambda kv: kv[1], reverse=True)
            )
            domestic_html = f"""
      <h3>国内银行流水分类（最新已结算季度 · 原始单据口径）</h3>
      <div class="cost-grid">{items}</div>
      <p class="muted small">口径：对公银行流水按 config domestic_rules 关键词分类的实际付款合计；采购/物流成本以当季发票为准，此处仅核对付款。</p>"""

        company_sections.append(f"""
    <section class="company">
      <div class="company-head">
        <div>
          <h2>{html.escape(company['company'])} <span class="muted">（{html.escape(company['store'])}{' · ' + html.escape(company['store_stage']) if company['store_stage'] else ''} · 站点：{html.escape('、'.join(company['sites']) or '未配置')}）</span></h2>
          <p class="muted">当前结账期：{html.escape(company['current_period'])}</p>
        </div>
        <div class="annual-cards">
          <div class="card"><span>{year} 年度收入</span><b>{fmt(company['annual']['income'])}</b></div>
          <div class="card"><span>{year} 年度净利润</span><b class="{'neg' if company['annual']['profit'] < 0 else 'pos'}">{fmt(company['annual']['profit'])}</b></div>
          <div class="card"><span>净利率</span><b>{(company['annual']['profit_margin'] or 0) * 100:.1f}%</b></div>
        </div>
      </div>
      <div class="formula-banner">净利润口径：{formula_line({'cost_summary_groups': next((q.get('cost_summary_groups') for q in reversed(company['quarters']) if q.get('cost_summary_groups')), [])})}</div>
      <h3>季度趋势（收入 / 净利润）</h3>
      <div class="chart">{css_bars(bars, max_abs)}
        <div class="legend"><span class="dot income"></span>收入 <span class="dot profit"></span>净利润</div>
      </div>
      {quarter_tables}
      {domestic_html}
    </section>""")

    html_text = f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{year} 公司财务看板</title>
<style>
:root{{--bg:#f5f6fa;--line:#e2e8f0;--muted:#64748b;--accent:#4f46e5}}
*{{box-sizing:border-box}}body{{font-family:'Segoe UI','Microsoft YaHei',system-ui,sans-serif;background:var(--bg);color:#1e293b;margin:0;padding:32px 20px}}
.wrap{{max-width:1240px;margin:0 auto}}
h1{{font-size:26px;margin:0 0 4px}}.muted{{color:var(--muted)}}.small{{font-size:12px}}
.hero{{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;margin-bottom:18px;flex-wrap:wrap}}
.hero .cards{{display:flex;gap:12px}}
.card{{background:#fff;border:1px solid var(--line);border-radius:10px;padding:14px 18px;min-width:150px}}
.card span{{display:block;color:var(--muted);font-size:12px;margin-bottom:6px}}.card b{{font-size:20px}}
.pos{{color:#166534}}.neg{{color:#dc2626}}
section.company{{background:#fff;border:1px solid var(--line);border-radius:10px;padding:22px;margin:18px 0}}
.company-head{{display:flex;justify-content:space-between;gap:16px;flex-wrap:wrap;margin-bottom:10px}}
.company-head h2{{margin:0 0 4px;font-size:19px}}.company-head p{{margin:0}}
.annual-cards{{display:flex;gap:10px;flex-wrap:wrap}}
.annual-cards.wide .card{{min-width:170px}}
.formula-banner{{background:#eef2ff;border-left:4px solid var(--accent);border-radius:6px;padding:10px 14px;font-size:13px;color:#3730a3;margin:10px 0 16px}}
h3{{font-size:15px;margin:16px 0 8px}}
.chart{{background:#fbfdff;border:1px solid var(--line);border-radius:8px;padding:14px}}
.bar-row{{display:flex;align-items:center;gap:12px;margin:7px 0}}
.bar-label{{width:70px;font-size:13px;font-weight:600;flex-shrink:0}}
.bars{{flex:1;display:flex;flex-direction:column;gap:3px}}
.bar-track{{display:flex;align-items:center;gap:8px}}
.bar{{height:13px;border-radius:3px;min-width:2px}}.bar.income{{background:#6366f1}}.bar.pos{{background:#22c55e}}.bar.neg{{background:#ef4444}}
.bar-val{{font-size:11.5px;color:var(--muted);white-space:nowrap;font-variant-numeric:tabular-nums}}
.legend{{margin-top:8px;font-size:12px;color:var(--muted)}}
.dot{{display:inline-block;width:10px;height:10px;border-radius:2px;margin:0 4px 0 10px}}
.dot.income{{background:#6366f1}}.dot.profit{{background:#22c55e}}
.quarter-card{{border:1px solid var(--line);border-radius:8px;padding:14px;margin:10px 0;background:#fff}}
.quarter-head{{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:8px}}
.pill{{display:inline-flex;border-radius:999px;padding:3px 10px;font-size:12px;font-weight:600}}
.ok-pill{{background:#dcfce7;color:#166534}}.warn-pill{{background:#fef3c7;color:#92400e}}.muted-pill{{background:#f1f5f9;color:#64748b}}
.current-tag{{background:#4f46e5;color:#fff;border-radius:999px;padding:3px 10px;font-size:12px;font-weight:600}}
.cost-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px;margin:8px 0}}
.cost-item{{background:#f8fafc;border:1px solid var(--line);border-radius:6px;padding:8px 10px}}
.cost-item span{{display:block;color:var(--muted);font-size:11.5px;margin-bottom:3px}}.cost-item b{{font-size:15px}}
.formula{{color:#475569;font-size:12.5px;margin:6px 0;background:#f8fafc;border-radius:6px;padding:8px 10px}}
table{{width:100%;border-collapse:collapse;font-size:12.5px;margin:8px 0}}
th,td{{border-bottom:1px solid var(--line);padding:7px 10px;text-align:left}}th{{background:#f8fafc;color:#475569}}
.num{{text-align:right;font-variant-numeric:tabular-nums}}
.warn{{background:#fffbeb;border-left:4px solid #f59e0b;padding:10px 14px;border-radius:6px;margin:10px 0;font-size:13px}}
footer{{margin-top:20px;color:var(--muted);font-size:12px;line-height:1.7}}
</style></head><body><div class="wrap">
<div class="hero">
  <div>
    <h1>{year} 公司财务看板</h1>
    <p class="muted">生成时间：{html.escape(data['generated_at'])} · 数据全部来自脚本确定性产出，口径公式随每个数字标注</p>
  </div>
  <div class="cards">
    <div class="card"><span>全公司年度收入</span><b>{fmt(combined['income'])}</b></div>
    <div class="card"><span>全公司年度净利润</span><b class="{'neg' if combined['profit'] < 0 else 'pos'}">{fmt(combined['profit'])}</b></div>
    <div class="card"><span>净利率</span><b>{(combined['profit_margin'] or 0) * 100:.1f}%</b></div>
  </div>
</div>
{"".join(company_sections)}
<footer>刷新方式：各公司目录跑 <code>python 工具脚本/generate_all.py</code> → 本项目根跑 <code>python 公司财务看板.py</code>。<br>
利润为外包财务交付口径（含公共成本分摊）；站点利润只含站点直接收支，公共成本未拆分到单站点。</footer>
</div></body></html>"""
    path.write_text(html_text, encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="生成统一公司财务看板")
    parser.add_argument("--year", type=int, default=datetime.now().year, help="统计年度（默认当前年）")
    args = parser.parse_args()

    data = build_dashboard(args.year)
    if not data["companies"]:
        raise SystemExit("[ERROR] 未找到任何「NN-店铺财务汇总-*」公司目录")
    out_html = ROOT / "公司财务看板.html"
    out_json = ROOT / "公司财务看板.source.json"
    out_json.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    render_html(data, out_html)
    settled = sum(1 for c in data["companies"] for q in c["quarters"] if q.get("status") == "已结算")
    print(f"[DONE] {out_html}")
    print(f"[CHECK] 公司数={len(data['companies'])} 已结算季度={settled} 全公司收入={fmt(data['combined']['income'])} 净利润={fmt(data['combined']['profit'])}")


if __name__ == "__main__":
    main()
