# -*- coding: utf-8 -*-
"""Generate an annual dashboard by aggregating verified quarterly outputs."""

from __future__ import annotations

import html
import json
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    import yaml
except ImportError:  # pragma: no cover - yaml is part of the project deps
    yaml = None


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
REPORT_DIR_NAME = "生成报表"
ANNUAL_DIR_NAME = "年度数据"
MONEY_FIELDS = [
    "income",
    "purchase_cost",
    "ad_fee",
    "platform_fee",
    "labor",
    "reimbursement_fee",
    "amazon_support_fee",
    "worldfirst_fee",
    "creditcard_fee",
    "vat",
    "profit",
]


def money(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    text = str(value).replace(",", "").replace("¥", "").strip()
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
    try:
        return f"{float(value) * 100:.1f}%"
    except (TypeError, ValueError):
        return "-"


def profit_status(value: Any) -> str:
    return "盈利" if money(value) >= 0 else "亏损"


def load_json(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def load_year(root: Path) -> int:
    config = root / "config.yaml"
    if config.exists() and yaml is not None:
        with config.open("r", encoding="utf-8") as f:
            data = yaml.safe_load(f) or {}
        period = str(data.get("period") or data.get("period_label") or "")
        match = re.search(r"(20\d{2})", period)
        if match:
            return int(match.group(1))
    return datetime.now().year


def period_label(year: int, quarter: int) -> str:
    return f"{year}年Q{quarter}"


def quarter_code(year: int, quarter: int) -> str:
    return f"{year}Q{quarter}"


def _vat_enabled(root: Path) -> bool | None:
    config = root / "config.yaml"
    if not config.exists() or yaml is None:
        return None
    try:
        data = yaml.safe_load(config.read_text(encoding="utf-8")) or {}
        if "vat_enabled" in data:
            return bool(data["vat_enabled"])
    except Exception:
        return None
    return None


def find_income_source(report_dir: Path, label: str, prefer_vat: bool | None = None) -> Path | None:
    # 兼容两种交付命名：网店收入数据_终版含VAT（vat_enabled=true）与 网店收入数据_终版
    vat_first = prefer_vat is not False
    ordered_patterns = (
        [
            f"{label}网店收入数据_终版含VAT.source.json",
            f"{label}网店收入数据_终版.source.json",
            "*网店收入数据_终版含VAT.source.json",
            "*网店收入数据_终版.source.json",
        ]
        if vat_first
        else [
            f"{label}网店收入数据_终版.source.json",
            f"{label}网店收入数据_终版含VAT.source.json",
            "*网店收入数据_终版.source.json",
            "*网店收入数据_终版含VAT.source.json",
        ]
    )
    for pattern in ordered_patterns:
        candidates = sorted(report_dir.glob(pattern))
        if candidates:
            return candidates[0]
    return None


def find_push_source(report_dir: Path, label: str) -> Path | None:
    candidates = sorted(report_dir.glob(f"{label}亚马逊推送数据核对.source.json"))
    if not candidates:
        candidates = sorted(report_dir.glob("*亚马逊推送数据核对.source.json"))
    return candidates[0] if candidates else None


def current_root_matches_quarter(root: Path, year: int, quarter: int) -> bool:
    source = find_income_source(root / REPORT_DIR_NAME, period_label(year, quarter))
    if not source:
        return False
    data = load_json(source)
    return str(data.get("period_label", "")).startswith(period_label(year, quarter))


def candidate_report_dirs(root: Path, year: int, quarter: int) -> list[tuple[str, Path]]:
    code = quarter_code(year, quarter)
    label = period_label(year, quarter)
    candidates = [
        ("当前目录", root / REPORT_DIR_NAME / code),
        ("当前目录", root / REPORT_DIR_NAME / label),
        ("年度数据", root / ANNUAL_DIR_NAME / code / REPORT_DIR_NAME),
        ("年度数据", root / ANNUAL_DIR_NAME / label / REPORT_DIR_NAME),
        ("季度数据", root / "季度数据" / code / REPORT_DIR_NAME),
        ("季度数据", root / "季度数据" / label / REPORT_DIR_NAME),
    ]
    if current_root_matches_quarter(root, year, quarter):
        candidates.append(("当前目录", root / REPORT_DIR_NAME))
    return candidates


def find_quarter_report_dir(root: Path, year: int, quarter: int) -> tuple[str, Path | None, Path | None]:
    label = period_label(year, quarter)
    prefer_vat = _vat_enabled(root)
    for source_kind, report_dir in candidate_report_dirs(root, year, quarter):
        source = find_income_source(report_dir, label, prefer_vat=prefer_vat)
        if source:
            return source_kind, report_dir, source
    return "", None, None


def add_money_fields(target: dict[str, float], source: dict[str, Any]) -> None:
    for field in MONEY_FIELDS:
        target[field] = round(target.get(field, 0.0) + money(source.get(field)), 2)


def empty_totals() -> dict[str, float]:
    return {field: 0.0 for field in MONEY_FIELDS}


def build_quarter_entry(root: Path, year: int, quarter: int) -> dict[str, Any]:
    label = period_label(year, quarter)
    code = f"Q{quarter}"
    source_kind, report_dir, income_source = find_quarter_report_dir(root, year, quarter)
    entry: dict[str, Any] = {
        "code": code,
        "period": quarter_code(year, quarter),
        "period_label": label,
        "status": "MISSING",
        "source_kind": source_kind,
        "report_dir": str(report_dir) if report_dir else "",
        "income_source": income_source.name if income_source else "",
        "total": empty_totals(),
        "site_rows": [],
        "links": {},
        "push": {"status": "MISSING", "review_count": 0, "income_diff": 0.0, "fee_diff": 0.0, "profit_impact": 0.0},
    }
    if not income_source or not report_dir:
        return entry

    income_data = load_json(income_source)
    entry["status"] = "READY"
    entry["period_label"] = income_data.get("period_label") or label
    total = empty_totals()
    add_money_fields(total, income_data.get("total", {}))
    if not total["profit"] and total["income"]:
        total["profit"] = money(income_data.get("total", {}).get("profit"))
    total["cost_total"] = round(total["income"] - total["profit"], 2)
    total["profit_margin"] = round(total["profit"] / total["income"], 4) if total["income"] else None
    total["profit_status"] = profit_status(total["profit"])
    entry["total"] = total

    site_rows = []
    for row in income_data.get("rows", []):
        site_row = {
            "quarter": code,
            "period_label": entry["period_label"],
            "site_code": str(row.get("site_code") or row.get("platform") or "").strip() or "未识别",
            "platform": str(row.get("platform") or row.get("site_code") or "未识别").strip(),
            "store": str(row.get("store") or "").strip(),
            "company": str(row.get("company") or "").strip(),
        }
        add_money_fields(site_row, row)
        site_row["cost_total"] = round(site_row["income"] - site_row["profit"], 2)
        site_row["profit_margin"] = round(site_row["profit"] / site_row["income"], 4) if site_row["income"] else None
        site_row["profit_status"] = profit_status(site_row["profit"])
        site_rows.append(site_row)
    entry["site_rows"] = site_rows

    for candidate_name in (
        f"{entry['period_label']}网店收入数据_终版含VAT.html",
        f"{entry['period_label']}网店收入数据_终版.html",
    ):
        html_report = report_dir / candidate_name
        if html_report.exists():
            entry["links"]["accountant_html"] = html_report.name
            break
    tax_note = report_dir / f"{entry['period_label']}报送税务差异说明.html"
    if tax_note.exists():
        entry["links"]["tax_note"] = tax_note.name

    push_source = find_push_source(report_dir, entry["period_label"])
    if push_source:
        push_data = load_json(push_source)
        push_summary = {"status": "READY", "review_count": 0, "income_diff": 0.0, "fee_diff": 0.0, "profit_impact": 0.0}
        for comparison in push_data.get("comparisons", []):
            income_diff = money(comparison.get("diff_official_net_vs_self_income"))
            fee_diff = money(comparison.get("diff_official_fee_vs_self_fee"))
            push_summary["income_diff"] = round(push_summary["income_diff"] + income_diff, 2)
            push_summary["fee_diff"] = round(push_summary["fee_diff"] + fee_diff, 2)
            push_summary["profit_impact"] = round(push_summary["profit_impact"] + income_diff - fee_diff, 2)
            if comparison.get("status") == "REVIEW":
                push_summary["review_count"] += 1
        entry["push"] = push_summary
        html_push = report_dir / f"{entry['period_label']}亚马逊推送数据核对.html"
        if html_push.exists():
            entry["links"]["push_html"] = html_push.name
    return entry


def build_annual_data(root: str | Path = ROOT, year: int | None = None) -> dict[str, Any]:
    root = Path(root)
    year = year or load_year(root)
    quarters = [build_quarter_entry(root, year, quarter) for quarter in range(1, 5)]
    annual_total = empty_totals()
    site_totals: dict[str, dict[str, Any]] = {}
    detail_rows: list[dict[str, Any]] = []
    push_summary = {"review_count": 0, "income_diff": 0.0, "fee_diff": 0.0, "profit_impact": 0.0}

    for quarter in quarters:
        if quarter["status"] != "READY":
            continue
        add_money_fields(annual_total, quarter["total"])
        for row in quarter["site_rows"]:
            detail_rows.append(row)
            key = row["site_code"]
            if key not in site_totals:
                site_totals[key] = {
                    "site_code": key,
                    "platform": row.get("platform", key),
                    "store": row.get("store", ""),
                    "quarters": [],
                    **empty_totals(),
                }
            add_money_fields(site_totals[key], row)
            if quarter["code"] not in site_totals[key]["quarters"]:
                site_totals[key]["quarters"].append(quarter["code"])
        push = quarter.get("push", {})
        push_summary["review_count"] += int(push.get("review_count", 0))
        push_summary["income_diff"] = round(push_summary["income_diff"] + money(push.get("income_diff")), 2)
        push_summary["fee_diff"] = round(push_summary["fee_diff"] + money(push.get("fee_diff")), 2)
        push_summary["profit_impact"] = round(push_summary["profit_impact"] + money(push.get("profit_impact")), 2)

    annual_total["cost_total"] = round(annual_total["income"] - annual_total["profit"], 2)
    annual_total["profit_margin"] = round(annual_total["profit"] / annual_total["income"], 4) if annual_total["income"] else None
    annual_total["profit_status"] = profit_status(annual_total["profit"])
    for site in site_totals.values():
        site["cost_total"] = round(site["income"] - site["profit"], 2)
        site["profit_margin"] = round(site["profit"] / site["income"], 4) if site["income"] else None
        site["profit_status"] = profit_status(site["profit"])

    return {
        "year": year,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "quarters": quarters,
        "annual_total": annual_total,
        "site_totals": dict(sorted(site_totals.items())),
        "detail_rows": detail_rows,
        "push_summary": push_summary,
        "missing_quarters": [q["code"] for q in quarters if q["status"] != "READY"],
        "outputs": {
            "html": f"{year}年度经营总览.html",
            "json": f"{year}年度经营总览.source.json",
        },
    }


def safe_json(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False).replace("</", "<\\/")


def render_html(data: dict[str, Any]) -> str:
    year = data["year"]
    annual = data["annual_total"]
    ready_quarters = [q for q in data["quarters"] if q["status"] == "READY"]
    missing = "、".join(data["missing_quarters"]) or "无"
    site_options = sorted(data["site_totals"].values(), key=lambda row: row["site_code"])
    quarter_rows = [
        {
            "quarter": q["code"],
            "period_label": q["period_label"],
            "status": q["status"],
            **q["total"],
        }
        for q in data["quarters"]
    ]
    detail_rows = data["detail_rows"]
    site_rows = list(data["site_totals"].values())
    css = """
    :root{--bg:#f5f6fa;--panel:#fff;--ink:#172033;--muted:#667085;--line:#dce3ed;--accent:#2563eb;--good:#166534;--bad:#dc2626;--warn:#b45309}
    *{box-sizing:border-box}body{font-family:"Microsoft YaHei","Segoe UI",system-ui,sans-serif;background:var(--bg);color:var(--ink);margin:0;padding:28px}
    .wrap{max-width:1240px;margin:0 auto}.hero,.panel{background:var(--panel);border:1px solid var(--line);border-radius:8px;padding:20px;margin-bottom:16px}
    .hero h1{font-size:26px;margin:0 0 8px}.muted{color:var(--muted);line-height:1.6}.toolbar{display:flex;gap:12px;flex-wrap:wrap;align-items:end}
    label{display:block;font-size:13px;color:var(--muted);margin-bottom:5px}select{min-width:150px;border:1px solid var(--line);border-radius:6px;background:#fff;padding:8px 10px;font-size:14px}
    .metrics{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px}.metric{border:1px solid var(--line);border-radius:8px;background:#fbfdff;padding:14px;min-height:86px}
    .metric span{display:block;color:var(--muted);font-size:13px;margin-bottom:7px}.metric b{font-size:21px}.pos{color:var(--good)}.neg{color:var(--bad)}
    h2{font-size:18px;margin:0 0 12px}.status{display:inline-flex;border-radius:999px;padding:4px 9px;font-size:12px;font-weight:700}.ok{background:#dcfce7;color:#166534}.miss{background:#fee2e2;color:#991b1b}.review{background:#fef3c7;color:#92400e}
    .grid2{display:grid;grid-template-columns:1fr 1fr;gap:16px}.table-wrap{overflow:auto}table{width:100%;border-collapse:collapse;font-size:14px;min-width:760px}th,td{border-bottom:1px solid var(--line);padding:10px;text-align:left;vertical-align:top}
    th{background:#f8fafc;color:#475569}.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}.bar{height:8px;background:#e2e8f0;border-radius:999px;overflow:hidden}.bar>i{display:block;height:100%;background:#2563eb}
    .hint{border-left:3px solid #f59e0b;padding-left:10px;color:var(--muted);line-height:1.65}.empty{color:var(--muted);padding:16px}.links a{display:inline-block;margin-right:8px;color:var(--accent);text-decoration:none}
    @media(max-width:860px){body{padding:16px}.metrics,.grid2{grid-template-columns:1fr}.hero h1{font-size:22px}}
    """
    site_option_html = "".join(
        f'<option value="{html.escape(site["site_code"])}">{html.escape(site["platform"] or site["site_code"])}</option>'
        for site in site_options
    )
    script = f"""
    const annualTotal = {safe_json(annual)};
    const quarterRows = {safe_json(quarter_rows)};
    const siteRows = {safe_json(site_rows)};
    const detailRows = {safe_json(detail_rows)};
    const money = v => {{
      const n = Number(v || 0);
      const sign = n < 0 ? '-' : '';
      return sign + '¥' + Math.abs(n).toLocaleString('zh-CN', {{minimumFractionDigits:2, maximumFractionDigits:2}});
    }};
    const pct = v => v === null || v === undefined ? '-' : (Number(v) * 100).toFixed(1) + '%';
    function sumRows(rows) {{
      const total = {{income:0,purchase_cost:0,ad_fee:0,platform_fee:0,labor:0,worldfirst_fee:0,creditcard_fee:0,vat:0,profit:0}};
      for (const row of rows) for (const key of Object.keys(total)) total[key] += Number(row[key] || 0);
      total.cost_total = total.income - total.profit;
      total.profit_margin = total.income ? total.profit / total.income : null;
      return total;
    }}
    function rowHtml(row) {{
      const cls = Number(row.profit || 0) < 0 ? 'neg' : 'pos';
      return `<tr><td>${{row.quarter || ''}}</td><td>${{row.platform || row.site_code || ''}}</td><td class="num">${{money(row.income)}}</td><td class="num">${{money(row.ad_fee)}}</td><td class="num">${{money(row.platform_fee)}}</td><td class="num">${{money(row.vat)}}</td><td class="num ${{cls}}">${{money(row.profit)}}</td><td class="num">${{pct(row.profit_margin)}}</td></tr>`;
    }}
    function update() {{
      const quarter = document.getElementById('quarterFilter').value;
      const site = document.getElementById('siteFilter').value;
      let rows = detailRows.slice();
      if (quarter !== 'ALL') rows = rows.filter(row => row.quarter === quarter);
      if (site !== 'ALL') rows = rows.filter(row => row.site_code === site);
      const total = quarter === 'ALL' && site === 'ALL' ? annualTotal : sumRows(rows);
      document.getElementById('mIncome').textContent = money(total.income);
      document.getElementById('mCost').textContent = money(total.cost_total);
      document.getElementById('mProfit').textContent = money(total.profit);
      document.getElementById('mProfit').className = Number(total.profit || 0) < 0 ? 'neg' : 'pos';
      document.getElementById('mMargin').textContent = pct(total.profit_margin);
      document.getElementById('detailBody').innerHTML = rows.length ? rows.map(rowHtml).join('') : '<tr><td colspan="8" class="empty">当前筛选条件下暂无数据</td></tr>';
    }}
    document.addEventListener('DOMContentLoaded', () => {{
      document.getElementById('quarterFilter').addEventListener('change', update);
      document.getElementById('siteFilter').addEventListener('change', update);
      update();
    }});
    """
    quarter_table_rows = "".join(
        f"""<tr>
          <td>{html.escape(row["quarter"])}</td>
          <td>{html.escape(row["period_label"])}</td>
          <td><span class="status {'ok' if row['status'] == 'READY' else 'miss'}">{'已加载' if row['status'] == 'READY' else '待补数据'}</span></td>
          <td class="num">{fmt_money(row.get("income"))}</td>
          <td class="num {'neg' if money(row.get("profit")) < 0 else 'pos'}">{fmt_money(row.get("profit"))}</td>
          <td class="num">{fmt_pct(row.get("profit_margin"))}</td>
        </tr>"""
        for row in quarter_rows
    )
    site_table_rows = "".join(
        f"""<tr>
          <td>{html.escape(site['site_code'])}</td>
          <td>{html.escape(site.get('platform') or site['site_code'])}</td>
          <td>{html.escape('、'.join(site.get('quarters', [])))}</td>
          <td class="num">{fmt_money(site.get('income'))}</td>
          <td class="num">{fmt_money(site.get('cost_total'))}</td>
          <td class="num {'neg' if money(site.get('profit')) < 0 else 'pos'}">{fmt_money(site.get('profit'))}</td>
          <td class="num">{fmt_pct(site.get('profit_margin'))}</td>
        </tr>"""
        for site in site_rows
    )
    push = data["push_summary"]
    return f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{year}年度经营总览</title><style>{css}</style></head>
<body><div class="wrap">
  <section class="hero">
    <h1>{year}年度经营总览</h1>
    <p class="muted">生成时间：{html.escape(data['generated_at'])} · 已加载 {len(ready_quarters)}/4 个季度 · 待补：{html.escape(missing)}</p>
  </section>
  <section class="panel">
    <div class="toolbar">
      <div><label for="quarterFilter">期间</label><select id="quarterFilter"><option value="ALL">全年</option><option value="Q1">Q1</option><option value="Q2">Q2</option><option value="Q3">Q3</option><option value="Q4">Q4</option></select></div>
      <div><label for="siteFilter">站点</label><select id="siteFilter"><option value="ALL">全部站点</option>{site_option_html}</select></div>
    </div>
  </section>
  <section class="metrics">
    <div class="metric"><span>综合收入</span><b id="mIncome">{fmt_money(annual.get('income'))}</b></div>
    <div class="metric"><span>综合成本费用</span><b id="mCost">{fmt_money(annual.get('cost_total'))}</b></div>
    <div class="metric"><span>净利润</span><b id="mProfit" class="{'neg' if money(annual.get('profit')) < 0 else 'pos'}">{fmt_money(annual.get('profit'))}</b></div>
    <div class="metric"><span>净利率</span><b id="mMargin">{fmt_pct(annual.get('profit_margin'))}</b></div>
  </section>
  <section class="panel">
    <h2>年度口径说明</h2>
    <p class="hint">年度页只汇总每个季度已经生成并校验过的“网店收入数据_终版含VAT.source.json”和“亚马逊推送数据核对.source.json”。Q2/Q3/Q4 数据放进对应季度文件夹并生成季度报表后，再运行本脚本即可纳入年度总览。</p>
  </section>
  <section class="grid2">
    <div class="panel">
      <h2>季度状态</h2>
      <div class="table-wrap"><table><thead><tr><th>季度</th><th>期间</th><th>状态</th><th>收入</th><th>利润</th><th>净利率</th></tr></thead><tbody>{quarter_table_rows}</tbody></table></div>
    </div>
    <div class="panel">
      <h2>亚马逊推送差异累计</h2>
      <p class="muted">需复核项：{push['review_count']}；官方净收入差异：{fmt_money(push['income_diff'])}；官方费用差异：{fmt_money(push['fee_diff'])}；利润口径影响：{fmt_money(push['profit_impact'])}</p>
      <p class="hint">该项用于年度留档复核，不直接替代账务收入和费用口径。</p>
    </div>
  </section>
  <section class="panel">
    <h2>站点年度汇总</h2>
    <div class="table-wrap"><table><thead><tr><th>站点代码</th><th>站点</th><th>覆盖季度</th><th>收入</th><th>成本费用</th><th>利润</th><th>净利率</th></tr></thead><tbody>{site_table_rows or '<tr><td colspan="7" class="empty">暂无站点数据</td></tr>'}</tbody></table></div>
  </section>
  <section class="panel">
    <h2>筛选明细</h2>
    <div class="table-wrap"><table><thead><tr><th>季度</th><th>站点</th><th>收入</th><th>广告费</th><th>平台费</th><th>VAT</th><th>利润</th><th>净利率</th></tr></thead><tbody id="detailBody"></tbody></table></div>
  </section>
</div><script>{script}</script></body></html>"""


def write_annual_dashboard(root: str | Path = ROOT, year: int | None = None) -> dict[str, Any]:
    root = Path(root)
    data = build_annual_data(root, year)
    report_dir = root / REPORT_DIR_NAME
    report_dir.mkdir(parents=True, exist_ok=True)
    (report_dir / data["outputs"]["json"]).write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    (report_dir / data["outputs"]["html"]).write_text(render_html(data), encoding="utf-8")
    return data


def main() -> None:
    data = write_annual_dashboard(ROOT)
    out = ROOT / REPORT_DIR_NAME / data["outputs"]["html"]
    ready = sum(1 for q in data["quarters"] if q["status"] == "READY")
    print(f"[DONE] {out}")
    print(f"[CHECK] year={data['year']} quarters={ready}/4 income={fmt_money(data['annual_total']['income'])} profit={fmt_money(data['annual_total']['profit'])}")


if __name__ == "__main__":
    main()
