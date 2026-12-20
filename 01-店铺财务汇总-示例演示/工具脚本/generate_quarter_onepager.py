# -*- coding: utf-8 -*-
"""季度一页通：把本季度全部报表整合成一份自包含 HTML，双击一次看完整季。

内容（按阅读顺序）：
  1. 核心指标卡 + 各站点明细（读 网店收入数据_终版*.source.json）
  2. 税务自查证据链说明.md 正文重排（如存在）
  3. 其余全部报表 iframe srcdoc 内嵌——单文件离线可开，各报表样式互不干扰

只新增一份《<期间标签>一页通.html》，不移动、不修改任何现有报表。
generate_all 命令链最后一步自动重生成。

用法（技能包根目录）：
  python 工具脚本/generate_quarter_onepager.py            # 按 config 当前期间
  python 工具脚本/generate_quarter_onepager.py --period 2026Q3
"""

from __future__ import annotations

import argparse
import html
import json
import re
import sys
from datetime import datetime
from pathlib import Path

ROOT = Path.cwd()
if str(ROOT / "工具脚本") not in sys.path:
    sys.path.insert(0, str(ROOT / "工具脚本"))

from quarter_close import current_period_key, load_config, parse_period, report_root  # noqa: E402

if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")

# 内嵌报表的阅读顺序：按文件名关键词匹配（找不到自动跳过；交付表已原生渲染，不再内嵌）
EMBED_ORDER = [
    ("财务外包数据汇总表", "财务外包数据汇总"),
    ("美国站财务汇总表", "美国站 · 综合财务汇总表"),
    ("美国站分项费用汇总表", "美国站 · 分项费用汇总"),
    ("英国站财务汇总表", "英国站 · 综合财务汇总表"),
    ("英国站分项费用汇总表", "英国站 · 分项费用汇总"),
    ("德国站财务汇总表", "德国站 · 综合财务汇总表"),
    ("德国站分项费用汇总表", "德国站 · 分项费用汇总"),
    ("国内对公流水总表", "国内对公流水总表"),
    ("万里汇资金看板", "万里汇资金流转看板"),
    ("信用卡亚马逊专项扣款看板", "信用卡亚马逊专项扣款看板"),
    ("季度结账状态总控", "季度结账状态总控"),
]

COST_ITEMS = [
    ("purchase_cost", "采购/物流"),
    ("ad_fee", "广告费"),
    ("platform_fee", "平台费"),
    ("labor", "人工"),
    ("reimbursement_fee", "公司报销"),
    ("worldfirst_fee", "万里汇费"),
    ("creditcard_fee", "信用卡费"),
    ("amazon_support_fee", "亚马逊支持费"),
    ("vat", "VAT"),
]


def find_report(report_path: Path, keyword: str) -> Path | None:
    hits = [p for p in report_path.glob(f"*{keyword}*.html") if "一页通" not in p.name and p.name != "index.html"]
    return min(hits, key=lambda p: len(p.name)) if hits else None


def inline_md(text: str) -> str:
    text = html.escape(text)
    return re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", text)


def md_table(rows: list[str]) -> str:
    parsed = []
    for row in rows:
        cells = [c.strip() for c in row.strip().strip("|").split("|")]
        if cells and all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
            continue
        if any(cells):
            parsed.append(cells)
    if not parsed:
        return ""
    head = parsed[0]
    body = parsed[1:]
    th = "".join(f"<th>{inline_md(c)}</th>" for c in head)
    trs = "".join("<tr>" + "".join(f"<td>{inline_md(c)}</td>" for c in row) + "</tr>" for row in body)
    return f"<table><thead><tr>{th}</tr></thead><tbody>{trs}</tbody></table>"


def md_to_html(md_text: str) -> str:
    out: list[str] = []
    in_list = False

    def close_list() -> None:
        nonlocal in_list
        if in_list:
            out.append("</ul>")
            in_list = False

    lines = md_text.split("\n")
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip():
            close_list()
        elif line.startswith("### "):
            close_list()
            out.append(f"<h4>{inline_md(line[4:])}</h4>")
        elif line.startswith("## "):
            close_list()
            out.append(f"<h3>{inline_md(line[3:])}</h3>")
        elif line.startswith("# "):
            close_list()
            out.append(f"<h2>{inline_md(line[2:])}</h2>")
        elif line.lstrip().startswith("|"):
            block = []
            while i < len(lines) and lines[i].lstrip().startswith("|"):
                block.append(lines[i].strip())
                i += 1
            close_list()
            out.append(md_table(block))
            continue
        elif re.match(r"^\s*[-*] ", line):
            if not in_list:
                out.append("<ul>")
                in_list = True
            out.append(f"<li>{inline_md(re.sub(r'^\s*[-*] ', '', line))}</li>")
        elif line.startswith("> "):
            close_list()
            out.append(f"<blockquote>{inline_md(line[2:])}</blockquote>")
        else:
            close_list()
            out.append(f"<p>{inline_md(line)}</p>")
        i += 1
    close_list()
    return "\n".join(out)


def kpi_section(report_path: Path) -> tuple[str, str]:
    """核心指标卡 + 站点明细表。返回 (HTML, 期间标签)。"""
    src = next(report_path.glob("*网店收入数据_终版*.source.json"), None)
    if src is None:
        return "<p class='muted'>未找到交付表数据源（网店收入数据 source.json）。</p>", ""
    data = json.loads(src.read_text(encoding="utf-8"))
    label = str(data.get("period_label") or "")
    total = data.get("total") or {}
    rows = data.get("rows") or []

    income = float(total.get("income") or 0)
    profit = float(total.get("profit") or 0)
    cards = [
        ("收入合计（人民币）", f"{income:,.2f}", "pos"),
        ("利润合计（人民币）", f"{profit:,.2f}", "pos" if profit >= 0 else "neg"),
    ]
    for key, lab in COST_ITEMS:
        value = float(total.get(key) or 0)
        if value:
            cards.append((lab, f"{value:,.2f}", "cost"))

    month_keys = ["jan", "feb", "mar"]
    # 月列表头按期间推导真实月份（如 2026Q3 → 7月/8月/9月），不用"第1月"通用标签
    m_quarter = re.search(r"Q([1-4])", label)
    first_month = (int(m_quarter.group(1)) - 1) * 3 + 1 if m_quarter else 1
    month_labels = [f"{first_month + i}月" for i in range(3)]
    month_header = "".join(f'<th class="num">{html.escape(lab)}</th>' for lab in month_labels)
    site_rows = "".join(
        "<tr><td>{}</td><td>{}</td>{}</tr>".format(
            html.escape(str(r.get("platform") or "")),
            html.escape(str(r.get("company") or "")),
            "".join(f"<td class='num'>{float(r.get(k) or 0):,.2f}</td>" for k in month_keys)
            + f"<td class='num strong'>{float(r.get('income') or 0):,.2f}</td>"
            + f"<td class='num {'pos' if float(r.get('profit') or 0) >= 0 else 'neg'}'>{float(r.get('profit') or 0):,.2f}</td>",
        )
        for r in rows
    )
    total_row = (
        "<tr class='total'><td>合计</td><td></td>"
        + "".join(f"<td class='num strong'>{float(total.get(k) or 0):,.2f}</td>" for k in month_keys)
        + f"<td class='num strong'>{income:,.2f}</td>"
        + f"<td class='num strong'>{profit:,.2f}</td></tr>"
    )
    body = f"""
<div class="cards">{''.join(f'<div class="card"><div class="lab">{html.escape(lab)}</div><div class="val {cls}">{val}</div></div>' for lab, val, cls in cards)}</div>
<table>
  <thead><tr><th>站点</th><th>执照主体</th>{month_header}</tr></thead>
  <tbody>{site_rows}{total_row}</tbody>
</table>
<p class="muted">金额均为人民币（按 config 月均中间价折算）；完整口径与勾稽见下方各报表。</p>
"""
    return body, label


CSS = """
:root { --line:#e3e6ea; --ink:#1c2733; --muted:#68727e; --blue:#1a66c2; --green:#0e8a4d; --red:#c0392b; }
* { box-sizing: border-box; }
body { margin:0; font-family:"Microsoft YaHei","PingFang SC",system-ui,sans-serif; color:var(--ink); background:#f5f6f8; }
nav { position:sticky; top:0; z-index:9; background:#ffffffee; backdrop-filter:blur(6px); border-bottom:1px solid var(--line); padding:10px 18px; }
nav a { margin-right:14px; color:var(--blue); text-decoration:none; font-size:13px; white-space:nowrap; }
header { padding:22px 18px 6px; }
header h1 { margin:0 0 4px; font-size:22px; }
header .sub { color:var(--muted); font-size:12px; }
main { padding:0 18px 40px; }
section { background:#fff; border:1px solid var(--line); border-radius:10px; padding:18px; margin:16px 0; }
h2 { margin:0 0 12px; font-size:17px; border-left:4px solid var(--blue); padding-left:10px; }
h3 { font-size:15px; margin:18px 0 8px; }
h4 { font-size:14px; margin:14px 0 6px; }
.cards { display:flex; flex-wrap:wrap; gap:10px; margin-bottom:14px; }
.card { min-width:150px; background:#f8f9fb; border:1px solid var(--line); border-radius:8px; padding:10px 14px; }
.card .lab { font-size:12px; color:var(--muted); }
.card .val { font-size:18px; font-weight:700; margin-top:4px; }
.val.pos { color:var(--green); } .val.neg { color:var(--red); } .val.cost { color:var(--ink); }
table { border-collapse:collapse; width:100%; font-size:13px; margin:8px 0; }
th, td { border:1px solid var(--line); padding:6px 9px; text-align:left; }
thead th { background:#f0f3f7; }
td.num, th.num { text-align:right; font-variant-numeric:tabular-nums; }
tr.total td { background:#f8f9fb; font-weight:700; }
td.strong, th.strong { font-weight:700; }
td.pos { color:var(--green); } td.neg { color:var(--red); }
.muted { color:var(--muted); font-size:12px; }
blockquote { margin:6px 0; padding:6px 12px; border-left:3px solid var(--line); color:var(--muted); font-size:12px; }
iframe { width:100%; height:1200px; border:1px solid var(--line); border-radius:8px; background:#fff; }
"""


def build_page(report_path: Path) -> None:
    config = load_config(ROOT) or {}
    period = current_period_key(ROOT)
    parsed = parse_period({**config, "period": period})
    year, quarter = parsed if parsed else (0, 0)
    label = f"{year}年Q{quarter}" if year else (period or "")

    kpi_html, src_label = kpi_section(report_path)
    label = src_label or label

    sections: list[tuple[str, str]] = [("kpi", "核心指标")]
    nav = ['<a href="#kpi">核心指标</a>']

    evidence = report_path / "税务自查证据链说明.md"
    if evidence.exists():
        sections.append(("evidence", "税务自查证据链"))
        nav.append('<a href="#evidence">证据链说明</a>')

    embeds: list[str] = []
    nav_items: list[str] = []
    for idx, (keyword, title) in enumerate(EMBED_ORDER):
        f = find_report(report_path, keyword)
        if f is None:
            continue
        doc = html.escape(f.read_text(encoding="utf-8"), quote=True)
        embeds.append(
            f'<iframe class="onepager" srcdoc="{doc}" title="{html.escape(title)}" loading="lazy"></iframe>'
        )
        anchor = f"embed-{idx}"
        sections.append((anchor, title))
        nav_items.append(f'<a href="#{anchor}">{html.escape(title)}</a>')

    nav_html = nav + nav_items

    evidence_html = ""
    if evidence.exists():
        evidence_html = f'<div class="md">{md_to_html(evidence.read_text(encoding="utf-8"))}</div>'

    parts = [
        f"<!DOCTYPE html><html lang='zh'><head><meta charset='utf-8'>"
        f"<meta name='viewport' content='width=device-width, initial-scale=1'>"
        f"<title>{html.escape(label)}一页通</title><style>{CSS}</style></head><body>",
        f"<nav>{''.join(nav_html)}</nav>",
        f"<header><h1>{html.escape(label)} 一页通 · {html.escape(str(config.get('company_legal') or config.get('company') or ''))}</h1>"
        f"<div class='sub'>整合版：全部报表合并在本页，按目录跳转或直接下滚 · 生成时间 {datetime.now():%Y-%m-%d %H:%M} · 原始报表文件未改动</div></header>",
        "<main>",
        f"<section id='kpi'><h2>核心指标</h2>{kpi_html}</section>",
    ]
    if evidence_html:
        parts.append(f"<section id='evidence'><h2>税务自查证据链</h2>{evidence_html}</section>")
    for (anchor, title), frame in zip(sections[2:], embeds):
        parts.append(f"<section id='{anchor}'><h2>{html.escape(title)}</h2>{frame}</section>")
    parts.append(
        "</main><script>"
        "document.querySelectorAll('iframe.onepager').forEach(function(f){"
        "f.addEventListener('load',function(){try{"
        "var h=f.contentDocument.documentElement.scrollHeight;"
        "if(h>300){f.style.height=(h+30)+'px';}"
        "}catch(e){}});});"
        "</script></body></html>"
    )

    out = report_path / f"{label}一页通.html"
    out.write_text("".join(parts), encoding="utf-8")
    print(f"[DONE] 季度一页通已生成：{out}")


def main() -> None:
    parser = argparse.ArgumentParser(description="生成本季度一页通（全部报表整合版）")
    parser.add_argument("--period", help="如 2026Q3；不填用 config 当前期间")
    args = parser.parse_args()

    config = load_config(ROOT) or {}
    period = args.period or current_period_key(ROOT)
    if args.period:
        parsed = parse_period({**config, "period": args.period})
        if not parsed:
            raise SystemExit(f"[ERROR] 无法解析期间：{args.period}")
        year, quarter = parsed
        report_path = report_root(ROOT) / f"{year}Q{quarter}"
    else:
        if not period:
            raise SystemExit("[ERROR] 无法确定期间：config.yaml 缺 period，也未用 --period 指定")
        report_path = report_root(ROOT) / period
    if not report_path.exists():
        raise SystemExit(f"[ERROR] 报表目录不存在：{report_path}")
    build_page(report_path)


if __name__ == "__main__":
    main()
