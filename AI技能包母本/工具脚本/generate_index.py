# -*- coding: utf-8 -*-
"""扫描 生成报表/ 目录，生成一个 index.html 汇总入口页，链接本期全部报表。
在技能包根目录下运行：python 工具脚本/generate_index.py"""
import os
import html as html_lib
import re
import sys
from datetime import datetime
from pathlib import Path

from quarter_close import build_quarter_close_status, report_dir, report_root, render_index_status_panel

if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")

PERIOD_LABEL = os.environ.get("PERIOD_LABEL", "2026年Q1")  # 跟随 config.yaml
ROOT = Path(os.getcwd())
REPORT_ROOT = report_root(ROOT)
REPORT_DIR = str(report_dir(ROOT))

# 报表分组：按关键词把文件归到不同板块
GROUPS = [
    ("年度经营总览", ["年度经营总览"]),
    ("季度结账状态总控", ["季度结账状态总控"]),
    ("站点财务汇总", ["财务汇总表"]),
    ("站点分项费用", ["分项费用汇总表"]),
    ("国内资金 / 费用", ["对公流水", "信用卡", "万里汇"]),
    ("数据明细 / 审计包", ["财务外包数据汇总表"]),
    ("发给外包财务的数据", ["网店收入数据"]),
    ("亚马逊推送数据核对", ["亚马逊推送数据核对", "亚马逊推送两次版本对比", "报送税务差异说明"]),
]


def classify(fname):
    for title, kws in GROUPS:
        if any(k in fname for k in kws):
            return title
    return "其他报表"


def display_name(name):
    stem = os.path.splitext(name)[0]
    stem = stem.replace("_终版含VAT", "").replace("_终版", "").replace("含VAT", "")
    return stem


def write_root_index(root_dir: Path, current_dir: Path, period_label: str, now: str) -> None:
    quarter_dirs = sorted(
        p for p in root_dir.iterdir()
        if p.is_dir() and re.fullmatch(r"\d{4}Q[1-4]", p.name)
    )
    quarter_items = ""
    for folder in quarter_dirs:
        index_path = folder / "index.html"
        href = f"{folder.name}/index.html" if index_path.exists() else f"{folder.name}/"
        marker = "（当前）" if folder.resolve() == current_dir.resolve() else ""
        quarter_items += f'<li><a href="{html_lib.escape(href)}">{html_lib.escape(folder.name)} {marker}</a></li>\n'

    root_files = sorted(
        p for p in root_dir.iterdir()
        if p.is_file()
        and p.name != "index.html"
        and (p.suffix.lower() in {".html", ".xlsx"})
    )
    root_items = "".join(
        f'<li><a href="{html_lib.escape(p.name)}">{html_lib.escape(display_name(p.name))}</a></li>\n'
        for p in root_files
    )

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>店铺财务报表总入口</title>
<style>
  :root {{ --bg:#f5f6fa; --card:#fff; --ink:#1e293b; --muted:#64748b; --line:#e2e8f0; --accent:#2563eb; }}
  * {{ box-sizing:border-box; }}
  body {{ font-family:'Segoe UI','Microsoft YaHei',system-ui,sans-serif; background:var(--bg); color:var(--ink); margin:0; padding:40px 20px; }}
  .wrap {{ max-width:980px; margin:0 auto; }}
  header {{ margin-bottom:22px; }}
  h1 {{ font-size:1.8rem; margin:0 0 8px; }}
  p {{ color:var(--muted); margin:0; }}
  section {{ background:var(--card); border:1px solid var(--line); border-radius:8px; padding:20px 24px; margin-bottom:18px; }}
  h2 {{ font-size:1.05rem; margin:0 0 12px; color:var(--accent); }}
  ul {{ list-style:none; padding:0; margin:0; }}
  li {{ border-bottom:1px solid var(--line); }}
  li:last-child {{ border-bottom:none; }}
  a {{ display:block; padding:11px 2px; color:var(--ink); text-decoration:none; }}
  a:hover {{ color:var(--accent); }}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>店铺财务报表总入口</h1>
    <p>当前配置：{html_lib.escape(period_label)} · 生成时间 {html_lib.escape(now)}</p>
  </header>
  <section>
    <h2>季度报表文件夹</h2>
    <ul>{quarter_items or '<li><span>暂无季度文件夹</span></li>'}</ul>
  </section>
  <section>
    <h2>通用模板 / 年度报表</h2>
    <ul>{root_items or '<li><span>暂无根目录报表</span></li>'}</ul>
  </section>
</div>
</body>
</html>"""
    (root_dir / "index.html").write_text(html, encoding="utf-8")


def main():
    if not os.path.isdir(REPORT_DIR):
        print(f"[跳过] 未找到当前季度报表目录：{REPORT_DIR}")
        return

    close_status = build_quarter_close_status(Path(os.getcwd()))
    period_label = close_status["period_label"]
    status_panel = render_index_status_panel(close_status)

    report_files = sorted(
        f for f in os.listdir(REPORT_DIR)
        if (f.lower().endswith(".html") or f.lower().endswith(".xlsx"))
        and f != "index.html"
        and not f.endswith(".source.xlsx")
    )
    if not report_files:
        print("[跳过] 当前季度报表目录下暂无报表文件，无需生成入口页。")
        return

    grouped = {}
    for f in report_files:
        grouped.setdefault(classify(f), []).append(f)

    order = [g[0] for g in GROUPS] + ["其他报表"]
    now = datetime.now().strftime("%Y-%m-%d %H:%M")

    cards = ""
    for grp in order:
        files = grouped.get(grp)
        if not files:
            continue
        items = "".join(
            f'<li><a href="{f}">{display_name(f)}'
            f'{"（Excel）" if f.lower().endswith(".xlsx") else ""}</a></li>\n'
            for f in files
        )
        cards += f'''
        <section class="group">
            <h2>{grp}</h2>
            <ul>{items}</ul>
        </section>'''

    html = f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{period_label} 店铺财务报表总览</title>
<style>
  :root {{ --bg:#f5f6fa; --card:#fff; --ink:#1e293b; --muted:#64748b; --line:#e2e8f0; --accent:#4f46e5; }}
  * {{ box-sizing:border-box; }}
  body {{ font-family:'Segoe UI',system-ui,-apple-system,sans-serif; background:var(--bg); color:var(--ink); margin:0; padding:40px 20px; }}
  .wrap {{ max-width:1120px; margin:0 auto; }}
  header {{ text-align:center; margin-bottom:28px; }}
  header h1 {{ font-size:2rem; font-weight:800; margin:0 0 8px; }}
  header p {{ color:var(--muted); margin:0; }}
  .close-status {{ background:var(--card); border:1px solid var(--line); border-radius:8px; padding:22px; margin-bottom:24px; }}
  .close-status-head {{ display:flex; align-items:flex-start; justify-content:space-between; gap:16px; margin-bottom:18px; }}
  .close-status h2 {{ font-size:1.25rem; margin:0 0 6px; color:var(--ink); }}
  .close-status p {{ color:var(--muted); margin:0; line-height:1.55; }}
  .status-grid {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:14px; }}
  .status-card {{ border:1px solid var(--line); border-radius:8px; padding:14px; background:#fbfdff; }}
  .status-card-head {{ display:flex; align-items:center; justify-content:space-between; gap:10px; margin-bottom:8px; }}
  .status-card h3 {{ font-size:1rem; margin:0; }}
  .status-links {{ display:flex; flex-wrap:wrap; gap:8px; margin-top:10px; }}
  .status-links a {{ font-size:.86rem; color:var(--accent); text-decoration:none; border:1px solid #c7d2fe; border-radius:999px; padding:4px 9px; background:#eef2ff; }}
  .status-badge {{ display:inline-flex; align-items:center; border-radius:999px; padding:5px 10px; font-size:.82rem; font-weight:700; white-space:nowrap; }}
  .status-badge.ok {{ background:#dcfce7; color:#166534; }}
  .status-badge.warn {{ background:#fef3c7; color:#92400e; }}
  .status-badge.bad {{ background:#fee2e2; color:#991b1b; }}
  .business-summary {{ border:1px solid var(--line); border-radius:8px; background:#fff; padding:16px; margin-bottom:18px; }}
  .business-head {{ display:flex; align-items:flex-start; justify-content:space-between; gap:16px; margin-bottom:14px; }}
  .business-head h3 {{ font-size:1.08rem; margin:0 0 6px; color:var(--ink); }}
  .profit-pill {{ display:inline-flex; border-radius:999px; padding:5px 12px; font-weight:700; white-space:nowrap; }}
  .profit-pill.gain {{ background:#dcfce7; color:#166534; }}
  .profit-pill.loss {{ background:#fee2e2; color:#991b1b; }}
  .metric-grid {{ display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:12px; }}
  .metric {{ border:1px solid var(--line); border-radius:8px; background:#fbfdff; padding:12px; }}
  .metric span {{ display:block; color:var(--muted); font-size:.82rem; margin-bottom:6px; }}
  .metric b {{ font-size:1.12rem; }}
  .pos {{ color:#166534; }}
  .neg {{ color:#dc2626; }}
  .cost-line,.attention-line,.summary-note {{ color:var(--muted); font-size:.9rem; line-height:1.55; margin-top:12px; }}
  .attention-line {{ border-left:3px solid #f59e0b; padding-left:10px; }}
  .site-table-wrap {{ overflow:auto; margin-top:14px; }}
  .site-table {{ width:100%; border-collapse:collapse; font-size:.9rem; min-width:760px; }}
  .site-table th,.site-table td {{ border-bottom:1px solid var(--line); padding:9px 10px; text-align:left; }}
  .site-table th {{ background:#f8fafc; color:#475569; }}
  .site-table .num {{ text-align:right; font-variant-numeric:tabular-nums; }}
  .group {{ background:var(--card); border:1px solid var(--line); border-radius:16px; padding:20px 24px; margin-bottom:20px; }}
  .group h2 {{ font-size:1.05rem; margin:0 0 12px; color:var(--accent); }}
  .group ul {{ list-style:none; margin:0; padding:0; }}
  .group li {{ border-bottom:1px solid var(--line); }}
  .group li:last-child {{ border-bottom:none; }}
  .group a {{ display:block; padding:12px 4px; color:var(--ink); text-decoration:none; font-size:1rem; transition:color .15s; }}
  .group a:hover {{ color:var(--accent); }}
  footer {{ text-align:center; color:var(--muted); font-size:.85rem; margin-top:24px; }}
  @media(max-width:760px) {{ .status-grid,.metric-grid {{ grid-template-columns:1fr; }} .close-status-head,.business-head {{ display:block; }} .close-status-head>.status-badge,.business-head>.profit-pill {{ margin-top:10px; }} }}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>{period_label} 店铺财务报表总览</h1>
    <p>共 {len(report_files)} 份报表/表格 · 生成于 {now}</p>
  </header>
  {status_panel}
  {cards}
  <footer>由「店铺财务汇总系统」自动生成 · 点击任一报表用浏览器查看</footer>
</div>
</body>
</html>'''

    out = os.path.join(REPORT_DIR, "index.html")
    with open(out, "w", encoding="utf-8") as f:
        f.write(html)
    write_root_index(REPORT_ROOT, Path(REPORT_DIR), period_label, now)
    print(f"[DONE] 已生成入口页（{len(report_files)} 份报表/表格）：{out}")


if __name__ == "__main__":
    main()
