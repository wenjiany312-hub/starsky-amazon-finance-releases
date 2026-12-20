import html as _html
import pandas as pd
import glob
import os
import datetime
from collections import defaultdict


def html_escape(value) -> str:
    return _html.escape(str(value))


# ╔══════════════════════════════════════════════════════════════╗
# ║  ★ 分类规则区 —— 权威来源是 config.yaml 的 domestic_rules    ║
# ║  本脚本启动时会自动从 config.yaml 读取分类规则/特殊备注/期间， ║
# ║  下面这几行只是 config 缺失时的兜底默认，改规则请改 config！  ║
# ╚══════════════════════════════════════════════════════════════╝
PERIOD_LABEL = "2026年Q1"   # config 无 period_label 时的兜底

CATEGORY_KEYWORDS = {
    # 以下关键词均为示例，正式关键词在 config.yaml 的 domestic_rules.categories 维护
    "物流成本": ["物流", "货运", "供应链"],
    "进货成本": ["采购", "塑料", "卫生用品"],
    "工资": [],
    "人工及运营费用": ["记账", "管理", "暂收款", "工资"],
}

# 特殊流水备注：按 对方户名+金额(+日期YYYYMMDD) 精确匹配，替换交易摘要
SPECIAL_REMARKS = [
    # 示例：{"name": "张三", "amount": 15000.0, "date": "20260103", "desc": "12月工资"},
]

# ── 从 config.yaml 覆盖上面三项（取不到就用上面的内置默认） ──
try:
    from pathlib import Path as _Path
    from quarter_close import load_config as _load_config
    from quarter_close import data_dir_with_audit as _data_dir_with_audit
    from quarter_close import print_data_dir_audit as _print_data_dir_audit
    from quarter_close import report_dir as _report_dir
    _cfg = _load_config(_Path(os.getcwd()))
    _pl = _cfg.get("period_label")
    if _pl:
        PERIOD_LABEL = str(_pl)
    _rules = _cfg.get("domestic_rules") or {}
    _cats = _rules.get("categories")
    if isinstance(_cats, dict) and _cats:
        CATEGORY_KEYWORDS = {str(k): list(v) for k, v in _cats.items()}
    _sr = _rules.get("special_remarks")
    if isinstance(_sr, list) and _sr:
        SPECIAL_REMARKS = _sr
except Exception:
    _Path = None
    _data_dir_with_audit = None
    _print_data_dir_audit = None
    _report_dir = None

def parse_amount(val):
    if pd.isna(val): return 0.0
    s = str(val).replace(',', '').strip()
    if s.startswith('+'): return 0.0
    if s.startswith('-'):
        try: return float(s.replace('-', ''))
        except: return 0.0
    return 0.0

def parse_positive_amount(val):
    if pd.isna(val):
        return 0.0
    s = str(val).replace(',', '').strip()
    if not s:
        return 0.0
    try:
        return abs(float(s))
    except Exception:
        return 0.0

def parse_signed_amount(val):
    """借方发生额带符号解析：正=支出，负=银行冲回/退款（参与轧平，禁止 abs）。"""
    if pd.isna(val):
        return 0.0
    s = str(val).replace(',', '').strip()
    if not s:
        return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0

def read_clean_cell(row, *keys):
    """按优先级取列值，NaN/空串归一为空字符串（避免 str(nan)='nan' 混进报表）。"""
    for k in keys:
        if k in row.index:
            v = row[k]
            if not pd.isna(v):
                s = str(v).strip()
                if s:
                    return s
    return ''

def read_bank_excel(path):
    preview = pd.read_excel(path, header=None, nrows=10)
    header_row = None
    required = {"交易时间", "借/贷"}
    for idx, row in preview.iterrows():
        values = {str(v).strip() for v in row.tolist() if not pd.isna(v)}
        if required.issubset(values) and ("借方发生额" in values or "借/贷发生额" in values):
            header_row = idx
            break
    if header_row is None:
        header_row = 3
    return pd.read_excel(path, header=header_row)

def generate_report():
    if _data_dir_with_audit:
        bank_dir_path, strays = _data_dir_with_audit(_Path(os.getcwd()), "国内数据", "银行流水")
        _print_data_dir_audit(bank_dir_path, strays, "银行流水")
        bank_dir = str(bank_dir_path)
    else:
        bank_dir = os.path.join("国内数据", "银行流水")
    files = sorted(glob.glob(os.path.join(bank_dir, "*.xls"))
                   + glob.glob(os.path.join(bank_dir, "*.xlsx")))
    
    records = []
    total_expense = 0.0
    category_totals = {cat: 0.0 for cat in CATEGORY_KEYWORDS}
    payee_totals = defaultdict(float)
    payee_category = {}
    
    for f in files:
        if not os.path.isfile(f): continue
        df = read_bank_excel(f)
        for idx, row in df.iterrows():
            name = read_clean_cell(row, '对方户名', '对方单位名称')
            if '打印方式' in name:
                continue
            if not name:
                name = read_clean_cell(row, '摘要') or '（无户名）'

            if '借方发生额' in df.columns:
                expense = parse_signed_amount(row.get('借方发生额'))
            else:
                expense = parse_amount(row.get('借/贷发生额'))

            if expense != 0:
                category = "未分类支出"
                for cat, kws in CATEGORY_KEYWORDS.items():
                    if any(k in name for k in kws):
                        category = cat
                        break
                    
                desc = str(row.get('摘要', ''))
                date_value = row.get('日期', row.get('交易时间', ''))
                if hasattr(date_value, 'strftime'):
                    date_str = date_value.strftime('%Y%m%d')
                else:
                    date_str = str(date_value).replace('.0', '').replace('-', '')[:8]
                for sp in SPECIAL_REMARKS:
                    if sp.get("name") == name and abs(expense - float(sp.get("amount", 0))) < 0.01 \
                            and (not sp.get("date") or str(sp["date"]) == date_str):
                        desc = str(sp.get("desc", desc))
                        if sp.get("category"):
                            category = str(sp["category"])
                        break

                records.append({
                    "Date": date_str,
                    "Name": name,
                    "Amount": expense,
                    "Category": category,
                    "Desc": desc
                })
                
                if category in category_totals:
                    category_totals[category] += expense
                else: 
                    category_totals[category] = expense
                total_expense += expense
                payee_totals[name] += expense
                payee_category[name] = category

    records.sort(key=lambda x: x['Date'])
    sorted_payees = sorted(payee_totals.items(), key=lambda x: x[1], reverse=True)

    # 汇总卡片按 config 类目动态生成（含“未分类支出”），不再写死四类
    card_value_classes = ["val-purchasing", "val-logistics", "val-labor", "val-salary"]
    category_cards_html = ""
    for idx, (cat, amount) in enumerate(sorted(category_totals.items(), key=lambda kv: kv[1], reverse=True)):
        if amount == 0 and cat == "未分类支出":
            continue
        pct = (amount / total_expense * 100) if total_expense else 0
        css = card_value_classes[idx % len(card_value_classes)]
        category_cards_html += f"""
            <div class="summary-card">
                <div class="card-title">{html_escape(cat)} ({pct:.1f}%)</div>
                <div class="card-value {css}">￥{amount:,.2f}</div>
            </div>"""

    # HTML Template
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{PERIOD_LABEL} 国内对公流水汇总总表</title>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <style>
        :root {{
            --bg-color: #0f172a;
            --text-color: #e2e8f0;
            --card-bg: rgba(30, 41, 59, 0.7);
            --card-border: rgba(255, 255, 255, 0.1);
            --accent-primary: #3b82f6;
            --accent-secondary: #8b5cf6;
        }}
        
        * {{
            box-sizing: border-box;
            margin: 0;
            padding: 0;
        }}
        
        body {{
            font-family: 'Inter', system-ui, -apple-system, sans-serif;
            background-color: var(--bg-color);
            background-image: 
                radial-gradient(circle at 15% 50%, rgba(59, 130, 246, 0.15), transparent 25%),
                radial-gradient(circle at 85% 30%, rgba(139, 92, 246, 0.15), transparent 25%);
            background-attachment: fixed;
            color: var(--text-color);
            line-height: 1.6;
            padding: 2rem;
            min-height: 100vh;
        }}
        
        .container {{
            max-width: 1200px;
            margin: 0 auto;
        }}
        
        header {{
            text-align: center;
            margin-bottom: 3rem;
            animation: fadeInDown 0.8s ease-out;
        }}
        
        header h1 {{
            font-size: 2.5rem;
            font-weight: 700;
            background: linear-gradient(135deg, #60a5fa, #a78bfa);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            margin-bottom: 0.5rem;
        }}
        
        header p {{
            color: #94a3b8;
            font-size: 1.1rem;
        }}
        
        .glass-panel {{
            background: var(--card-bg);
            backdrop-filter: blur(12px);
            -webkit-backdrop-filter: blur(12px);
            border: 1px solid var(--card-border);
            border-radius: 16px;
            padding: 2rem;
            margin-bottom: 2rem;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1), 0 2px 4px -1px rgba(0, 0, 0, 0.06);
            animation: fadeIn 1s ease-out;
        }}
        
        .summary-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
            gap: 1.5rem;
            margin-bottom: 2rem;
        }}
        
        .summary-card {{
            background: rgba(15, 23, 42, 0.6);
            border: 1px solid rgba(255, 255, 255, 0.05);
            border-radius: 12px;
            padding: 1.5rem;
            text-align: center;
            transition: transform 0.3s ease, box-shadow 0.3s ease;
        }}
        
        .summary-card:hover {{
            transform: translateY(-5px);
            box-shadow: 0 10px 15px -3px rgba(0, 0, 0, 0.2);
        }}
        
        .card-title {{
            font-size: 0.9rem;
            color: #cbd5e1;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            margin-bottom: 0.5rem;
        }}
        
        .card-value {{
            font-size: 2rem;
            font-weight: 700;
        }}
        
        .val-total {{ color: #f8fafc; }}
        .val-purchasing {{ color: #38bdf8; }} /* Sky Blue */
        .val-logistics {{ color: #fb7185; }}  /* Rose/Red */
        .val-labor {{ color: #facc15; }}     /* Yellow */
        .val-salary {{ color: #34d399; }}    /* Green */
        .val-other {{ color: #94a3b8; }}     /* Gray */
        
        .table-container {{
            overflow-x: auto;
        }}
        
        table {{
            width: 100%;
            border-collapse: collapse;
            text-align: left;
        }}
        
        th, td {{
            padding: 1rem;
            border-bottom: 1px solid rgba(255, 255, 255, 0.05);
        }}
        
        th {{
            text-transform: uppercase;
            font-size: 0.85rem;
            letter-spacing: 0.05em;
            color: #94a3b8;
            font-weight: 600;
        }}
        
        tbody tr {{
            transition: background-color 0.2s ease;
        }}
        
        tbody tr:hover {{
            background-color: rgba(255, 255, 255, 0.03);
        }}
        
        .badge {{
            display: inline-block;
            padding: 0.25rem 0.75rem;
            border-radius: 9999px;
            font-size: 0.75rem;
            font-weight: 600;
            letter-spacing: 0.025em;
        }}
        
        /* Updated Colors to match User preference */
        .badge-purchasing {{ background: rgba(56, 189, 248, 0.2); color: #38bdf8; border: 1px solid rgba(56, 189, 248, 0.3);}} /* Blue */
        .badge-logistics {{ background: rgba(251, 113, 133, 0.2); color: #fb7185; border: 1px solid rgba(251, 113, 133, 0.3);}} /* Red */
        .badge-labor {{ background: rgba(250, 204, 21, 0.2); color: #facc15; border: 1px solid rgba(250, 204, 21, 0.3);}} /* Yellow */
        .badge-salary {{ background: rgba(52, 211, 153, 0.2); color: #34d399; border: 1px solid rgba(52, 211, 153, 0.3);}} /* Green */
        .badge-other {{ background: rgba(148, 163, 184, 0.2); color: #94a3b8; border: 1px solid rgba(148, 163, 184, 0.3);}} /* Gray */
        
        .amount-col {{
            font-family: 'Courier New', Courier, monospace;
            font-weight: 600;
            text-align: right;
            color: #ef4444;
        }}

        @keyframes fadeInDown {{
            from {{ opacity: 0; transform: translateY(-20px); }}
            to {{ opacity: 1; transform: translateY(0); }}
        }}
        
        @keyframes fadeIn {{
            from {{ opacity: 0; }}
            to {{ opacity: 1; }}
        }}
    </style>
</head>
<body>
    <div class="container">
        <header>
            <h1>{PERIOD_LABEL} 国内公司资金流出总表</h1>
            <p>基于对公账户及流水智能识别系统生成</p>
        </header>

        <div class="summary-grid">
            <div class="summary-card">
                <div class="card-title">{PERIOD_LABEL} 总计流出</div>
                <div class="card-value val-total">￥{total_expense:,.2f}</div>
            </div>
            {category_cards_html}
        </div>
        
        <div class="glass-panel">
            <div style="display: flex; justify-content: space-between; align-items: flex-end; margin-bottom: 1.5rem;">
                <h2 style="font-size: 1.25rem; font-weight: 600; margin: 0;">收款方汇总榜单 (Top Payees)</h2>
            </div>
            
            <div class="table-container">
                <table>
                    <thead>
                        <tr>
                            <th style="width: 50%;">对方 / 收款名称</th>
                            <th style="width: 20%;">业务归属分类</th>
                            <th style="text-align: right; width: 30%;">累计收款金额 (RMB)</th>
                        </tr>
                    </thead>
                    <tbody>
"""
    for name, amt in sorted_payees:
        cat = payee_category.get(name, '未分类支出')
        badge_class = "badge-other"
        
        if cat == "进货成本": badge_class = "badge-purchasing"
        elif cat == "物流成本": badge_class = "badge-logistics"
        elif cat == "人工及运营费用": badge_class = "badge-labor"
        elif cat == "工资": badge_class = "badge-salary"
        
        val_class = "val-other"
        if cat == "进货成本": val_class = "val-purchasing"
        elif cat == "物流成本": val_class = "val-logistics"
        elif cat == "人工及运营费用": val_class = "val-labor"
        elif cat == "工资": val_class = "val-salary"
        
        html += f"""
                        <tr>
                            <td style="font-weight: 500; color: #f8fafc;">{name}</td>
                            <td><span class="badge {badge_class}">{cat}</span></td>
                            <td class="{val_class}" style="font-size: 1.1rem; font-weight: 600; text-align: right; font-family: monospace;">￥{amt:,.2f}</td>
                        </tr>
"""

    html += f"""
                    </tbody>
                </table>
            </div>
        </div>

        <div class="glass-panel">
            <h2 style="margin-bottom: 1.5rem; font-size: 1.25rem; font-weight: 600;">交易明细清单 ({len(records)}笔流水)</h2>
            <div class="table-container">
                <table>
                    <thead>
                        <tr>
                            <th>交易日期</th>
                            <th>对方 / 收款名称</th>
                            <th>业务分类</th>
                            <th>交易摘要</th>
                            <th style="text-align: right;">单笔金额 (RMB)</th>
                        </tr>
                    </thead>
                    <tbody>
"""
    
    for r in records:
        cat = r['Category']
        badge_class = "badge-other"
        if cat == "进货成本": badge_class = "badge-purchasing"
        elif cat == "物流成本": badge_class = "badge-logistics"
        elif cat == "人工及运营费用": badge_class = "badge-labor"
        elif cat == "工资": badge_class = "badge-salary"
            
        dt_str = r['Date']
        if len(dt_str) == 8:
            dt_str = f"{dt_str[:4]}-{dt_str[4:6]}-{dt_str[6:]}"

        html += f"""
                        <tr>
                            <td style="color: #94a3b8; font-family: monospace;">{dt_str}</td>
                            <td style="font-weight: 500;">{r['Name']}</td>
                            <td><span class="badge {badge_class}">{cat}</span></td>
                            <td style="color: #cbd5e1;">{r['Desc']}</td>
                            <td class="amount-col">{'- ' if r['Amount'] >= 0 else '+ '}{abs(r['Amount']):,.2f}{'（冲回）' if r['Amount'] < 0 else ''}</td>
                        </tr>
"""
                        
    html += """
                    </tbody>
                </table>
            </div>
        </div>
        
        <div style="text-align: center; color: #64748b; font-size: 0.85rem; margin-top: 2rem;">
            Generated automatically by AI Financial Processor - Data strictly matched accurately to source Bank CSV/XLS
        </div>
    </div>
</body>
</html>
"""
    
    out_dir = str(_report_dir(_Path(os.getcwd()))) if _report_dir else os.path.join("生成报表")
    out_path = os.path.join(out_dir, f"{PERIOD_LABEL}国内对公流水总表.html")
    os.makedirs(out_dir, exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Successfully updated dashboard with explicit 3-way split: {out_path}")

if __name__ == "__main__":
    generate_report()
