import pandas as pd
import os

def current_report_dir():
    try:
        from pathlib import Path
        from quarter_close import report_dir
        return str(report_dir(Path(os.getcwd())))
    except Exception:
        return '生成报表'


def current_period_label():
    try:
        from pathlib import Path
        from quarter_close import load_config
        config = load_config(Path(os.getcwd()))
        return str(config.get("period_label") or config.get("period") or "本期")
    except Exception:
        return "本期"

def generate_cc_html():
    out_dir = current_report_dir()
    period_label = current_period_label()
    file_path = os.path.join(out_dir, '信用卡亚马逊专项扣款明细.xlsx')
    if not os.path.exists(file_path):
        print(f"找不到数据文件：{file_path}")
        return

    df = pd.read_excel(file_path)
    # 区分明细行和汇总行
    detail_df = df[df['账单月份'] != '本期总计'].copy()
    details = detail_df.to_dict(orient='records')
    summary_rows = df[df['账单月份'] == '本期总计'].to_dict(orient='records')
    total_rmb = summary_rows[0]['入账人民币(总计)'] if summary_rows else sum([r['入账人民币(总计)'] for r in details])
    excluded_ad_rmb = 0.0
    if '计入利润' in detail_df.columns:
        excluded_ad_rmb = detail_df[detail_df['计入利润'].astype(str) == '否']['入账人民币(总计)'].sum()

    # 把不同站点的拆分下？根据扣款卡尾号或者扣款摘要
    # Amazon MKT AU -> 澳洲
    # Mktplce EU-DE -> 欧洲
    # Amazon Payments -> 美国
    
    au_total = sum([r['入账人民币(总计)'] for r in details if 'AU' in str(r['清算币种(卡组织)']) or 'Australia' in str(r.get('原流水记录',''))])
    us_total = sum([r['入账人民币(总计)'] for r in details if 'US' in str(r['清算币种(卡组织)'])])
    eu_total = sum([r['入账人民币(总计)'] for r in details if 'LU' in str(r['清算币种(卡组织)']) or 'EU' in str(r.get('扣款摘要',''))])

    html_template = f"""
    <!DOCTYPE html>
    <html lang="zh-CN">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>{period_label} 信用卡 Amazon 专项费用看板</title>
        <style>
            :root {{
                --bg-main: #f4f6fb;
                --bg-card: #ffffff;
                --text-primary: #1e293b;
                --text-secondary: #64748b;
                --border-color: #e2e8f0;
                --accent-blue: #2563eb;
                --accent-indigo: #4f46e5;
                --accent-orange: #ea580c;
                --accent-teal: #0d9488;
                --accent-rose: #e11d48;
            }}
            body {{ font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; background-color: var(--bg-main); margin: 0; padding: 40px 20px; color: var(--text-primary); }}
            .container {{ max-width: 1000px; margin: 0 auto; }}
            
            .header {{ text-align: center; margin-bottom: 40px; }}
            .header h1 {{ font-size: 2.5rem; font-weight: 800; color: #0f172a; margin-bottom: 10px; letter-spacing: -0.02em; }}
            .header p {{ font-size: 1.1rem; color: var(--text-secondary); }}

            .summary-cards {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 20px; margin-bottom: 40px; }}
            .card {{ background: var(--bg-card); padding: 30px 24px; border-radius: 20px; box-shadow: 0 10px 15px -3px rgba(0, 0, 0, 0.05), 0 4px 6px -4px rgba(0, 0, 0, 0.05); text-align: center; border: 1px solid rgba(255,255,255,0.5); backdrop-filter: blur(10px); transition: transform 0.2s; }}
            .card:hover {{ transform: translateY(-5px); }}
            .card h3 {{ margin-top: 0; font-size: 0.95rem; color: var(--text-secondary); text-transform: uppercase; letter-spacing: 0.05em; font-weight: 600; margin-bottom: 15px; }}
            .card .val {{ font-size: 2.2rem; font-weight: 800; font-variant-numeric: tabular-nums; }}
            
            .val.total {{ color: var(--accent-indigo); }}
            .val.us {{ color: var(--accent-blue); }}
            .val.eu {{ color: var(--accent-teal); }}
            .val.au {{ color: var(--accent-orange); }}

            .table-container {{ background: var(--bg-card); border-radius: 20px; padding: 24px; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05); }}
            .table-container h2 {{ margin-top: 0; font-size: 1.25rem; color: var(--text-primary); border-bottom: 2px solid var(--bg-main); padding-bottom: 15px; margin-bottom: 20px; }}
            
            table {{ width: 100%; border-collapse: separate; border-spacing: 0; }}
            th, td {{ padding: 16px 12px; text-align: left; border-bottom: 1px solid var(--border-color); }}
            th {{ font-weight: 600; color: var(--text-secondary); font-size: 0.85rem; text-transform: uppercase; letter-spacing: 0.05em; background-color: #f8fafc; }}
            th:first-child {{ border-top-left-radius: 12px; border-bottom-left-radius: 12px; }}
            th:last-child {{ border-top-right-radius: 12px; border-bottom-right-radius: 12px; }}
            tr:last-child td {{ border-bottom: none; }}
            tr:hover td {{ background-color: #f8fafc; }}
            
            .badge {{ display: inline-block; padding: 4px 10px; border-radius: 9999px; font-size: 0.75rem; font-weight: 600; letter-spacing: 0.025em; }}
            .badge-us {{ background-color: #dbeafe; color: #1e40af; }}
            .badge-eu {{ background-color: #ccfbf1; color: #115e59; }}
            .badge-au {{ background-color: #ffedd5; color: #9a3412; }}
            
            .num {{ font-family: 'SF Mono', ui-monospace, monospace; text-align: right; font-weight: 500; }}
            .text-right {{ text-align: right; }}
            .text-sm {{ font-size: 0.875rem; color: var(--text-secondary); }}
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>💳 {period_label} 信用卡 Amazon 专项支出</h1>
                <p>信用卡账单全自动解析归档核算</p>
            </div>
            
            <div class="summary-cards">
                <div class="card" style="grid-column: 1 / -1; background: linear-gradient(135deg, #e0e7ff 0%, #ede9fe 100%);">
                    <h3>计入利润的非广告扣款 (人民币)</h3>
                    <div class="val total">¥ {total_rmb:,.2f}</div>
                </div>
                <div class="card" style="grid-column: 1 / -1;">
                    <h3>已排除广告发票付款（避免重复扣广告费）</h3>
                    <div class="val" style="color:#64748b;">¥ {excluded_ad_rmb:,.2f}</div>
                </div>
                <div class="card">
                    <h3>北美站 (美国)</h3>
                    <div class="val us">¥ {us_total:,.2f}</div>
                </div>
                <div class="card">
                    <h3>欧洲站 (德/法/等)</h3>
                    <div class="val eu">¥ {eu_total:,.2f}</div>
                </div>
                <div class="card">
                    <h3>澳洲站</h3>
                    <div class="val au">¥ {au_total:,.2f}</div>
                </div>
            </div>
            
            <div class="table-container">
                <h2>📑 历史扣款流水明细</h2>
                <table>
                    <thead>
                        <tr>
                            <th>账期</th>
                            <th>记账/交易日</th>
                            <th>地区 / 商户描述</th>
                            <th class="text-right">原币入账金额</th>
                            <th class="text-right">结算汇率</th>
                            <th class="text-right">人民币成本</th>
                        </tr>
                    </thead>
                    <tbody>
    """
    
    for row in details:
        # Determine region logic
        region_desc = str(row['扣款摘要'])
        category = str(row.get('费用分类', ''))
        include_profit = str(row.get('计入利润', ''))
        tcurr = str(row['清算币种(卡组织)'])
        badge = ""
        if 'US' in tcurr: badge = '<span class="badge badge-us">🇺🇸 NA / US</span>'
        elif 'LU' in tcurr or 'EU' in region_desc: badge = '<span class="badge badge-eu">🇪🇺 EU / DE</span>'
        elif 'AU' in tcurr: badge = '<span class="badge badge-au">🇦🇺 AU</span>'
        else: badge = f'<span class="badge">{tcurr}</span>'
        
        rate = f"{row['结算汇率']}" if row['结算汇率'] else "-"
        orig_val = f"{row.get('外币金额', 0):,.2f} {tcurr}"
        rmb_val = f"¥ {row['入账人民币(总计)']:,.2f}"
        
        html_template += f"""
                        <tr>
                            <td class="text-sm"><b>{row['账单月份']}</b><br>卡: {row['扣款卡尾号']}</td>
                            <td class="text-sm">交易: {row['交易日']}<br>入帐: {row['记账日']}</td>
                            <td>{badge}<br><span style="font-size:0.8rem;color:#64748b;margin-top:4px;display:inline-block;">{region_desc}</span><br><span style="font-size:0.75rem;color:#475569;">{category} · 计入利润：{include_profit}</span></td>
                            <td class="num text-right">{orig_val}</td>
                            <td class="num text-right" style="color: #94a3b8;">{rate}</td>
                            <td class="num text-right" style="font-weight: 700; color: #1e293b;">{rmb_val}</td>
                        </tr>
        """
        
    html_template += """
                    </tbody>
                </table>
            </div>
        </div>
    </body>
    </html>
    """

    out_html = os.path.join(out_dir, '信用卡亚马逊专项扣款看板.html')
    os.makedirs(os.path.dirname(out_html), exist_ok=True)
    with open(out_html, 'w', encoding='utf-8') as f:
        f.write(html_template)
    
    print(f"HTML 看板生成完毕：{out_html}")

if __name__ == "__main__":
    generate_cc_html()
