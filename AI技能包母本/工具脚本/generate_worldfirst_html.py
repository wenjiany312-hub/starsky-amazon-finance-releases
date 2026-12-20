import pandas as pd
import glob
import os
import datetime

def parse_amount(val):
    if pd.isna(val): return 0.0
    s = str(val).replace(',', '').strip()
    try: return float(s)
    except: return 0.0

def generate_dashboard():
    try:
        from pathlib import Path
        from quarter_close import data_dir_with_audit, print_data_dir_audit, report_dir
        root = Path(os.getcwd())
        wf_path, strays = data_dir_with_audit(root, "国内数据", "万里汇")
        print_data_dir_audit(wf_path, strays, "万里汇")
        wf_dir = str(wf_path)
        out_dir = str(report_dir(root))
    except Exception:
        wf_dir = os.path.join("国内数据", "万里汇")
        out_dir = "生成报表"
    files = sorted(glob.glob(os.path.join(wf_dir, "*.xlsx")))
    if not files:
        print("未找到万里汇数据文件！")
        return

    all_txs = []
    
    # 按照动账类型和币种汇总
    summary_by_type = {}
    transfers_by_payee = {} # 新增：统计转账到各个收款人的总额

    for f in files:
        try:
            df = pd.read_excel(f)
            df = df.fillna("")
            
            for idx, row in df.iterrows():
                tx_type = str(row.get('动账类型', '')).strip()
                desc = str(row.get('描述', '')).strip()
                currency = str(row.get('币种', '')).strip()
                exchange_rate = parse_amount(row.get('汇率', 1.0))
                payee = str(row.get('收款人名称', '')).strip()
                
                debit = parse_amount(row.get('借记金额', 0)) # 出账
                credit = parse_amount(row.get('贷记金额', 0)) # 入账
                
                rmb_amount = parse_amount(row.get('转入金额', 0)) # 实际人民币
                tx_date = str(row.get('交易创建时间', ''))
                
                amt = credit if credit > 0 else debit
                is_outflow = debit > 0
                
                # 如果是服务费，并且汇率可用，计算它折合损失了多少人民币
                fee_rmb_estimated = 0.0
                if tx_type == "服务费":
                    # 如果有具体汇率则根据外币金额*汇率，如果没有则取它显示的扣费净额相关逻辑，这里通过汇率直接换算最准
                    fee_rmb_estimated = amt * exchange_rate
                
                if tx_type not in summary_by_type:
                    summary_by_type[tx_type] = {}
                if currency not in summary_by_type[tx_type]:
                    summary_by_type[tx_type][currency] = 0.0
                    
                summary_by_type[tx_type][currency] += amt

                if tx_type == "服务费":
                    if "人民币折算" not in summary_by_type[tx_type]:
                        summary_by_type[tx_type]["人民币折算"] = 0.0
                    summary_by_type[tx_type]["人民币折算"] += fee_rmb_estimated
                    
                if tx_type in ["转账", "提款", "支付"]:
                    if not payee: payee = "未知收款人"
                    c_curr = str(row.get('币种', '')).strip()
                    if rmb_amount > 0:
                        if abs(rmb_amount - debit) < 0.01 and c_curr != "":
                            tx_curr = c_curr
                            tx_val = debit
                        else:
                            tx_curr = "人民币"
                            tx_val = rmb_amount
                    else:
                        tx_curr = c_curr if c_curr else "外币"
                        tx_val = debit
                    
                    key = (payee, tx_curr)
                    if key not in transfers_by_payee:
                        transfers_by_payee[key] = 0.0
                    transfers_by_payee[key] += tx_val
                else:
                    tx_curr = ""
                    tx_val = 0.0

                all_txs.append({
                    "date": tx_date,
                    "type": tx_type,
                    "desc": desc,
                    "currency": currency,
                    "amount": amt,
                    "is_outflow": is_outflow,
                    "rmb_amount": rmb_amount,
                    "fee_rmb": fee_rmb_estimated,
                    "payee": payee,
                    "tx_curr": tx_curr,
                    "tx_val": tx_val
                })
        except Exception as e:
            print(f"Error processing {f}: {e}")

    # Generate HTML
    html_template = """
    <!DOCTYPE html>
    <html lang="zh-CN">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>万里汇 (WorldFirst) 资金流转看板</title>
        <style>
            :root {
                --bg-main: #f0f2f5;
                --bg-card: #ffffff;
                --text-primary: #1f2937;
                --text-secondary: #6b7280;
                --border-color: #e5e7eb;
                --accent-blue: #3b82f6;
                --accent-green: #10b981;
                --accent-purple: #8b5cf6;
                --accent-red: #ef4444;
            }
            body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; background-color: var(--bg-main); margin: 0; padding: 20px; color: var(--text-primary); }
            .container { max-width: 1200px; margin: 0 auto; }
            h1 { text-align: center; font-weight: 800; color: #111827; margin-bottom: 30px; letter-spacing: -0.025em; }
            
            .grid-3 { display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 20px; margin-bottom: 30px; }
            .card { background: var(--bg-card); padding: 24px; border-radius: 16px; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05), 0 2px 4px -1px rgba(0, 0, 0, 0.03); }
            .card h3 { margin-top: 0; font-size: 1rem; color: var(--text-secondary); text-transform: uppercase; letter-spacing: 0.05em; font-weight: 600; }
            
            .amount-list { list-style: none; padding: 0; margin: 0; }
            .amount-list li { font-size: 1.5rem; font-weight: 700; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; border-bottom: 1px dashed #eee; padding-bottom: 4px; }
            .amount-list li:last-child { border-bottom: none; margin-bottom: 0; padding-bottom: 0; }
            .currency-tag { font-size: 0.875rem; background: #f3f4f6; padding: 2px 8px; border-radius: 9999px; color: #4b5563; font-weight: 500; }
            
            .text-green { color: var(--accent-green); }
            .text-red { color: var(--accent-red); }
            .text-purple { color: var(--accent-purple); }

            table { width: 100%; border-collapse: separate; border-spacing: 0; background: var(--bg-card); border-radius: 12px; overflow: hidden; box-shadow: 0 1px 3px rgba(0,0,0,0.1); margin-top: 20px; }
            th, td { padding: 16px; text-align: left; border-bottom: 1px solid var(--border-color); }
            th { background-color: #f8fafc; font-weight: 600; color: var(--text-secondary); text-transform: uppercase; font-size: 0.75rem; letter-spacing: 0.05em; }
            tr:last-child td { border-bottom: none; }
            tr:hover { background-color: #f8fafc; }
            
            .badge { padding: 4px 10px; border-radius: 9999px; font-size: 0.75rem; font-weight: 600; }
            .badge-receive { background-color: #d1fae5; color: #065f46; }
            .badge-transfer { background-color: #dbeafe; color: #1e40af; }
            .badge-fee { background-color: #fee2e2; color: #991b1b; }
            
            .amount-cell { font-family: 'Courier New', Courier, monospace; font-weight: 600; text-align: right; }
        </style>
    </head>
    <body>
        <div class="container">
            <h1>🌍 万里汇 (WorldFirst) 资金流转看板</h1>
            
            <div class="grid-3">
    """
    
    # Generate cards
    type_icons = {
        "收款": (" Amazon 入账金额", "text-green"),
        "转账": (" 结汇提现金额", "text-purple"),
        "提款": (" 个人账户提款", "text-purple"),
        "支付": (" 跨境宝/站外支付", "text-purple"),
        "服务费": (" 万里汇手续费", "text-red")
    }
    
    for tx_type in ["收款", "转账", "提款", "支付", "服务费"]:
        if tx_type in summary_by_type:
            title, color_class = type_icons.get(tx_type, (tx_type, "text-primary"))
            html_template += f"""
                <div class="card">
                    <h3>{title}</h3>
                    <ul class="amount-list {color_class}">
            """
            for curr, val in summary_by_type[tx_type].items():
                if curr != "人民币折算":
                    html_template += f'<li><span>{val:,.2f}</span> <span class="currency-tag">{curr}</span></li>'
            
            # 汇总的人民币折损成本永远在列表最下方
            if "人民币折算" in summary_by_type[tx_type]:
                val = summary_by_type[tx_type]["人民币折算"]
                html_template += f'<li style="font-size: 1.1rem; color: #4b5563; padding-top: 10px; border-top: 1px dashed #e5e7eb; border-bottom: none; margin-top: 8px;"><span>约 ¥{val:,.2f}</span> <span class="currency-tag" style="background-color: #fee2e2; color: #991b1b;">总记账成本</span></li>'
            html_template += """
                    </ul>
                </div>
            """

    html_template += """
            </div>
    """

    if transfers_by_payee:
        html_template += """
            <div class="card" style="margin-bottom: 30px;">
                <h3>🏢 转账收款人资金明细汇总</h3>
                <ul class="amount-list text-purple">
        """
        for (p_name, p_curr), p_amt in transfers_by_payee.items():
            if p_curr == "人民币":
                symbol = "¥"
                label = p_name
            elif p_curr in ["离岸人民币", "CNH"]:
                symbol = "¥"
                label = p_name + " (离岸人民币)"
            elif p_curr == "英镑":
                symbol = "£"
                label = p_name + " (英镑)"
            elif p_curr == "美元":
                symbol = "$"
                label = p_name + " (美元)"
            else:
                symbol = ""
                label = p_name + f" ({p_curr})"
            html_template += f'<li><span>{symbol}{p_amt:,.2f}</span> <span class="currency-tag">{label}</span></li>'
        html_template += """
                </ul>
            </div>
        """
            
    html_template += """
            <div class="card">
                <h3>📜 交易明细清单</h3>
                <table>
                    <thead>
                        <tr>
                            <th>交易时间</th>
                            <th>类型</th>
                            <th>描述</th>
                            <th style="text-align: right;">外币金额</th>
                            <th style="text-align: right;">换算人民币 (成本/转入)</th>
                        </tr>
                    </thead>
                    <tbody>
    """
    
    for tx in all_txs:
        badge_class = "badge-receive"
        if tx["type"] in ["转账", "提款", "支付"]: badge_class = "badge-transfer"
        elif "服务费" in tx["type"]: badge_class = "badge-fee"
        
        sign = "-" if tx["is_outflow"] else "+"
        
        rmb_str = "-"
        if tx['type'] == "服务费" and tx['fee_rmb'] > 0:
            rmb_str = f"约 ¥{tx['fee_rmb']:,.2f} (折耗)"
        elif tx['type'] in ["转账", "提款", "支付"]:
            if tx.get("tx_curr") == "人民币":
                rmb_str = f"¥{tx['tx_val']:,.2f}"
            elif tx.get("tx_curr") in ["离岸人民币", "CNH"]:
                rmb_str = f"¥{tx['tx_val']:,.2f} (离岸)"
            else:
                rmb_str = "- (原币直付)"
        elif tx['type'] == "收款":
            rmb_str = "- (存入原币)"
            
        html_template += f"""
            <tr>
                <td style="color: var(--text-secondary); font-size: 0.875rem;">{tx['date']}</td>
                <td><span class="badge {badge_class}">{tx['type']}</span></td>
                <td>{tx['desc']}</td>
                <td class="amount-cell">{sign}{tx['amount']:,.2f} {tx['currency']}</td>
                <td class="amount-cell" style="color: #6b7280;">{rmb_str}</td>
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
    
    output_path = os.path.join(out_dir, "万里汇资金看板.html")
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(html_template)
        
    print(f"万里汇看板已生成！路径: {output_path}")

if __name__ == "__main__":
    generate_dashboard()
