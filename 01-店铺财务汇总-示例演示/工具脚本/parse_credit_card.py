import pdfplumber
import glob
import pandas as pd
import os
import re


def classify_charge(desc):
    text = str(desc or "").upper()
    if "AMZPRODUCTAD" in text:
        return "广告发票付款", "否"
    return "非广告亚马逊扣款", "是"


def amazon_rows_from_markdown(path):
    text = open(path, "r", encoding="utf-8").read()
    card_tail_match = re.search(r"信用卡尾号[:：]\s*(\d+)", text)
    card_tail = card_tail_match.group(1) if card_tail_match else "-"
    record_date_match = re.search(r"> 日期[:：]\s*(\d{4})-(\d{2})-\d{2}", text)
    bill_month = os.path.basename(path).replace(".md", "")
    if record_date_match:
        bill_month = f"{record_date_match.group(1)}年{int(record_date_match.group(2))}月信用卡账单"

    rows = []
    in_detail_table = False
    for line in text.splitlines():
        stripped = line.strip()
        if stripped.startswith("### 交易明细"):
            in_detail_table = True
            continue
        if in_detail_table and stripped.startswith("### "):
            break
        if not in_detail_table or not stripped.startswith("|"):
            continue
        if "---" in stripped or "日期" in stripped or "合计" in stripped:
            continue
        cells = [cell.strip().strip("*") for cell in stripped.strip("|").split("|")]
        if len(cells) < 3:
            continue
        trans_date, desc, amount_text = cells[0], cells[1], cells[2]
        if not re.search(r"AMZ|AMAZON", desc, re.I):
            continue
        try:
            amount = float(amount_text.replace(",", "").replace("¥", ""))
        except ValueError:
            continue
        if amount <= 0:
            continue
        category, include_profit = classify_charge(desc)
        rows.append({
            '账单月份': bill_month,
            '交易日': trans_date,
            '记账日': trans_date,
            '扣款摘要': desc,
            '费用分类': category,
            '计入利润': include_profit,
            '外币金额': amount,
            '清算币种(卡组织)': 'US',
            '结算汇率': 1,
            '入账人民币(总计)': amount,
            '扣款卡尾号': card_tail,
            '原流水记录': stripped
        })
    return rows

def parse_credit_card_amazon_fees():
    try:
        from pathlib import Path
        from quarter_close import data_dir_with_audit, print_data_dir_audit, report_dir
        root = Path(os.getcwd())
        bill_dir, strays = data_dir_with_audit(root, "国内数据", "信用卡账单")
        print_data_dir_audit(bill_dir, strays, "信用卡账单")
        out_dir = report_dir(root)
    except Exception:
        bill_dir = os.path.join('国内数据', '信用卡账单')
        out_dir = os.path.join('生成报表')
    files = sorted(glob.glob(os.path.join(bill_dir, '**', '*.pdf'), recursive=True))
    data = []
    
    for f in files:
        filename = os.path.basename(f)
        with pdfplumber.open(f) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if not text: continue
                for line in text.splitlines():
                    if 'AMAZON' in line.upper() or 'AMZ*' in line.upper():
                        try:
                            parts = line.split()
                            trans_date = parts[0]
                            book_date = parts[1]
                            
                            orig_info = parts[-1] 
                            card_tail = parts[-2]
                            rmb_amt = parts[-3]
                            
                            rate = ""
                            desc_end_idx = -3
                            if parts[-5] == "汇率":
                                rate = parts[-4]
                                desc_end_idx = -5
                            
                            desc = " ".join(parts[2:desc_end_idx])
                            
                            orig_amt = orig_info.split('(')[0].replace(',', '')
                            orig_curr = orig_info.split('(')[1].replace(')', '')
                            
                            category, include_profit = classify_charge(desc)
                            data.append({
                                '账单月份': filename.replace('.pdf', ''),
                                '交易日': trans_date,
                                '记账日': book_date,
                                '扣款摘要': desc,
                                '费用分类': category,
                                '计入利润': include_profit,
                                '外币金额': float(orig_amt),
                                '清算币种(卡组织)': orig_curr,
                                '结算汇率': float(rate) if rate else "",
                                '入账人民币(总计)': float(rmb_amt.replace(',', '')),
                                '扣款卡尾号': card_tail,
                                '原流水记录': line
                            })
                        except Exception as e:
                            print(f"Error parsing line: {line} -> {e}")

    for f in sorted(glob.glob(os.path.join(bill_dir, '**', '*.md'), recursive=True)):
        data.extend(amazon_rows_from_markdown(f))

    if not data:
        # 无 PDF/MD 账单时回退 config 手工明细（凭证为截图时人工读图登记）
        try:
            from quarter_close import load_config
            cfg = load_config(Path(os.getcwd())) or {}
            for r in ((cfg.get("manual_costs") or {}).get("creditcard_manual_rows") or []):
                data.append({
                    '账单月份': r.get('账单月份', ''),
                    '交易日': str(r.get('交易日', '')),
                    '记账日': str(r.get('记账日', '')),
                    '扣款摘要': r.get('扣款摘要', ''),
                    '费用分类': r.get('费用分类', '非广告亚马逊扣款'),
                    '计入利润': r.get('计入利润', '是'),
                    '外币金额': float(r.get('外币金额', 0) or 0),
                    '清算币种(卡组织)': r.get('清算币种', ''),
                    '结算汇率': float(r.get('结算汇率', 0) or 0) or "",
                    '入账人民币(总计)': float(r.get('入账人民币', 0) or 0),
                    '扣款卡尾号': r.get('扣款卡尾号', '6393'),
                    '原流水记录': 'config 手工登记（截图人工读图）',
                })
            if data:
                print(f"未找到 PDF 账单，已使用 config 手工明细 {len(data)} 条（截图人工读图口径）。")
        except Exception as e:
            print(f"读取 config 信用卡手工明细失败: {e}")

    df = pd.DataFrame(data)
    if df.empty:
        df = pd.DataFrame(columns=[
            '账单月份', '交易日', '记账日', '扣款摘要', '费用分类', '计入利润', '外币金额',
            '清算币种(卡组织)', '结算汇率', '入账人民币(总计)',
            '扣款卡尾号', '原流水记录'
        ])
    
    # 按时间排序
    df = df.sort_values(by=['账单月份', '交易日'])

    # 添加汇总行
    included = df[df.get('计入利润', '') == '是'] if '计入利润' in df.columns else df
    total_rmb = included['入账人民币(总计)'].sum()
    ad_payment_rmb = df[df.get('计入利润', '') == '否']['入账人民币(总计)'].sum() if '计入利润' in df.columns else 0.0
    summary_row = {
        '账单月份': '本期总计',
        '交易日': '-',
        '记账日': '-',
        '扣款摘要': '非广告亚马逊信用卡扣款总额（计入利润）',
        '费用分类': '非广告亚马逊扣款',
        '计入利润': '是',
        '外币金额': '-',
        '清算币种(卡组织)': '-',
        '结算汇率': '-',
        '入账人民币(总计)': total_rmb,
        '扣款卡尾号': '-',
        '原流水记录': '-'
    }
    df = pd.concat([df, pd.DataFrame([summary_row])], ignore_index=True)

    out_path = os.path.join(out_dir, '信用卡亚马逊专项扣款明细.xlsx')
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    df.to_excel(out_path, index=False)
    print(f"解析成功！共提取到 {len(data)} 条亚马逊扣款流水。")
    print(f"本期计入利润的非广告亚马逊信用卡支出: {total_rmb:,.2f} 元")
    print(f"已排除广告发票付款（避免重复扣广告费）: {ad_payment_rmb:,.2f} 元")
    print(f"报表已保存至: {out_path}")

if __name__ == "__main__":
    parse_credit_card_amazon_fees()
