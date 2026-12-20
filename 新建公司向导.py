# -*- coding: utf-8 -*-
"""新建公司向导：回答几个问题，生成一家公司的完整工作目录。

用法：
    python 新建公司向导.py                        # 交互式
    python 新建公司向导.py --company 我的公司 --store MyStore --sites US,UK --period 2026Q3

生成内容（目录名 NN-店铺财务汇总-<公司名>）：
  config.yaml（预填公司/店铺/站点/期间，汇率留空待填）
  工具脚本/（从 AI技能包母本 同步）+ AGENTS.md/CLAUDE.md
  测试数据/网店收入数据模板.xlsx（Excel 交付版式模板）
  站点数据/<站点>/… + 国内数据/… 目录骨架（每层带「请把文件放这里.txt」下载指引）
"""

from __future__ import annotations

import argparse
import re
import shutil
import sys
from pathlib import Path


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path(__file__).resolve().parent
MASTER = ROOT / "AI技能包母本"
SCRIPT_EXTS = {".py", ".mjs"}

SITE_NAMES = {"US": "美国站", "UK": "英国站", "DE": "德国站", "AU": "澳洲站", "JP": "日本站"}
CURRENCY = {"US": "USD", "UK": "GBP", "DE": "EUR", "AU": "AUD", "JP": "JPY"}
SYMBOL = {"USD": "$", "GBP": "£", "EUR": "€", "AUD": "A$", "JPY": "¥"}

DATA_HINTS = {
    ("站点数据", "交易明细表"): "Amazon Seller Central → Payments → Transaction View，按月导出 CSV（每月 1 个，必需）。",
    ("站点数据", "广告费账单"): "广告平台 → Billing，statement CSV / 发票 PDF（有广告投放时需要）。",
    ("站点数据", "结算单"): "Payments → Statement View（建议）。",
    ("站点数据", "月度仓储费报告"): "库存 → 月度仓储费（可选，没有留空）。",
    ("站点数据", "长期仓储费报告"): "库存 → 超龄库存附加费（可选）。",
    ("站点数据", "入库配置服务费报告"): "货件 → 入库配置服务费（可选）。",
    ("站点数据", "库存分类账报告"): "库存 → 库存分类账汇总 CSV（可选，建议）。",
    ("国内数据", "银行流水"): "对公网银导出 .xls/.xlsx（必需）。表头需含：交易时间、对方户名、借/贷、借/贷发生额。",
    ("国内数据", "信用卡账单"): "法人信用卡月度 PDF 账单（有信用卡扣款才需要）。",
    ("国内数据", "万里汇"): "WorldFirst → 动账明细 → 导出 .xlsx（必需）。列：动账类型/借记金额/贷记金额/汇率。",
    ("国内数据", "汇率资料"): "国家外汇管理局 人民币汇率中间价 Excel，工作表名 Sheet0，列：日期 + 币种中文名（必需）。",
    ("国内数据", "采购物流发票"): "采购/物流发票 Excel/CSV/PDF，脚本按开票日期自动解析价税合计（建议）。",
}


def ask(prompt: str, default: str = "") -> str:
    suffix = f"（回车={default}）" if default else ""
    value = input(f"{prompt}{suffix}: ").strip()
    return value or default


def next_company_index() -> int:
    numbers = []
    if ROOT.exists():
        for d in ROOT.iterdir():
            m = re.match(r"^(\d{2})-店铺财务汇总", d.name)
            if d.is_dir() and m:
                numbers.append(int(m.group(1)))
    return (max(numbers) + 1) if numbers else 1


def build_config(company: str, company_legal: str, store: str, sites: list[str], period: str, period_label: str) -> str:
    site_lines = []
    for code in sites:
        cur = CURRENCY[code]
        site_lines.append(f"  - {{code: {code}, name: {SITE_NAMES[code]}, currency: {cur}, symbol: \"{SYMBOL[cur]}\", enabled: true}}")
    first_month = (int(period[-1]) - 1) * 3 + 1
    months = [f"{period[:4]}-{m:02d}" for m in (first_month, first_month + 1, first_month + 2)]
    currencies = sorted({CURRENCY[code] for code in sites})
    rates = "\n".join(
        f'    {cur}: {{{", ".join(chr(34) + m + chr(34) + ": null" for m in months)}}}'
        for cur in currencies
    )
    month_list = ", ".join(chr(34) + m + chr(34) for m in months)
    return f"""# ══════════════════════════════════════════════════════════════
#  店铺财务汇总系统 · 主配置文件（{company}）
#  ⚠ 本文件将包含供应商/人名等敏感信息——对外分享务必用
#    工具脚本/create_public_share_package.py 生成脱敏包
# ══════════════════════════════════════════════════════════════

period: {period}
period_label: {period_label}
company: "{company}"
company_legal: "{company_legal or company}"
store_name: "{store}"
store_stage: ""
vat_enabled: {"true" if any(s in ("UK", "DE") for s in sites) else "false"}

sites:
{chr(10).join(site_lines)}

# 汇率：本季度三个月的央行人民币中间价（必填，缺失脚本报错）
# 来源：国家外汇管理局 www.safe.gov.cn → 人民币汇率中间价
rates:
  monthly:
{rates}

site_settings:
  US: {{ad_cost_source: transaction}}   # 美国：广告费从交易明细拆出；用广告发票口径改 statement

deliverable:
  purchase_label: "汇总进货成本（汇总不出来可暂不填写）"
  extras:
    - {{key: worldfirst_fee, label: "万里汇手续费提现(元)"}}
    - {{key: creditcard_fee, label: "亚马逊信用卡扣费(非广告)(元)"}}
    - {{key: vat, label: "VAT申报(人民币)", only_if_show_vat: true}}
  template_path: "测试数据/网店收入数据模板.xlsx"

domestic_rules:
  payroll_note: "工资按应发/应承担口径确认（应计），银行实付只用于核对未付部分。"
  payroll_accrual:
    months: [{month_list}]
    employees: []   # 填法：- {{name: 员工名, monthly_salary: 0.00, monthly_social_security: 0.00, monthly_individual_income_tax: 0.00}}
  categories:       # 关键词命中"对方户名"即归类；遇到未分类流水 AI 会问一次并写回这里
    进货成本: []
    物流成本: [物流, 货运, 供应链]
    工资: []
    人工及运营费用: [记账, 管理]
  special_remarks: []

manual_costs:
  purchase_logistics_invoices:
    note: "采购/物流成本按当季度开票日期的发票价税合计确认；银行流水只作为付款核对。"
    invoices: []
    # - {{invoice_date: "2026-04-01", category: 采购产品, vendor: "供应商名", amount_tax_included: 0.00, invoice_no: "发票号"}}

# ---------- API 数据拉取（可选；手动投喂数据始终可用，二者可混用） ----------
lingxing:
  enabled: false          # 领星 ERP 开放平台。填好后用 财务工具箱 [7] 或
                          # python 工具脚本/fetch_lingxing.py 拉取结算汇总与 MSKU 利润
  base_url: "https://openapi.lingxing.com"
  app_id: ""
  app_secret: ""          # 敏感凭据：对外分享请走脱敏脚本，勿直接发 config
  stores: []              # 每店两条，如： - sid: 12345 与 nickname: "别名-US"（后缀识别站点）

sp_api:
  enabled: false          # 亚马逊 SP-API（Beta）：拉结算报表转成交易明细 CSV
  region: "NA"            # NA=北美 / EU=欧洲 / FE=日本
  refresh_token: ""
  client_id: ""
  client_secret: ""
  aws_access_key: ""
  aws_secret_key: ""
  marketplace_id: "ATVPDKIKX0DER"
  site: "美国"            # 站点数据/ 下的目录名（Beta 单店铺；多站点暂请分公司目录或手工投喂）

privacy:
  sensitive_tokens: {{}}   # 对外脱敏词表，填法如「公司全名: 示例公司、店铺名: SampleStore、人名: 张三」
"""


def create_company(company: str, company_legal: str, store: str, sites: list[str], period: str) -> Path:
    for code in sites:
        if code not in SITE_NAMES:
            raise SystemExit(f"[ERROR] 暂不内置站点 {code}（可选：{', '.join(SITE_NAMES)}）——新增站点见 AGENTS.md")
    if not re.match(r"^\d{4}Q[1-4]$", period):
        raise SystemExit(f"[ERROR] 期间格式应为 2026Q3 这种，收到：{period}")
    period_label = f"{period[:4]}年Q{period[-1]}"

    idx = next_company_index()
    company_dir = ROOT / f"{idx:02d}-店铺财务汇总-{company}"
    if company_dir.exists():
        raise SystemExit(f"[ERROR] 目录已存在：{company_dir.name}")

    # 脚本与文档（母本同步）
    script_dir = company_dir / "工具脚本"
    script_dir.mkdir(parents=True)
    for path in sorted((MASTER / "工具脚本").iterdir()):
        if path.suffix in SCRIPT_EXTS:
            shutil.copy2(path, script_dir / path.name)
    for doc in ("AGENTS.md", "CLAUDE.md"):
        src = MASTER / doc
        if src.exists():
            shutil.copy2(src, company_dir / doc)
    template_src = MASTER / "模板" / "网店收入数据模板.xlsx"
    if template_src.exists():
        target = company_dir / "测试数据" / template_src.name
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(template_src, target)

    # 数据目录骨架 + 下载指引（目录名不带「站」：管道按 美国站→美国 映射读取）
    for (root_name, kind), hint in DATA_HINTS.items():
        for code in sites:
            if root_name == "站点数据":
                target = company_dir / root_name / SITE_NAMES[code][:-1] / kind
                target.mkdir(parents=True, exist_ok=True)
                (target / "请把文件放这里.txt").write_text(hint + "\n", encoding="utf-8")
        if root_name == "国内数据":
            target = company_dir / root_name / kind
            target.mkdir(parents=True, exist_ok=True)
            (target / "请把文件放这里.txt").write_text(hint + "\n", encoding="utf-8")
    (company_dir / "生成报表").mkdir(exist_ok=True)
    (company_dir / "生成报表" / period).mkdir(exist_ok=True)

    # config
    config_text = build_config(company, company_legal, store, sites, period, period_label)
    (company_dir / "config.yaml").write_text(config_text, encoding="utf-8")
    return company_dir


def main() -> None:
    parser = argparse.ArgumentParser(description="新建公司向导")
    parser.add_argument("--company")
    parser.add_argument("--company-legal", dest="company_legal")
    parser.add_argument("--store")
    parser.add_argument("--sites", help="逗号分隔，如 US,UK")
    parser.add_argument("--period", help="如 2026Q3")
    args = parser.parse_args()

    print("=== 新建公司向导 ===（所有问题直接回车可用默认值）")
    interactive = not args.company
    company = args.company or (ask("公司名（如：星河贸易）") if interactive else "")
    if not company:
        raise SystemExit("[ERROR] 公司名不能为空（或用 --company 指定）")
    company_legal = args.company_legal or (ask("法定全称（可回车=公司名）", company) if interactive else company)
    store = args.store or (ask("店铺名（报表显示用）", company) if interactive else company)
    sites_raw = args.sites or (ask("结算站点（US/UK/DE/AU，逗号分隔）", "US") if interactive else "US")
    sites = [s.strip().upper() for s in sites_raw.split(",") if s.strip()]
    period = args.period or (ask("首个结算期间", "2026Q3") if interactive else "2026Q3")

    company_dir = create_company(company, company_legal, store, sites, period)
    print(f"\n[DONE] 已创建：{company_dir.name}")
    print("下一步：")
    print(f"  1. 编辑 {company_dir.name}\\config.yaml：填 rates.monthly 本季度汇率")
    print(f"  2. cd {company_dir.name} && python 工具脚本\\inventory_quarter_data.py   # 盘点缺什么")
    print(f"  3. 放好单据后：python 工具脚本\\generate_all.py")


if __name__ == "__main__":
    main()
