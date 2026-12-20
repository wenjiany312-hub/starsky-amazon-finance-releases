# -*- coding: utf-8 -*-
"""季度数据盘点：检查本季度各数据目录的文件准备情况，缺什么、去后台哪里下。

用法（在技能包根目录运行）：
    python 工具脚本/inventory_quarter_data.py            # 盘点 config 当前期间
    python 工具脚本/inventory_quarter_data.py --period 2026Q3
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from quarter_close import current_period_key, enabled_sites, load_config, parse_period, report_dir


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()

# 每类数据的期望与后台下载指引（与 数据下载指引.md 保持一致）
DATA_SITES = [
    ("交易明细表", "Payments → 交易明细 CSV（必须，每月 1 个）", "必需"),
    ("结算单", "Payments → 结算单（Date range reports）", "建议"),
    ("广告费账单", "广告后台 statement CSV / 发票 PDF", "必需（有广告投放时）"),
    ("月度仓储费报告", "库存 → 月度仓储费 Estimated Fee CSV", "可选，没有留空"),
    ("长期仓储费报告", "库存 → 超龄库存附加费 CSV", "可选，没有留空"),
    ("入库配置服务费报告", "货件 → 入库配置服务费 CSV", "可选，没有留空"),
    ("库存分类账报告", "库存 → 库存分类账汇总 CSV（季末存货估值与海外仓货物流留证）", "建议"),
    ("卖家费用税务发票", "数据报告 → 税务文件库 → 卖家费用发票 PDF（佣金与FBA官方税票）", "合规留证"),
]
DATA_DOMESTIC = [
    ("银行流水", "对公账户流水 .xls/.xlsx（每月 1 个）", "必需"),
    ("信用卡账单", "法人信用卡 PDF 账单（每月 1 个）", "有信用卡扣款时必需"),
    ("万里汇", "万里汇动账明细导出 .xlsx", "必需"),
    ("汇率资料", "本季度《人民币汇率中间价》Excel（Sheet0，含日期与币种列，月均+逐日共用）", "必需"),
    ("采购物流发票", "采购/物流发票 Excel/CSV/PDF（脚本按开票日期自动解析计成本；人工登记在 config 则可空）", "建议"),
    ("报销费用发票", "日常报销费用发票 PDF 与报销统计表（按开票归因日期放对应季度）", "建议"),
    ("工资与社保", "月度工资表与社保增减员说明", "有员工时必需"),
    ("报关出口单证", "出口报关单、放行单、箱唛发票与货代账单", "出口留证"),
]
DATA_EXTRA = [
    ("站点数据/亚马逊官方推送", "亚马逊官方季度税务推送（.xlsx 或 UUID .csv 文件包）", "推送后放入"),
    ("站点数据/领星数据", "领星 ERP 结算汇总与 MSKU 利润报表（可选）", "可选"),
    ("站点数据/优麦云数据", "优麦云 ERP 导出/OpenAPI/MCP 结算毛利数据（可选）", "可选"),
    ("站点数据/赛狐数据", "赛狐 ERP 导出/OpenAPI/MCP 店铺利润数据（可选）", "可选"),
    ("国内数据/合同与往来档案", "采购物流/代账税代/股东借款/劳动劳务合同原件", "台账建档"),
]
DATA_DOMAIN_TEXT = {
    "交易明细表": "Seller Central → Payments → Transaction View，按月导出 CSV",
    "结算单": "Seller Central → Payments → Statement View",
    "广告费账单": "广告平台 → Billing → Holiday/statement 导出 CSV，发票 PDF 一并保存",
    "月度仓储费报告": "Seller Central → 库存 → 月度仓储费，Storage Fee 报告",
    "长期仓储费报告": "Seller Central → 库存 → 库存仓储费（长期仓储附加费）",
    "入库配置服务费报告": "Seller Central → 货件 → 入库配置服务费",
    "库存分类账报告": "Seller Central → 库存 → 库存分类账（汇总视图 CSV）",
    "银行流水": "对公网银 → 电子回单/流水导出 .xls",
    "信用卡账单": "信用卡 App/网银 → 月度纸质/电子账单 PDF",
    "万里汇": "WorldFirst → 动账明细 → 导出 .xlsx",
    "汇率资料": "国家外汇管理局 www.safe.gov.cn → 人民币汇率中间价（月度 Excel；或让 AI 查 CFETS 后经确认填 config）",
    "采购物流发票": "供应商开票后保存 PDF/Excel，放入 国内数据/采购物流发票/<季度>/（脚本自动解析价税合计）",
}

SUFFIXES = {".csv", ".xls", ".xlsx", ".pdf", ".md"}


def site_folder(site: dict) -> str:
    """站点数据目录名：优先 config 的 folder 键；否则把展示名（如「美国站」）去掉「站」。

    与 generate_income_table 的 MARKETPLACE_CONFIG folder 映射保持同一目录口径。
    """
    name = str(site.get("folder") or site.get("name") or site.get("code") or "").strip()
    return name[:-1] if name.endswith("站") and len(name) > 1 else name


def count_files(directory: Path) -> int:
    if not directory.exists():
        return 0
    return sum(1 for p in directory.iterdir() if p.is_file() and p.suffix.lower() in SUFFIXES and not p.name.startswith("~$"))


def main() -> None:
    parser = argparse.ArgumentParser(description="季度数据盘点")
    parser.add_argument("--period", help="如 2026Q3；不填用 config 当前期间")
    args = parser.parse_args()

    config = load_config(ROOT) or {}
    period = args.period or current_period_key(ROOT)
    if not period:
        raise SystemExit("[ERROR] 无法确定期间：config.yaml 缺 period，也未用 --period 指定")
    parsed = parse_period({**config, "period": period})
    if args.period and args.period != str(config.get("period") or ""):
        # 用 --period 盘点其他季度时，标签跟随盘点期间而不是 config 的当前期间
        period_label = f"{parsed[0]}年Q{parsed[1]}" if parsed else period
    else:
        period_label = str(config.get("period_label") or period)
    print(f"== {period_label}（{period}）数据盘点 · 公司：{config.get('company') or '未填'} ==\n")

    missing_required = []
    for site in enabled_sites(config):
        site_code = str(site.get("code") or "")
        site_name = str(site.get("name") or site_code)
        folder = site_folder(site)
        print(f"—— 站点：{site_name} ——")
        for folder_name, desc, need in DATA_SITES:
            base = ROOT / "站点数据" / folder / folder_name
            n_quarter = count_files(base / period)
            n_base = count_files(base) if not (base / period).exists() else 0
            total = n_quarter + n_base
            mark = "✅" if total else ("⚠️" if need == "必需" else "➖")
            if not total and need == "必需":
                missing_required.append(f"站点数据/{folder}/{folder_name}/{period}/（{desc}）")
            extra = "" if n_quarter or not n_base else f"（注意：文件在基本目录，未归入 {period}/ 子目录）"
            print(f"  {mark} {folder_name}: {total} 个文件 [{need}]{extra}")
        print()

    print("—— 国内数据 ——")
    for folder, desc, need in DATA_DOMESTIC:
        base = ROOT / "国内数据" / folder
        n_quarter = count_files(base / period)
        n_base = count_files(base) if not (base / period).exists() else 0
        total = n_quarter + n_base
        mark = "✅" if total else ("⚠️" if need == "必需" else "➖")
        if not total and need == "必需":
            missing_required.append(f"国内数据/{folder}/{period}/（{desc}）")
        print(f"  {mark} {folder}: {total} 个文件 [{need}]")
    print()

    print("—— 官方推送、第三方 ERP 与合同档案 ——")
    push_dir = ROOT / "站点数据" / "亚马逊官方推送" / period
    push_cnt = count_files(push_dir)
    print(f"  {'✅' if push_cnt else '➖'} 站点数据/亚马逊官方推送/{period}: {push_cnt} 个文件 [推送后放入]")
    for erp_dir_name, erp_label in (("领星数据", "领星 ERP"), ("优麦云数据", "优麦云 ERP"), ("赛狐数据", "赛狐 ERP")):
        erp_cnt = count_files(ROOT / "站点数据" / erp_dir_name / period)
        if erp_cnt:
            print(f"  ✅ 站点数据/{erp_dir_name}/{period}: {erp_cnt} 个文件 [{erp_label} 辅助核对]")
    contract_dir = ROOT / "国内数据" / "合同与往来档案"
    contract_cnt = sum(1 for p in contract_dir.rglob("*") if p.is_file() and not p.name.startswith("~$")) if contract_dir.exists() else 0
    print(f"  {'✅' if contract_cnt else '➖'} 国内数据/合同与往来档案: {contract_cnt} 个文件 [台账建档]")
    print()

    print("—— 输出目录 ——")
    print(f"  生成报表/{period}/: {count_files(report_dir(ROOT)) if period == current_period_key(ROOT) else count_files(ROOT / '生成报表' / period)} 个文件\n")

    if missing_required:
        print("⚠ 缺少必需数据，下载指引：")
        for item in missing_required:
            folder_name = item.split("/")[1] if item.startswith("站点数据") else item.split("/")[1]
            guide = DATA_DOMAIN_TEXT.get(folder_name, "见 数据下载指引.md")
            print(f"  - {item}\n    → {guide}")
    else:
        print("✅ 必需数据齐备，可以按 AGENTS.md 开始汇总（或直接 python 工具脚本/generate_all.py）")


if __name__ == "__main__":
    main()
