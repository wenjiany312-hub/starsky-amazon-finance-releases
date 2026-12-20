# -*- coding: utf-8 -*-
"""CFO 经营决策中枢服务（Service 层）：
1. 双轨损益与库存估值（税务外账开票口径 vs 经营权责毛利口径 + SKU 进销存估值）
2. 资金水位与 90 天现金流安全垫预测（90-Day Cash Runway）
3. 简易资产负债轧平表（Balance Sheet Lite · 对接电子税务局季报前置报表）
4. 8 维 AI 财务异常体检雷达（Automated Financial Health Radar）
"""

from __future__ import annotations

import csv
import logging
from pathlib import Path
from typing import Any

from app.model.entities import CompanyDescriptor
from app.repository.document_repo import to_money
from app.repository.workspace_repo import (
    get_company,
    load_json_file,
    load_yaml_file,
    resolve_companies,
    resolve_target_quarters,
    save_json_file,
)
from app.service.dashboard_service import build_overview, get_amazon_and_push_details
from app.service.intake_service import list_pending_review_invoices
from app.service.ledger_service import (
    get_contracts_and_intercompany,
    get_payroll_ledger,
    get_procurement_ledger,
    get_reimbursement_ledger,
    get_treasury_ledger,
)
from app.service.tax_and_system_service import get_edition_mode

LOGGER = logging.getLogger("finance_server.service.cfo")

SKU_LEDGER_REL_PATH = Path("国内数据") / "SKU成本与库存台账.json"


def _discover_sold_skus_from_transactions(company: CompanyDescriptor, quarters: tuple[str, ...]) -> list[dict[str, Any]]:
    """从已投喂的亚马逊交易明细 CSV 自动扫描在售 SKU 与净销量，降低老板首次录入 SKU 成本的门槛。"""
    sku_buckets: dict[str, dict[str, Any]] = {}
    site_root = company.path / "站点数据"
    if not site_root.exists():
        return []

    for site_dir in sorted(d for d in site_root.iterdir() if d.is_dir() and d.name != "亚马逊官方推送"):
        tx_base = site_dir / "交易明细表"
        if not tx_base.exists():
            continue
        for q in quarters:
            q_dir = tx_base / q
            if not q_dir.exists():
                continue
            for csv_file in sorted(q_dir.glob("*.csv")):
                try:
                    with csv_file.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
                        lines = []
                        for _ in range(25):
                            pos = f.tell()
                            ln = f.readline()
                            if not ln:
                                break
                            if "sku" in ln.lower() and "," in ln:
                                f.seek(pos)
                                break
                            lines.append(ln)
                        else:
                            continue
                        reader = csv.DictReader(f)
                        if not reader.fieldnames:
                            continue
                        sku_col = next((c for c in reader.fieldnames if c and c.strip().lower() == "sku"), None)
                        qty_col = next((c for c in reader.fieldnames if c and c.strip().lower() in {"quantity", "数量", "qty"}), None)
                        type_col = next((c for c in reader.fieldnames if c and c.strip().lower() in {"type", "类型"}), None)
                        desc_col = next((c for c in reader.fieldnames if c and c.strip().lower() in {"description", "说明", "商品名称"}), None)
                        if not sku_col:
                            continue
                        for row in reader:
                            sku = str(row.get(sku_col) or "").strip()
                            if not sku or sku.lower() in {"nan", "none"}:
                                continue
                            tx_type = str(row.get(type_col) or "").lower() if type_col else "order"
                            raw_qty = to_money(row.get(qty_col)) if qty_col else 0.0
                            qty_delta = 0
                            if any(k in tx_type for k in ("refund", "退款")):
                                qty_delta = -int(abs(raw_qty) or 1)
                            elif any(k in tx_type for k in ("order", "订单", "shipment")):
                                qty_delta = int(abs(raw_qty) or 1)
                            entry = sku_buckets.setdefault(
                                sku,
                                {
                                    "sku": sku,
                                    "product_name": str(row.get(desc_col) or sku).strip()[:48] if desc_col else sku,
                                    "site_name": site_dir.name,
                                    "sold_qty": 0,
                                },
                            )
                            entry["sold_qty"] += qty_delta
                except OSError:
                    continue

    items = [v for v in sku_buckets.values() if v["sold_qty"] > 0]
    items.sort(key=lambda x: x["sold_qty"], reverse=True)
    return items[:25]


def _load_company_sku_and_cash_config(company: CompanyDescriptor, quarters: tuple[str, ...]) -> dict[str, Any]:
    """加载公司本地 SKU 单位成本/库存与资金水位配置（若未配置则自动从交易明细提取在售 SKU 草稿）。"""
    path = company.path / SKU_LEDGER_REL_PATH
    saved = load_json_file(path)
    items = list(saved.get("items") or []) if isinstance(saved, dict) else []
    auto_discovered = False

    if not items:
        discovered = _discover_sold_skus_from_transactions(company, quarters)
        if discovered:
            auto_discovered = True
            items = [
                {
                    "sku": d["sku"],
                    "product_name": d["product_name"],
                    "site_name": d["site_name"],
                    "unit_purchase_cost": 0.0,
                    "unit_head_freight": 0.0,
                    "sold_qty": max(0, int(d["sold_qty"])),
                    "fba_on_hand_qty": 0,
                    "in_transit_qty": 0,
                }
                for d in discovered
            ]

    return {
        "company_id": company.id,
        "company_name": company.short_name,
        "auto_discovered": auto_discovered,
        "current_cash_override": saved.get("current_cash_override") if isinstance(saved, dict) else None,
        "in_transit_payout_estimate": to_money(saved.get("in_transit_payout_estimate")) if isinstance(saved, dict) else 0.0,
        "items": items,
    }


def save_company_sku_and_cash_config(payload: dict[str, Any]) -> dict[str, Any]:
    """保存用户在 CFO 驾驶舱维护的 SKU 单位采购/头程成本、期末库存数量及资金水位修正值。"""
    company = get_company(str(payload["company_id"]))
    raw_items = payload.get("items") or []
    cleaned_items: list[dict[str, Any]] = []
    for row in raw_items:
        if not isinstance(row, dict):
            continue
        sku = str(row.get("sku") or "").strip()
        if not sku:
            continue
        cleaned_items.append({
            "sku": sku,
            "product_name": str(row.get("product_name") or sku).strip()[:80],
            "site_name": str(row.get("site_name") or "全站").strip()[:24],
            "unit_purchase_cost": max(0.0, to_money(row.get("unit_purchase_cost"))),
            "unit_head_freight": max(0.0, to_money(row.get("unit_head_freight"))),
            "sold_qty": max(0, int(float(row.get("sold_qty") or 0))),
            "fba_on_hand_qty": max(0, int(float(row.get("fba_on_hand_qty") or 0))),
            "in_transit_qty": max(0, int(float(row.get("in_transit_qty") or 0))),
        })

    cash_override = payload.get("current_cash_override")
    data = {
        "current_cash_override": round(float(cash_override), 2) if cash_override not in {None, ""} else None,
        "in_transit_payout_estimate": max(0.0, to_money(payload.get("in_transit_payout_estimate"))),
        "items": cleaned_items,
    }
    save_json_file(company.path / SKU_LEDGER_REL_PATH, data)
    LOGGER.info("已更新 [%s] CFO SKU 成本与库存估值台账（%d 个 SKU）", company.short_name, len(cleaned_items))
    return {"company_id": company.id, **data}


def build_cfo_cockpit(company_id: str, period: str) -> dict[str, Any]:
    """构建 CFO 经营决策中枢全量视图：双轨毛利与存货估值 + 90天现金流安全垫 + 简易资产负债表 + 8维体检雷达。"""
    companies = resolve_companies(company_id)
    quarters = resolve_target_quarters(period, companies)
    overview = build_overview(company_id, period)
    amazon_details = get_amazon_and_push_details(company_id, period)
    procurement = get_procurement_ledger(company_id, period)
    payroll = get_payroll_ledger(company_id, period)
    reimb = get_reimbursement_ledger(company_id, period)
    treasury = get_treasury_ledger(company_id, period)
    contracts = get_contracts_and_intercompany(company_id)
    pending_invs = list_pending_review_invoices(company_id, period)

    # ---------- 1. 双轨利润引擎（外账税务口径 vs 经营权责毛利口径 + 库存资产估值） ----------
    cost_by_key = {c["key"]: float(c["amount"]) for c in overview["cost_breakdown"]}
    tax_revenue = float(overview["kpis"]["income"])
    tax_net_profit = float(overview["kpis"]["profit"])
    tax_purchase_invoice_cost = round(cost_by_key.get("purchase_cost", 0.0), 2)
    tax_ad_fee = round(cost_by_key.get("ad_fee", 0.0), 2)
    tax_platform_fee = round(cost_by_key.get("platform_fee", 0.0), 2)
    tax_other_opex = round(
        tax_revenue - tax_net_profit - tax_purchase_invoice_cost - tax_ad_fee - tax_platform_fee,
        2,
    )

    sku_ledgers: list[dict[str, Any]] = []
    sku_cogs_sold_total = 0.0
    ending_inventory_value = 0.0
    priced_sku_count = 0
    total_cash_override = 0.0
    has_any_cash_override = False
    in_transit_payout_total = 0.0

    for comp in companies:
        sc = _load_company_sku_and_cash_config(comp, quarters)
        if sc["current_cash_override"] is not None:
            has_any_cash_override = True
            total_cash_override = round(total_cash_override + float(sc["current_cash_override"]), 2)
        in_transit_payout_total = round(in_transit_payout_total + float(sc["in_transit_payout_estimate"]), 2)

        for item in sc["items"]:
            unit_full = round(float(item["unit_purchase_cost"]) + float(item["unit_head_freight"]), 2)
            if unit_full > 0:
                priced_sku_count += 1
            sold_cogs = round(unit_full * int(item["sold_qty"]), 2)
            inv_val = round(unit_full * (int(item["fba_on_hand_qty"]) + int(item["in_transit_qty"])), 2)
            sku_cogs_sold_total = round(sku_cogs_sold_total + sold_cogs, 2)
            ending_inventory_value = round(ending_inventory_value + inv_val, 2)

        sku_ledgers.append(sc)

    has_priced_sku = priced_sku_count > 0
    operating_cogs = sku_cogs_sold_total if has_priced_sku else tax_purchase_invoice_cost
    operating_gross_profit = round(tax_revenue - operating_cogs - tax_platform_fee, 2)
    operating_net_profit = round(
        tax_revenue - operating_cogs - tax_ad_fee - tax_platform_fee - tax_other_opex,
        2,
    )
    profit_track_gap = round(operating_net_profit - tax_net_profit, 2)
    tacos = round(tax_ad_fee / tax_revenue, 4) if tax_revenue > 0 else 0.0
    platform_fee_ratio = round(tax_platform_fee / tax_revenue, 4) if tax_revenue > 0 else 0.0

    dual_track_profit = {
        "has_priced_sku": has_priced_sku,
        "priced_sku_count": priced_sku_count,
        "tax_track": {
            "label": "税务外账口径（按当季开票一次性列支）",
            "revenue": tax_revenue,
            "cogs_or_invoice": tax_purchase_invoice_cost,
            "ad_fee": tax_ad_fee,
            "platform_fee": tax_platform_fee,
            "other_opex": tax_other_opex,
            "net_profit": tax_net_profit,
            "margin": round(tax_net_profit / tax_revenue, 4) if tax_revenue > 0 else None,
        },
        "operating_track": {
            "label": "经营权责口径（按当期实售 SKU 成本匹配）" if has_priced_sku else "经营权责口径（待填 SKU 单价 · 当前暂对齐开票成本）",
            "revenue": tax_revenue,
            "sold_cogs": operating_cogs,
            "gross_profit": operating_gross_profit,
            "gross_margin": round(operating_gross_profit / tax_revenue, 4) if tax_revenue > 0 else None,
            "ad_fee": tax_ad_fee,
            "tacos": tacos,
            "platform_fee": tax_platform_fee,
            "platform_fee_ratio": platform_fee_ratio,
            "other_opex": tax_other_opex,
            "net_profit": operating_net_profit,
            "net_margin": round(operating_net_profit / tax_revenue, 4) if tax_revenue > 0 else None,
        },
        "ending_inventory_value": ending_inventory_value,
        "profit_gap": profit_track_gap,
        "gap_explanation": (
            f"经营净利润比税务外账高 ¥{profit_track_gap:,.2f}：主要系当期已开票备货沉淀在 FBA 在库/头程在途存货（期末货值 ¥{ending_inventory_value:,.2f}），并非真实经营亏损。"
            if has_priced_sku and profit_track_gap > 0.05
            else (
                f"经营净利润比税务外账低 ¥{abs(profit_track_gap):,.2f}：当期消化了前期备货库存，需关注补货现金占用。"
                if has_priced_sku and profit_track_gap < -0.05
                else "在下方录入主力 SKU 拿货单价、头程单价与在库数量后，系统将自动剥离跨季囤货干扰，算出真实售出毛利与期末库存资产！"
            )
        ),
        "company_sku_ledgers": sku_ledgers,
    }

    # ---------- 2. 资金水位与 90 天现金流安全垫预测（90-Day Cash Runway） ----------
    all_year_treasury = get_treasury_ledger(company_id, "ALL")
    derived_bank_balance = max(0.0, round(float(all_year_treasury["summary"]["net_cashflow"]), 2))
    available_cash = total_cash_override if has_any_cash_override else derived_bank_balance

    dossiers = procurement["vendor_dossiers"]
    prepaid_suppliers = round(
        sum(max(0.0, float(d["paid_total"]) - float(d["invoice_total"])) for d in dossiers),
        2,
    )
    payable_suppliers = round(
        sum(max(0.0, float(d["invoice_total"]) - float(d["paid_total"])) for d in dossiers),
        2,
    )
    unpaid_payroll = max(0.0, round(float(payroll["summary"]["unpaid_payable"]), 2))
    unpaid_reimbursements = max(
        0.0,
        round(float(reimb["summary"]["invoice_total"]) - float(reimb["summary"]["bank_reimb_paid"]), 2),
    )

    short_term_payables = round(payable_suppliers + unpaid_payroll + unpaid_reimbursements, 2)
    liquid_plus_transit = round(available_cash + in_transit_payout_total, 2)
    net_cash_buffer = round(liquid_plus_transit - short_term_payables, 2)

    # 月均刚性固定支出估算：在册员工月度应计薪酬社保 + 月均基础运营报销
    monthly_fixed_payroll = 0.0
    for comp in companies:
        cfg = load_yaml_file(comp.path / "config.yaml")
        emps = ((cfg.get("domestic_rules") or {}).get("payroll_accrual") or {}).get("employees") or []
        for e in emps:
            monthly_fixed_payroll += (
                to_money(e.get("monthly_salary"))
                + to_money(e.get("monthly_social_security"))
                + to_money(e.get("monthly_individual_income_tax"))
            )
    settled_q_count = max(1, sum(1 for q in overview["quarter_trend"] if q["settled"]))
    monthly_avg_opex = round(max(0.0, tax_other_opex - float(payroll["summary"]["accrued_total"])) / (settled_q_count * 3), 2)
    monthly_fixed_burn = round(max(500.0, monthly_fixed_payroll + monthly_avg_opex), 2)
    monthly_operating_net_inflow = round(operating_net_profit / (settled_q_count * 3), 2)

    runway_months = round(liquid_plus_transit / monthly_fixed_burn, 1) if monthly_fixed_burn > 0 else 99.0
    projection_90d = [
        {"horizon": "当前可用+在途", "cash": liquid_plus_transit, "safe_line": monthly_fixed_burn * 2},
        {"horizon": "+30天预测", "cash": round(liquid_plus_transit - (short_term_payables * 0.4) + monthly_operating_net_inflow, 2), "safe_line": monthly_fixed_burn * 2},
        {"horizon": "+60天预测", "cash": round(liquid_plus_transit - (short_term_payables * 0.7) + monthly_operating_net_inflow * 2, 2), "safe_line": monthly_fixed_burn * 2},
        {"horizon": "+90天预测", "cash": round(liquid_plus_transit - short_term_payables + monthly_operating_net_inflow * 3, 2), "safe_line": monthly_fixed_burn * 2},
    ]

    cash_runway = {
        "has_cash_override": has_any_cash_override,
        "available_cash": available_cash,
        "in_transit_payout": in_transit_payout_total,
        "payable_suppliers": payable_suppliers,
        "unpaid_payroll": unpaid_payroll,
        "unpaid_reimbursements": unpaid_reimbursements,
        "short_term_payables": short_term_payables,
        "net_cash_buffer": net_cash_buffer,
        "monthly_fixed_burn": monthly_fixed_burn,
        "runway_months": runway_months,
        "projection_90d": projection_90d,
    }

    # ---------- 3. 简易资产负债轧平表（Balance Sheet Lite · 电子税务局季报前置参考） ----------
    inter_events = contracts["intercompany_events"]
    paid_in_capital = round(
        sum(float(ev["amount"]) for ev in inter_events if ev["direction"] == "收入" and "实收资本" in ev["nature"]),
        2,
    )
    shareholder_loans = round(
        sum(float(ev["amount"]) for ev in inter_events if ev["direction"] == "收入" and "借款" in f"{ev['nature']} {ev['summary']}"),
        2,
    )
    other_payables_total = round(shareholder_loans + unpaid_reimbursements, 2)

    assets_rows = [
        {"item": "货币资金（银行公户及收款账户可用余额）", "amount": available_cash},
        {"item": "应收账款（亚马逊平台待结算在途回款）", "amount": in_transit_payout_total},
        {"item": "预付账款（预付合作工厂未回票货款）", "amount": prepaid_suppliers},
        {"item": "存货（FBA 海外仓在库 + 头程在途商品估值）", "amount": ending_inventory_value},
    ]
    total_assets = round(sum(r["amount"] for r in assets_rows), 2)

    total_liabilities = round(payable_suppliers + unpaid_payroll + other_payables_total, 2)
    opening_equity_adjustment = round(total_assets - total_liabilities - paid_in_capital - tax_net_profit, 2)
    total_equity = round(paid_in_capital + tax_net_profit + opening_equity_adjustment, 2)

    liabilities_equity_rows = [
        {"group": "流动负债", "item": "应付账款（已收数电票待公户支付货款）", "amount": payable_suppliers},
        {"group": "流动负债", "item": "应付职工薪酬（已计提尚未实发工资社保）", "amount": unpaid_payroll},
        {"group": "流动负债", "item": "其他应付款（股东借款及法人垫付待报销款）", "amount": other_payables_total},
        {"group": "所有者权益", "item": "实收资本（法人实缴注册出资款）", "amount": paid_in_capital},
        {"group": "所有者权益", "item": "本年累计净利润（按税务交付表损益口径）", "amount": tax_net_profit},
        {"group": "所有者权益", "item": "期初留存收益与往来平衡调节项", "amount": opening_equity_adjustment},
    ]

    balance_sheet_lite = {
        "balanced": abs(total_assets - (total_liabilities + total_equity)) < 0.02,
        "total_assets": total_assets,
        "total_liabilities": total_liabilities,
        "total_equity": total_equity,
        "assets": assets_rows,
        "liabilities_and_equity": liabilities_equity_rows,
        "note": "提示：电子税务局季报须先报《资产负债表》《利润表》再报增值税。本简表根据公户流水、欠薪矩阵、三流台账与库存估值自动轧平（资产总计 = 负债 + 所有者权益），供自报税或核对代账底稿参考。",
    }

    # ---------- 4. 8 维 AI 财务异常体检雷达（Automated Financial Health Radar） ----------
    edition = get_edition_mode()
    radar_items: list[dict[str, Any]] = []

    # 维度 1：官方税务推送与后台收入核对
    push_list = amazon_details["push_reconciliations"]
    if push_list:
        max_fee_ratio = max(float(p["combined_diagnosis"]["fee_diff_ratio"]) for p in push_list)
        st = "healthy" if max_fee_ratio <= 0.03 else ("warning" if max_fee_ratio <= 0.08 else "critical")
        radar_items.append({
            "id": "tax_push_consistency",
            "dimension": "涉税推送三方核对",
            "status": st,
            "metric": f"全站费用合并偏差 {max_fee_ratio * 100:.2f}%",
            "finding": "亚马逊官方报送数据与系统自算已完成对冲诊断，跨站代扣广告费已配平并附差异说明。" if st == "healthy" else "官方推送与后台自算费用偏差偏大，建议复核跨期广告账单与汇率。",
            "action_label": "查看推送核对",
            "target_section": "amazon",
        })
    else:
        radar_items.append({
            "id": "tax_push_consistency",
            "dimension": "涉税推送三方核对",
            "status": "healthy" if tax_revenue == 0 else "warning",
            "metric": "本期间暂无官方推送包",
            "finding": "收到亚马逊季度税务报送邮件后，拖入智能投喂舱即可自动完成 Gross 收入核对。",
            "action_label": "前往投喂推送包",
            "target_section": "feeding",
        })

    # 维度 2：对公银行未分类支出
    unclassified_cnt = int(treasury["summary"]["unclassified_count"])
    radar_items.append({
        "id": "unclassified_bank_tx",
        "dimension": "对公银行流水归类",
        "status": "healthy" if unclassified_cnt == 0 else "warning",
        "metric": f"未分类支出 {unclassified_cnt} 笔",
        "finding": "全部对公支出均已命中分类规则或特殊备注。" if unclassified_cnt == 0 else f"发现 {unclassified_cnt} 笔对公支出尚未归类，可在资金中心一键绑定对方户名关键词。",
        "action_label": "处理流水分类",
        "target_section": "treasury",
    })

    # 维度 3：采购 1..N 工厂三流合一与预付回票
    radar_items.append({
        "id": "three_flow_procurement",
        "dimension": "采购三流合一与欠票",
        "status": "warning" if prepaid_suppliers > 500 else "healthy",
        "metric": f"预付待回票 ¥{prepaid_suppliers:,.2f}",
        "finding": f"存在 ¥{prepaid_suppliers:,.2f} 公户已付货款尚未收回本季数电票（或属跨季开票），请跟进供应商催票归档。" if prepaid_suppliers > 500 else "各合作工厂发票流、公户资金流与合同档案勾稽平齐。",
        "action_label": "核查工厂档案",
        "target_section": "procurement",
    })

    # 维度 4：异常/扫描票据待人工补录队列
    pending_cnt = int(pending_invs["pending_count"])
    radar_items.append({
        "id": "invoice_anomaly_queue",
        "dimension": "票据自动解析质量",
        "status": "warning" if pending_cnt > 0 else "healthy",
        "metric": f"待补录异常票 {pending_cnt} 张",
        "finding": f"有 {pending_cnt} 张扫描件或特殊版式发票缺少金额/销方，可在投喂页在线补录无需手改 YAML。" if pending_cnt > 0 else "所有已归档 PDF 数电发票均已完整提取开票日、发票号、销方与价税合计。",
        "action_label": "补录异常票据",
        "target_section": "feeding",
    })

    # 维度 5：跨境收款公对公合规闭环
    psp_rows = treasury["worldfirst_rows"]
    legacy_psp_cnt = sum(1 for r in psp_rows if "过渡" in str(r.get("account_subject") or ""))
    radar_items.append({
        "id": "public_to_public_loop",
        "dimension": "跨境收款公对公闭环",
        "status": "healthy" if legacy_psp_cnt == 0 else "warning",
        "metric": "已建立公对公切换档案" if legacy_psp_cnt > 0 else "100% 企户公对公回款",
        "finding": "存在历史过渡期法人收款记录，已按公对公切换节点留痕，后续新季度保持企业同名收款户结汇入公户即可。" if legacy_psp_cnt > 0 else "跨境平台回款已实现企业收款户至对公基本户闭环。",
        "action_label": "查看资金合规",
        "target_section": "treasury",
    })

    # 维度 6：广告 TACOS 与平台履约费率健康度
    ad_status = "critical" if tacos > 0.25 else ("warning" if tacos > 0.16 else "healthy")
    radar_items.append({
        "id": "ad_and_fee_efficiency",
        "dimension": "广告 TACOS 与费率",
        "status": ad_status,
        "metric": f"TACOS {tacos * 100:.1f}% · 平台费 {platform_fee_ratio * 100:.1f}%",
        "finding": (
            "广告综合占比超过 25% 警戒线，显著侵蚀净利，建议收紧低转化词预算。"
            if ad_status == "critical"
            else ("广告占比处于成长期区间（16%~25%），建议持续跟踪自然单占比。" if ad_status == "warning" else "站内广告 TACOS 控制在健康区间（≤16%）。")
        ),
        "action_label": "分析站点费率",
        "target_section": "amazon",
    })

    # 维度 7：累计欠薪与净资金安全垫
    cash_st = "critical" if net_cash_buffer < -20000 else ("warning" if (net_cash_buffer < 0 or unpaid_payroll > 0) else "healthy")
    radar_items.append({
        "id": "payroll_and_cash_buffer",
        "dimension": "欠薪负债与资金安全垫",
        "status": cash_st,
        "metric": f"净安全垫 ¥{net_cash_buffer:,.0f} · 欠薪 ¥{unpaid_payroll:,.0f}",
        "finding": (
            f"当前可用现金+在途回款扣除欠薪（¥{unpaid_payroll:,.2f}）及待付货款后缺口 ¥{abs(net_cash_buffer):,.2f}，旺季备货前请预留流动性或补充真实公户余额。"
            if net_cash_buffer < 0
            else "可用现金足以覆盖全部应付工资与短期供应商货款。"
        ),
        "action_label": "查看工资与现金",
        "target_section": "payroll" if unpaid_payroll > 0 else "cfo",
    })

    # 维度 8：未结算跨期单据与交付就绪度
    unsettled_alerts = len(overview["alerts"])
    radar_items.append({
        "id": "quarter_settlement_readiness",
        "dimension": "新季度待结单据与交付",
        "status": "warning" if unsettled_alerts > 0 else "healthy",
        "metric": f"待结提醒 {unsettled_alerts} 项",
        "finding": overview["alerts"][0]["message"] if unsettled_alerts > 0 else "所选期间已结算完毕，可随时导出外包财务交付 ZIP 或查看报税直抄表。",
        "action_label": "前往交付/报税",
        "target_section": "tax" if edition == "internal_full" else "handoff",
    })

    penalty = sum(18 if r["status"] == "critical" else (7 if r["status"] == "warning" else 0) for r in radar_items)
    health_score = max(20, 100 - penalty)

    return {
        "company_id": company_id,
        "period": period,
        "dual_track_profit": dual_track_profit,
        "cash_runway": cash_runway,
        "balance_sheet_lite": balance_sheet_lite,
        "health_radar": {
            "score": health_score,
            "critical_count": sum(1 for r in radar_items if r["status"] == "critical"),
            "warning_count": sum(1 for r in radar_items if r["status"] == "warning"),
            "healthy_count": sum(1 for r in radar_items if r["status"] == "healthy"),
            "items": radar_items,
        },
    }
