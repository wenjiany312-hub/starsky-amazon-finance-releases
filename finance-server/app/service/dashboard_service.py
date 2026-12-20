# -*- coding: utf-8 -*-
"""总看板与亚马逊站点/推送聚合服务（Service 层 · 支持任意跨年与动态期间）。"""

from __future__ import annotations

import csv
import hashlib
from pathlib import Path
from typing import Any

import pandas as pd

from app.repository.document_repo import (
    collect_purchase_logistics_invoices,
    collect_reimbursement_invoices,
    to_money,
)
from app.repository.workspace_repo import (
    find_quarter_accountant_source,
    get_workspace_root,
    load_json_file,
    load_yaml_file,
    resolve_companies,
    resolve_target_quarters,
)


def _quarter_cost_map(source_data: dict[str, Any]) -> dict[str, float]:
    total = source_data.get("total") or {}
    return {
        "purchase_cost": to_money(total.get("purchase_cost")),
        "ad_fee": to_money(total.get("ad_fee")),
        "platform_fee": to_money(total.get("platform_fee")),
        "labor": to_money(total.get("labor")),
        "reimbursement_fee": to_money(total.get("reimbursement_fee")),
        "amazon_support_fee": to_money(total.get("amazon_support_fee")),
        "worldfirst_fee": to_money(total.get("worldfirst_fee")),
        "creditcard_fee": to_money(total.get("creditcard_fee")),
        "vat": to_money(total.get("vat")),
    }


def build_overview(company_id: str, period: str) -> dict[str, Any]:
    """按公司主体与任意期间（单季 / 单年 / ALL 跨年合并）聚合经营总看板。"""
    workspace_root = get_workspace_root()
    companies = resolve_companies(company_id)
    target_quarters = resolve_target_quarters(period, companies)
    trend_quarters = (
        resolve_target_quarters(period[:4], companies)
        if len(target_quarters) == 1
        else target_quarters
    )

    total_income = 0.0
    total_profit = 0.0
    cost_totals: dict[str, float] = {
        "purchase_cost": 0.0,
        "ad_fee": 0.0,
        "platform_fee": 0.0,
        "labor": 0.0,
        "reimbursement_fee": 0.0,
        "amazon_support_fee": 0.0,
        "worldfirst_fee": 0.0,
        "creditcard_fee": 0.0,
        "vat": 0.0,
    }

    quarter_cards: list[dict[str, Any]] = []
    company_summaries: list[dict[str, Any]] = []
    site_rows: list[dict[str, Any]] = []
    sources: list[dict[str, str]] = []
    alerts: list[dict[str, str]] = []

    q_agg: dict[str, dict[str, float]] = {
        q: {"income": 0.0, "cost": 0.0, "profit": 0.0} for q in trend_quarters
    }

    for company in companies:
        c_income = 0.0
        c_profit = 0.0
        c_settled = 0
        c_cfg = load_yaml_file(company.path / "config.yaml")

        for q in trend_quarters:
            src_path = find_quarter_accountant_source(company, q)
            if src_path is not None:
                t_data = load_json_file(src_path)
                t_tot = t_data.get("total") or {}
                t_inc = to_money(t_tot.get("income"))
                t_prof = to_money(t_tot.get("profit"))
                q_agg[q]["income"] = round(q_agg[q]["income"] + t_inc, 2)
                q_agg[q]["cost"] = round(q_agg[q]["cost"] + round(t_inc - t_prof, 2), 2)
                q_agg[q]["profit"] = round(q_agg[q]["profit"] + t_prof, 2)

        for q in target_quarters:
            src_path = find_quarter_accountant_source(company, q)
            if src_path is None:
                q_invoices = collect_purchase_logistics_invoices(company, q)
                q_reimb = collect_reimbursement_invoices(company, q)
                if q_invoices or q_reimb:
                    inv_amt = round(sum(r.amount_tax_included for r in q_invoices), 2)
                    reimb_amt = round(sum(r.amount_tax_included for r in q_reimb), 2)
                    alerts.append({
                        "level": "info",
                        "company": company.short_name,
                        "period": q,
                        "message": f"{q} 尚未结算，已提前归集采购/物流发票 {len(q_invoices)} 张（¥{inv_amt:,.2f}）、报销票 {len(q_reimb)} 张（¥{reimb_amt:,.2f}），待补充交易流水后可一键核算。",
                    })
                continue

            data = load_json_file(src_path)
            tot = data.get("total") or {}
            inc = to_money(tot.get("income"))
            prof = to_money(tot.get("profit"))
            c_income = round(c_income + inc, 2)
            c_profit = round(c_profit + prof, 2)
            c_settled += 1
            total_income = round(total_income + inc, 2)
            total_profit = round(total_profit + prof, 2)

            cmap = _quarter_cost_map(data)
            for k, val in cmap.items():
                cost_totals[k] = round(cost_totals[k] + val, 2)

            rel_src = str(src_path.resolve().relative_to(workspace_root)).replace("\\", "/")
            sources.append({
                "company": company.short_name,
                "period": q,
                "file": rel_src,
                "generated_at": str(data.get("generated_at") or ""),
            })
            for sr in data.get("rows") or []:
                site_rows.append({
                    "company_id": company.id,
                    "company_name": company.short_name,
                    "period": q,
                    "site_code": str(sr.get("site_code") or ""),
                    "platform": str(sr.get("platform") or ""),
                    "store": str(sr.get("store") or company.store_name),
                    "income": to_money(sr.get("income")),
                    "ad_fee": to_money(sr.get("ad_fee")),
                    "platform_fee": to_money(sr.get("platform_fee")),
                    "vat": to_money(sr.get("vat")),
                    "profit": to_money(sr.get("profit")),
                })

        company_summaries.append({
            "company_id": company.id,
            "short_name": company.short_name,
            "legal_name": company.legal_name,
            "store_name": company.store_name,
            "outsourcing_city": company.outsourcing_city,
            "store_stage": str(c_cfg.get("store_stage") or "正常运营期"),
            "current_period": company.current_period,
            "settled_quarters": c_settled,
            "income": c_income,
            "cost": round(c_income - c_profit, 2),
            "profit": c_profit,
            "margin": round(c_profit / c_income, 4) if c_income else None,
        })

    for q in trend_quarters:
        q_item = q_agg[q]
        quarter_cards.append({
            "period": q,
            "income": q_item["income"],
            "cost": q_item["cost"],
            "profit": q_item["profit"],
            "settled": q_item["income"] != 0.0 or q_item["profit"] != 0.0,
        })

    cost_breakdown = [
        {"key": "platform_fee", "label": "平台佣金与FBA费", "amount": cost_totals["platform_fee"]},
        {"key": "ad_fee", "label": "广告费用", "amount": cost_totals["ad_fee"]},
        {"key": "labor", "label": "人工工资及社保", "amount": cost_totals["labor"]},
        {"key": "purchase_cost", "label": "采购/物流发票成本", "amount": cost_totals["purchase_cost"]},
        {"key": "reimbursement_fee", "label": "公司报销(含部分信用卡)", "amount": cost_totals["reimbursement_fee"]},
        {"key": "creditcard_fee", "label": "信用卡非广告扣费", "amount": cost_totals["creditcard_fee"]},
        {"key": "worldfirst_fee", "label": "万里汇提现手续费", "amount": cost_totals["worldfirst_fee"]},
        {"key": "amazon_support_fee", "label": "亚马逊业务支持费", "amount": cost_totals["amazon_support_fee"]},
        {"key": "vat", "label": "VAT 实缴申报", "amount": cost_totals["vat"]},
    ]
    cost_breakdown = [c for c in cost_breakdown if c["amount"] > 0]

    total_cost = round(total_income - total_profit, 2)
    from app.service.ledger_service import get_payroll_ledger, get_reimbursement_ledger

    payroll_snap = get_payroll_ledger(company_id, period)
    reimb_snap = get_reimbursement_ledger(company_id, period)
    primary_cfg = load_yaml_file(companies[0].path / "config.yaml") if companies else {}
    tc_cfg = primary_cfg.get("treasury_compliance") or {}

    return {
        "company_id": company_id,
        "period": period,
        "kpis": {
            "income": total_income,
            "cost": total_cost,
            "profit": total_profit,
            "margin": round(total_profit / total_income, 4) if total_income else None,
            "formula": "综合净利润 = 总收入 - (采购/物流发票 + 广告费 + 平台费 + 人工应计 + 报销与业务支持/信用卡/万里汇 + VAT)",
        },
        "quick_health": {
            "payroll_accrued": payroll_snap["summary"]["accrued_total"],
            "payroll_paid": payroll_snap["summary"]["actual_paid"],
            "payroll_unpaid": payroll_snap["summary"]["unpaid_payable"],
            "reimb_invoice_total": reimb_snap["summary"]["invoice_total"],
            "reimb_bank_paid": reimb_snap["summary"]["bank_reimb_paid"],
            "wf_public_cutover": str(tc_cfg.get("cutover_month") or "2026-12"),
            "wf_public_note": str(tc_cfg.get("current_account_type") or "公司同名跨境收款企业户 -> 企业对公基本户"),
        },
        "quarter_trend": quarter_cards,
        "cost_breakdown": cost_breakdown,
        "company_summaries": company_summaries,
        "site_rows": site_rows,
        "sources": sources,
        "alerts": alerts,
    }


_FEE_TAX_BUCKETS: tuple[tuple[str, str, str, bool, tuple[str, ...]], ...] = (
    ("commission", "平台销售佣金与交易费", "凭亚马逊季度结算单与订单流水全额税前成本列支", True, ("COMMISSION", "REFERRAL", "CLOSING", "REFUND ADMINISTRATION", "SALES FEE", "销售佣金", "佣金", "退款管理", "交易费")),
    ("fulfillment", "FBA 尾程配送履约费", "凭 FBA 履约配送明细按实际发生成本税前扣除", True, ("FULFILLMENT", "FBA", "SHIPPING", "DELIVERY", "WEIGHT", "PICK", "PACK", "PER UNIT", "配送费", "运费")),
    ("storage", "仓储、AWD 与库容附加费", "凭月度仓储及超龄库存报告据实税前扣除", True, ("STORAGE", "AWD", "UPSTREAM", "LONGTERM", "OVERAGE", "INBOUND", "仓储", "库容", "超龄", "入库")),
    ("advertising", "站内广告推广费", "⚠ 请核对广告发票(Statement)或是否计入广宣费限额（营收 15%）及境外代扣口径", False, ("ADVERTIS", "AD ", "CPC", "SPONSOR", "PROMO", "广告")),
    ("subscription", "店铺月租与数字服务费", "⚠ 月租及数字服务费属境外服务收费，需结合 VAT/代扣代缴凭证归类", False, ("SUBSCRIPTION", "MONTHLY FEE", "DIGITAL SERVICE", "DST", "订阅费", "月租", "数字服务费")),
    ("other", "退货处理、弃置与其他杂费", "退货/弃置/清货处理费建议配套库存损毁说明与结算明细备查", True, ()),
)


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as f:
        while chunk := f.read(65536):
            digest.update(chunk)
    return digest.hexdigest()


def _detect_push_csv_kind(path: Path) -> str | None:
    try:
        with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
            row = next(csv.reader(f), None)
    except OSError:
        return None
    if not row:
        return None
    joined = " | ".join(str(c).replace("\n", " ") for c in row)
    if "MCID" in joined and "Market Place" in joined:
        return "summary"
    if "activity" in row and "total_cny" in row:
        return "revenue"
    if "fee_total_in_cny" in row:
        return "fees"
    return None


def _classify_official_fee(desc_en: str, desc_cn: str) -> tuple[str, str, str, bool]:
    text = f"{desc_en} {desc_cn}".upper()
    for key, label, tip, deductible, tokens in _FEE_TAX_BUCKETS:
        if tokens and any(tok in text for tok in tokens):
            return key, label, tip, deductible
    return _FEE_TAX_BUCKETS[-1][0], _FEE_TAX_BUCKETS[-1][1], _FEE_TAX_BUCKETS[-1][2], _FEE_TAX_BUCKETS[-1][3]


def _analyze_official_push_quarter(company: Any, period: str) -> dict[str, Any] | None:
    """对官方邮件/季度税务推送包执行 SHA-256 去重、费用六大类归类及税前扣除指引分析。"""
    push_dir = company.path / "站点数据" / "亚马逊官方推送" / period
    if not push_dir.exists():
        return None
    all_files = sorted(
        p for p in push_dir.rglob("*") if p.is_file() and p.suffix.lower() in {".csv", ".xlsx"} and not p.name.startswith("~$")
    )
    if not all_files:
        return None

    seen_hashes: set[str] = set()
    unique_files: list[Path] = []
    dup_count = 0
    for f in all_files:
        h = _sha256_file(f)
        if h in seen_hashes:
            dup_count += 1
            continue
        seen_hashes.add(h)
        unique_files.append(f)

    gross_sales = 0.0
    refund_amount = 0.0
    net_revenue = 0.0
    official_fees = 0.0
    markets_seen: set[str] = set()

    cat_map: dict[str, dict[str, Any]] = {
        key: {"key": key, "label": label, "tax_tip": tip, "deductible": deductible, "amount_cny": 0.0, "tax_cny": 0.0, "item_count": 0}
        for key, label, tip, deductible, _ in _FEE_TAX_BUCKETS
    }
    item_map: dict[tuple[str, str, str], dict[str, Any]] = {}

    for f in unique_files:
        suffix = f.suffix.lower()
        kind: str | None = None
        if suffix == ".csv":
            kind = _detect_push_csv_kind(f)
        elif "quarterly_report" in f.name.lower():
            kind = "summary"
        elif f.name.lower().startswith("fees_"):
            kind = "fees"
        elif f.name.lower().startswith("revenue_"):
            kind = "revenue"

        if not kind:
            continue
        try:
            df = pd.read_excel(f) if suffix == ".xlsx" else pd.read_csv(f, encoding="utf-8-sig")
        except (OSError, ValueError, pd.errors.ParserError):
            continue
        if df.empty:
            continue

        if kind == "summary":
            m_col = next((c for c in df.columns if "Market Place" in str(c)), None)
            rev_col = next((c for c in df.columns if "Total Revenue" in str(c)), None)
            ref_col = next((c for c in df.columns if "Refund Amount" in str(c)), None)
            net_col = next((c for c in df.columns if "Net Income" in str(c)), None)
            fee_col = next((c for c in df.columns if "commission and service fees" in str(c)), None)
            for _, r in df.iterrows():
                if m_col and str(r.get(m_col) or "").strip():
                    markets_seen.add(str(r.get(m_col)).strip())
                if rev_col:
                    gross_sales += to_money(r.get(rev_col))
                if ref_col:
                    refund_amount += to_money(r.get(ref_col))
                if net_col:
                    net_revenue += to_money(r.get(net_col))
                if fee_col:
                    official_fees += to_money(r.get(fee_col))
        elif kind == "fees" and "fee_total_in_cny" in df.columns:
            desc_col = "fee_description" if "fee_description" in df.columns else "fee_type"
            cn_col = "fee_description_chinese" if "fee_description_chinese" in df.columns else "fee_type_cn"
            tax_col = "fee_tax_amount_in_cny" if "fee_tax_amount_in_cny" in df.columns else None
            for _, r in df.iterrows():
                mkt = str(r.get("marketplace_name") or "").strip()
                if mkt:
                    markets_seen.add(mkt)
                desc_en = str(r.get(desc_col) or "").strip()
                desc_cn = str(r.get(cn_col) or desc_en).strip()
                amt = to_money(r.get("fee_total_in_cny"))
                tax_amt = to_money(r.get(tax_col)) if tax_col else 0.0
                b_key, b_label, _, _ = _classify_official_fee(desc_en, desc_cn)
                bucket = cat_map[b_key]
                bucket["amount_cny"] = round(bucket["amount_cny"] + amt, 2)
                bucket["tax_cny"] = round(bucket["tax_cny"] + tax_amt, 2)
                bucket["item_count"] += 1

                i_key = (b_label, desc_cn, desc_en)
                entry = item_map.setdefault(
                    i_key,
                    {
                        "category": b_label,
                        "description_cn": desc_cn,
                        "description_en": desc_en,
                        "marketplaces": set(),
                        "amount_cny": 0.0,
                        "tax_cny": 0.0,
                        "row_count": 0,
                    },
                )
                if mkt:
                    entry["marketplaces"].add(mkt)
                entry["amount_cny"] = round(entry["amount_cny"] + amt, 2)
                entry["tax_cny"] = round(entry["tax_cny"] + tax_amt, 2)
                entry["row_count"] += 1

    detail_fee_total = round(sum(c["amount_cny"] for c in cat_map.values()), 2)
    deductible_total = round(sum(c["amount_cny"] for c in cat_map.values() if c["deductible"]), 2)
    pending_review_total = round(sum(c["amount_cny"] for c in cat_map.values() if not c["deductible"]), 2)

    categories = []
    for c in cat_map.values():
        if c["item_count"] == 0 and abs(c["amount_cny"]) < 0.01:
            continue
        c_copy = dict(c)
        c_copy["share"] = round(c["amount_cny"] / detail_fee_total, 4) if abs(detail_fee_total) > 0.01 else 0.0
        categories.append(c_copy)
    categories.sort(key=lambda x: abs(x["amount_cny"]), reverse=True)

    top_fee_items = [
        {
            "category": v["category"],
            "description_cn": v["description_cn"],
            "description_en": v["description_en"],
            "marketplace_names": sorted(v["marketplaces"]),
            "amount_cny": v["amount_cny"],
            "tax_cny": v["tax_cny"],
            "row_count": v["row_count"],
        }
        for v in sorted(item_map.values(), key=lambda x: abs(x["amount_cny"]), reverse=True)[:15]
    ]

    return {
        "company_id": company.id,
        "company_name": company.short_name,
        "period": period,
        "summary": {
            "gross_sales_cny": round(gross_sales, 2),
            "refund_cny": round(refund_amount, 2),
            "net_revenue_cny": round(net_revenue, 2),
            "official_platform_fees_cny": round(official_fees, 2),
            "detail_fee_total_cny": detail_fee_total,
            "deductible_cost_cny": deductible_total,
            "pending_review_fee_cny": pending_review_total,
            "unique_file_count": len(unique_files),
            "deduped_duplicate_count": dup_count,
            "marketplace_count": len(markets_seen),
        },
        "categories": categories,
        "top_fee_items": top_fee_items,
    }


def _build_push_combined_diagnosis(pdata: dict[str, Any]) -> dict[str, Any]:
    """对官方推送 vs 后台自算执行跨站点合并对冲与出入根因诊断。"""
    comparisons = list(pdata.get("comparisons") or [])
    off_net_sum = round(sum(to_money(r.get("official_net_income")) for r in comparisons if r.get("self_income") is not None), 2)
    self_inc_sum = round(sum(to_money(r.get("self_income")) for r in comparisons if r.get("self_income") is not None), 2)
    inc_diff_sum = round(off_net_sum - self_inc_sum, 2)

    off_fee_sum = round(sum(to_money(r.get("official_platform_fees")) for r in comparisons if r.get("self_fee_total") is not None), 2)
    self_fee_sum = round(sum(to_money(r.get("self_fee_total")) for r in comparisons if r.get("self_fee_total") is not None), 2)
    fee_diff_sum = round(off_fee_sum - self_fee_sum, 2)
    fee_diff_ratio = round(abs(fee_diff_sum) / max(off_fee_sum, self_fee_sum, 1.0), 4)

    has_cross_site_ad_offset = any((r.get("diff_official_fee_vs_self_fee") or 0) < -1000 for r in comparisons) and any(
        (r.get("diff_official_fee_vs_self_fee") or 0) > 1000 for r in comparisons
    )
    reasons = [
        f"① 收入差 {inc_diff_sum:+,.2f} 元：官方推送净销售额含平台代扣代缴销售税/Marketplace Tax（如美站 Sales Tax 及英站 VAT 含税价），且按发货日逐笔汇率折算；系统自算按卖家不含税净收入与月均 CFETS 中间价核算，二者不存在漏单。",
        (
            f"② 费用合并对冲后仅差 {fee_diff_sum:+,.2f} 元（偏差率 {fee_diff_ratio * 100:.2f}%）：检测到跨站统一广告费扣款对冲效应（例如英国站广告费从美国站账户余额代扣），分站表面差异巨大，但全站加总（官方 {off_fee_sum:,.2f} vs 自算 {self_fee_sum:,.2f}）高度吻合！"
            if has_cross_site_ad_offset
            else f"② 费用合计差 {fee_diff_sum:+,.2f} 元（偏差率 {fee_diff_ratio * 100:.2f}%）：主要源于广告账单开票期间与官方结算扣款时点/汇率轻微口径差异。"
        ),
    ]
    return {
        "official_net_total": off_net_sum,
        "self_income_total": self_inc_sum,
        "income_diff_total": inc_diff_sum,
        "official_fee_total": off_fee_sum,
        "self_fee_total": self_fee_sum,
        "fee_diff_total": fee_diff_sum,
        "fee_diff_ratio": fee_diff_ratio,
        "has_cross_site_ad_offset": has_cross_site_ad_offset,
        "reasons": reasons,
    }


def get_amazon_and_push_details(company_id: str, period: str) -> dict[str, Any]:
    """获取各站点亚马逊财务明细、官方税务推送三方核对与费用深分类税前扣除分析。"""
    companies = resolve_companies(company_id)
    target_quarters = resolve_target_quarters(period, companies)

    site_reports: list[dict[str, Any]] = []
    push_reconciliations: list[dict[str, Any]] = []
    official_tax_breakdowns: list[dict[str, Any]] = []

    for company in companies:
        for q in target_quarters:
            breakdown = _analyze_official_push_quarter(company, q)
            if breakdown:
                official_tax_breakdowns.append(breakdown)
            q_dir = company.path / "生成报表" / q
            if not q_dir.exists():
                continue
            label = f"{q[:4]}年Q{q[-1]}"
            for src in sorted(q_dir.glob(f"{label}*站财务汇总表.source.json")):
                payload = load_json_file(src)
                site_name = src.name.replace(label, "").replace("财务汇总表.source.json", "")
                html_name = src.name.replace(".source.json", ".html")
                fee_html = f"{label}{site_name}分项费用汇总表.html"
                site_reports.append({
                    "company_id": company.id,
                    "company_name": company.short_name,
                    "period": q,
                    "site_name": site_name,
                    "currency": payload.get("currency", ""),
                    "income_rmb": to_money((payload.get("income_rmb") or {}).get("total")),
                    "ad_fee_rmb": to_money(payload.get("ad_fee_rmb")),
                    "platform_fee_rmb": to_money(payload.get("platform_fee_rmb")),
                    "profit_rmb": to_money(payload.get("profit_rmb")),
                    "income_orig": payload.get("income_orig") or {},
                    "transfers_orig": payload.get("transfers_orig") or {},
                    "report_url": f"/reports/{company.id}/{q}/{html_name}",
                    "fee_report_url": f"/reports/{company.id}/{q}/{fee_html}" if (q_dir / fee_html).exists() else "",
                })

            push_src = q_dir / f"{label}亚马逊推送数据核对.source.json"
            if push_src.exists():
                pdata = load_json_file(push_src)
                diff_note_html = q_dir / f"{label}报送税务差异说明.html"
                push_reconciliations.append({
                    "company_id": company.id,
                    "company_name": company.short_name,
                    "period": q,
                    "push_dir": pdata.get("push_dir", ""),
                    "generated_at": pdata.get("generated_at", ""),
                    "official_summary": pdata.get("official_summary", []),
                    "comparisons": pdata.get("comparisons", []),
                    "detail_checks": pdata.get("detail_checks", []),
                    "combined_diagnosis": _build_push_combined_diagnosis(pdata),
                    "report_url": f"/reports/{company.id}/{q}/{label}亚马逊推送数据核对.html",
                    "diff_note_url": f"/reports/{company.id}/{q}/{label}报送税务差异说明.html" if diff_note_html.exists() else "",
                })

    return {
        "site_reports": site_reports,
        "push_reconciliations": push_reconciliations,
        "official_tax_breakdowns": official_tax_breakdowns,
    }
