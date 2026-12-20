# -*- coding: utf-8 -*-
"""分项台账服务：采购、物流报关、报销、工资社保、资金流水（含规则回写）与合同往来（支持任意跨年）。"""

from __future__ import annotations

from dataclasses import asdict
from pathlib import Path
import re
from typing import Any
import uuid

import pandas as pd

from app.repository.document_repo import (
    collect_bank_transactions,
    collect_contracts,
    collect_customs_batches,
    collect_purchase_logistics_invoices,
    collect_reimbursement_invoices,
    to_money,
)
from app.repository.workspace_repo import (
    find_quarter_accountant_source,
    get_company,
    load_json_file,
    load_yaml_file,
    resolve_companies,
    resolve_target_quarters,
    save_json_file,
    save_yaml_file,
)


def _normalize_vendor_alias(vendor: str) -> str:
    """统一供应商名称，剥离省市区镇前缀与企业组织后缀以做模糊关联对齐。"""
    text = str(vendor or "").strip()
    text = re.sub(r"^(?:[\u4e00-\u9fa5]{2,6}(?:省|市|区|县|镇))+", "", text)
    for suffix in ("有限责任公司", "有限公司", "分公司", "工厂", "厂"):
        text = text.replace(suffix, "")
    return text.strip()


def _extract_payee_vendor_aliases(cfg: dict[str, Any], known_vendors: set[str]) -> dict[str, str]:
    """从 config.yaml special_remarks 摘要中提取个人收款人与工厂主体映射。"""
    aliases: dict[str, str] = {}
    remarks = (cfg.get("domestic_rules") or {}).get("special_remarks") or []
    for item in remarks:
        if not isinstance(item, dict):
            continue
        payee = str(item.get("name") or "").strip()
        desc = str(item.get("desc") or "").strip()
        if not payee or not desc:
            continue
        for vendor in known_vendors:
            clean_v = _normalize_vendor_alias(vendor)
            if vendor in desc or (len(clean_v) >= 4 and clean_v in desc):
                aliases[payee] = vendor
                break
    return aliases


def _annual_scope_for_period(period: str) -> str:
    """根据当前查询期间推断所属年度汇总范围（单季取当年，ALL 取 ALL）。"""
    clean = (period or "").strip()
    if re.fullmatch(r"20\d{2}Q[1-4]", clean):
        return clean[:4]
    if re.fullmatch(r"20\d{2}", clean):
        return clean
    return "ALL"


def _collect_company_vendor_dossiers(
    company: Any,
    period: str,
) -> list[dict[str, Any]]:
    """按公司×供应商聚合 1..N 采购工厂三流合一档案（合同 × 发票 × 公户货款）。"""
    annual_scope = _annual_scope_for_period(period)
    all_year_invs = [r for r in collect_purchase_logistics_invoices(company, annual_scope) if "物流" not in r.category]
    all_year_txs = [
        t
        for t in collect_bank_transactions(company, annual_scope)
        if t.direction == "支出" and t.category in {"进货成本", "投资阶段支出"}
    ]
    contracts = [c for c in collect_contracts(company) if c.category in {"采购物流合同", "股东借款与代付"}]

    internal_placeholders = {
        "合作供应商 / 服务方",
        "外部运营顾问",
        "法人/股东 / 内部",
        f"{company.owner_name} / 内部",
    }

    cfg = load_yaml_file(company.path / "config.yaml")
    known_vendors: set[str] = {r.vendor for r in all_year_invs if r.vendor}
    for c in contracts:
        if c.counterparty and c.counterparty not in internal_placeholders:
            known_vendors.add(c.counterparty)
    for t in all_year_txs:
        if t.counterparty and len(t.counterparty) >= 4:
            known_vendors.add(t.counterparty)

    payee_aliases = _extract_payee_vendor_aliases(cfg, known_vendors)

    def _resolve_vendor(name: str) -> str:
        raw = str(name or "").strip()
        return payee_aliases.get(raw, raw)

    period_set = set(resolve_target_quarters(period, [company]))
    is_annual_or_all = len(period_set) > 1
    buckets: dict[str, dict[str, Any]] = {}

    def _bucket(vendor_name: str) -> dict[str, Any]:
        key = vendor_name or "未识别供应商"
        if key not in buckets:
            buckets[key] = {
                "company_id": company.id,
                "company_name": company.short_name,
                "vendor_name": key,
                "alias_payees": set(),
                "contracts": [],
                "period_invoices": [],
                "annual_invoices": [],
                "period_payments": [],
                "annual_payments": [],
            }
        return buckets[key]

    for inv in all_year_invs:
        b = _bucket(inv.vendor)
        inv_dict = asdict(inv)
        b["annual_invoices"].append(inv_dict)
        if inv.period in period_set:
            b["period_invoices"].append(inv_dict)

    for tx in all_year_txs:
        resolved = _resolve_vendor(tx.counterparty)
        b = _bucket(resolved)
        if resolved != tx.counterparty:
            b["alias_payees"].add(tx.counterparty)
        tx_dict = asdict(tx)
        b["annual_payments"].append(tx_dict)
        if tx.period in period_set:
            b["period_payments"].append(tx_dict)

    for c in contracts:
        if not c.counterparty or c.counterparty in internal_placeholders:
            continue
        matched_key = next(
            (
                k
                for k in buckets
                if k == c.counterparty
                or (_normalize_vendor_alias(k) and _normalize_vendor_alias(k) in _normalize_vendor_alias(c.counterparty))
            ),
            c.counterparty,
        )
        _bucket(matched_key)["contracts"].append(asdict(c))

    dossiers: list[dict[str, Any]] = []
    for vendor_name, b in buckets.items():
        p_inv = round(sum(float(i["amount_tax_included"]) for i in b["period_invoices"]), 2)
        p_paid = round(sum(float(t["amount"]) for t in b["period_payments"]), 2)
        a_inv = round(sum(float(i["amount_tax_included"]) for i in b["annual_invoices"]), 2)
        a_paid = round(sum(float(t["amount"]) for t in b["annual_payments"]), 2)
        p_diff = round(p_inv - p_paid, 2)
        a_diff = round(a_inv - a_paid, 2)

        if is_annual_or_all:
            active = bool(b["annual_invoices"] or b["annual_payments"] or b["contracts"])
            disp_inv, disp_paid, disp_diff = a_inv, a_paid, a_diff
            shown_invs, shown_pays = b["annual_invoices"], b["annual_payments"]
        else:
            active = bool(b["period_invoices"] or b["period_payments"])
            disp_inv, disp_paid, disp_diff = p_inv, p_paid, p_diff
            shown_invs, shown_pays = b["period_invoices"], b["period_payments"]
        if not active:
            continue

        if abs(disp_diff) <= 0.05:
            status = "三流/期平齐" if b["contracts"] else "发票付款平齐(补归档合同)"
        elif abs(a_diff) <= 0.05 and a_inv > 0:
            status = "跨期预付/延后开票(全年已平)"
        elif disp_paid > disp_inv + 0.05:
            status = "公户已预付/待回发票"
        else:
            status = "已收发票/待公户付款或法人代付"

        dossiers.append({
            "company_id": b["company_id"],
            "company_name": b["company_name"],
            "vendor_name": vendor_name,
            "alias_payees": sorted(b["alias_payees"]),
            "contract_count": len(b["contracts"]),
            "invoice_count": len(shown_invs),
            "payment_count": len(shown_pays),
            "invoice_total": disp_inv,
            "paid_total": disp_paid,
            "difference": disp_diff,
            "annual_invoice_total": a_inv,
            "annual_paid_total": a_paid,
            "annual_difference": a_diff,
            "reconcile_status": status,
            "contracts": b["contracts"],
            "invoices": shown_invs,
            "payments": shown_pays,
        })

    return sorted(dossiers, key=lambda d: max(d["invoice_total"], d["paid_total"]), reverse=True)


def get_procurement_ledger(company_id: str, period: str) -> dict[str, Any]:
    """获取采购台账（按开票日期归因）、对公付款勾稽及 1..N 合作工厂三流合一档案。"""
    companies = resolve_companies(company_id)
    all_invoices = []
    bank_purchase_paid = 0.0
    vendor_dossiers: list[dict[str, Any]] = []

    for company in companies:
        invs = [r for r in collect_purchase_logistics_invoices(company, period) if "物流" not in r.category]
        all_invoices.extend(asdict(r) for r in invs)
        txs = collect_bank_transactions(company, period)
        bank_purchase_paid = round(
            bank_purchase_paid + sum(t.amount for t in txs if t.direction == "支出" and t.category in {"进货成本", "投资阶段支出"}),
            2,
        )
        vendor_dossiers.extend(_collect_company_vendor_dossiers(company, period))

    invoice_total = round(sum(item["amount_tax_included"] for item in all_invoices), 2)
    return {
        "summary": {
            "invoice_count": len(all_invoices),
            "invoice_total": invoice_total,
            "bank_purchase_paid": bank_purchase_paid,
            "difference": round(invoice_total - bank_purchase_paid, 2),
            "vendor_count": len(vendor_dossiers),
            "note": "采购成本严格按发票开票日期归入所属季度；支持按合作工厂聚合合同、数电票与对公付款（含个体户经营者个人收款映射）。",
        },
        "rows": all_invoices,
        "vendor_dossiers": vendor_dossiers,
    }


COMPLIANCE_BATCH_REL_PATH = Path("国内数据") / "采购报关批次合规台账.json"


def _decorate_compliance_batch(raw: dict[str, Any], company_name: str) -> dict[str, Any]:
    """计算单票发货批次的五证齐套得分（0~5）与闭环状态标签。"""
    has_contract = bool(str(raw.get("contract_ref") or "").strip()) and str(raw.get("contract_status") or "") != "待补拟"
    has_purchase_inv = bool(str(raw.get("purchase_invoice_no") or "").strip() or to_money(raw.get("purchase_amount")) > 0)
    has_logistics_inv = bool(str(raw.get("logistics_invoice_no") or "").strip() or to_money(raw.get("logistics_amount")) > 0)
    has_customs_decl = bool(raw.get("has_customs_declaration"))
    has_packing_or_fba = bool(raw.get("has_packing_invoice") or raw.get("has_fba_receipt"))

    checks = [has_contract, has_purchase_inv, has_logistics_inv, has_customs_decl, has_packing_or_fba]
    done_cnt = sum(1 for x in checks if x)
    if done_cnt == 5:
        status_label = "5/5 五证全闭环"
    elif done_cnt >= 3:
        status_label = f"{done_cnt}/5 核心齐备(待补尾项)"
    else:
        status_label = f"{done_cnt}/5 待完善单证"

    return {
        "batch_id": str(raw.get("batch_id") or ""),
        "company_id": str(raw.get("company_id") or ""),
        "company_name": company_name,
        "period": str(raw.get("period") or ""),
        "batch_title": str(raw.get("batch_title") or ""),
        "fba_shipment_id": str(raw.get("fba_shipment_id") or ""),
        "export_mode": str(raw.get("export_mode") or "9810跨境电商B2B出口"),
        "contract_ref": str(raw.get("contract_ref") or ""),
        "contract_status": str(raw.get("contract_status") or "已拟定存档(未盖章)"),
        "purchase_vendor": str(raw.get("purchase_vendor") or ""),
        "purchase_invoice_no": str(raw.get("purchase_invoice_no") or ""),
        "purchase_amount": to_money(raw.get("purchase_amount")),
        "logistics_vendor": str(raw.get("logistics_vendor") or ""),
        "logistics_invoice_no": str(raw.get("logistics_invoice_no") or ""),
        "logistics_amount": to_money(raw.get("logistics_amount")),
        "has_customs_declaration": has_customs_decl,
        "has_packing_invoice": bool(raw.get("has_packing_invoice")),
        "has_fba_receipt": bool(raw.get("has_fba_receipt")),
        "dir_path": str(raw.get("dir_path") or ""),
        "note": str(raw.get("note") or ""),
        "completeness_count": done_cnt,
        "completeness_label": status_label,
    }


def _collect_company_compliance_batches(
    company: Any,
    period: str,
    raw_batches: list[dict[str, Any]],
    purchase_invs: list[Any],
    logistics_invs: list[Any],
    contracts: list[Any],
) -> list[dict[str, Any]]:
    """合并已保存的手工批次台账与自动从报关文件夹+当季合同发票推导的批次记录。"""
    target_set = set(resolve_target_quarters(period, [company]))
    saved_payload = load_json_file(company.path / COMPLIANCE_BATCH_REL_PATH)
    saved_list = list(saved_payload.get("batches") or []) if isinstance(saved_payload, dict) else []

    by_id: dict[str, dict[str, Any]] = {}
    for item in saved_list:
        if isinstance(item, dict) and str(item.get("period") or "") in target_set:
            bid = str(item.get("batch_id") or "")
            if bid:
                by_id[bid] = _decorate_compliance_batch({**item, "company_id": company.id}, company.short_name)

    purchase_contracts = [c for c in contracts if "采购" in c.category]
    default_contract = purchase_contracts[0].contract_no if purchase_contracts and purchase_contracts[0].contract_no != "-" else (purchase_contracts[0].title if purchase_contracts else "")

    for idx, cb in enumerate(raw_batches, start=1):
        auto_id = f"AUTO-{company.id}-{cb['period']}-{idx:02d}"
        if auto_id in by_id:
            continue
        f_names = " ".join(str(f.get("name") or "").lower() for f in cb.get("files") or [])
        has_decl = any(k in f_names for k in ("报关", "放行", "9810", "declaration", "customs", "预录入", "底单"))
        has_pack = any(k in f_names for k in ("箱单", "箱唛", "发票", "packing", "invoice", "清单"))
        q_p_invs = [p for p in purchase_invs if p.period == cb["period"]]
        q_l_invs = [l for l in logistics_invs if l.period == cb["period"]]
        p_pick = q_p_invs[0] if q_p_invs else None
        l_pick = q_l_invs[0] if q_l_invs else None

        by_id[auto_id] = _decorate_compliance_batch(
            {
                "batch_id": auto_id,
                "company_id": company.id,
                "period": cb["period"],
                "batch_title": cb["batch_name"],
                "fba_shipment_id": "",
                "export_mode": "9810跨境电商B2B出口" if "9810" in f_names else "合规出口报关/专线留证",
                "contract_ref": default_contract,
                "contract_status": "已拟定存档(未盖章)" if default_contract else "待补拟",
                "purchase_vendor": p_pick.vendor if p_pick else "",
                "purchase_invoice_no": p_pick.invoice_no if p_pick else "",
                "purchase_amount": p_pick.amount_tax_included if p_pick else 0.0,
                "logistics_vendor": l_pick.vendor if l_pick else "",
                "logistics_invoice_no": l_pick.invoice_no if l_pick else "",
                "logistics_amount": l_pick.amount_tax_included if l_pick else 0.0,
                "has_customs_declaration": has_decl,
                "has_packing_invoice": has_pack,
                "has_fba_receipt": False,
                "dir_path": cb.get("dir_path") or "",
                "note": "系统根据报关出口文件夹与当季合同发票自动串联（可点击编辑补充 FBA 货件号与精确映射）",
            },
            company.short_name,
        )

    return sorted(by_id.values(), key=lambda x: (x["period"], x["batch_id"]), reverse=True)


def upsert_shipment_compliance_batch(payload: dict[str, Any]) -> dict[str, Any]:
    """新建或更新单票采购×合同×发票×物流×报关×FBA货件（五证合一）批次合规台账记录。"""
    company = get_company(str(payload["company_id"]))
    file_path = company.path / COMPLIANCE_BATCH_REL_PATH
    saved_payload = load_json_file(file_path)
    items: list[dict[str, Any]] = list(saved_payload.get("batches") or []) if isinstance(saved_payload, dict) else []

    batch_id = str(payload.get("batch_id") or "").strip() or f"BATCH-{company.id}-{uuid.uuid4().hex[:8].upper()}"
    entry = {
        "batch_id": batch_id,
        "company_id": company.id,
        "period": str(payload["period"]).strip(),
        "batch_title": str(payload["batch_title"]).strip(),
        "fba_shipment_id": str(payload.get("fba_shipment_id") or "").strip(),
        "export_mode": str(payload.get("export_mode") or "9810跨境电商B2B出口").strip(),
        "contract_ref": str(payload.get("contract_ref") or "").strip(),
        "contract_status": str(payload.get("contract_status") or "已拟定存档(未盖章)").strip(),
        "purchase_vendor": str(payload.get("purchase_vendor") or "").strip(),
        "purchase_invoice_no": str(payload.get("purchase_invoice_no") or "").strip(),
        "purchase_amount": to_money(payload.get("purchase_amount")),
        "logistics_vendor": str(payload.get("logistics_vendor") or "").strip(),
        "logistics_invoice_no": str(payload.get("logistics_invoice_no") or "").strip(),
        "logistics_amount": to_money(payload.get("logistics_amount")),
        "has_customs_declaration": bool(payload.get("has_customs_declaration", False)),
        "has_packing_invoice": bool(payload.get("has_packing_invoice", False)),
        "has_fba_receipt": bool(payload.get("has_fba_receipt", False)),
        "note": str(payload.get("note") or "").strip(),
    }

    replaced = False
    for idx, existing in enumerate(items):
        if isinstance(existing, dict) and str(existing.get("batch_id") or "") == batch_id:
            entry["dir_path"] = str(existing.get("dir_path") or "")
            items[idx] = entry
            replaced = True
            break
    if not replaced:
        items.append(entry)

    save_json_file(file_path, {"batches": items})
    decorated = _decorate_compliance_batch(entry, company.short_name)
    return {"company_id": company.id, "batch": decorated}


def get_logistics_customs_ledger(company_id: str, period: str) -> dict[str, Any]:
    """获取头程物流发票台账、出口报关/发货批次档案及五证合一批次合规总台账。"""
    companies = resolve_companies(company_id)
    logistics_invoices = []
    batches = []
    compliance_batches: list[dict[str, Any]] = []
    bank_logistics_paid = 0.0

    for company in companies:
        all_p_l_invs = collect_purchase_logistics_invoices(company, period)
        p_invs = [r for r in all_p_l_invs if "物流" not in r.category]
        l_invs = [r for r in all_p_l_invs if "物流" in r.category]
        logistics_invoices.extend(asdict(r) for r in l_invs)

        c_batches = collect_customs_batches(company, period)
        batches.extend(c_batches)
        contracts = collect_contracts(company)
        compliance_batches.extend(
            _collect_company_compliance_batches(company, period, c_batches, p_invs, l_invs, contracts)
        )

        txs = collect_bank_transactions(company, period)
        bank_logistics_paid = round(
            bank_logistics_paid + sum(t.amount for t in txs if t.direction == "支出" and t.category == "物流成本"),
            2,
        )

    closed_cnt = sum(1 for b in compliance_batches if b["completeness_count"] == 5)
    return {
        "summary": {
            "invoice_count": len(logistics_invoices),
            "invoice_total": round(sum(i["amount_tax_included"] for i in logistics_invoices), 2),
            "bank_logistics_paid": bank_logistics_paid,
            "batch_count": len(batches),
            "compliance_batch_count": len(compliance_batches),
            "fully_closed_batch_count": closed_cnt,
        },
        "invoices": logistics_invoices,
        "batches": batches,
        "compliance_batches": compliance_batches,
    }


def get_reimbursement_ledger(company_id: str, period: str) -> dict[str, Any]:
    """获取日常报销费用发票、信用卡非广告扣款与跨期往来提示。"""
    companies = resolve_companies(company_id)
    target_quarters = resolve_target_quarters(period, companies)
    invoice_rows = []
    creditcard_rows = []
    notes: list[dict[str, str]] = []
    bank_reimb_paid = 0.0

    for company in companies:
        invs = collect_reimbursement_invoices(company, period)
        invoice_rows.extend(asdict(r) for r in invs)
        txs = collect_bank_transactions(company, period)
        bank_reimb_paid = round(
            bank_reimb_paid + sum(t.amount for t in txs if t.direction == "支出" and t.category == "报销费用"),
            2,
        )
        cfg = load_yaml_file(company.path / "config.yaml")
        mc = cfg.get("manual_costs") or {}
        rr = mc.get("reimbursement_reconciliation") or {}
        for note in rr.get("invoice_notes") or []:
            notes.append({"company_name": company.short_name, "note": str(note)})

        for q in target_quarters:
            cc_xlsx = company.path / "生成报表" / q / "信用卡亚马逊专项扣款明细.xlsx"
            if cc_xlsx.exists():
                try:
                    df = pd.read_excel(cc_xlsx)
                    for _, row in df.iterrows():
                        amt = to_money(row.get("入账人民币"))
                        if amt == 0:
                            continue
                        summary = str(row.get("扣款摘要") or row.get("商户名称") or "")
                        creditcard_rows.append({
                            "company_id": company.id,
                            "company_name": company.short_name,
                            "period": q,
                            "bill_month": str(row.get("账单月份") or ""),
                            "trade_date": str(row.get("交易日") or ""),
                            "summary": summary,
                            "currency": str(row.get("清算币种") or ""),
                            "foreign_amount": to_money(row.get("外币金额")),
                            "amount_rmb": amt,
                            "is_ad_excluded": "PRODUCTAD" in summary.upper() or "广告" in summary,
                        })
                except (OSError, ValueError):
                    continue

    return {
        "summary": {
            "invoice_count": len(invoice_rows),
            "invoice_total": round(sum(i["amount_tax_included"] for i in invoice_rows), 2),
            "bank_reimb_paid": bank_reimb_paid,
            "creditcard_non_ad_total": round(sum(c["amount_rmb"] for c in creditcard_rows if not c["is_ad_excluded"]), 2),
        },
        "invoices": invoice_rows,
        "creditcard_rows": creditcard_rows,
        "notes": notes,
    }


def get_payroll_ledger(company_id: str, period: str) -> dict[str, Any]:
    """获取工资与社保应计 vs 对公实发 vs 应付未付台账（含按人头欠薪汇总与逐月发放矩阵）。"""
    companies = resolve_companies(company_id)
    target_quarters = resolve_target_quarters(period, companies)
    annual_scope = _annual_scope_for_period(period)
    records: list[dict[str, Any]] = []
    notes: list[dict[str, str]] = []
    total_accrued = 0.0
    total_paid = 0.0

    emp_agg: dict[tuple[str, str], dict[str, Any]] = {}
    monthly_matrix: list[dict[str, Any]] = []

    for company in companies:
        cfg = load_yaml_file(company.path / "config.yaml")
        p_note = (cfg.get("domestic_rules") or {}).get("payroll_note")
        if p_note:
            notes.append({"company_name": company.short_name, "note": str(p_note)})
        cfg_employees = ((cfg.get("domestic_rules") or {}).get("payroll_accrual") or {}).get("employees") or []
        all_bank_txs = collect_bank_transactions(company, annual_scope)
        salary_txs = [
            t
            for t in all_bank_txs
            if t.direction == "支出" and (t.category == "工资" or "工资" in f"{t.summary} {t.category}")
        ]

        for q in target_quarters:
            src = find_quarter_accountant_source(company, q)
            if src is None:
                continue
            payload = load_json_file(src)
            cc = payload.get("computed_costs") or {}
            pa = cc.get("payroll_accrual") or {}
            accrued = to_money(cc.get("labor_accrued") or pa.get("accrued_total") or (payload.get("total") or {}).get("labor"))
            paid = to_money(cc.get("labor_from_bank") or pa.get("actual_paid"))
            total_accrued = round(total_accrued + accrued, 2)
            total_paid = round(total_paid + paid, 2)

            q_months = list(pa.get("months") or [])
            if not q_months:
                q_num = int(q[-1])
                q_months = [f"{q[:4]}-{(q_num - 1) * 3 + m:02d}" for m in (1, 2, 3)]

            details = pa.get("details") or []
            if details:
                for emp in details:
                    emp_name = str(emp.get("name") or "").strip()
                    m_cnt = int(emp.get("months") or len(q_months) or 3)
                    m_sal = to_money(emp.get("monthly_salary"))
                    m_ss = to_money(emp.get("monthly_social_security"))
                    m_iit = to_money(emp.get("monthly_individual_income_tax"))

                    q_sal = to_money(emp.get("salary_total")) or round(m_sal * m_cnt, 2)
                    q_ss = to_money(emp.get("social_security_total")) or round(m_ss * m_cnt, 2)
                    q_iit = to_money(emp.get("iit_total")) or round(m_iit * m_cnt, 2)
                    q_accrued = to_money(emp.get("accrued") or emp.get("total")) or round(q_sal + q_ss + q_iit, 2)

                    emp_q_paid = round(
                        sum(t.amount for t in salary_txs if t.period == q and (emp_name in t.counterparty or emp_name in t.summary)),
                        2,
                    )
                    emp_q_unpaid = round(q_sal - emp_q_paid, 2)

                    records.append({
                        "company_id": company.id,
                        "company_name": company.short_name,
                        "period": q,
                        "name": emp_name,
                        "salary": q_sal,
                        "social_security": q_ss,
                        "iit": q_iit,
                        "accrued": q_accrued,
                        "bank_paid": emp_q_paid,
                        "unpaid_salary": emp_q_unpaid,
                    })

                    agg_key = (company.id, emp_name)
                    bucket = emp_agg.setdefault(
                        agg_key,
                        {
                            "company_id": company.id,
                            "company_name": company.short_name,
                            "name": emp_name,
                            "salary_accrued": 0.0,
                            "salary_paid": 0.0,
                            "social_security": 0.0,
                            "iit": 0.0,
                            "total_accrued": 0.0,
                            "unpaid_months": [],
                            "quarters": [],
                        },
                    )
                    bucket["salary_accrued"] = round(bucket["salary_accrued"] + q_sal, 2)
                    bucket["salary_paid"] = round(bucket["salary_paid"] + emp_q_paid, 2)
                    bucket["social_security"] = round(bucket["social_security"] + q_ss, 2)
                    bucket["iit"] = round(bucket["iit"] + q_iit, 2)
                    bucket["total_accrued"] = round(bucket["total_accrued"] + q_accrued, 2)
                    bucket["quarters"].append(q)

                    for m_key in q_months:
                        m_paid = round(
                            sum(
                                t.amount
                                for t in salary_txs
                                if t.date.startswith(m_key) and (emp_name in t.counterparty or emp_name in t.summary)
                            ),
                            2,
                        )
                        m_unpaid = round(m_sal - m_paid, 2)
                        if m_sal > 0 and m_paid <= 0.01:
                            m_status = "本月未发(欠薪)"
                            if m_key not in bucket["unpaid_months"]:
                                bucket["unpaid_months"].append(m_key)
                        elif m_unpaid > 0.05:
                            m_status = "部分发放"
                        else:
                            m_status = "已足额发放"
                        monthly_matrix.append({
                            "company_id": company.id,
                            "company_name": company.short_name,
                            "month": m_key,
                            "period": q,
                            "name": emp_name,
                            "expected_salary": m_sal,
                            "paid_salary": m_paid,
                            "unpaid_salary": m_unpaid,
                            "status": m_status,
                        })
            else:
                records.append({
                    "company_id": company.id,
                    "company_name": company.short_name,
                    "period": q,
                    "name": "全公司合计（见说明）" if accrued > 0 else "养店期无在册发薪人员",
                    "salary": accrued,
                    "social_security": 0.0,
                    "iit": 0.0,
                    "accrued": accrued,
                    "bank_paid": paid,
                    "unpaid_salary": round(accrued - paid, 2),
                })
                if accrued > 0 and cfg_employees:
                    for emp_cfg in cfg_employees:
                        en = str(emp_cfg.get("name") or "").strip()
                        if not en:
                            continue
                        exp_sal = to_money(emp_cfg.get("monthly_salary"))
                        for m_key in q_months:
                            m_paid = round(
                                sum(t.amount for t in salary_txs if t.date.startswith(m_key) and (en in t.counterparty or en in t.summary)),
                                2,
                            )
                            monthly_matrix.append({
                                "company_id": company.id,
                                "company_name": company.short_name,
                                "month": m_key,
                                "period": q,
                                "name": en,
                                "expected_salary": exp_sal,
                                "paid_salary": m_paid,
                                "unpaid_salary": round(exp_sal - m_paid, 2),
                                "status": f"{q[-2:]}汇总含跨期调剂" if m_paid != exp_sal else "已足额发放",
                            })

    employee_summaries = []
    for bucket in emp_agg.values():
        unpaid_sal = round(bucket["salary_accrued"] - bucket["salary_paid"], 2)
        employee_summaries.append({
            **bucket,
            "unpaid_salary": unpaid_sal,
            "unpaid_months_label": "、".join(sorted(bucket["unpaid_months"])) if bucket["unpaid_months"] else "无欠发月",
        })

    return {
        "summary": {
            "accrued_total": total_accrued,
            "actual_paid": total_paid,
            "unpaid_payable": round(total_accrued - total_paid, 2),
        },
        "rows": records,
        "employee_summaries": employee_summaries,
        "monthly_matrix": sorted(monthly_matrix, key=lambda x: (x["company_id"], x["month"], x["name"])),
        "notes": notes,
    }


_PSP_DIRS: tuple[tuple[str, str], ...] = (
    ("万里汇", "万里汇 (WorldFirst)"),
    ("跨境收款平台", "跨境收款平台"),
    ("PingPong", "PingPong"),
    ("连连国际", "连连国际"),
    ("连连支付", "连连国际"),
    ("派安盈", "派安盈 (Payoneer)"),
    ("空中云汇", "空中云汇 (Airwallex)"),
)


def _detect_psp_provider(file_name: str, folder_default: str) -> str:
    upper = file_name.upper()
    if "PINGPONG" in upper:
        return "PingPong"
    if "LIANLIAN" in upper or "连连" in file_name:
        return "连连国际"
    if "PAYONEER" in upper or "派安盈" in file_name or "P卡" in upper:
        return "派安盈 (Payoneer)"
    if "AIRWALLEX" in upper or "空中云汇" in file_name:
        return "空中云汇 (Airwallex)"
    if "WORLDFIRST" in upper or "万里汇" in file_name:
        return "万里汇 (WorldFirst)"
    return folder_default


def _col_pick(row: Any, candidates: tuple[str, ...]) -> Any:
    for key in candidates:
        if key in row and str(row.get(key)) not in {"", "nan", "None"}:
            return row.get(key)
    return ""


def get_treasury_ledger(company_id: str, period: str) -> dict[str, Any]:
    """获取资金账户中心：对公全量流水 + 多跨境收款平台 + 主体公对公切换档案。"""
    companies = resolve_companies(company_id)
    target_quarters = resolve_target_quarters(period, companies)
    bank_rows = []
    psp_rows: list[dict[str, Any]] = []
    cc_reports: list[dict[str, str]] = []
    provider_counts: dict[str, dict[str, Any]] = {}
    compliance_profiles: list[dict[str, Any]] = []

    for company in companies:
        cfg = load_yaml_file(company.path / "config.yaml")
        tc = cfg.get("treasury_compliance") or {}
        cutover_month = str(tc.get("cutover_month") or "2026-12")
        compliance_profiles.append({
            "company_id": company.id,
            "company_name": company.short_name,
            "cutover_month": cutover_month,
            "legacy_account_type": str(tc.get("legacy_account_type") or "法人个人名下收款账户（过渡期）"),
            "current_account_type": str(tc.get("current_account_type") or f"公司抬头企业收款户 -> {company.bank_name}对公户"),
            "domestic_bank_account": str(tc.get("domestic_bank_account") or company.bank_name),
            "note": str(tc.get("note") or f"自 {cutover_month} 起建议统一由公司同名企业收款户结汇至{company.bank_name}对公基本户，形成公对公资金闭环。"),
        })

        txs = collect_bank_transactions(company, period)
        bank_rows.extend(asdict(t) for t in txs)

        for q in target_quarters:
            for folder_name, folder_provider in _PSP_DIRS:
                psp_dir = company.path / "国内数据" / folder_name / q
                if not psp_dir.exists():
                    continue
                files = sorted(
                    p
                    for p in psp_dir.rglob("*")
                    if p.is_file() and p.suffix.lower() in {".xlsx", ".csv"} and not p.name.startswith("~$")
                )
                for file in files:
                    provider = _detect_psp_provider(file.name, folder_provider)
                    try:
                        df = pd.read_excel(file) if file.suffix.lower() == ".xlsx" else pd.read_csv(file, encoding="utf-8-sig")
                        for _, r in df.iterrows():
                            t_type = str(_col_pick(r, ("动账类型", "交易类型", "类型", "Type")) or "")
                            if not t_type or t_type == "nan":
                                continue
                            date_str = str(_col_pick(r, ("动账时间", "创建时间", "交易时间", "日期", "Date")) or "")[:19]
                            month_part = date_str[:7] if len(date_str) >= 7 else ""
                            acct_subject = (
                                "公司同名企户(公对公)"
                                if month_part and month_part >= cutover_month
                                else "法人名下户(历史过渡)"
                            )
                            debit_v = to_money(_col_pick(r, ("借记金额", "出账金额", "支出金额", "支出", "Debit")))
                            credit_v = to_money(_col_pick(r, ("贷记金额", "入账金额", "收入金额", "收入", "Credit")))
                            psp_rows.append({
                                "company_id": company.id,
                                "company_name": company.short_name,
                                "period": q,
                                "provider": provider,
                                "account_subject": acct_subject,
                                "date": date_str,
                                "type": t_type,
                                "currency": str(_col_pick(r, ("账户币种", "币种", "Currency")) or ""),
                                "debit": debit_v,
                                "credit": credit_v,
                                "rate": str(_col_pick(r, ("汇率", "成交汇率", "Rate")) or ""),
                                "status": str(_col_pick(r, ("状态", "交易状态", "Status")) or ""),
                                "source_file": file.name,
                            })
                            stat = provider_counts.setdefault(
                                provider,
                                {"provider": provider, "row_count": 0, "credit_total": 0.0, "debit_total": 0.0},
                            )
                            stat["row_count"] += 1
                            stat["credit_total"] = round(stat["credit_total"] + credit_v, 2)
                            stat["debit_total"] = round(stat["debit_total"] + debit_v, 2)
                    except (OSError, ValueError, pd.errors.ParserError):
                        continue

            q_dir = company.path / "生成报表" / q
            for name, label in (
                ("万里汇资金看板.html", "跨境收款资金流转看板"),
                ("信用卡亚马逊专项扣款看板.html", "信用卡亚马逊扣款看板"),
                (f"{q[:4]}年Q{q[-1]}国内对公流水总表.html", "国内对公流水总表"),
            ):
                if (q_dir / name).exists():
                    cc_reports.append({
                        "company_name": company.short_name,
                        "period": q,
                        "label": label,
                        "url": f"/reports/{company.id}/{q}/{name}",
                    })

    total_out = round(sum(r["amount"] for r in bank_rows if r["direction"] == "支出"), 2)
    total_in = round(sum(r["amount"] for r in bank_rows if r["direction"] == "收入"), 2)
    unclassified = [r for r in bank_rows if r["direction"] == "支出" and r["category"] == "未分类支出"]

    return {
        "summary": {
            "bank_in_total": total_in,
            "bank_out_total": total_out,
            "net_cashflow": round(total_in - total_out, 2),
            "tx_count": len(bank_rows),
            "unclassified_count": len(unclassified),
            "wf_count": len(psp_rows),
            "psp_count": len(psp_rows),
        },
        "bank_rows": bank_rows,
        "worldfirst_rows": psp_rows[:300],
        "psp_providers": sorted(provider_counts.values(), key=lambda x: x["row_count"], reverse=True),
        "compliance_profiles": compliance_profiles,
        "report_links": cc_reports,
    }


def add_bank_category_rule(company_id: str, category: str, keyword: str) -> dict[str, Any]:
    """将用户确认的未分类流水关键词追加写回公司 config.yaml 的 domestic_rules.categories。"""
    company = get_company(company_id)
    cfg_path = company.path / "config.yaml"
    cfg = load_yaml_file(cfg_path)
    rules = cfg.setdefault("domestic_rules", {}).setdefault("categories", {})
    bucket = list(rules.get(category) or [])
    if keyword not in bucket:
        bucket.append(keyword)
        rules[category] = bucket
        save_yaml_file(cfg_path, cfg)
    return {"company_id": company_id, "category": category, "keywords": bucket}


def get_contracts_and_intercompany(company_id: str) -> dict[str, Any]:
    """获取四大合同台账与股东/法人往来总账（跨所有年度自动聚合）。"""
    companies = resolve_companies(company_id)
    contracts = []
    intercompany_events: list[dict[str, Any]] = []

    for company in companies:
        contracts.extend(asdict(c) for c in collect_contracts(company))
        txs = collect_bank_transactions(company, "ALL")
        for t in txs:
            if any(k in f"{t.category} {t.summary} {t.counterparty}" for k in ("实收资本", "投资款", "借款", "备用金", "报销费用")):
                intercompany_events.append({
                    "company_id": company.id,
                    "company_name": company.short_name,
                    "date": t.date,
                    "direction": t.direction,
                    "counterparty": t.counterparty,
                    "nature": t.category,
                    "amount": t.amount,
                    "summary": t.summary,
                    "source_file": t.source_file,
                })

    return {
        "contracts": contracts,
        "intercompany_events": intercompany_events,
    }
