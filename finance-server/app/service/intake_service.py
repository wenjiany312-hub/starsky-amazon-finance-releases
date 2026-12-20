# -*- coding: utf-8 -*-
"""智能单据拖拽投喂嗅探归档与待确认异常票据人工补录服务（Service 层）。"""

from __future__ import annotations

from dataclasses import asdict
import csv
import hashlib
import io
import logging
import re
from pathlib import Path
from typing import Any

import pandas as pd

from app.repository.document_repo import (
    GENERIC_LOGISTICS_TOKENS,
    GENERIC_REIMBURSEMENT_TOKENS,
    collect_purchase_logistics_invoices,
    collect_reimbursement_invoices,
    date_to_period,
    extract_pdf_invoice_fields,
    save_invoice_override,
)
from app.repository.workspace_repo import (
    get_company,
    get_workspace_root,
    load_yaml_file,
    resolve_companies,
    resolve_focus_quarter,
    resolve_safe_workspace_path,
)

LOGGER = logging.getLogger("finance_server.service.intake")

MAX_UPLOAD_FILE_BYTES = 50 * 1024 * 1024
ALLOWED_UPLOAD_SUFFIXES = {".pdf", ".csv", ".xlsx", ".xls", ".txt", ".md", ".png", ".jpg", ".jpeg"}


def _sha256_bytes(content: bytes) -> str:
    return hashlib.sha256(content).hexdigest()


def _safe_filename(raw_name: str) -> str:
    clean = Path(raw_name or "uploaded_file").name.strip()
    clean = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", clean)
    return clean or "uploaded_document"


def _site_folder_for_company(company: Any, preferred_code: str = "") -> str:
    sites = company.sites or [{"code": "US", "name": "美国站", "folder": "美国"}]
    if preferred_code:
        matched = next((s for s in sites if str(s.get("code") or "").upper() == preferred_code.upper()), None)
        if matched:
            raw = str(matched.get("folder") or matched.get("name") or matched.get("code") or "美国").strip()
            return raw[:-1] if raw.endswith("站") and len(raw) > 1 else raw
    first = sites[0]
    raw = str(first.get("folder") or first.get("name") or first.get("code") or "美国").strip()
    return raw[:-1] if raw.endswith("站") and len(raw) > 1 else raw


def _detect_site_from_name_or_headers(filename: str, sample_text: str) -> str:
    joined = f"{filename} {sample_text}".upper()
    for code, tokens in (
        ("UK", ("AMAZON.CO.UK", "_UK", "-UK", "英国", "GBP")),
        ("DE", ("AMAZON.DE", "_DE", "-DE", "德国", "EUR")),
        ("JP", ("AMAZON.CO.JP", "_JP", "-JP", "日本", "JPY")),
        ("CA", ("AMAZON.CA", "_CA", "-CA", "加拿大", "CAD")),
        ("AU", ("AMAZON.COM.AU", "_AU", "-AU", "澳洲", "AUD")),
        ("US", ("AMAZON.COM", "_US", "-US", "美国", "USD")),
    ):
        if any(t in joined for t in tokens):
            return code
    return "US"


def _sniff_csv_or_excel(filename: str, content: bytes, default_quarter: str) -> tuple[str, str, str, str]:
    """嗅探 CSV / Excel 文件的业务归属类型：(category_label, relative_sub_dir_kind, detected_period, site_code)。"""
    suffix = Path(filename).suffix.lower()
    header_text = ""
    sample_dates: list[str] = []

    if suffix == ".csv":
        text = content[:16384].decode("utf-8-sig", errors="replace")
        lines = [ln for ln in text.splitlines() if ln.strip()][:12]
        header_text = "\n".join(lines)
        for ln in lines[1:8]:
            m = re.search(r"(20\d{2}[-/年.]\d{1,2})", ln)
            if m:
                sample_dates.append(m.group(1))
    elif suffix in {".xlsx", ".xls"}:
        try:
            df = pd.read_excel(io.BytesIO(content), nrows=10)
            cols = [str(c) for c in df.columns]
            vals = df.astype(str).values.flatten().tolist()[:60]
            header_text = " | ".join(cols + vals)
            for v in vals:
                m = re.search(r"(20\d{2}[-/年.]\d{1,2})", str(v))
                if m:
                    sample_dates.append(m.group(1))
        except Exception:
            header_text = filename

    detected_period = ""
    m_fn_q = re.search(r"(20\d{2}Q[1-4])", filename, re.I)
    if m_fn_q:
        detected_period = m_fn_q.group(1).upper()
    if not detected_period:
        for d in [filename, *sample_dates]:
            p = date_to_period(d)
            if p:
                detected_period = p
                break
    period = detected_period or default_quarter
    upper = f"{filename} {header_text}".upper()
    site_code = _detect_site_from_name_or_headers(filename, header_text)

    if any(k in upper for k in ("MCID", "FEE_TOTAL_IN_CNY", "QUARTERLY_REPORT", "TOTAL_CNY")):
        return ("亚马逊官方推送", "push", period, site_code)
    if any(k in header_text for k in ("人民币汇率中间价", "美元", "英镑")) and any(k in header_text for k in ("日期", "汇率", "欧元", "100日元")):
        return ("汇率中间价资料", "exchange_rate", period, site_code)
    if any(k in header_text for k in ("对方户名", "借方发生额", "贷方发生额", "借/贷")):
        return ("国内银行对公流水", "bank", period, site_code)
    if any(k in header_text for k in ("动账类型", "借记金额", "贷记金额")) or any(
        k in upper for k in ("WORLDFIRST", "万里汇", "PINGPONG", "连连", "PAYONEER", "派安盈", "AIRWALLEX", "空中云汇")
    ):
        return ("跨境收款平台流水", "psp", period, site_code)
    if any(k in header_text for k in ("报关单号", "海关编号", "申报日期", "离境口岸", "境内发货人")) or "报关" in filename:
        return ("出口报关单证表", "customs_doc", period, site_code)
    if any(k in header_text for k in ("发票号码", "价税合计", "销方名称", "开票日期", "发票代码")) or (
        "发票" in filename and "AMAZON" not in upper and "ADVERTIS" not in upper
    ):
        combined_cn = f"{filename} {header_text}"
        if any(k in combined_cn for k in GENERIC_REIMBURSEMENT_TOKENS) and "采购" not in filename and "头程" not in filename:
            return ("日常报销发票汇总表", "reimbursement_invoice", period, site_code)
        return ("采购与物流发票汇总表", "purchase_invoice", period, site_code)
    if (
        "UNIFIEDTRANSACTION" in upper
        or ("PRODUCT SALES" in upper and "SELLING FEES" in upper and "FBA FEES" in upper)
        or ("SETTLEMENT ID" in upper and "ORDER ID" in upper and "PRODUCT SALES" in upper)
    ):
        return ("亚马逊站点交易明细表", "site_tx", period, site_code)
    if any(k in upper for k in ("INVENTORY LEDGER", "ENDING WAREHOUSE BALANCE", "库存分类账", "期末仓库余额")):
        return ("亚马逊库存分类账报告", "site_inventory", period, site_code)
    if any(k in upper for k in ("MONTHLY STORAGE", "STORAGE FEE", "月度仓储", "超龄库存")):
        return ("亚马逊月度仓储费", "site_storage", period, site_code)
    if any(k in upper for k in ("CAMPAIGN", "ADVERTIS", "SPONSORED", "IMPRESSIONS", "CLICKS", "广告")):
        return ("亚马逊广告费账单", "site_ad", period, site_code)
    if any(k in upper for k in ("SETTLEMENT", "DATE/TIME", "ORDER ID", "PRODUCT SALES", "SELLING FEES", "FBA FEES", "交易")):
        return ("亚马逊站点交易明细表", "site_tx", period, site_code)

    return ("待确认表格单据(默认归入交易明细)", "site_tx", period, site_code)


def classify_and_store_uploads(
    company_id: str,
    period: str,
    files: list[tuple[str, bytes]],
    target_dir_override: str = "",
) -> dict[str, Any]:
    """接收多文件上传：自动嗅探单据种类、归属季度与站点，执行 SHA-256 去重后安全归入规范目录。"""
    workspace_root = get_workspace_root()
    company = get_company(company_id)
    focus_quarter = resolve_focus_quarter(period, [company])
    cfg = load_yaml_file(company.path / "config.yaml")
    extra_log_tokens = tuple(str(x).strip() for x in (cfg.get("invoice_logistics_keywords") or []) if str(x).strip())

    saved_items: list[dict[str, Any]] = []
    skipped_duplicates: list[dict[str, str]] = []

    explicit_dir: Path | None = None
    if target_dir_override.strip():
        resolved = resolve_safe_workspace_path(target_dir_override.strip())
        if not resolved.is_relative_to(company.path.resolve()):
            raise PermissionError("目标目录必须位于当前所选公司账套目录内")
        explicit_dir = resolved

    for raw_name, content in files:
        safe_name = _safe_filename(raw_name)
        suffix = Path(safe_name).suffix.lower()
        if suffix not in ALLOWED_UPLOAD_SUFFIXES:
            raise ValueError(f"不支持上传该文件后缀：{safe_name}")
        if len(content) > MAX_UPLOAD_FILE_BYTES:
            raise ValueError(f"单文件体积超过 50MB 限制：{safe_name}")

        digest = _sha256_bytes(content)
        category_label = "指定目录直投"
        detected_period = focus_quarter

        if explicit_dir is not None:
            dest_dir = explicit_dir
        elif suffix == ".pdf":
            # 先写入临时探测或内存判断 PDF 类型（数电发票 vs 信用卡账单 vs 亚马逊结算单/广告发票）
            tmp_dir = company.path / ".config_backups" / "_upload_probe"
            tmp_dir.mkdir(parents=True, exist_ok=True)
            probe_path = tmp_dir / safe_name
            try:
                probe_path.write_bytes(content)
                parsed = extract_pdf_invoice_fields(probe_path)
            finally:
                probe_path.unlink(missing_ok=True)

            text = str(parsed.get("text") or "")
            upper_text = f"{safe_name} {text}".upper()
            inv_period = date_to_period(str(parsed.get("invoice_date") or "")) or focus_quarter
            detected_period = inv_period

            if any(k in upper_text for k in ("信用卡", "账单日", "到期还款日", "CREDIT CARD")):
                category_label = "法人信用卡账单 PDF"
                dest_dir = company.path / "国内数据" / "信用卡账单" / detected_period
            elif any(k in upper_text for k in ("AMAZON", "ADVERTISING INVOICE", "SELLER CENTRAL", "SETTLEMENT", "TAX INVOICE", "MERCHANT VAT")):
                site_code = _detect_site_from_name_or_headers(safe_name, text)
                s_folder = _site_folder_for_company(company, site_code)
                if "ADVERTIS" in upper_text:
                    category_label = f"亚马逊广告发票 PDF ({s_folder}站)"
                    dest_dir = company.path / "站点数据" / s_folder / "广告费账单" / detected_period
                elif any(k in upper_text for k in ("TAX INVOICE", "SELLER FEE", "MERCHANT VAT", "CREDIT NOTE")):
                    category_label = f"亚马逊卖家费用税票 PDF ({s_folder}站)"
                    dest_dir = company.path / "站点数据" / s_folder / "卖家费用税务发票" / detected_period
                else:
                    category_label = f"亚马逊结算单 PDF ({s_folder}站)"
                    dest_dir = company.path / "站点数据" / s_folder / "结算单(汇总报告)" / detected_period
            else:
                combined = f"{safe_name} {text}"
                if any(k in combined for k in GENERIC_REIMBURSEMENT_TOKENS):
                    category_label = "日常报销费用发票 PDF"
                    dest_dir = company.path / "国内数据" / "报销费用发票" / detected_period
                elif any(k in combined for k in (*GENERIC_LOGISTICS_TOKENS, *extra_log_tokens)):
                    category_label = "头程物流/报关发票 PDF"
                    dest_dir = company.path / "国内数据" / "采购物流发票" / detected_period
                else:
                    category_label = "采购进货数电票 PDF"
                    dest_dir = company.path / "国内数据" / "采购物流发票" / detected_period
        else:
            cat_label, kind, det_q, site_code = _sniff_csv_or_excel(safe_name, content, focus_quarter)
            category_label = cat_label
            detected_period = det_q
            s_folder = _site_folder_for_company(company, site_code)
            if kind == "push":
                dest_dir = company.path / "站点数据" / "亚马逊官方推送" / detected_period
            elif kind == "exchange_rate":
                dest_dir = company.path / "国内数据" / "汇率资料" / detected_period
            elif kind == "bank":
                dest_dir = company.path / "国内数据" / "银行流水" / detected_period
            elif kind == "psp":
                psp_new = company.path / "国内数据" / "跨境收款平台" / detected_period
                wf_legacy = company.path / "国内数据" / "万里汇" / detected_period
                dest_dir = psp_new if psp_new.exists() or not wf_legacy.exists() else wf_legacy
            elif kind == "purchase_invoice":
                dest_dir = company.path / "国内数据" / "采购物流发票" / detected_period
            elif kind == "reimbursement_invoice":
                dest_dir = company.path / "国内数据" / "报销费用发票" / detected_period
            elif kind == "customs_doc":
                dest_dir = company.path / "国内数据" / "报关出口单证" / detected_period
            elif kind == "site_ad":
                dest_dir = company.path / "站点数据" / s_folder / "广告费账单" / detected_period
            elif kind == "site_inventory":
                dest_dir = company.path / "站点数据" / s_folder / "库存分类账报告" / detected_period
            elif kind == "site_storage":
                dest_dir = company.path / "站点数据" / s_folder / "月度仓储费报告" / detected_period
            else:
                dest_dir = company.path / "站点数据" / s_folder / "交易明细表" / detected_period

        dest_dir.mkdir(parents=True, exist_ok=True)
        existing_hashes = {
            hashlib.sha256(p.read_bytes()).hexdigest(): p.name
            for p in dest_dir.iterdir()
            if p.is_file() and p.stat().st_size == len(content)
        }
        if digest in existing_hashes:
            skipped_duplicates.append({
                "file_name": safe_name,
                "existing_file": existing_hashes[digest],
                "dir_path": str(dest_dir.resolve().relative_to(workspace_root)).replace("\\", "/"),
            })
            continue

        dest_path = dest_dir / safe_name
        if dest_path.exists():
            stem, ext = dest_path.stem, dest_path.suffix
            dest_path = dest_dir / f"{stem}_{digest[:6]}{ext}"

        dest_path.write_bytes(content)
        rel_dest = str(dest_path.resolve().relative_to(workspace_root)).replace("\\", "/")
        LOGGER.info("单据智能投喂已归档 [%s] %s -> %s", company.short_name, safe_name, rel_dest)
        saved_items.append({
            "file_name": dest_path.name,
            "category": category_label,
            "period": detected_period,
            "rel_path": rel_dest,
            "size_kb": round(len(content) / 1024, 1),
        })

    return {
        "company_id": company.id,
        "company_name": company.short_name,
        "saved_count": len(saved_items),
        "duplicate_skipped_count": len(skipped_duplicates),
        "saved": saved_items,
        "duplicates": skipped_duplicates,
    }


def list_pending_review_invoices(company_id: str, period: str) -> dict[str, Any]:
    """列出需要人工确认/补录的异常发票（金额为 0 或未识别销方）以及已人工修正的票据记录。"""
    companies = resolve_companies(company_id)
    pending: list[dict[str, Any]] = []
    overridden: list[dict[str, Any]] = []

    for comp in companies:
        all_invs = [
            *collect_purchase_logistics_invoices(comp, period),
            *collect_reimbursement_invoices(comp, period),
        ]
        for inv in all_invs:
            row = asdict(inv)
            if inv.needs_review:
                pending.append(row)
            elif inv.override_applied:
                overridden.append(row)

    return {
        "pending_count": len(pending),
        "overridden_count": len(overridden),
        "pending_items": pending,
        "overridden_items": overridden,
    }


def apply_manual_invoice_override(payload: dict[str, Any]) -> dict[str, Any]:
    """将用户在 Web 端补填的发票信息写入公司发票人工补录覆写台账。"""
    company = get_company(str(payload["company_id"]))
    rel_path = str(payload["file_path"]).strip()
    resolved = resolve_safe_workspace_path(rel_path)
    if not resolved.is_relative_to(company.path.resolve()):
        raise PermissionError("发票文件路径不属于指定公司账套")
    saved = save_invoice_override(company, rel_path, payload)
    return {"company_id": company.id, "file_path": rel_path, "override": saved}
