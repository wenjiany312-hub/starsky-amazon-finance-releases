# -*- coding: utf-8 -*-
"""单据仓储层：解析发票 PDF/Excel（带 SQLite 缓存、可选 OCR 兜底与人工补录覆写）、银行流水、报关与合同档案。"""

from __future__ import annotations

import json
import logging
import re
import sqlite3
from pathlib import Path
from typing import Any

import pandas as pd

from app.config import SERVER_ROOT
from app.model.entities import BankTransactionRecord, CompanyDescriptor, ContractRecord, InvoiceRecord
from app.repository.workspace_repo import (
    get_workspace_root,
    load_json_file,
    load_yaml_file,
    resolve_target_quarters,
    save_json_file,
)

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

LOGGER = logging.getLogger("finance_server.repository.document")

CACHE_DB_PATH = SERVER_ROOT / "logs" / "doc_parse_cache.sqlite3"
OVERRIDES_REL_PATH = Path("国内数据") / "发票人工补录覆写.json"
GENERIC_LOGISTICS_TOKENS = ("物流", "货运", "快递", "报关", "供应链", "国际货运", "集运", "海运", "空运")
GENERIC_REIMBURSEMENT_TOKENS = ("餐饮", "美食", "火锅", "停车", "汽车修理", "生鲜", "超市", "朴朴", "日用品", "出行", "打车", "酒店")

_OCR_ENGINE: Any = None
_OCR_CHECKED = False


def _get_cache_conn() -> sqlite3.Connection | None:
    """获取本地单据解析 SQLite 缓存连接（按文件绝对路径 + mtime_ns + size 命中）。"""
    try:
        CACHE_DB_PATH.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(str(CACHE_DB_PATH), timeout=5.0)
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS doc_cache (
                cache_key TEXT PRIMARY KEY,
                mtime_ns INTEGER NOT NULL,
                file_size INTEGER NOT NULL,
                payload_json TEXT NOT NULL
            )
            """
        )
        return conn
    except sqlite3.Error as exc:
        LOGGER.warning("初始化单据缓存库失败，降级为直接解析: %s", exc)
        return None


def _cache_get(kind: str, path: Path) -> Any | None:
    try:
        stat = path.stat()
    except OSError:
        return None
    conn = _get_cache_conn()
    if conn is None:
        return None
    try:
        key = f"{kind}:{path.resolve()}"
        row = conn.execute(
            "SELECT mtime_ns, file_size, payload_json FROM doc_cache WHERE cache_key = ?",
            (key,),
        ).fetchone()
        if row and int(row[0]) == stat.st_mtime_ns and int(row[1]) == stat.st_size:
            return json.loads(row[2])
    except (sqlite3.Error, json.JSONDecodeError):
        return None
    finally:
        conn.close()
    return None


def _cache_set(kind: str, path: Path, payload: Any) -> None:
    try:
        stat = path.stat()
    except OSError:
        return
    conn = _get_cache_conn()
    if conn is None:
        return
    try:
        key = f"{kind}:{path.resolve()}"
        conn.execute(
            """
            INSERT OR REPLACE INTO doc_cache (cache_key, mtime_ns, file_size, payload_json)
            VALUES (?, ?, ?, ?)
            """,
            (key, stat.st_mtime_ns, stat.st_size, json.dumps(payload, ensure_ascii=False)),
        )
        conn.commit()
    except sqlite3.Error:
        pass
    finally:
        conn.close()


def to_money(value: Any) -> float:
    """安全将任意金额文本规范化为保留两位小数的浮点数。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    text = str(value).replace(",", "").replace("¥", "").replace("￥", "").replace("元", "").strip()
    if text in {"", "-", "None", "nan", "NaN"}:
        return 0.0
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    try:
        return round(float(text), 2)
    except ValueError:
        return 0.0


def date_to_period(date_text: str) -> str:
    """按日期归因到 20XXQ1~20XXQ4。"""
    match = re.search(r"(20\d{2})[-/年.]?(\d{1,2})", date_text or "")
    if not match:
        return ""
    year = int(match.group(1))
    month = int(match.group(2))
    quarter = (month - 1) // 3 + 1
    return f"{year}Q{quarter}" if 1 <= quarter <= 4 else ""


def _try_ocr_pdf_first_page(path: Path) -> str:
    """当扫描版 PDF 无文本层时，按需懒加载 PyMuPDF + RapidOCR 提取首屏文字。"""
    global _OCR_ENGINE, _OCR_CHECKED  # noqa: PLW0603
    if not _OCR_CHECKED:
        _OCR_CHECKED = True
        try:
            from rapidocr import RapidOCR  # noqa: PLC0415

            _OCR_ENGINE = RapidOCR()
        except Exception:
            _OCR_ENGINE = None

    if _OCR_ENGINE is None:
        return ""

    try:
        import fitz  # noqa: PLC0415

        with fitz.open(str(path)) as doc:
            if len(doc) == 0:
                return ""
            pix = doc[0].get_pixmap(dpi=160)
            png_bytes = pix.tobytes("png")
        ocr_out = _OCR_ENGINE(png_bytes)
        if hasattr(ocr_out, "txts") and ocr_out.txts:
            return "\n".join(str(t) for t in ocr_out.txts)
        if isinstance(ocr_out, tuple) and ocr_out and ocr_out[0]:
            return "\n".join(str(item[1]) for item in ocr_out[0] if len(item) > 1)
    except Exception as exc:
        LOGGER.debug("扫描票据 OCR 兜底跳过 %s: %s", path.name, exc)
    return ""


def _parse_invoice_fields_from_text(text: str, filename: str, stem: str) -> dict[str, Any]:
    date_match = re.search(r"(?:开票日期|发票日期)[:：]?\s*(\d{4}[年./-]\d{1,2}[月./-]\d{1,2}日?)", text)
    if not date_match:
        date_match = re.search(r"国家税务总局\s*(\d{4}[年./-]\d{1,2}[月./-]\d{1,2}日?)", text)
    inv_date = ""
    if date_match:
        raw = date_match.group(1).replace("年", "-").replace("月", "-").replace("日", "").replace(".", "-").replace("/", "-")
        parts = [p.zfill(2) if i > 0 else p for i, p in enumerate(raw.split("-"))]
        inv_date = "-".join(parts[:3])
    if not inv_date:
        m_name = re.search(r"(20\d{2})(\d{2})(\d{2})", filename)
        if m_name:
            inv_date = f"{m_name.group(1)}-{m_name.group(2)}-{m_name.group(3)}"

    amt_match = re.search(r"[（(]小写[)）]\s*[¥￥]?\s*([0-9,]+(?:\.\d{1,2})?)", text)
    if not amt_match:
        amt_match = re.search(r"(?:价税合计|合计)[:：\s]*[¥￥]?\s*([0-9,]+(?:\.\d{1,2})?)", text)
    amount = to_money(amt_match.group(1)) if amt_match else 0.0
    if amount == 0.0:
        m_amt = re.search(r"[-_](\d+(?:\.\d{1,2})?)\.pdf$", filename, re.I)
        if m_amt:
            amount = to_money(m_amt.group(1))

    no_match = re.search(r"发票号码[:：]?\s*([0-9]{8,24})", text)
    invoice_no = no_match.group(1) if no_match else ""
    if not invoice_no:
        m_no = re.search(r"(\d{18,22})", filename)
        if m_no:
            invoice_no = m_no.group(1)

    seller = ""
    seller_match = re.search(r"(?:销售方|销)\s*名称[:：]?\s*([^\s\n]+)", text)
    if not seller_match:
        all_names = re.findall(r"名称[:：]\s*([^\s\n]+)", text)
        if len(all_names) >= 2:
            seller = all_names[1].strip()
    else:
        seller = seller_match.group(1).strip()
    if not seller:
        parts = stem.split("-")
        if len(parts) >= 2 and re.fullmatch(r"\d{8}", parts[0]):
            seller = parts[1]

    return {
        "invoice_date": inv_date,
        "amount": amount,
        "invoice_no": invoice_no,
        "vendor": seller,
        "text": text[:1600],
    }


def extract_pdf_invoice_fields(path: Path, allow_ocr_fallback: bool = True) -> dict[str, Any]:
    """从中国电子发票 PDF 提取开票日期、价税合计、发票号码与销方（带 SQLite 缓存与可选 OCR 兜底）。"""
    cached = _cache_get("pdf_inv_v2", path)
    if isinstance(cached, dict):
        return cached

    text = ""
    if pdfplumber is not None:
        try:
            with pdfplumber.open(path) as pdf:
                text = "\n".join(page.extract_text() or "" for page in pdf.pages)
        except Exception as exc:
            LOGGER.warning("PDF 解析失败 %s: %s", path.name, exc)

    parsed = _parse_invoice_fields_from_text(text, path.name, path.stem)
    if allow_ocr_fallback and (not text.strip()) and parsed["amount"] == 0.0:
        ocr_text = _try_ocr_pdf_first_page(path)
        if ocr_text.strip():
            parsed = _parse_invoice_fields_from_text(ocr_text, path.name, path.stem)
            parsed["ocr_used"] = True

    _cache_set("pdf_inv_v2", path, parsed)
    return parsed


def load_invoice_overrides(company: CompanyDescriptor) -> dict[str, dict[str, Any]]:
    """读取公司本地发票人工补录覆写表（按相对工作区路径索引）。"""
    raw = load_json_file(company.path / OVERRIDES_REL_PATH)
    items = raw.get("overrides") if isinstance(raw, dict) else None
    return items if isinstance(items, dict) else {}


def save_invoice_override(
    company: CompanyDescriptor,
    file_path: str,
    override_data: dict[str, Any],
) -> dict[str, Any]:
    """保存或更新单张异常发票的人工补录字段（无需手工改 YAML）。"""
    target_file = company.path / OVERRIDES_REL_PATH
    overrides = load_invoice_overrides(company)
    clean_key = file_path.replace("\\", "/").strip()
    overrides[clean_key] = {
        "invoice_date": str(override_data.get("invoice_date") or "").strip(),
        "vendor": str(override_data.get("vendor") or "").strip(),
        "invoice_no": str(override_data.get("invoice_no") or "").strip(),
        "amount_tax_included": to_money(override_data.get("amount_tax_included")),
        "category": str(override_data.get("category") or "").strip(),
        "note": str(override_data.get("note") or "人工确认补录").strip(),
    }
    save_json_file(target_file, {"overrides": overrides})
    return overrides[clean_key]


def _classify_invoice_text(text: str, filename: str, default_cat: str, extra_logistics_tokens: tuple[str, ...] = ()) -> str:
    combined = f"{filename} {text}"
    logistics_tokens = (*GENERIC_LOGISTICS_TOKENS, *extra_logistics_tokens)
    if any(k and k in combined for k in logistics_tokens):
        return "物流成本"
    if any(k in combined for k in GENERIC_REIMBURSEMENT_TOKENS):
        return "日常报销"
    return default_cat


def _extra_logistics_tokens_from_cfg(cfg: dict[str, Any]) -> tuple[str, ...]:
    configured = list(cfg.get("invoice_logistics_keywords") or [])
    dom_cat = ((cfg.get("domestic_rules") or {}).get("categories") or {}).get("物流成本") or []
    tokens = [str(x).strip() for x in [*configured, *dom_cat] if str(x).strip()]
    return tuple(dict.fromkeys(tokens))


def _apply_override_to_record(record: InvoiceRecord, overrides: dict[str, dict[str, Any]]) -> InvoiceRecord:
    ov = overrides.get(record.file_path)
    if ov:
        if ov.get("invoice_date"):
            record.invoice_date = str(ov["invoice_date"])
            new_p = date_to_period(record.invoice_date)
            if new_p:
                record.period = new_p
        if ov.get("vendor"):
            record.vendor = str(ov["vendor"])
        if ov.get("invoice_no"):
            record.invoice_no = str(ov["invoice_no"])
        if to_money(ov.get("amount_tax_included")) > 0:
            record.amount_tax_included = to_money(ov["amount_tax_included"])
        if ov.get("category"):
            record.category = str(ov["category"])
        if ov.get("note"):
            record.note = str(ov["note"])
        record.override_applied = True
        record.status = "已人工确认"

    record.needs_review = bool(
        record.amount_tax_included <= 0.0
        or not record.vendor
        or record.vendor in {"待识别供应商", "未识别供应商"}
    )
    return record


def collect_purchase_logistics_invoices(company: CompanyDescriptor, period_filter: str) -> list[InvoiceRecord]:
    """收集采购与物流发票（汇总文件夹 PDF + 人工覆写 + config 登记 + 已结算底稿，按发票号去重）。"""
    workspace_root = get_workspace_root()
    cfg = load_yaml_file(company.path / "config.yaml")
    extra_log_tokens = _extra_logistics_tokens_from_cfg(cfg)
    overrides = load_invoice_overrides(company)
    records: list[InvoiceRecord] = []
    seen_no: set[str] = set()

    scan_quarters = resolve_target_quarters(
        "ALL" if period_filter == "ALL" else (period_filter[:4] if len(period_filter) >= 4 and period_filter[:4].isdigit() else period_filter),
        [company],
    )
    target_set = set(resolve_target_quarters(period_filter, [company]))

    # 1) 扫描 国内数据/采购物流发票/<季度>/
    for q in scan_quarters:
        inv_dir = company.path / "国内数据" / "采购物流发票" / q
        if not inv_dir.exists():
            continue
        for file in sorted(inv_dir.iterdir()):
            if not file.is_file() or file.name.startswith("~$") or file.suffix.lower() != ".pdf":
                continue
            parsed = extract_pdf_invoice_fields(file)
            rel_file = str(file.resolve().relative_to(workspace_root)).replace("\\", "/")
            inv_date = parsed["invoice_date"]
            actual_period = date_to_period(inv_date) or q
            cat = _classify_invoice_text(parsed.get("text", ""), file.name, "进货成本", extra_log_tokens)
            rec = InvoiceRecord(
                company_id=company.id,
                company_name=company.short_name,
                period=actual_period,
                invoice_date=inv_date,
                category=cat,
                vendor=parsed["vendor"] or "待识别供应商",
                invoice_no=parsed["invoice_no"],
                amount_tax_included=parsed["amount"],
                status="已归集原件",
                source_type="PDF发票OCR解析" if parsed.get("ocr_used") else "PDF发票自动解析",
                source_file=file.name,
                file_path=rel_file,
            )
            rec = _apply_override_to_record(rec, overrides)
            if rec.invoice_no and rec.invoice_no in seen_no:
                continue
            if rec.invoice_no:
                seen_no.add(rec.invoice_no)
            records.append(rec)

    # 2) 读取 config.yaml 中的人工登记发票
    manual = ((cfg.get("manual_costs") or {}).get("purchase_logistics_invoices") or {}).get("invoices") or []
    for inv in manual:
        if not isinstance(inv, dict):
            continue
        inv_date = str(inv.get("invoice_date") or "")
        actual_period = date_to_period(inv_date) or company.current_period
        if actual_period not in target_set:
            continue
        inv_no = str(inv.get("invoice_no") or "").strip()
        if inv_no and inv_no in seen_no:
            continue
        if inv_no:
            seen_no.add(inv_no)
        cat_raw = str(inv.get("category") or "进货成本")
        cat = "物流成本" if any(k in cat_raw for k in ("物流", "货代", "货运")) else "进货成本"
        records.append(
            InvoiceRecord(
                company_id=company.id,
                company_name=company.short_name,
                period=actual_period,
                invoice_date=inv_date,
                category=cat,
                vendor=str(inv.get("vendor") or ""),
                invoice_no=inv_no,
                amount_tax_included=to_money(inv.get("amount_tax_included")),
                status="已登记入账",
                source_type="config手工台账",
                source_file="config.yaml",
                file_path=str((company.path / "config.yaml").resolve().relative_to(workspace_root)).replace("\\", "/"),
                note=str(inv.get("note") or ""),
            )
        )

    # 3) 从已结算各季度的 终版*.source.json 读取历史归档发票
    for q in target_set:
        q_dir = company.path / "生成报表" / q
        if not q_dir.exists():
            continue
        for src_json in sorted(q_dir.glob("*网店收入数据_终版*.source.json")):
            payload = load_json_file(src_json)
            if not payload:
                continue
            for row in payload.get("purchase_invoice_rows") or []:
                inv_date = str(row.get("invoice_date") or "")
                inv_no = str(row.get("invoice_no") or "").strip()
                if inv_no and inv_no in seen_no:
                    continue
                sig = f"{inv_date}:{to_money(row.get('amount'))}"
                if any(f"{r.invoice_date}:{r.amount_tax_included}" == sig and r.company_id == company.id for r in records):
                    continue
                if inv_no:
                    seen_no.add(inv_no)
                records.append(
                    InvoiceRecord(
                        company_id=company.id,
                        company_name=company.short_name,
                        period=date_to_period(inv_date) or q,
                        invoice_date=inv_date,
                        category=str(row.get("category") or "进货成本"),
                        vendor=str(row.get("seller") or ""),
                        invoice_no=inv_no,
                        amount_tax_included=to_money(row.get("amount")),
                        status="已结算归档",
                        source_type="终版结算底稿",
                        source_file=str(row.get("source_file") or src_json.name),
                        file_path=str(src_json.resolve().relative_to(workspace_root)).replace("\\", "/"),
                        note=str(row.get("description") or ""),
                    )
                )
            break

    records = [r for r in records if r.period in target_set]
    records.sort(key=lambda r: (r.invoice_date or "9999", r.company_id, r.vendor), reverse=True)
    return records


def collect_reimbursement_invoices(company: CompanyDescriptor, period_filter: str) -> list[InvoiceRecord]:
    """收集公司日常报销费用发票（按开票日期归因季度，支持 OCR 兜底与人工补录覆写）。"""
    workspace_root = get_workspace_root()
    overrides = load_invoice_overrides(company)
    records: list[InvoiceRecord] = []
    seen_no: set[str] = set()

    scan_quarters = resolve_target_quarters(
        "ALL" if period_filter == "ALL" else (period_filter[:4] if len(period_filter) >= 4 and period_filter[:4].isdigit() else period_filter),
        [company],
    )
    target_set = set(resolve_target_quarters(period_filter, [company]))
    settled_quarters = {
        q for q in scan_quarters if (company.path / "生成报表" / q).exists() and any((company.path / "生成报表" / q).glob("*网店收入数据_终版*.source.json"))
    }

    for q in scan_quarters:
        r_dir = company.path / "国内数据" / "报销费用发票" / q
        if not r_dir.exists():
            continue
        for file in sorted(r_dir.iterdir()):
            if not file.is_file() or file.name.startswith("~$") or file.suffix.lower() != ".pdf":
                continue
            parsed = extract_pdf_invoice_fields(file)
            rel_file = str(file.resolve().relative_to(workspace_root)).replace("\\", "/")
            inv_date = parsed["invoice_date"]
            actual_period = date_to_period(inv_date) or q
            rec = InvoiceRecord(
                company_id=company.id,
                company_name=company.short_name,
                period=actual_period,
                invoice_date=inv_date,
                category="日常报销",
                vendor=parsed["vendor"] or file.stem,
                invoice_no=parsed["invoice_no"],
                amount_tax_included=parsed["amount"],
                status="已报销付讫" if actual_period in settled_quarters else "待报销核对",
                source_type="报销发票OCR" if parsed.get("ocr_used") else "报销发票PDF",
                source_file=file.name,
                file_path=rel_file,
            )
            rec = _apply_override_to_record(rec, overrides)
            if rec.invoice_no and rec.invoice_no in seen_no:
                continue
            if rec.invoice_no:
                seen_no.add(rec.invoice_no)
            records.append(rec)

    records = [r for r in records if r.period in target_set]
    records.sort(key=lambda r: (r.invoice_date or "9999", r.source_file), reverse=True)
    return records


def _parse_bank_excel_raw_rows(file: Path) -> list[dict[str, Any]]:
    """读取单份银行流水 Excel 并缓存原始结构化行，避免每次请求重复打开 Excel。"""
    cached = _cache_get("bank_xls_v1", file)
    if isinstance(cached, list):
        return cached

    try:
        preview = pd.read_excel(file, header=None, nrows=10)
        header_row = 3
        for idx, r in preview.iterrows():
            vals = {str(v).strip() for v in r.tolist() if not pd.isna(v)}
            if {"交易时间", "借/贷"}.issubset(vals):
                header_row = int(idx)
                break
        df = pd.read_excel(file, header=header_row)
    except Exception as exc:
        LOGGER.warning("解析银行流水失败 %s: %s", file.name, exc)
        return []

    extracted: list[dict[str, Any]] = []
    for _, r in df.iterrows():
        payee = ""
        for col in ("对方户名", "对方单位名称"):
            if col in df.columns and not pd.isna(r.get(col)):
                val = str(r.get(col)).strip()
                if val:
                    payee = val
                    break
        if "打印方式" in payee:
            continue
        summary = ""
        for col in ("摘要", "附言", "用途"):
            if col in df.columns and not pd.isna(r.get(col)):
                val = str(r.get(col)).strip()
                if val:
                    summary = val
                    break
        if not payee:
            payee = summary or "（银行手续费/利息/无户名）"

        raw_date = r.get("日期", r.get("交易时间", ""))
        if hasattr(raw_date, "strftime"):
            date_str = raw_date.strftime("%Y-%m-%d")
            compact_date = raw_date.strftime("%Y%m%d")
        else:
            s = str(raw_date).replace(".0", "").strip()
            digits = re.sub(r"[^0-9]", "", s)[:8]
            compact_date = digits
            date_str = f"{digits[:4]}-{digits[4:6]}-{digits[6:8]}" if len(digits) == 8 else s[:10]

        debit = to_money(r.get("借方发生额")) if "借方发生额" in df.columns else 0.0
        credit = to_money(r.get("贷方发生额")) if "贷方发生额" in df.columns else 0.0
        if "借方发生额" not in df.columns and "借/贷发生额" in df.columns:
            raw_signed = str(r.get("借/贷发生额") or "").replace(",", "").strip()
            if raw_signed.startswith("-"):
                debit = to_money(raw_signed[1:])
            elif raw_signed.startswith("+"):
                credit = to_money(raw_signed[1:])

        if debit == 0.0 and credit == 0.0:
            continue

        extracted.append({
            "payee": payee,
            "summary": summary,
            "date_str": date_str,
            "compact_date": compact_date,
            "debit": debit,
            "credit": credit,
        })

    _cache_set("bank_xls_v1", file, extracted)
    return extracted


def collect_bank_transactions(company: CompanyDescriptor, period_filter: str) -> list[BankTransactionRecord]:
    """解析对公银行流水（含支出与收入双向明细，并按实时 config domestic_rules 自动分类）。"""
    workspace_root = get_workspace_root()
    cfg = load_yaml_file(company.path / "config.yaml")
    rules = (cfg.get("domestic_rules") or {}).get("categories") or {}
    special_remarks = (cfg.get("domestic_rules") or {}).get("special_remarks") or []
    target_quarters = resolve_target_quarters(period_filter, [company])
    rows: list[BankTransactionRecord] = []

    for q in target_quarters:
        bank_dir = company.path / "国内数据" / "银行流水" / q
        if not bank_dir.exists():
            continue
        files = sorted(list(bank_dir.glob("*.xls")) + list(bank_dir.glob("*.xlsx")))
        for file in files:
            if file.name.startswith("~$"):
                continue
            rel_source = str(file.resolve().relative_to(workspace_root)).replace("\\", "/")
            for item in _parse_bank_excel_raw_rows(file):
                payee = item["payee"]
                summary = item["summary"]
                date_str = item["date_str"]
                compact_date = item["compact_date"]
                debit = float(item["debit"])
                credit = float(item["credit"])

                if debit != 0.0:
                    direction = "支出"
                    amount = debit
                    category = "未分类支出"
                    for cat, kws in rules.items():
                        if any(str(k) in payee for k in (kws or [])):
                            category = str(cat)
                            break
                else:
                    direction = "收入"
                    amount = credit
                    category = (
                        "万里汇/平台结汇回款"
                        if any(k in f"{payee} {summary}" for k in ("支付宝", "WorldFirst", "万里汇", "结汇", "网银转入", "PingPong", "连连", "Payoneer"))
                        else "其他收款"
                    )

                for sp in special_remarks:
                    if str(sp.get("name") or "") == payee and abs(amount - float(sp.get("amount", 0))) < 0.01:
                        if not sp.get("date") or str(sp.get("date")) == compact_date:
                            if sp.get("desc"):
                                summary = str(sp["desc"])
                            if sp.get("category"):
                                category = str(sp["category"])
                            break

                rows.append(
                    BankTransactionRecord(
                        company_id=company.id,
                        company_name=company.short_name,
                        period=date_to_period(date_str) or q,
                        date=date_str,
                        direction=direction,
                        counterparty=payee,
                        amount=amount,
                        category=category,
                        summary=summary,
                        source_file=rel_source,
                    )
                )

    rows.sort(key=lambda r: (r.date, r.company_id), reverse=True)
    return rows


def _extract_external_company_from_text(text: str, self_legal: str, self_short: str) -> str:
    """从合同文本通用提取外部签约企业主体名称（零私有硬编码）。"""
    candidates = re.findall(r"([\u4e00-\u9fa5]{2,24}(?:有限责任公司|有限公司|个体工商户|宠物用品厂|制品厂|工厂))", text)
    for cand in candidates:
        clean = cand.strip()
        if clean == self_legal or (self_short and len(self_short) >= 2 and self_short in clean):
            continue
        if any(skip in clean for skip in ("国家税务总局", "中华人民共和国", "银行股份有限公司")):
            continue
        return clean
    return ""


def collect_contracts(company: CompanyDescriptor) -> list[ContractRecord]:
    """扫描公司 国内数据/合同与往来档案/ 构建结构化合同与往来协议台账（零硬编码人名/公司名）。"""
    workspace_root = get_workspace_root()
    base = company.path / "国内数据" / "合同与往来档案"
    records: list[ContractRecord] = []
    if not base.exists():
        return records
    for cat_dir in sorted(d for d in base.iterdir() if d.is_dir()):
        for file in sorted(cat_dir.rglob("*")):
            if not file.is_file() or file.name.startswith("~$"):
                continue
            text = ""
            if file.suffix.lower() in {".md", ".txt"}:
                text = file.read_text(encoding="utf-8", errors="replace")[:3200]
            no_match = re.search(r"([A-Z]{2,}-[A-Z0-9-]{4,})", file.stem + " " + text)
            amt_match = re.search(r"([0-9,]+\.\d{2})\s*元", text)
            date_match = re.search(r"(20\d{2}[-/年]\d{1,2}[-/月]?\d{0,2})", file.stem + " " + text)

            ext_vendor = _extract_external_company_from_text(text, company.legal_name, company.short_name)
            if ext_vendor:
                counterparty = ext_vendor
            elif "运营顾问" in file.name or "顾问" in text[:300]:
                counterparty = "外部运营顾问"
            elif "股东" in cat_dir.name or "劳动" in cat_dir.name:
                counterparty = f"{company.owner_name} / 内部"
            else:
                counterparty = "合作供应商 / 服务方"

            records.append(
                ContractRecord(
                    company_id=company.id,
                    company_name=company.short_name,
                    category=cat_dir.name,
                    title=file.stem,
                    contract_no=no_match.group(1) if no_match else "-",
                    counterparty=counterparty,
                    period_hint=date_match.group(1) if date_match else company.current_period[:4],
                    amount_hint=f"¥{amt_match.group(1)}" if amt_match else "-",
                    file_path=str(file.resolve().relative_to(workspace_root)).replace("\\", "/"),
                    file_name=file.name,
                )
            )
    return records


def collect_customs_batches(company: CompanyDescriptor, period_filter: str) -> list[dict[str, Any]]:
    """收集出口报关与发货批次档案。"""
    workspace_root = get_workspace_root()
    base = company.path / "国内数据" / "报关出口单证"
    batches: list[dict[str, Any]] = []
    if not base.exists():
        return batches
    target_quarters = resolve_target_quarters(period_filter, [company])
    for q in target_quarters:
        q_dir = base / q
        if not q_dir.exists():
            continue
        direct_files = [f for f in sorted(q_dir.iterdir()) if f.is_file() and not f.name.startswith("~$")]
        if direct_files:
            batches.append({
                "company_id": company.id,
                "company_name": company.short_name,
                "period": q,
                "batch_name": f"{q} 出口报关配套单证",
                "dir_path": str(q_dir.resolve().relative_to(workspace_root)).replace("\\", "/"),
                "files": [
                    {
                        "name": f.name,
                        "size_kb": round(f.stat().st_size / 1024, 1),
                        "file_path": str(f.resolve().relative_to(workspace_root)).replace("\\", "/"),
                    }
                    for f in direct_files
                ],
            })
        for sub in sorted(d for d in q_dir.iterdir() if d.is_dir()):
            sub_files = [f for f in sorted(sub.rglob("*")) if f.is_file() and not f.name.startswith("~$")]
            if sub_files:
                batches.append({
                    "company_id": company.id,
                    "company_name": company.short_name,
                    "period": q,
                    "batch_name": sub.name,
                    "dir_path": str(sub.resolve().relative_to(workspace_root)).replace("\\", "/"),
                    "files": [
                        {
                            "name": f.name,
                            "size_kb": round(f.stat().st_size / 1024, 1),
                            "file_path": str(f.resolve().relative_to(workspace_root)).replace("\\", "/"),
                        }
                        for f in sub_files
                    ],
                })
    return batches
