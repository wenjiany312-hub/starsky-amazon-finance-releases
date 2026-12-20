# -*- coding: utf-8 -*-
"""财务系统领域数据模型定义（Model 层）。"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class CompanyDescriptor:
    """公司主体描述模型（全部属性从工作区目录与公司 config.yaml 动态解析）。"""

    id: str
    dir_name: str
    path: Path
    short_name: str
    legal_name: str
    store_name: str
    outsourcing_city: str
    bank_name: str
    handoff_mode: str
    current_period: str
    owner_name: str = "法人/股东"
    sites: list[dict[str, Any]] = field(default_factory=list)


@dataclass
class InvoiceRecord:
    """采购、物流或报销发票记录模型（按开票日期归属季度，支持 OCR 兜底与人工补录覆写）。"""

    company_id: str
    company_name: str
    period: str
    invoice_date: str
    category: str
    vendor: str
    invoice_no: str
    amount_tax_included: float
    status: str
    source_type: str
    source_file: str
    file_path: str
    note: str = ""
    needs_review: bool = False
    override_applied: bool = False


@dataclass
class BankTransactionRecord:
    """对公账户收支流水明细模型。"""

    company_id: str
    company_name: str
    period: str
    date: str
    direction: str
    counterparty: str
    amount: float
    category: str
    summary: str
    source_file: str


@dataclass
class ContractRecord:
    """合同与协议台账模型。"""

    company_id: str
    company_name: str
    category: str
    title: str
    contract_no: str
    counterparty: str
    period_hint: str
    amount_hint: str
    file_path: str
    file_name: str
