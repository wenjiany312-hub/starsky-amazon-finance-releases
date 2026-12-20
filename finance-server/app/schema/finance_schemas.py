# -*- coding: utf-8 -*-
"""FastAPI 请求与响应 Pydantic 校验模型（Schema 层 · 支持任意跨年与 v2.0 全特性）。"""

from __future__ import annotations

from typing import Any
from pydantic import BaseModel, Field

from app.config import PERIOD_PATTERN, QUARTER_PATTERN


class OpenPathRequest(BaseModel):
    """请求打开工作区内部目录或定位文件。"""

    path: str = Field(..., min_length=1, max_length=500, description="相对工作区或工作区内的绝对路径")
    select: bool = Field(default=False, description="为 true 时在资源管理器中选中文件")


class BankRuleUpdateRequest(BaseModel):
    """把未分类银行流水对方户名写入公司 config.yaml 分类规则。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    category: str = Field(..., min_length=1, max_length=40)
    keyword: str = Field(..., min_length=1, max_length=80)


class SettlementRunRequest(BaseModel):
    """触发季度报表全链重算或年度看板刷新（支持同步与后台异步任务）。"""

    company_id: str = Field(..., pattern=r"^(ALL|\d{2})$")


class ConnectorActionRequest(BaseModel):
    """触发 API / ERP 连接器连通性自检或季度拉取。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    connector: str = Field(..., pattern="^(sp_api|ads_api|lingxing|sellerspace|seefox)$")
    period: str = Field(default="2026Q3", pattern=QUARTER_PATTERN)
    action: str = Field(default="smoke", pattern="^(smoke|fetch)$")


class DataSourceSettingsUpdateRequest(BaseModel):
    """更新指定公司多店铺防关联锁、官方 API 权限与第三方 ERP 接入策略。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    store_role: str = Field(default="isolated_secondary", pattern="^(host_primary|isolated_secondary)$")
    anti_association_lock: bool = Field(default=True)
    official_amazon_api_enabled: bool = Field(default=False)
    allow_machine_global_credentials: bool = Field(default=False)
    erp_enabled: bool = Field(default=False)
    erp_provider: str = Field(default="none", pattern="^(none|lingxing|sellerspace|seefox)$")
    erp_protocol: str = Field(default="openapi", pattern="^(openapi|mcp)$")
    erp_lifecycle_status: str = Field(default="active", pattern="^(active|trial|expired_manual)$")
    erp_trial_expires_at: str = Field(default="", max_length=20)
    erp_base_url: str = Field(default="", max_length=240)
    erp_mcp_server: str = Field(default="", max_length=80)
    erp_note: str = Field(default="", max_length=300)
    secret_values: dict[str, str] = Field(default_factory=dict)


class ExchangeSyncRequest(BaseModel):
    """汇率提取预览或确认写回 config.yaml。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    period: str = Field(..., pattern=QUARTER_PATTERN)
    apply: bool = Field(default=False)


class HandoffBuildRequest(BaseModel):
    """一键生成外包财务交付 ZIP 包。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")


class CustomTemplateExportRequest(BaseModel):
    """按用户上传或生成的自定义代账公司 Excel 模板映射导出季度报表。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    period: str = Field(default="2026Q3", pattern=PERIOD_PATTERN)
    template_name: str = Field(default="", max_length=180)
    create_sample_if_empty: bool = Field(default=False)


class TaxTaskToggleRequest(BaseModel):
    """切换月度/季度自主报税与社保核对节点打卡状态。"""

    task_key: str = Field(..., min_length=3, max_length=120)
    done: bool


class CustomPortalCreateRequest(BaseModel):
    """新增自定义省市电子税务局或政务直达入口。"""

    title: str = Field(..., min_length=2, max_length=80)
    url: str = Field(..., min_length=8, max_length=300)
    region: str = Field(default="自定义地区", max_length=40)
    desc: str = Field(default="", max_length=200)


class EditionSwitchRequest(BaseModel):
    """切换内部自用全功能版与对外商业发售裁剪版模式。"""

    edition_mode: str = Field(..., pattern="^(internal_full|commercial_public)$")


class UpdateCheckRequest(BaseModel):
    """检测 GitHub Release 更新请求。"""

    repo: str = Field(default="", max_length=120)


class LicenseActivateRequest(BaseModel):
    """激活 ¥299 Ed25519 离线永久买断授权码。"""

    license_token: str = Field(..., min_length=16, max_length=2048)


class CompanyWorkspaceCreateRequest(BaseModel):
    """Web 可视化新建公司账套请求。"""

    company_short: str = Field(..., min_length=1, max_length=40)
    company_legal: str = Field(default="", max_length=80)
    store_name: str = Field(..., min_length=1, max_length=60)
    site_codes: list[str] = Field(default_factory=lambda: ["US"], min_length=1, max_length=20)
    period: str = Field(default="2026Q4", pattern=QUARTER_PATTERN)
    outsourcing_city: str = Field(default="外包财务代账", max_length=40)
    bank_name: str = Field(default="企业对公基本户", max_length=50)
    handoff_mode: str = Field(default="standard", pattern="^(standard|shenzhen|meizhou)$")
    owner_name: str = Field(default="法人/股东", max_length=30)
    anti_association_lock: bool = Field(default=True)


class OpenNewPeriodRequest(BaseModel):
    """为指定公司或全部公司初始化新的年度/季度目录骨架（如 2026Q4、2027Q1）。"""

    company_id: str = Field(default="ALL", pattern=r"^(ALL|\d{2})$")
    period: str = Field(..., pattern=QUARTER_PATTERN)
    set_as_current: bool = Field(default=False)


class InvoiceManualOverrideRequest(BaseModel):
    """对扫描件或字段缺失的异常发票执行在线人工补录修正。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    file_path: str = Field(..., min_length=3, max_length=400)
    invoice_date: str = Field(default="", max_length=20)
    vendor: str = Field(..., min_length=1, max_length=100)
    invoice_no: str = Field(default="", max_length=40)
    amount_tax_included: float = Field(..., gt=0)
    category: str = Field(default="进货成本", max_length=30)
    note: str = Field(default="人工在线确认补录", max_length=200)


class SkuInventoryItemSchema(BaseModel):
    """单个 SKU 经营采购单价、头程分摊与期末库存数量条目。"""

    sku: str = Field(..., min_length=1, max_length=80)
    product_name: str = Field(default="", max_length=100)
    site_name: str = Field(default="全站", max_length=30)
    unit_purchase_cost: float = Field(default=0.0, ge=0.0)
    unit_head_freight: float = Field(default=0.0, ge=0.0)
    sold_qty: int = Field(default=0, ge=0)
    fba_on_hand_qty: int = Field(default=0, ge=0)
    in_transit_qty: int = Field(default=0, ge=0)


class SkuInventoryUpsertRequest(BaseModel):
    """保存公司 CFO 驾驶舱 SKU 成本/库存估值与资金水位修正值。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    current_cash_override: float | None = Field(default=None, ge=0.0)
    in_transit_payout_estimate: float = Field(default=0.0, ge=0.0)
    items: list[SkuInventoryItemSchema] = Field(default_factory=list)


class AmazonSiteUpsertRequest(BaseModel):
    """新增或更新公司自建/全球预设亚马逊运营站点配置与数据目录。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    code: str = Field(..., min_length=2, max_length=12, pattern=r"^[A-Za-z0-9_-]+$")
    name: str = Field(..., min_length=1, max_length=40)
    currency: str = Field(..., min_length=3, max_length=8, pattern=r"^[A-Za-z]{3,6}$")
    symbol: str = Field(default="", max_length=8)
    folder: str = Field(default="", max_length=40)
    decimal_format: str = Field(default="us", pattern=r"^(us|eu)$")
    ad_cost_source: str = Field(default="transaction", pattern=r"^(statement|transaction)$")
    enabled: bool = Field(default=True)
    create_folders: bool = Field(default=True)


class ExchangeOnlineFetchRequest(BaseModel):
    """从中国货币网 CFETS 官网在线拉取汇率中间价并留档/写入 config.yaml。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    period: str = Field(..., pattern=QUARTER_PATTERN)
    apply: bool = Field(default=True)


class BackupExportRequest(BaseModel):
    """一键生成工作区全部公司配置与台账快照备份 ZIP。"""

    company_id: str = Field(default="ALL", pattern=r"^(ALL|\d{2})$")
    create_zip: bool = Field(default=True)


class ShipmentComplianceBatchUpsertRequest(BaseModel):
    """新建或更新单票采购发货×合同×发票×报关单×FBA货件（五证合一）合规台账记录。"""

    company_id: str = Field(..., pattern=r"^\d{2}$")
    batch_id: str = Field(default="", max_length=64)
    period: str = Field(..., pattern=QUARTER_PATTERN)
    batch_title: str = Field(..., min_length=1, max_length=100)
    fba_shipment_id: str = Field(default="", max_length=40)
    export_mode: str = Field(default="9810跨境电商B2B出口", max_length=40)
    contract_ref: str = Field(default="", max_length=80)
    contract_status: str = Field(default="已拟定存档(未盖章)", max_length=30)
    purchase_vendor: str = Field(default="", max_length=80)
    purchase_invoice_no: str = Field(default="", max_length=40)
    purchase_amount: float = Field(default=0.0, ge=0.0)
    logistics_vendor: str = Field(default="", max_length=80)
    logistics_invoice_no: str = Field(default="", max_length=40)
    logistics_amount: float = Field(default=0.0, ge=0.0)
    has_customs_declaration: bool = Field(default=False)
    has_packing_invoice: bool = Field(default=False)
    has_fba_receipt: bool = Field(default=False)
    note: str = Field(default="", max_length=240)


class ApiResponse(BaseModel):
    """通用操作响应模型。"""

    ok: bool
    message: str
    data: dict[str, Any] = Field(default_factory=dict)
