# -*- coding: utf-8 -*-
"""FastAPI 路由层（API 层）：只负责参数校验、服务调度与标准响应封装，不直接读写文件。"""

from __future__ import annotations

import logging

from fastapi import APIRouter, File, Form, HTTPException, Query, UploadFile

from app.config import PERIOD_PATTERN
from app.repository.workspace_repo import (
    discover_available_periods,
    discover_available_years,
    list_companies,
)
from app.schema.finance_schemas import (
    AmazonSiteUpsertRequest,
    ApiResponse,
    BackupExportRequest,
    BankRuleUpdateRequest,
    CompanyWorkspaceCreateRequest,
    ConnectorActionRequest,
    CustomPortalCreateRequest,
    CustomTemplateExportRequest,
    DataSourceSettingsUpdateRequest,
    EditionSwitchRequest,
    ExchangeOnlineFetchRequest,
    ExchangeSyncRequest,
    HandoffBuildRequest,
    InvoiceManualOverrideRequest,
    LicenseActivateRequest,
    OpenNewPeriodRequest,
    OpenPathRequest,
    SettlementRunRequest,
    ShipmentComplianceBatchUpsertRequest,
    SkuInventoryUpsertRequest,
    TaxTaskToggleRequest,
    UpdateCheckRequest,
)
from app.service.cfo_service import build_cfo_cockpit, save_company_sku_and_cash_config
from app.service.dashboard_service import build_overview, get_amazon_and_push_details
from app.service.intake_service import (
    apply_manual_invoice_override,
    classify_and_store_uploads,
    list_pending_review_invoices,
)
from app.service.ledger_service import (
    add_bank_category_rule,
    get_contracts_and_intercompany,
    get_logistics_customs_ledger,
    get_payroll_ledger,
    get_procurement_ledger,
    get_reimbursement_ledger,
    get_treasury_ledger,
    upsert_shipment_compliance_batch,
)
from app.service.license_service import activate_license_token, deactivate_local_license
from app.service.ops_service import (
    build_handoff_zip,
    create_company_workspace,
    export_by_custom_template,
    fetch_online_exchange_rates,
    get_amazon_site_catalog,
    get_backups_and_export,
    get_connectors_status,
    get_custom_templates_overview,
    get_datasource_settings,
    get_exchange_rates_overview,
    get_feeding_matrix,
    get_handoff_status,
    get_settlement_job_status,
    open_company_period,
    open_workspace_path,
    run_connector_action,
    run_settlement_pipeline,
    start_settlement_job,
    sync_company_exchange_rates,
    update_datasource_settings,
    upsert_company_amazon_site,
)
from app.service.tax_and_system_service import (
    add_custom_tax_portal,
    apply_github_update,
    check_github_update,
    get_edition_mode,
    get_system_license_and_version,
    get_tax_filing_center,
    set_edition_mode,
    toggle_tax_task_done,
)

LOGGER = logging.getLogger("finance_server.api")
router = APIRouter(prefix="/api/v1")


@router.get("/health")
def health_check() -> dict[str, str]:
    """系统健康检查探针。"""
    return {"status": "ok", "service": "amazon-one-person-finance"}


@router.get("/context")
def get_context() -> dict:
    """获取动态发现的公司列表、跨年期间选项与双版本形态模式。"""
    comp_list = list_companies()
    years = discover_available_years(comp_list)
    periods = discover_available_periods(comp_list)
    default_period = str(years[-1]) if years else "2026"
    companies = [
        {
            "id": c.id,
            "dir_name": c.dir_name,
            "short_name": c.short_name,
            "legal_name": c.legal_name,
            "store_name": c.store_name,
            "outsourcing_city": c.outsourcing_city,
            "bank_name": c.bank_name,
            "current_period": c.current_period,
            "owner_name": c.owner_name,
            "sites": c.sites,
        }
        for c in comp_list
    ]
    return {
        "companies": companies,
        "years": years,
        "periods": periods,
        "default_company": "ALL",
        "default_period": default_period,
        "edition_mode": get_edition_mode(),
    }


@router.post("/companies/create", response_model=ApiResponse)
def companies_create(req: CompanyWorkspaceCreateRequest) -> ApiResponse:
    """Web 可视化新建公司工作目录、同步脚本与初始化季度骨架。"""
    try:
        res = create_company_workspace(req.model_dump())
        return ApiResponse(ok=True, message=f"已创建公司账套：{res['dir_name']}", data=res)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        LOGGER.warning("新建公司账套失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.post("/companies/open-period", response_model=ApiResponse)
def companies_open_period(req: OpenNewPeriodRequest) -> ApiResponse:
    """为指定公司或全部公司初始化新年度/新季度文件夹并可选切换当前结算期。"""
    try:
        res = open_company_period(req.model_dump())
        return ApiResponse(ok=True, message=f"已就绪期间 {res['period']}（初始化 {res['created_dirs_count']} 个目录）", data=res)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        LOGGER.warning("初始化新期间失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/dashboard/overview")
def dashboard_overview(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取经营总看板聚合数据（支持单季、单年或跨年 ALL）。"""
    return build_overview(company, period)


@router.get("/cfo/cockpit")
def cfo_cockpit(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取 CFO 经营中枢（双轨毛利与库存估值、90天现金流安全垫、简易资产负债表与 8 维体检雷达）。"""
    return build_cfo_cockpit(company, period)


@router.post("/cfo/sku-inventory", response_model=ApiResponse)
def cfo_sku_inventory_save(req: SkuInventoryUpsertRequest) -> ApiResponse:
    """保存公司 SKU 单位采购/头程成本、在库在途数量及资金水位修正。"""
    try:
        res = save_company_sku_and_cash_config(req.model_dump())
        return ApiResponse(ok=True, message="已保存 SKU 经营成本与库存估值台账", data=res)
    except Exception as exc:
        LOGGER.warning("保存 SKU 成本台账失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/amazon/stores")
def amazon_stores(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取亚马逊站点财务与官方推送三方核对数据。"""
    return get_amazon_and_push_details(company, period)


@router.get("/amazon/site-catalog")
def amazon_site_catalog(company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$")) -> dict:
    """获取全球亚马逊预设站点字典及各公司已启用/自建运营站点。"""
    return get_amazon_site_catalog(company)


@router.post("/amazon/sites", response_model=ApiResponse)
def amazon_site_upsert(req: AmazonSiteUpsertRequest) -> ApiResponse:
    """为指定公司新增预设或自建亚马逊运营站点并初始化数据目录。"""
    try:
        res = upsert_company_amazon_site(req.model_dump())
        return ApiResponse(ok=True, message=f"已保存站点 {res['site']['name']} ({res['site']['code']})", data=res)
    except Exception as exc:
        LOGGER.warning("保存运营站点失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/ledgers/procurement")
def procurement_ledger(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取采购发票与付款勾稽台账。"""
    return get_procurement_ledger(company, period)


@router.get("/ledgers/logistics")
def logistics_ledger(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取物流发票、出口报关批次档案与采购×合同×发票×报关五证合一总台账。"""
    return get_logistics_customs_ledger(company, period)


@router.post("/ledgers/logistics/batches", response_model=ApiResponse)
def logistics_batch_upsert(req: ShipmentComplianceBatchUpsertRequest) -> ApiResponse:
    """保存或更新单票发货批次的合同、采购票、物流票、报关单证与 FBA 货件五证合一台账。"""
    try:
        res = upsert_shipment_compliance_batch(req.model_dump())
        return ApiResponse(ok=True, message=f"已保存批次合规台账：{res['batch']['batch_title']}", data=res)
    except Exception as exc:
        LOGGER.warning("保存批次合规台账失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/ledgers/reimbursements")
def reimbursements_ledger(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取报销费用发票与信用卡非广告垫付台账。"""
    return get_reimbursement_ledger(company, period)


@router.get("/ledgers/payroll")
def payroll_ledger(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取工资与社保应计实发台账。"""
    return get_payroll_ledger(company, period)


@router.get("/ledgers/treasury")
def treasury_ledger(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取银行公户流水、跨境收款与信用卡账户中心数据。"""
    return get_treasury_ledger(company, period)


@router.post("/ledgers/treasury/classify", response_model=ApiResponse)
def classify_bank_rule(req: BankRuleUpdateRequest) -> ApiResponse:
    """新增对公流水对方户名关键词分类规则并写回 config.yaml（自动保留备份快照）。"""
    data = add_bank_category_rule(req.company_id, req.category, req.keyword)
    return ApiResponse(ok=True, message="已写入分类规则，实时生效", data=data)


@router.get("/ledgers/contracts")
def contracts_ledger(company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$")) -> dict:
    """获取四大合同档案台账与股东/法人往来总账。"""
    return get_contracts_and_intercompany(company)


@router.get("/exchange-rates")
def exchange_rates(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取 CFETS 人民币汇率中间价配置与季度 Excel 统计。"""
    return get_exchange_rates_overview(company, period)


@router.post("/exchange-rates/sync", response_model=ApiResponse)
def sync_rates(req: ExchangeSyncRequest) -> ApiResponse:
    """从季度汇率资料提取月均价预览或确认写回 config.yaml。"""
    try:
        res = sync_company_exchange_rates(req.company_id, req.period, req.apply)
        msg = "已确认写入 config.yaml 月均汇率" if req.apply else "汇率预览提取成功"
        return ApiResponse(ok=True, message=msg, data=res)
    except Exception as exc:
        LOGGER.warning("汇率同步异常: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.post("/exchange-rates/fetch-online", response_model=ApiResponse)
def fetch_online_rates(req: ExchangeOnlineFetchRequest) -> ApiResponse:
    """一键从中国货币网 CFETS 官网在线拉取季度人民币中间价并算月均。"""
    try:
        res = fetch_online_exchange_rates(req.company_id, req.period, req.apply)
        msg = "已从中国货币网拉取并更新月均汇率" if req.apply else "已从中国货币网拉取并生成预览"
        return ApiResponse(ok=True, message=msg, data=res)
    except Exception as exc:
        LOGGER.warning("在线拉取官方汇率失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/handoff")
def handoff_overview(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取外包财务对接交付包状态。"""
    return get_handoff_status(company, period)


@router.post("/handoff/build", response_model=ApiResponse)
def handoff_build(req: HandoffBuildRequest) -> ApiResponse:
    """生成指定公司最新外包财务交付 ZIP 包。"""
    try:
        res = build_handoff_zip(req.company_id)
        return ApiResponse(ok=True, message="外包财务交付 ZIP 已更新", data=res)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/handoff/templates")
def handoff_templates(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """扫描自定义外包财务模板并返回智能表头映射识别结果。"""
    return get_custom_templates_overview(company, period)


@router.post("/handoff/export-custom", response_model=ApiResponse)
def handoff_export_custom(req: CustomTemplateExportRequest) -> ApiResponse:
    """按用户自定义合作财务公司表格样式映射导出当季 Excel。"""
    try:
        res = export_by_custom_template(req.company_id, req.period, req.template_name, req.create_sample_if_empty)
        return ApiResponse(ok=True, message=f"已按自定义模板导出：{res['output_file']}", data=res)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        LOGGER.warning("自定义模板导出异常: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/feeding")
def feeding_matrix(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取资料投喂一键触达目录矩阵与使用指引。"""
    return get_feeding_matrix(company, period)


@router.post("/feeding/upload", response_model=ApiResponse)
async def feeding_upload(
    company_id: str = Form(..., pattern=r"^\d{2}$"),
    period: str = Form(default="2026Q3"),
    target_dir: str = Form(default=""),
    files: list[UploadFile] = File(...),
) -> ApiResponse:
    """接收 Web 拖拽的多份原始单据，自动嗅探类别、归属季度与站点，SHA-256 防重并归入规范目录。"""
    try:
        payload_files: list[tuple[str, bytes]] = []
        for uf in files:
            content = await uf.read()
            payload_files.append((uf.filename or "document", content))
        res = classify_and_store_uploads(company_id, period, payload_files, target_dir_override=target_dir)
        msg = f"成功归档 {res['saved_count']} 份单据" + (
            f"（跳过重复文件 {res['duplicate_skipped_count']} 份）" if res["duplicate_skipped_count"] else ""
        )
        return ApiResponse(ok=True, message=msg, data=res)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        LOGGER.warning("拖拽上传归档失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/feeding/review-queue")
def feeding_review_queue(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取待人工确认/补录的异常票据队列及已修正票据列表。"""
    return list_pending_review_invoices(company, period)


@router.post("/feeding/overrides", response_model=ApiResponse)
def feeding_save_override(req: InvoiceManualOverrideRequest) -> ApiResponse:
    """保存异常票据的在线人工补录信息，立即参与采购/物流/报销台账汇总。"""
    try:
        res = apply_manual_invoice_override(req.model_dump())
        return ApiResponse(ok=True, message="异常票据人工补录已生效", data=res)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/connectors")
def connectors_status(company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$")) -> dict:
    """获取受防关联策略管控的 API / ERP 接入状态（全脱敏）。"""
    return get_connectors_status(company)


@router.post("/connectors/run", response_model=ApiResponse)
def connectors_run(req: ConnectorActionRequest) -> ApiResponse:
    """执行 API / ERP 连接器连通自检或季度数据拉取（含防关联锁拦截）。"""
    try:
        res = run_connector_action(req.company_id, req.connector, req.period, req.action)
        return ApiResponse(ok=True, message="连接器执行成功", data=res)
    except PermissionError as exc:
        LOGGER.warning("防关联拦截连接器调用: %s", exc)
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        LOGGER.warning("连接器运行异常: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/datasources")
def datasources_overview(company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$")) -> dict:
    """获取多店铺防关联保护状态与三大标准化数据源接入端口设置。"""
    return get_datasource_settings(company)


@router.post("/datasources/update", response_model=ApiResponse)
def datasources_update(req: DataSourceSettingsUpdateRequest) -> ApiResponse:
    """保存指定公司防关联锁、官方 API 权限与领星/优麦云/赛狐 ERP 设置。"""
    try:
        res = update_datasource_settings(req.model_dump())
        return ApiResponse(ok=True, message="数据源与防关联策略已保存生效", data=res)
    except Exception as exc:
        LOGGER.warning("保存数据源设置异常: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/tax-filing")
def tax_filing_center(
    company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$"),
    period: str = Query(default="2026", pattern=PERIOD_PATTERN),
) -> dict:
    """获取自用版自主报税与社保提醒中心（对外发售裁剪版受控禁止访问）。"""
    if get_edition_mode() != "internal_full":
        raise HTTPException(status_code=403, detail="当前处于对外商业发售裁剪版，自主报税实操模块已隐藏")
    return get_tax_filing_center(company, period)


@router.post("/tax-filing/toggle", response_model=ApiResponse)
def tax_filing_toggle(req: TaxTaskToggleRequest) -> ApiResponse:
    """保存月度/季度自主报税与社保核对打卡状态。"""
    if get_edition_mode() != "internal_full":
        raise HTTPException(status_code=403, detail="当前版本模式不允许访问自主报税台账")
    res = toggle_tax_task_done(req.task_key, req.done)
    return ApiResponse(ok=True, message="申报节点状态已记录", data=res)


@router.post("/tax-filing/portals", response_model=ApiResponse)
def tax_filing_add_portal(req: CustomPortalCreateRequest) -> ApiResponse:
    """新增自定义省市电子税务局或社保政务直达入口。"""
    if get_edition_mode() != "internal_full":
        raise HTTPException(status_code=403, detail="当前版本模式不允许编辑税务直达入口")
    try:
        items = add_custom_tax_portal(req.title, req.url, req.region, req.desc)
        return ApiResponse(ok=True, message="已保存自定义政务直达入口", data={"custom_portals": items})
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/system/info")
def system_info() -> dict:
    """获取当前版本号、双版本模式、本机硬件机器码与 ¥299 双机位买断授权信息。"""
    return get_system_license_and_version()


@router.post("/system/license/activate", response_model=ApiResponse)
def system_license_activate(req: LicenseActivateRequest) -> ApiResponse:
    """离线校验并激活 ¥299 Ed25519 商业买断授权码。"""
    try:
        res = activate_license_token(req.license_token)
        return ApiResponse(ok=True, message=f"授权激活成功（订单：{res['order_id']}）", data=res)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.post("/system/license/deactivate", response_model=ApiResponse)
def system_license_deactivate() -> ApiResponse:
    """解绑清除本机保存的商业授权记录。"""
    res = deactivate_local_license()
    return ApiResponse(ok=True, message="已在本机解绑商业授权", data=res)


@router.get("/system/backups")
def system_backups(company: str = Query(default="ALL", pattern=r"^(ALL|\d{2})$")) -> dict:
    """查看最近自动保存的 config.yaml 配置快照列表。"""
    return get_backups_and_export(company, create_zip=False)


@router.post("/system/backups/export", response_model=ApiResponse)
def system_backups_export(req: BackupExportRequest) -> ApiResponse:
    """一键导出全工作区各公司配置文件与台账冷备 ZIP。"""
    res = get_backups_and_export(req.company_id, create_zip=req.create_zip)
    return ApiResponse(ok=True, message=f"已生成配置备份包：{res['exported_zip']}", data=res)


@router.post("/system/edition", response_model=ApiResponse)
def system_edition_switch(req: EditionSwitchRequest) -> ApiResponse:
    """切换内部自用完整版与对外商业发售裁剪版视图。"""
    res = set_edition_mode(req.edition_mode)
    return ApiResponse(ok=True, message=f"已切换至：{res['edition_label']}", data=res)


@router.post("/system/update-check", response_model=ApiResponse)
def system_update_check(req: UpdateCheckRequest) -> ApiResponse:
    """检测 GitHub Release 更新状态并保存更新仓库配置。"""
    res = check_github_update(req.repo)
    return ApiResponse(ok=True, message=str(res.get("message") or "更新检查完成"), data=res)


@router.post("/system/apply-update", response_model=ApiResponse)
def system_apply_update(req: UpdateCheckRequest) -> ApiResponse:
    """一键从 GitHub Release 下载并无损更新程序引擎与前端（100% 跳过保留所有公司财务账套与授权记录）。"""
    try:
        res = apply_github_update(req.repo)
        return ApiResponse(ok=True, message=str(res.get("message") or "无损升级完成"), data=res)
    except Exception as exc:
        LOGGER.warning("在线无损更新失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.post("/settlement/run", response_model=ApiResponse)
def settlement_run(req: SettlementRunRequest) -> ApiResponse:
    """同步触发季度全链生成与全公司财务看板刷新。"""
    try:
        res = run_settlement_pipeline(req.company_id)
        return ApiResponse(ok=True, message="全链财务报表与总看板刷新成功", data=res)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        LOGGER.warning("全链核算失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.post("/settlement/start", response_model=ApiResponse)
def settlement_start_async(req: SettlementRunRequest) -> ApiResponse:
    """异步启动全链报表核算后台任务并返回 job_id，供前端展示实时进度条。"""
    try:
        job = start_settlement_job(req.company_id)
        return ApiResponse(ok=True, message="已启动后台全链核算任务", data=job)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        LOGGER.warning("启动异步核算失败: %s", exc)
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.get("/settlement/jobs/{job_id}")
def settlement_job_poll(job_id: str) -> dict:
    """查询指定异步核算任务的实时百分比、当前子脚本与输出日志。"""
    try:
        return get_settlement_job_status(job_id)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@router.post("/system/open-path", response_model=ApiResponse)
def system_open_path(req: OpenPathRequest) -> ApiResponse:
    """在 Windows 资源管理器中打开工作区指定目录或文件。"""
    try:
        res = open_workspace_path(req.path, req.select)
        return ApiResponse(ok=True, message="已在本地打开", data=res)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
