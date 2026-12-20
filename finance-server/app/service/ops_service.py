# -*- coding: utf-8 -*-
"""汇率中心、资料投喂与连接器、外包代账交付、Web新建公司/新季度向导与异步核算服务（Service 层）。"""

from __future__ import annotations

from datetime import datetime
import json
import logging
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import threading
import uuid
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
import yaml

from app.model.entities import CompanyDescriptor
from app.repository.workspace_repo import (
    export_config_snapshot_zip,
    find_quarter_accountant_source,
    get_company,
    get_workspace_root,
    is_demo_company,
    list_companies,
    list_config_backups,
    load_json_file,
    load_yaml_file,
    resolve_companies,
    resolve_focus_quarter,
    resolve_safe_workspace_path,
    resolve_target_quarters,
    save_yaml_file,
)
from app.service.license_service import assert_commercial_write_allowed

LOGGER = logging.getLogger("finance_server.service.ops")

FEEDING_ITEMS = [
    ("亚马逊站点", "交易明细表", "Payments → 报告库 → 日期范围交易（CSV）", "必需", lambda c, s, q: c.path / "站点数据" / s / "交易明细表" / q),
    ("亚马逊站点", "广告费账单", "广告后台 → 账单与付款（Statement CSV + 广告税票 PDF）", "必需", lambda c, s, q: c.path / "站点数据" / s / "广告费账单" / q),
    ("亚马逊站点", "结算单(汇总报告)", "Payments → 报告库 → 汇总报告（Summary PDF，官方盖章对账总表）", "建议", lambda c, s, q: c.path / "站点数据" / s / "结算单(汇总报告)" / q),
    ("亚马逊站点", "库存分类账报告", "数据报告 → 库存和销售报告 → 库存分类账汇总 CSV（期末存货与境外货物流留证）", "建议", lambda c, s, q: c.path / "站点数据" / s / "库存分类账报告" / q),
    ("亚马逊站点", "卖家费用税务发票", "数据报告 → 税务文件库 → 卖家费用发票 PDF（佣金/FBA费官方形式税票）", "合规留证", lambda c, s, q: c.path / "站点数据" / s / "卖家费用税务发票" / q),
    ("亚马逊站点", "月度/超龄仓储与入库费", "数据报告 → 配送 → 仓储/超龄/入库配置 CSV", "可选", lambda c, s, q: c.path / "站点数据" / s / "月度仓储费报告" / q),
    ("官方推送", "亚马逊官方推送", "邮箱或后台推送的季度税务包（.xlsx / UUID .csv）", "推送后放入", lambda c, s, q: c.path / "站点数据" / "亚马逊官方推送" / q),
    ("国内单据", "银行流水", "企业网银导出对公交易明细 .xls/.xlsx + 回单", "必需", lambda c, s, q: c.path / "国内数据" / "银行流水" / q),
    ("国内单据", "跨境收款(万里汇等)", "万里汇 / PingPong / 连连国际 / 派安盈 / 空中云汇 → 动账明细 .xlsx/.csv", "必需", lambda c, s, q: (c.path / "国内数据" / "跨境收款平台" / q) if (c.path / "国内数据" / "跨境收款平台" / q).exists() else (c.path / "国内数据" / "万里汇" / q)),
    ("国内单据", "信用卡账单", "法人信用卡月度 PDF 账单或账单截图", "有扣款必需", lambda c, s, q: c.path / "国内数据" / "信用卡账单" / q),
    ("国内单据", "汇率资料", "国家外汇管理局《人民币汇率中间价》Excel", "必需", lambda c, s, q: c.path / "国内数据" / "汇率资料" / q),
    ("国内单据", "采购物流发票", "按发票开票日期放入采购/货代数电票 PDF", "建议", lambda c, s, q: c.path / "国内数据" / "采购物流发票" / q),
    ("国内单据", "报销费用发票", "按开票归因日期放入日常报销票与统计表", "建议", lambda c, s, q: c.path / "国内数据" / "报销费用发票" / q),
    ("国内单据", "工资与社保", "月度工资表与社保增减员说明", "有员工必需", lambda c, s, q: c.path / "国内数据" / "工资与社保" / q),
    ("国内单据", "报关出口单证", "报关单、放行单、9810推单、箱唛发票", "出口留证", lambda c, s, q: c.path / "国内数据" / "报关出口单证" / q),
    ("国内单据", "合同与往来档案", "采购物流/代账税代/股东借款/劳动劳务合同", "长期归档", lambda c, s, q: c.path / "国内数据" / "合同与往来档案"),
]

ERP_CATALOG: dict[str, dict[str, Any]] = {
    "lingxing": {
        "label": "领星 ERP",
        "dir_name": "领星数据",
        "default_base_url": "https://openapi.lingxing.com",
        "default_mcp_server": "lingxing-mcp",
        "capability": "结算汇总与 MSKU 利润报表交叉核对（支持 OpenAPI / MCP）",
        "secret_fields": [
            {"key": "LINGXING_APP_ID", "label": "App ID"},
            {"key": "LINGXING_APP_SECRET", "label": "App Secret"},
            {"key": "LINGXING_MCP_URL", "label": "MCP Bridge URL (可选)"},
        ],
    },
    "sellerspace": {
        "label": "优麦云 ERP",
        "dir_name": "优麦云数据",
        "default_base_url": "https://api.sellerspace.com",
        "default_mcp_server": "sellerspace-mcp",
        "capability": "优麦云店铺利润结算与广告花费采集（支持 OpenAPI / MCP）",
        "secret_fields": [
            {"key": "SELLERSPACE_APP_KEY", "label": "App Key"},
            {"key": "SELLERSPACE_APP_SECRET", "label": "App Secret"},
            {"key": "SELLERSPACE_TOKEN", "label": "Access Token (可选)"},
            {"key": "SELLERSPACE_MCP_URL", "label": "MCP Bridge URL (可选)"},
        ],
    },
    "seefox": {
        "label": "赛狐 ERP",
        "dir_name": "赛狐数据",
        "default_base_url": "https://openapi.seefox.com",
        "default_mcp_server": "seefox-mcp",
        "capability": "赛狐财务利润核算与门店销售对接（支持 OpenAPI / MCP，试用期到期可一键转纯手动）",
        "secret_fields": [
            {"key": "SEEFOX_CLIENT_ID", "label": "Client ID"},
            {"key": "SEEFOX_CLIENT_SECRET", "label": "Client Secret"},
            {"key": "SEEFOX_MCP_URL", "label": "MCP Bridge URL (可选)"},
        ],
    },
}

AMAZON_SITE_CATALOG: list[dict[str, str]] = [
    {"code": "US", "name": "美国站", "region": "北美", "currency": "USD", "symbol": "$", "folder": "美国", "decimal_format": "us", "ad_cost_source": "statement", "domain": "amazon.com"},
    {"code": "CA", "name": "加拿大站", "region": "北美", "currency": "CAD", "symbol": "CA$", "folder": "加拿大", "decimal_format": "us", "ad_cost_source": "transaction", "domain": "amazon.ca"},
    {"code": "MX", "name": "墨西哥站", "region": "北美", "currency": "MXN", "symbol": "MX$", "folder": "墨西哥", "decimal_format": "us", "ad_cost_source": "transaction", "domain": "amazon.com.mx"},
    {"code": "BR", "name": "巴西站", "region": "南美", "currency": "BRL", "symbol": "R$", "folder": "巴西", "decimal_format": "eu", "ad_cost_source": "transaction", "domain": "amazon.com.br"},
    {"code": "UK", "name": "英国站", "region": "欧洲", "currency": "GBP", "symbol": "£", "folder": "英国", "decimal_format": "us", "ad_cost_source": "statement", "domain": "amazon.co.uk"},
    {"code": "DE", "name": "德国站", "region": "欧洲", "currency": "EUR", "symbol": "€", "folder": "德国", "decimal_format": "eu", "ad_cost_source": "statement", "domain": "amazon.de"},
    {"code": "FR", "name": "法国站", "region": "欧洲", "currency": "EUR", "symbol": "€", "folder": "法国", "decimal_format": "eu", "ad_cost_source": "statement", "domain": "amazon.fr"},
    {"code": "IT", "name": "意大利站", "region": "欧洲", "currency": "EUR", "symbol": "€", "folder": "意大利", "decimal_format": "eu", "ad_cost_source": "statement", "domain": "amazon.it"},
    {"code": "ES", "name": "西班牙站", "region": "欧洲", "currency": "EUR", "symbol": "€", "folder": "西班牙", "decimal_format": "eu", "ad_cost_source": "statement", "domain": "amazon.es"},
    {"code": "NL", "name": "荷兰站", "region": "欧洲", "currency": "EUR", "symbol": "€", "folder": "荷兰", "decimal_format": "eu", "ad_cost_source": "statement", "domain": "amazon.nl"},
    {"code": "BE", "name": "比利时站", "region": "欧洲", "currency": "EUR", "symbol": "€", "folder": "比利时", "decimal_format": "eu", "ad_cost_source": "statement", "domain": "amazon.com.be"},
    {"code": "PL", "name": "波兰站", "region": "欧洲", "currency": "PLN", "symbol": "zł", "folder": "波兰", "decimal_format": "eu", "ad_cost_source": "transaction", "domain": "amazon.pl"},
    {"code": "SE", "name": "瑞典站", "region": "欧洲", "currency": "SEK", "symbol": "kr", "folder": "瑞典", "decimal_format": "eu", "ad_cost_source": "transaction", "domain": "amazon.se"},
    {"code": "TR", "name": "土耳其站", "region": "欧非中东", "currency": "TRY", "symbol": "₺", "folder": "土耳其", "decimal_format": "eu", "ad_cost_source": "transaction", "domain": "amazon.com.tr"},
    {"code": "JP", "name": "日本站", "region": "亚太", "currency": "JPY", "symbol": "¥", "folder": "日本", "decimal_format": "us", "ad_cost_source": "transaction", "domain": "amazon.co.jp"},
    {"code": "AU", "name": "澳洲站", "region": "亚太", "currency": "AUD", "symbol": "A$", "folder": "澳洲", "decimal_format": "us", "ad_cost_source": "transaction", "domain": "amazon.com.au"},
    {"code": "SG", "name": "新加坡站", "region": "亚太", "currency": "SGD", "symbol": "S$", "folder": "新加坡", "decimal_format": "us", "ad_cost_source": "transaction", "domain": "amazon.sg"},
    {"code": "AE", "name": "阿联酋站", "region": "欧非中东", "currency": "AED", "symbol": "AED", "folder": "阿联酋", "decimal_format": "us", "ad_cost_source": "transaction", "domain": "amazon.ae"},
    {"code": "SA", "name": "沙特站", "region": "欧非中东", "currency": "SAR", "symbol": "SAR", "folder": "沙特", "decimal_format": "us", "ad_cost_source": "transaction", "domain": "amazon.sa"},
    {"code": "IN", "name": "印度站", "region": "亚太", "currency": "INR", "symbol": "₹", "folder": "印度", "decimal_format": "us", "ad_cost_source": "transaction", "domain": "amazon.in"},
]


def _site_folder_name(site: dict[str, Any]) -> str:
    raw = str(site.get("folder") or site.get("name") or site.get("code") or "").strip()
    return raw[:-1] if raw.endswith("站") and len(raw) > 1 else raw


def _parse_rate_excel(path: Path, year: int, quarter: int) -> dict[str, Any]:
    currency_cols = {
        "USD": ("美元", "USD"),
        "GBP": ("英镑", "GBP"),
        "EUR": ("欧元", "EUR"),
        "AUD": ("澳元", "澳大利亚元", "AUD"),
        "CAD": ("加元", "加拿大元", "CAD"),
        "JPY": ("日元", "100日元", "JPY"),
        "SGD": ("新加坡元", "新元", "SGD"),
        "MXN": ("墨西哥比索", "比索", "MXN"),
        "AED": ("阿联酋迪拉姆", "迪拉姆", "AED"),
        "SAR": ("沙特里亚尔", "里亚尔", "SAR"),
        "PLN": ("兹罗提", "波兰兹罗提", "PLN"),
        "SEK": ("瑞典克朗", "SEK"),
        "TRY": ("土耳其里拉", "里拉", "TRY"),
        "HKD": ("港元", "港币", "HKD"),
    }
    df = pd.read_excel(path)
    if df.empty:
        return {"monthly": {}, "daily_count": 0}
    date_col = next((c for c in df.columns if "日期" in str(c) or "date" in str(c).lower()), df.columns[0])
    col_map: dict[str, str] = {}
    for cur, tokens in currency_cols.items():
        for col in df.columns:
            if any(t in str(col) for t in tokens):
                col_map[cur] = col
                break
    months = {1: [1, 2, 3], 2: [4, 5, 6], 3: [7, 8, 9], 4: [10, 11, 12]}[quarter]
    target_months = {f"{year}-{m:02d}" for m in months}
    buckets: dict[str, dict[str, list[float]]] = {c: {} for c in col_map}
    daily_count = 0
    for _, row in df.iterrows():
        dt = pd.to_datetime(row.get(date_col), errors="coerce")
        if pd.isna(dt):
            continue
        m_key = dt.strftime("%Y-%m")
        if m_key not in target_months:
            continue
        daily_count += 1
        for cur, col in col_map.items():
            val = pd.to_numeric(row.get(col), errors="coerce")
            if pd.isna(val) or float(val) <= 0:
                continue
            rate = float(val)
            if cur in {"USD", "GBP", "EUR", "AUD", "CAD"} and rate > 20:
                rate = round(rate / 100.0, 6)
            elif cur == "JPY" and rate > 1:
                rate = round(rate / 100.0, 6)
            buckets[cur].setdefault(m_key, []).append(rate)
    monthly = {
        cur: {m: {"avg": round(sum(vs) / len(vs), 4), "days": len(vs), "min": round(min(vs), 4), "max": round(max(vs), 4)} for m, vs in sorted(md.items())}
        for cur, md in buckets.items()
        if md
    }
    return {"monthly": monthly, "daily_count": daily_count}


def get_exchange_rates_overview(company_id: str, period: str) -> dict[str, Any]:
    """查看公司已配置汇率及各季度《人民币汇率中间价》Excel 解析统计。"""
    workspace_root = get_workspace_root()
    companies = resolve_companies(company_id)
    target_quarters = resolve_target_quarters(period, companies)
    items: list[dict[str, Any]] = []
    for company in companies:
        cfg = load_yaml_file(company.path / "config.yaml")
        configured_monthly = (cfg.get("rates") or {}).get("monthly") or {}
        quarter_files: list[dict[str, Any]] = []
        for q in target_quarters:
            r_dir = company.path / "国内数据" / "汇率资料" / q
            files = (
                sorted(p for p in r_dir.iterdir() if p.is_file() and p.suffix.lower() in {".xls", ".xlsx"} and not p.name.startswith("~$"))
                if r_dir.exists()
                else []
            )
            parsed_summary: dict[str, Any] = {}
            daily_count = 0
            for f in files:
                try:
                    res = _parse_rate_excel(f, int(q[:4]), int(q[-1]))
                    daily_count += res["daily_count"]
                    for cur, md in res["monthly"].items():
                        parsed_summary.setdefault(cur, {}).update(md)
                except Exception as exc:
                    LOGGER.warning("解析汇率文件失败 %s: %s", f.name, exc)
            quarter_files.append({
                "period": q,
                "dir_path": str(r_dir.resolve().relative_to(workspace_root)).replace("\\", "/"),
                "files": [f.name for f in files],
                "daily_count": daily_count,
                "excel_monthly": parsed_summary,
            })
        items.append({
            "company_id": company.id,
            "company_name": company.short_name,
            "current_period": company.current_period,
            "configured_monthly": configured_monthly,
            "quarters": quarter_files,
        })
    return {"items": items}


def _run_rate_script(company_id: str, period: str, apply: bool, *, online: bool = False) -> dict[str, Any]:
    company = get_company(company_id)
    script = company.path / "工具脚本" / "sync_exchange_rates.py"
    cmd = [sys.executable, str(script), "--period", period]
    cmd.append("--fetch-online" if online else "--preview")
    if apply:
        cmd.append("--apply")
    res = subprocess.run(cmd, cwd=str(company.path), capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=60)
    if res.returncode != 0:
        raise RuntimeError(res.stderr or res.stdout or "汇率脚本执行失败")
    return json.loads(res.stdout)


def sync_company_exchange_rates(company_id: str, period: str, apply: bool) -> dict[str, Any]:
    """从季度汇率资料提取月均价预览；apply=True 时写入 config.yaml 的 rates.monthly。"""
    return _run_rate_script(company_id, period, apply, online=False)


def fetch_online_exchange_rates(company_id: str, period: str, apply: bool) -> dict[str, Any]:
    """一键从中国货币网 CFETS 官网拉取季度人民币中间价、留档 Excel 并计算月均汇率。"""
    return _run_rate_script(company_id, period, apply, online=True)


def _read_company_secrets(company: CompanyDescriptor) -> dict[str, str]:
    path = company.path / ".datasource_secrets.env"
    values: dict[str, str] = {}
    if not path.exists() or not path.is_file():
        return values
    for raw in path.read_text(encoding="utf-8", errors="replace").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        values[k.strip()] = v.strip().strip('"').strip("'")
    return values


def _write_company_secrets(company: CompanyDescriptor, updates: dict[str, str]) -> None:
    clean_updates = {k.strip(): v.strip() for k, v in updates.items() if k.strip() and v.strip()}
    if not clean_updates:
        return
    existing = _read_company_secrets(company)
    existing.update(clean_updates)
    lines = ["# 公司专属数据源密钥（由财务系统本地安全写入，已被 .gitignore 隔离）"]
    for k in sorted(existing):
        lines.append(f'{k}="{existing[k]}"')
    (company.path / ".datasource_secrets.env").write_text("\n".join(lines) + "\n", encoding="utf-8")


def _inspect_local_lingxing_pointer() -> dict[str, Any]:
    candidates = [
        Path.home() / ".starsky-antigravity" / "config" / "lingxing_config.yaml",
        Path.home() / ".agents" / "skills" / "amazon-lingxing-connector" / "lingxing_config.yaml",
    ]
    for path in candidates:
        if not path.exists():
            continue
        try:
            raw = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
        except (OSError, yaml.YAMLError):
            continue
        lx = raw.get("lingxing") or {}
        stores = raw.get("stores") or lx.get("stores") or []
        if lx.get("app_id") and lx.get("app_secret"):
            return {
                "configured": True,
                "source_name": path.name,
                "store_count": len(stores),
            }
    return {"configured": False, "source_name": "", "store_count": 0}


def _resolve_company_policy(company: CompanyDescriptor) -> dict[str, Any]:
    cfg = load_yaml_file(company.path / "config.yaml")
    ds = cfg.get("data_sources") or {}
    is_default_primary = company.id == "01" and not ds
    anti_lock = bool(ds.get("anti_association_lock", not is_default_primary))
    role = str(ds.get("store_role") or ("host_primary" if not anti_lock else "isolated_secondary"))
    official_enabled = bool(ds.get("official_amazon_api_enabled", not anti_lock)) and (not anti_lock)
    allow_global = bool(ds.get("allow_machine_global_credentials", not anti_lock)) and (not anti_lock)

    erp_raw = ds.get("erp") or {}
    provider = str(erp_raw.get("provider") or ("lingxing" if is_default_primary else "none")).strip().lower()
    protocol = str(erp_raw.get("protocol") or "openapi").strip().lower()
    lifecycle = str(erp_raw.get("lifecycle_status") or ("active" if provider != "none" else "expired_manual")).strip().lower()
    erp_enabled = bool(erp_raw.get("enabled", provider != "none")) and provider != "none" and lifecycle != "expired_manual"
    spec = ERP_CATALOG.get(provider, {})
    return {
        "store_role": role,
        "manual_upload_enabled": True,
        "anti_association_lock": anti_lock,
        "official_amazon_api_enabled": official_enabled,
        "allow_machine_global_credentials": allow_global,
        "erp": {
            "enabled": erp_enabled,
            "provider": provider,
            "protocol": protocol if protocol in {"openapi", "mcp"} else "openapi",
            "lifecycle_status": lifecycle,
            "trial_expires_at": str(erp_raw.get("trial_expires_at") or ""),
            "base_url": str(erp_raw.get("base_url") or spec.get("default_base_url") or ""),
            "mcp_server": str(erp_raw.get("mcp_server") or spec.get("default_mcp_server") or ""),
            "note": str(erp_raw.get("note") or ""),
            "dir_name": str(spec.get("dir_name") or ""),
        },
        "raw_cfg": cfg,
    }


def _scan_global_pointers() -> dict[str, Any]:
    starsky_cfg_dir = Path.home() / ".starsky-antigravity" / "config"
    local_sp_files = [p.name for p in sorted(starsky_cfg_dir.glob("sp_api_config*.yaml"))] if starsky_cfg_dir.exists() else []
    local_ads_files = [p.name for p in sorted(starsky_cfg_dir.glob("amazon_ads_api*.yaml"))] if starsky_cfg_dir.exists() else []
    all_companies = resolve_companies("ALL")
    unlocked = [c for c in all_companies if _resolve_company_policy(c)["official_amazon_api_enabled"]]
    return {
        "local_sp_files": local_sp_files,
        "local_ads_files": local_ads_files,
        "lingxing": _inspect_local_lingxing_pointer(),
        "unlocked_count": len(unlocked),
    }


def get_feeding_matrix(company_id: str, period: str) -> dict[str, Any]:
    """构建一键触达投喂文件夹矩阵与使用说明（支持任意跨年季度与 ERP 动态目录）。"""
    workspace_root = get_workspace_root()
    companies = resolve_companies(company_id)
    target_quarter = resolve_focus_quarter(period, companies)
    cards: list[dict[str, Any]] = []

    for company in companies:
        sites = company.sites or [{"code": "US", "name": "美国站"}]
        for group_name, label, guide, level, path_fn in FEEDING_ITEMS:
            if group_name == "亚马逊站点":
                for site in sites:
                    s_folder = _site_folder_name(site)
                    folder = path_fn(company, s_folder, target_quarter)
                    count = sum(1 for p in folder.iterdir() if p.is_file() and not p.name.startswith("~$")) if folder.exists() else 0
                    cards.append({
                        "company_id": company.id,
                        "company_name": company.short_name,
                        "period": target_quarter,
                        "group": f"{group_name} · {site.get('name') or s_folder}",
                        "label": label,
                        "guide": guide,
                        "level": level,
                        "file_count": count,
                        "ready": count > 0,
                        "dir_path": str(folder.resolve().relative_to(workspace_root)).replace("\\", "/"),
                    })
            else:
                folder = path_fn(company, "", target_quarter)
                if label == "合同与往来档案":
                    count = sum(1 for p in folder.rglob("*") if p.is_file() and not p.name.startswith("~$")) if folder.exists() else 0
                else:
                    count = sum(1 for p in folder.iterdir() if p.is_file() and not p.name.startswith("~$")) if folder.exists() else 0
                cards.append({
                    "company_id": company.id,
                    "company_name": company.short_name,
                    "period": target_quarter,
                    "group": group_name,
                    "label": label,
                    "guide": guide,
                    "level": level,
                    "file_count": count,
                    "ready": count > 0,
                    "dir_path": str(folder.resolve().relative_to(workspace_root)).replace("\\", "/"),
                })

        policy = _resolve_company_policy(company)
        erp_provider = policy["erp"]["provider"]
        if erp_provider in ERP_CATALOG:
            spec = ERP_CATALOG[erp_provider]
            erp_folder = company.path / "站点数据" / spec["dir_name"] / target_quarter
            erp_count = sum(1 for p in erp_folder.iterdir() if p.is_file() and not p.name.startswith("~$")) if erp_folder.exists() else 0
            cards.append({
                "company_id": company.id,
                "company_name": company.short_name,
                "period": target_quarter,
                "group": f"第三方 ERP ({spec['label']})",
                "label": spec["dir_name"],
                "guide": f"存放通过 {spec['label']}（OpenAPI / MCP / 手工导出）同步的结算与利润报表",
                "level": "ERP核对" if policy["erp"]["enabled"] else "历史存档",
                "file_count": erp_count,
                "ready": erp_count > 0,
                "dir_path": str(erp_folder.resolve().relative_to(workspace_root)).replace("\\", "/"),
            })

    guide_steps = [
        {"step": "1. 智能拖拽归档（推荐 · 零关联风险）", "detail": "直接把数电发票 PDF、亚马逊交易 CSV、官方推送包、银行流水或汇率表拖入本页「智能投喂舱」，系统自动识别分类、去重并归入对应季度文件夹。"},
        {"step": "2. 单店官方 API（严控本机唯一主店）", "detail": "仅本机主店铺可在解除防关联保护锁后拉取 SP-API / Ads API；其余副店物理锁定拦截，杜绝同机同 IP 关联。"},
        {"step": "3. 第三方 ERP（领星 / 优麦云 / 赛狐）", "detail": "支持 OpenAPI 与 MCP 双协议；若某店 ERP 试用期到期，可在「数据源设置」一键切换回纯手动投喂。"},
        {"step": "4. 拉齐汇率与交付外包", "detail": "核对 CFETS 汇率后点击顶部「一键核算刷新」，并在「外包交付与自定义模板」按合作方表格样式导出交付。"},
    ]
    return {"cards": cards, "guide_steps": guide_steps}


def _evaluate_erp_status(company: CompanyDescriptor, policy: dict[str, Any], secrets: dict[str, str], pointers: dict[str, Any]) -> dict[str, Any]:
    erp = policy["erp"]
    provider = erp["provider"]
    if provider == "none" or not erp["enabled"]:
        label = ERP_CATALOG.get(provider, {}).get("label", "第三方 ERP")
        return {
            "key": provider if provider in ERP_CATALOG else "lingxing",
            "name": f"{label}（已停用 / 转纯手动）" if provider in ERP_CATALOG else "未启用第三方 ERP（纯手动投喂）",
            "configured": False,
            "protocol": erp["protocol"],
            "lifecycle_status": erp["lifecycle_status"],
            "source": "纯手动复制粘贴投喂模式（零关联风险，历史数据完整保留）",
            "capability": "可在「数据源与防关联设置」随时切换 领星 / 优麦云 / 赛狐 并选择 OpenAPI 或 MCP 协议",
        }

    spec = ERP_CATALOG[provider]
    cfg = policy["raw_cfg"]
    section = cfg.get(provider) or {}
    protocol = erp["protocol"]

    configured = False
    source = "待配置（可填写凭据或手工导出文件放入 ERP 季度目录）"

    if provider == "lingxing" and protocol == "openapi":
        if section.get("enabled") and section.get("app_id"):
            configured = True
            source = "公司 config.yaml（专属领星凭据）"
        elif secrets.get("LINGXING_APP_ID") and secrets.get("LINGXING_APP_SECRET"):
            configured = True
            source = "公司独立 .datasource_secrets.env（已隔离）"
        elif policy["allow_machine_global_credentials"] and pointers["lingxing"]["configured"]:
            lx_meta = pointers["lingxing"]
            configured = True
            source = f"本机全局 {lx_meta['source_name']}（{lx_meta['store_count']} 个店铺映射，已隔离防副店误用）"
    elif protocol == "openapi":
        if any(secrets.get(f["key"]) for f in spec["secret_fields"] if "MCP" not in f["key"]):
            configured = True
            source = "公司独立 .datasource_secrets.env（已加密隔离）"
        elif section.get("enabled") or section.get("app_key") or section.get("client_id"):
            configured = True
            source = "公司 config.yaml 专属配置"
    else:
        mcp_url_key = next((f["key"] for f in spec["secret_fields"] if "MCP" in f["key"]), "")
        has_mcp_url = bool(mcp_url_key and secrets.get(mcp_url_key))
        configured = bool(erp["mcp_server"] or has_mcp_url)
        source = f"MCP 通道（{secrets.get(mcp_url_key) or erp['mcp_server']}）"

    lifecycle_tag = "试用期中" if erp["lifecycle_status"] == "trial" else "正式启用"
    return {
        "key": provider,
        "name": f"{spec['label']} {'MCP 接入' if protocol == 'mcp' else 'OpenAPI'}（{lifecycle_tag}）",
        "configured": configured,
        "protocol": protocol,
        "lifecycle_status": erp["lifecycle_status"],
        "source": source,
        "capability": spec["capability"],
    }


def get_connectors_status(company_id: str) -> dict[str, Any]:
    """按防关联策略探测各公司允许的数据连接器状态（严格隔离副店与零明文密钥）。"""
    companies = resolve_companies(company_id)
    pointers = _scan_global_pointers()
    items: list[dict[str, Any]] = []

    for company in companies:
        policy = _resolve_company_policy(company)
        secrets = _read_company_secrets(company)
        cfg = policy["raw_cfg"]
        sp = cfg.get("sp_api") or {}
        ads = cfg.get("ads_api") or {}
        connectors: list[dict[str, Any]] = []

        if not policy["anti_association_lock"] and policy["official_amazon_api_enabled"]:
            sp_self = bool((sp.get("enabled") and sp.get("refresh_token")) or (secrets.get("SP_CLIENT_ID") and secrets.get("SP_REFRESH_TOKEN")))
            sp_global = policy["allow_machine_global_credentials"] and bool(pointers["local_sp_files"])
            ads_self = bool((ads.get("enabled") and ads.get("refresh_token")) or (secrets.get("ADS_CLIENT_ID") and secrets.get("ADS_REFRESH_TOKEN")))
            ads_global = policy["allow_machine_global_credentials"] and bool(pointers["local_ads_files"])
            connectors.extend([
                {
                    "key": "sp_api",
                    "name": "亚马逊 SP-API（纯 LWA · 主店）",
                    "configured": sp_self or sp_global,
                    "source": "公司独立配置" if sp_self else (f"本机主店指针 {', '.join(pointers['local_sp_files'])}" if sp_global else "待配置"),
                    "capability": "结算明细拉取（与交易明细 CSV 同构，免 AWS Key）",
                },
                {
                    "key": "ads_api",
                    "name": "亚马逊 Ads API（只读 · 主店）",
                    "configured": ads_self or ads_global,
                    "source": "公司独立配置" if ads_self else (f"本机主店指针 {', '.join(pointers['local_ads_files'])}" if ads_global else "待配置"),
                    "capability": "Sponsored Products 广告花费与活动效果只读采集",
                },
            ])

        erp_entry = _evaluate_erp_status(company, policy, secrets, pointers)
        if policy["erp"]["provider"] in ERP_CATALOG and policy["erp"]["enabled"]:
            connectors.append(erp_entry)

        lock_message = ""
        if policy["anti_association_lock"]:
            lock_message = (
                "已启用多店铺防关联保护锁：本机已物理禁用该公司直连亚马逊 SP-API / Ads API，"
                "且禁止读取全局领星密钥（防止多店同机同IP关联及串号）。请使用独立环境导出粘贴或下方授权 ERP。"
            )

        items.append({
            "company_id": company.id,
            "company_name": company.short_name,
            "store_name": company.store_name,
            "store_role": policy["store_role"],
            "anti_association_locked": policy["anti_association_lock"],
            "lock_message": lock_message,
            "erp_summary": erp_entry,
            "connectors": connectors,
        })

    return {
        "multi_store_warning": (
            "⚠ 防关联严重告警：检测到本机同时开启了超过 1 家店铺的亚马逊官方 API 直连，存在店铺关联封号风险，建议立即锁定副店！"
            if pointers["unlocked_count"] > 1
            else ""
        ),
        "items": items,
    }


def get_datasource_settings(company_id: str) -> dict[str, Any]:
    """返回三大数据源接入端口、防关联状态、脱敏凭据标志及 ERP 选项目录。"""
    companies = resolve_companies(company_id)
    pointers = _scan_global_pointers()
    company_configs: list[dict[str, Any]] = []

    for comp in companies:
        policy = _resolve_company_policy(comp)
        secrets = _read_company_secrets(comp)
        erp_status = _evaluate_erp_status(comp, policy, secrets, pointers)
        secret_mask_flags = {k: bool(v) for k, v in secrets.items()}
        if policy["allow_machine_global_credentials"]:
            if pointers["lingxing"]["configured"]:
                secret_mask_flags["LINGXING_GLOBAL_AVAILABLE"] = True
            if pointers["local_sp_files"]:
                secret_mask_flags["SP_GLOBAL_AVAILABLE"] = True
            if pointers["local_ads_files"]:
                secret_mask_flags["ADS_GLOBAL_AVAILABLE"] = True

        company_configs.append({
            "company_id": comp.id,
            "company_name": comp.short_name,
            "legal_name": comp.legal_name,
            "store_name": comp.store_name,
            "dir_name": comp.dir_name,
            "store_role": policy["store_role"],
            "manual_upload_enabled": True,
            "anti_association_lock": policy["anti_association_lock"],
            "official_amazon_api_enabled": policy["official_amazon_api_enabled"],
            "allow_machine_global_credentials": policy["allow_machine_global_credentials"],
            "erp": {
                **policy["erp"],
                "configured": erp_status["configured"],
                "source": erp_status["source"],
            },
            "secret_flags": secret_mask_flags,
        })

    return {
        "multi_store_warning": (
            "⚠ 防关联严重告警：同一台电脑同时启用多店 SP-API / Ads API 直连存在关联风险，请仅保留唯一本机主店！"
            if pointers["unlocked_count"] > 1
            else ""
        ),
        "erp_catalog": [{"provider": key, **val} for key, val in ERP_CATALOG.items()],
        "companies": company_configs,
    }


def update_datasource_settings(payload: dict[str, Any]) -> dict[str, Any]:
    """持久化更新公司防关联策略、三大数据源端口配置与脱敏写入 .datasource_secrets.env。"""
    company = get_company(str(payload["company_id"]))
    cfg_path = company.path / "config.yaml"
    cfg = load_yaml_file(cfg_path)

    anti_lock = bool(payload.get("anti_association_lock", True))
    store_role = "isolated_secondary" if anti_lock else str(payload.get("store_role") or "host_primary")
    official_enabled = False if anti_lock else bool(payload.get("official_amazon_api_enabled", False))
    allow_global = False if anti_lock else bool(payload.get("allow_machine_global_credentials", False))

    provider = str(payload.get("erp_provider") or "none").lower()
    lifecycle = str(payload.get("erp_lifecycle_status") or "active").lower()
    erp_enabled = bool(payload.get("erp_enabled", False)) and provider != "none" and lifecycle != "expired_manual"
    spec = ERP_CATALOG.get(provider, {})

    cfg["data_sources"] = {
        "store_role": store_role,
        "manual_upload_enabled": True,
        "anti_association_lock": anti_lock,
        "official_amazon_api_enabled": official_enabled,
        "allow_machine_global_credentials": allow_global,
        "erp": {
            "enabled": erp_enabled,
            "provider": provider,
            "protocol": str(payload.get("erp_protocol") or "openapi"),
            "lifecycle_status": lifecycle,
            "trial_expires_at": str(payload.get("erp_trial_expires_at") or "").strip(),
            "base_url": str(payload.get("erp_base_url") or spec.get("default_base_url") or "").strip(),
            "mcp_server": str(payload.get("erp_mcp_server") or spec.get("default_mcp_server") or "").strip(),
            "note": str(payload.get("erp_note") or "").strip(),
        },
    }
    save_yaml_file(cfg_path, cfg)

    secret_values = payload.get("secret_values") or {}
    if isinstance(secret_values, dict) and secret_values:
        _write_company_secrets(company, {str(k): str(v) for k, v in secret_values.items()})

    return {"company_id": company.id, "anti_association_lock": anti_lock, "erp_provider": provider}


def run_connector_action(company_id: str, connector: str, period: str, action: str) -> dict[str, Any]:
    """调度运行 API / ERP 连接器测试或季度数据拉取（含防关联锁强校验）。"""
    company = get_company(company_id)
    policy = _resolve_company_policy(company)

    if connector in {"sp_api", "ads_api"} and (policy["anti_association_lock"] or not policy["official_amazon_api_enabled"]):
        raise PermissionError(
            f"[防关联拦截] 「{company.short_name}」已开启多店铺防关联保护锁，禁止在本机调用亚马逊官方 {connector.upper()}！"
        )

    if connector in ERP_CATALOG:
        script_path = company.path / "工具脚本" / "fetch_erp_data.py"
        cmd = [sys.executable, str(script_path), "--provider", connector]
        if policy["erp"]["provider"] == connector:
            cmd.extend(["--protocol", policy["erp"]["protocol"]])
    else:
        script_name = "fetch_sp_api.py" if connector == "sp_api" else "fetch_ads_api.py"
        cmd = [sys.executable, str(company.path / "工具脚本" / script_name)]

    if action == "smoke":
        cmd.append("--smoke")
    else:
        cmd.extend(["--period", period])

    res = subprocess.run(cmd, cwd=str(company.path), capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180)
    output = (res.stdout or "") + ("\n" + res.stderr if res.stderr else "")
    if res.returncode != 0:
        raise RuntimeError(output.strip()[:500] or "连接器执行失败")
    return {"company_id": company_id, "connector": connector, "action": action, "period": period, "log": output.strip()}


# ---------------- 自定义合作代账公司表格模板识别与映射导出 ----------------

TEMPLATE_FIELD_RULES: list[tuple[str, str, tuple[str, ...]]] = [
    ("company_legal", "执照/公司名称", ("执照名称", "公司名称", "企业名称", "公司")),
    ("store_name", "店铺名称", ("店铺", "store", "账号")),
    ("period", "期间/季度", ("期间", "季度", "月份")),
    ("site_name", "站点/平台", ("平台", "站点", "商城", "site")),
    ("income", "营业收入", ("汇总收入", "营业收入", "总收入", "收入", "销售额")),
    ("purchase_cost", "采购/物流成本", ("采购", "进货", "物流", "成本合计")),
    ("ad_fee", "广告费", ("广告费", "广告")),
    ("platform_fee", "平台费/佣金", ("平台费", "佣金", "平台支出", "fba")),
    ("labor", "人工工资社保", ("人工", "工资", "薪酬", "社保")),
    ("reimbursement_fee", "公司报销费用", ("报销", "日常费用")),
    ("worldfirst_fee", "万里汇手续费", ("万里汇", "结汇手续费", "提现费")),
    ("creditcard_fee", "信用卡扣费", ("信用卡",)),
    ("vat", "VAT税费", ("vat", "增值税")),
    ("amazon_support_fee", "业务支持费用", ("业务支持",)),
    ("profit", "利润/净利润", ("净利润", "利润")),
]


def _match_header_field(header_text: str) -> tuple[str, str] | None:
    norm = header_text.strip().lower()
    if not norm:
        return None
    for key, label, tokens in TEMPLATE_FIELD_RULES:
        if any(tok in norm for tok in tokens):
            return key, label
    return None


def _inspect_xlsx_template(path: Path) -> dict[str, Any]:
    wb = load_workbook(path, data_only=False)
    ws = wb.active
    best_row = 1
    best_headers: list[tuple[int, str]] = []
    for r_idx in range(1, min(12, ws.max_row + 1)):
        row_vals = [
            (c_idx, str(ws.cell(row=r_idx, column=c_idx).value or "").strip())
            for c_idx in range(1, min(30, ws.max_column + 1))
        ]
        non_empty = [(c, txt) for c, txt in row_vals if txt]
        if len(non_empty) > len(best_headers):
            best_headers = non_empty
            best_row = r_idx

    mappings: list[dict[str, Any]] = []
    for c_idx, txt in best_headers:
        matched = _match_header_field(txt)
        mappings.append({
            "col_index": c_idx,
            "header": txt,
            "mapped_key": matched[0] if matched else "",
            "mapped_label": matched[1] if matched else "保留原列/人工补充",
        })
    return {
        "sheet_name": ws.title,
        "header_row": best_row,
        "column_count": len(best_headers),
        "mapped_count": sum(1 for m in mappings if m["mapped_key"]),
        "mappings": mappings,
    }


def _ensure_sample_template(template_dir: Path) -> Path:
    template_dir.mkdir(parents=True, exist_ok=True)
    sample_path = template_dir / "通用合作代账公司财务对接模板_可自定义改列名.xlsx"
    if sample_path.exists():
        return sample_path
    wb = Workbook()
    ws = wb.active
    ws.title = "网店季度汇总"
    ws["A1"] = "亚马逊店铺季度财务核算表（可替换为贵司代账公司任意表头）"
    ws["A1"].font = Font(name="Microsoft YaHei", size=12, bold=True, color="1E293B")
    headers = [
        "期间", "公司名称", "店铺名称", "站点", "营业收入(RMB)",
        "采购/物流发票合计", "广告费", "平台佣金与FBA费", "人工工资社保",
        "报销费用", "万里汇手续费", "VAT申报税额", "净利润",
    ]
    fill = PatternFill(start_color="EEF2FF", end_color="EEF2FF", fill_type="solid")
    for idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=idx, value=text)
        cell.font = Font(name="Microsoft YaHei", size=10, bold=True, color="312E81")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = 18
    wb.save(sample_path)
    return sample_path


def get_custom_templates_overview(company_id: str, period: str) -> dict[str, Any]:
    """扫描各公司 自定义代账模板/ 目录并展示表头识别映射。"""
    workspace_root = get_workspace_root()
    companies = resolve_companies(company_id)
    target_quarter = resolve_focus_quarter(period, companies)
    items: list[dict[str, Any]] = []
    for comp in companies:
        t_dir = comp.path / "国内数据" / "自定义代账模板"
        files = (
            sorted(p for p in t_dir.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx" and not p.name.startswith("~$"))
            if t_dir.exists()
            else []
        )
        parsed_templates: list[dict[str, Any]] = []
        for f in files:
            try:
                info = _inspect_xlsx_template(f)
                parsed_templates.append({
                    "file_name": f.name,
                    "file_path": str(f.resolve().relative_to(workspace_root)).replace("\\", "/"),
                    **info,
                })
            except Exception as exc:
                LOGGER.warning("解析自定义代账模板失败 %s: %s", f.name, exc)
        items.append({
            "company_id": comp.id,
            "company_name": comp.short_name,
            "legal_name": comp.legal_name,
            "period": target_quarter,
            "template_dir": str(t_dir.resolve().relative_to(workspace_root)).replace("\\", "/"),
            "templates": parsed_templates,
        })
    return {"items": items}


def export_by_custom_template(
    company_id: str,
    period: str,
    template_name: str = "",
    create_sample_if_empty: bool = False,
) -> dict[str, Any]:
    """读取季度核算源数据并按客户合作外包财务的自定义 Excel 模板样式填充输出。"""
    workspace_root = get_workspace_root()
    company = get_company(company_id)
    target_quarter = resolve_focus_quarter(period, [company])
    t_dir = company.path / "国内数据" / "自定义代账模板"
    t_dir.mkdir(parents=True, exist_ok=True)
    candidates = sorted(
        p for p in t_dir.iterdir()
        if p.is_file() and p.suffix.lower() == ".xlsx" and not p.name.startswith("~$")
    )
    if not candidates and create_sample_if_empty:
        candidates = [_ensure_sample_template(t_dir)]
    if not candidates:
        raise FileNotFoundError(
            f"目录 {t_dir.resolve().relative_to(workspace_root)} 下尚无 .xlsx 模板文件，请放入合作财务公司表格或点击「生成通用样表测试」。"
        )

    chosen = next((p for p in candidates if p.name == template_name), candidates[0])
    meta = _inspect_xlsx_template(chosen)
    header_row = int(meta["header_row"])
    mappings = meta["mappings"]

    src_path = find_quarter_accountant_source(company, target_quarter) or find_quarter_accountant_source(company, company.current_period)
    if not src_path:
        raise FileNotFoundError(f"{company.short_name} {target_quarter} 尚未结算，请先点击顶部「一键核算刷新」。")
    src = load_json_file(src_path)
    totals = src.get("total") or src.get("totals") or {}
    site_rows = src.get("rows") or []

    wb = load_workbook(chosen)
    ws = wb.active

    def _row_value(data_dict: dict[str, Any], key: str, default_site: str = "") -> Any:
        text_map: dict[str, Any] = {
            "company_legal": company.legal_name,
            "store_name": company.store_name,
            "period": target_quarter,
            "site_name": default_site,
        }
        if key in text_map:
            return text_map[key]
        val = data_dict.get(key)
        return round(float(val), 2) if val is not None else None

    write_cursor = header_row + 1
    for s_row in site_rows:
        for col_meta in mappings:
            mkey = col_meta["mapped_key"]
            if not mkey:
                continue
            val = _row_value(s_row, mkey, str(s_row.get("platform") or ""))
            if val is not None:
                ws.cell(row=write_cursor, column=int(col_meta["col_index"]), value=val)
        write_cursor += 1

    for col_meta in mappings:
        mkey = col_meta["mapped_key"]
        if not mkey:
            continue
        val = _row_value(totals, mkey, "公司季度合计")
        if val is not None:
            cell = ws.cell(row=write_cursor, column=int(col_meta["col_index"]), value=val)
            cell.font = Font(name="Microsoft YaHei", size=10, bold=True)

    out_dir = company.path / "生成报表" / target_quarter
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / f"{target_quarter}_自定义代账交付_{chosen.stem}.xlsx"
    wb.save(out_path)
    rel_out = str(out_path.resolve().relative_to(workspace_root)).replace("\\", "/")
    return {
        "company_id": company.id,
        "period": target_quarter,
        "template_used": chosen.name,
        "mapped_fields": [f"{m['header']}→{m['mapped_key']}" for m in mappings if m["mapped_key"]],
        "output_file": rel_out,
        "download_url": f"/reports/{company.id}/{target_quarter}/{out_path.name}",
    }


def get_handoff_status(company_id: str, period: str) -> dict[str, Any]:
    """展示各公司外包财务交付包就绪状态与核心文件清单。"""
    workspace_root = get_workspace_root()
    companies = resolve_companies(company_id)
    target_quarter = resolve_focus_quarter(period, companies)
    packages: list[dict[str, Any]] = []

    for company in companies:
        q_dir = company.path / "生成报表" / target_quarter
        label = f"{target_quarter[:4]}年Q{target_quarter[-1]}"
        zip_path = q_dir / f"{label}财务外包交付包.zip"
        onepager = q_dir / f"{label}一页通.html"
        xlsx_deliver = next(iter(sorted(q_dir.glob(f"{label}网店收入数据_终版*.xlsx"))), None) if q_dir.exists() else None
        status_src = load_json_file(q_dir / f"{label}季度结账状态总控.source.json")

        sub_items: list[dict[str, Any]] = []
        if company.handoff_mode == "shenzhen":
            special_dir = q_dir / "发代账-2026年9月资料包" if (q_dir / "发代账-2026年9月资料包").exists() else q_dir / f"{label}财务外包交付包"
            evidence_md = q_dir / "税务自查证据链说明.md"
            sub_items = [
                {"item": "《网店收入数据_终版含VAT.xlsx》", "ready": xlsx_deliver is not None, "path": str(xlsx_deliver.resolve().relative_to(workspace_root)).replace("\\", "/") if xlsx_deliver else ""},
                {"item": "对公流水归类交接表 & 银行电子回单", "ready": (company.path / "国内数据" / "外部财务").exists(), "path": str((company.path / "国内数据" / "外部财务").resolve().relative_to(workspace_root)).replace("\\", "/") if (company.path / "国内数据" / "外部财务").exists() else ""},
                {"item": "采购/物流/报销成本票与工资社保包", "ready": special_dir.exists(), "path": str(special_dir.resolve().relative_to(workspace_root)).replace("\\", "/") if special_dir.exists() else ""},
                {"item": "税务自查证据链说明", "ready": evidence_md.exists(), "path": str(evidence_md.resolve().relative_to(workspace_root)).replace("\\", "/") if evidence_md.exists() else ""},
            ]
        else:
            special_dir = q_dir / f"{label}会计入账资料包"
            sub_items = [
                {"item": "00-资料清单与入账说明 +《网店收入数据_终版.xlsx》", "ready": xlsx_deliver is not None, "path": str(xlsx_deliver.resolve().relative_to(workspace_root)).replace("\\", "/") if xlsx_deliver else ""},
                {"item": "01-成本票(对公数电票) & 02-个人垫付/借款确认单", "ready": special_dir.exists(), "path": str(special_dir.resolve().relative_to(workspace_root)).replace("\\", "/") if special_dir.exists() else ""},
                {"item": "03-广告形式发票 & 04-对公银行流水", "ready": special_dir.exists(), "path": str(special_dir.resolve().relative_to(workspace_root)).replace("\\", "/") if special_dir.exists() else ""},
                {"item": "05-站点交易明细/结算单 & 06-一页通汇总", "ready": onepager.exists(), "path": str(onepager.resolve().relative_to(workspace_root)).replace("\\", "/") if onepager.exists() else ""},
            ]

        packages.append({
            "company_id": company.id,
            "company_name": company.short_name,
            "legal_name": company.legal_name,
            "outsourcing_city": company.outsourcing_city,
            "handoff_mode": company.handoff_mode,
            "period": target_quarter,
            "overall_status": status_src.get("overall_label") or ("已生成" if xlsx_deliver else "待结算"),
            "zip_exists": zip_path.exists(),
            "zip_path": str(zip_path.resolve().relative_to(workspace_root)).replace("\\", "/") if zip_path.exists() else "",
            "onepager_url": f"/reports/{company.id}/{target_quarter}/{onepager.name}" if onepager.exists() else "",
            "report_dir": str(q_dir.resolve().relative_to(workspace_root)).replace("\\", "/"),
            "items": sub_items,
        })
    return {"packages": packages}


def build_handoff_zip(company_id: str) -> dict[str, Any]:
    """执行公司目录 generate_handoff_zip.py 刷新交付 ZIP 包。"""
    company = get_company(company_id)
    script = company.path / "工具脚本" / "generate_handoff_zip.py"
    res = subprocess.run([sys.executable, str(script)], cwd=str(company.path), capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120)
    if res.returncode != 0:
        raise RuntimeError(res.stderr or res.stdout or "打包失败")
    return {"company_id": company_id, "log": res.stdout.strip()}


# ---------------- 同步 + 异步全链核算引擎（带实时步骤进度与错误定位） ----------------

_JOBS_LOCK = threading.Lock()
_SETTLEMENT_JOBS: dict[str, dict[str, Any]] = {}


def _ensure_company_exchange_rates_ready(company: CompanyDescriptor) -> str | None:
    """在执行季度结账前自动检查当季汇率中间价：已有 Excel 未写配置则自动写回，无 Excel 则尝试从中国货币网在线补齐。"""
    cfg = load_yaml_file(company.path / "config.yaml")
    period_key = str(cfg.get("period") or company.current_period or "").strip().upper()
    if not re.fullmatch(r"20\d{2}Q[1-4]", period_key):
        return None

    rate_dir = company.path / "国内数据" / "汇率资料" / period_key
    excel_files = (
        [p for p in rate_dir.iterdir() if p.is_file() and p.suffix.lower() in {".xls", ".xlsx"} and not p.name.startswith("~$")]
        if rate_dir.exists()
        else []
    )
    monthly_cfg = (cfg.get("rates") or {}).get("monthly") or {}
    has_missing_monthly = not monthly_cfg or any(
        v is None
        for cur_map in monthly_cfg.values()
        if isinstance(cur_map, dict)
        for v in cur_map.values()
    )

    try:
        if excel_files and has_missing_monthly:
            sync_company_exchange_rates(company.id, period_key, apply=True)
            return f"[{company.short_name}] 已自动从汇率 Excel 提取并同步 {period_key} 月均中间价"
        if not excel_files:
            fetch_online_exchange_rates(company.id, period_key, apply=True)
            return f"[{company.short_name}] 检测到缺少 {period_key} 汇率表，已自动从中国货币网拉取官方中间价并留档"
    except Exception as exc:
        LOGGER.warning("自动补齐公司 %s (%s) 汇率跳过: %s", company.short_name, period_key, exc)
    return None


def run_settlement_pipeline(company_id: str) -> dict[str, Any]:
    """同步重算指定公司全链季度报表并刷新全公司总看板（向下兼容接口）。"""
    workspace_root = get_workspace_root()
    companies = resolve_companies(company_id)
    if any(not is_demo_company(c) for c in companies):
        assert_commercial_write_allowed(allow_demo_company=False)

    logs: list[str] = []
    for company in companies:
        rate_note = _ensure_company_exchange_rates_ready(company)
        if rate_note:
            logs.append(rate_note)
        res = subprocess.run(
            [sys.executable, str(company.path / "工具脚本" / "generate_all.py")],
            cwd=str(company.path),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=300,
        )
        if res.returncode != 0:
            raise RuntimeError(f"{company.short_name} 全链运行失败：{(res.stderr or res.stdout)[-400:]}")
        logs.append(f"[{company.short_name}] 季度全链报表与年度总览已刷新")

    dash_script = workspace_root / "公司财务看板.py"
    if dash_script.exists():
        dash_res = subprocess.run(
            [sys.executable, str(dash_script)],
            cwd=str(workspace_root),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=60,
        )
        if dash_res.returncode != 0:
            raise RuntimeError(f"全公司财务看板刷新失败：{dash_res.stderr or dash_res.stdout}")
        logs.append("[集团] 公司财务看板.html 已刷新")
    return {"logs": logs}


def _count_company_dry_run_steps(company: CompanyDescriptor) -> int:
    script = company.path / "工具脚本" / "generate_all.py"
    if not script.exists():
        return 1
    try:
        res = subprocess.run(
            [sys.executable, str(script), "--dry-run"],
            cwd=str(company.path),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=15,
        )
        count = sum(1 for ln in (res.stdout or "").splitlines() if ln.strip().startswith("[RUN]"))
        return max(1, count)
    except Exception:
        return 15


def _execute_async_settlement(job_id: str, companies: list[CompanyDescriptor], workspace_root: Path) -> None:
    try:
        step_counts = {c.id: _count_company_dry_run_steps(c) for c in companies}
        dash_script = workspace_root / "公司财务看板.py"
        total_steps = sum(step_counts.values()) + (1 if dash_script.exists() else 0)
        done_steps = 0

        with _JOBS_LOCK:
            _SETTLEMENT_JOBS[job_id]["total_steps"] = total_steps

        for company in companies:
            rate_note = _ensure_company_exchange_rates_ready(company)
            if rate_note:
                with _JOBS_LOCK:
                    _SETTLEMENT_JOBS[job_id]["logs"].append(rate_note)
            script = company.path / "工具脚本" / "generate_all.py"
            proc = subprocess.Popen(
                [sys.executable, str(script)],
                cwd=str(company.path),
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            assert proc.stdout is not None
            for raw_line in proc.stdout:
                line = raw_line.strip()
                if not line:
                    continue
                with _JOBS_LOCK:
                    job = _SETTLEMENT_JOBS[job_id]
                    job["logs"].append(f"[{company.short_name}] {line}")
                    if len(job["logs"]) > 160:
                        job["logs"] = job["logs"][-160:]
                    if line.startswith("[RUN]"):
                        done_steps = min(total_steps, done_steps + 1)
                        script_short = Path(line.split()[2]).name if len(line.split()) >= 3 else line[:48]
                        job["completed_steps"] = done_steps
                        job["percent"] = min(96, round(done_steps / max(total_steps, 1) * 100))
                        job["current_label"] = f"正在核算 {company.short_name}：{script_short}"

            ret = proc.wait(timeout=300)
            if ret != 0:
                with _JOBS_LOCK:
                    job = _SETTLEMENT_JOBS[job_id]
                    tail = "\n".join(job["logs"][-12:])
                    job["status"] = "failed"
                    job["error"] = f"{company.short_name} 核算脚本退出码 {ret}：\n{tail}"
                    job["finished_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                return

        if dash_script.exists():
            with _JOBS_LOCK:
                _SETTLEMENT_JOBS[job_id]["current_label"] = "正在汇总生成集团公司财务看板..."
            dash_res = subprocess.run(
                [sys.executable, str(dash_script)],
                cwd=str(workspace_root),
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=60,
            )
            if dash_res.returncode != 0:
                with _JOBS_LOCK:
                    job = _SETTLEMENT_JOBS[job_id]
                    job["status"] = "failed"
                    job["error"] = f"汇总总看板失败：{(dash_res.stderr or dash_res.stdout)[-400:]}"
                    job["finished_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                return

        with _JOBS_LOCK:
            job = _SETTLEMENT_JOBS[job_id]
            job["completed_steps"] = total_steps
            job["percent"] = 100
            job["status"] = "completed"
            job["current_label"] = "全链财务报表与年度看板核算完成！"
            job["finished_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    except Exception as exc:
        LOGGER.error("异步核算任务异常: %s", exc)
        with _JOBS_LOCK:
            job = _SETTLEMENT_JOBS[job_id]
            job["status"] = "failed"
            job["error"] = str(exc)
            job["finished_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def start_settlement_job(company_id: str) -> dict[str, Any]:
    """启动后台异步核算任务并返回 job_id，前端可实时轮询进度条与子脚本日志。"""
    workspace_root = get_workspace_root()
    companies = resolve_companies(company_id)
    if any(not is_demo_company(c) for c in companies):
        assert_commercial_write_allowed(allow_demo_company=False)

    job_id = uuid.uuid4().hex[:12]
    initial = {
        "job_id": job_id,
        "company_id": company_id,
        "status": "running",
        "percent": 2,
        "completed_steps": 0,
        "total_steps": max(1, len(companies) * 15),
        "current_label": "正在准备核算环境与校验单据...",
        "logs": [],
        "error": "",
        "started_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "finished_at": "",
    }
    with _JOBS_LOCK:
        _SETTLEMENT_JOBS[job_id] = initial

    worker = threading.Thread(
        target=_execute_async_settlement,
        args=(job_id, companies, workspace_root),
        daemon=True,
    )
    worker.start()
    return dict(initial)


def get_settlement_job_status(job_id: str) -> dict[str, Any]:
    """查询指定异步核算任务的实时执行进度与日志。"""
    with _JOBS_LOCK:
        job = _SETTLEMENT_JOBS.get(job_id)
        if not job:
            raise KeyError(f"未找到核算任务：{job_id}")
        return {**job, "logs": list(job["logs"][-40:])}


# ---------------- Web 可视化新建公司账套 & 开启新年度/新季度向导 ----------------

def create_company_workspace(payload: dict[str, Any]) -> dict[str, Any]:
    """在 Web 界面一键初始化新公司完整工作目录、同步母本工具脚本、写入 config.yaml 与投喂骨架。"""
    assert_commercial_write_allowed(allow_demo_company=False)
    workspace_root = get_workspace_root()

    short_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", str(payload["company_short"]).strip())
    if not short_name:
        raise ValueError("公司简称不能为空")
    legal_name = str(payload.get("company_legal") or short_name).strip()
    store_name = str(payload["store_name"]).strip()
    period = str(payload.get("period") or "2026Q4").strip().upper()
    if not re.fullmatch(r"20\d{2}Q[1-4]", period):
        raise ValueError("初始结算期间格式须为 2026Q4 或 2027Q1")

    site_codes = [str(c).strip().upper() for c in (payload.get("site_codes") or ["US"]) if str(c).strip()]
    if not site_codes:
        site_codes = ["US"]

    existing = list_companies()
    next_idx = (max(int(c.id) for c in existing) + 1) if existing else 1
    cid = f"{next_idx:02d}"
    company_dir = workspace_root / f"{cid}-店铺财务汇总-{short_name}"
    if company_dir.exists():
        raise ValueError(f"公司目录已存在：{company_dir.name}")

    master_dir = workspace_root / "AI技能包母本"
    script_dst = company_dir / "工具脚本"
    script_dst.mkdir(parents=True, exist_ok=True)
    if (master_dir / "工具脚本").exists():
        for src_file in sorted((master_dir / "工具脚本").iterdir()):
            if src_file.suffix in {".py", ".mjs"}:
                shutil.copy2(src_file, script_dst / src_file.name)
    for doc_name in ("AGENTS.md", "CLAUDE.md"):
        if (master_dir / doc_name).exists():
            shutil.copy2(master_dir / doc_name, company_dir / doc_name)
    tpl_src = master_dir / "模板" / "网店收入数据模板.xlsx"
    if tpl_src.exists():
        (company_dir / "测试数据").mkdir(parents=True, exist_ok=True)
        shutil.copy2(tpl_src, company_dir / "测试数据" / tpl_src.name)

    sites_cfg: list[dict[str, Any]] = []
    site_settings: dict[str, dict[str, str]] = {}
    currencies: set[str] = set()
    for code in site_codes:
        preset = next((p for p in AMAZON_SITE_CATALOG if p["code"] == code), None) or {
            "code": code,
            "name": f"{code}站",
            "currency": "USD",
            "symbol": "$",
            "folder": code,
            "decimal_format": "us",
            "ad_cost_source": "transaction",
        }
        sites_cfg.append({
            "code": code,
            "name": preset["name"],
            "currency": preset["currency"],
            "symbol": preset["symbol"],
            "folder": preset["folder"],
            "decimal_format": preset["decimal_format"],
            "enabled": True,
        })
        site_settings[code] = {
            "ad_cost_source": preset["ad_cost_source"],
            "decimal_format": preset["decimal_format"],
        }
        currencies.add(preset["currency"])
        for sub in ("交易明细表", "广告费账单", "结算单(汇总报告)", "库存分类账报告", "卖家费用税务发票", "月度仓储费报告"):
            (company_dir / "站点数据" / preset["folder"] / sub / period).mkdir(parents=True, exist_ok=True)

    for dom_sub in ("银行流水", "跨境收款平台", "万里汇", "信用卡账单", "汇率资料", "采购物流发票", "报销费用发票", "工资与社保", "报关出口单证"):
        (company_dir / "国内数据" / dom_sub / period).mkdir(parents=True, exist_ok=True)
    (company_dir / "国内数据" / "合同与往来档案").mkdir(parents=True, exist_ok=True)
    (company_dir / "站点数据" / "亚马逊官方推送" / period).mkdir(parents=True, exist_ok=True)
    (company_dir / "生成报表" / period).mkdir(parents=True, exist_ok=True)

    q_num = int(period[-1])
    months = [f"{period[:4]}-{(q_num - 1) * 3 + m:02d}" for m in (1, 2, 3)]
    anti_lock = bool(payload.get("anti_association_lock", True))

    cfg_data: dict[str, Any] = {
        "period": period,
        "period_label": f"{period[:4]}年Q{q_num}",
        "company": short_name,
        "company_short": short_name,
        "company_legal": legal_name,
        "store_name": store_name,
        "outsourcing_city": str(payload.get("outsourcing_city") or "外包财务代账").strip(),
        "bank_name": str(payload.get("bank_name") or "企业对公基本户").strip(),
        "handoff_mode": str(payload.get("handoff_mode") or "standard").strip(),
        "owner_name": str(payload.get("owner_name") or "法人/股东").strip(),
        "store_stage": str(payload.get("store_stage") or "正常运营期").strip(),
        "vat_enabled": any(c in {"UK", "DE", "FR", "IT", "ES", "NL", "BE", "PL", "SE"} for c in site_codes),
        "sites": sites_cfg,
        "site_settings": site_settings,
        "rates": {"monthly": {cur: {m: None for m in months} for cur in sorted(currencies)}},
        "deliverable": {
            "purchase_label": "汇总进货成本（按当季开票日期归集）",
            "extras": [
                {"key": "worldfirst_fee", "label": "万里汇手续费提现(元)"},
                {"key": "creditcard_fee", "label": "亚马逊信用卡扣费(非广告)(元)"},
                {"key": "vat", "label": "VAT申报(人民币)", "only_if_show_vat": True},
            ],
            "template_path": "测试数据/网店收入数据模板.xlsx",
        },
        "domestic_rules": {
            "payroll_note": "工资成本按应发/应承担口径确认，银行实付只用于核对未付部分。",
            "payroll_accrual": {"months": months, "employees": []},
            "categories": {
                "进货成本": [],
                "物流成本": ["物流", "货运", "供应链", "国际货运"],
                "工资": [],
                "人工及运营费用": ["记账", "管理", "社保"],
            },
            "special_remarks": [],
        },
        "manual_costs": {
            "worldfirst_fee_rmb": None,
            "creditcard_amazon_rmb": None,
            "purchase_logistics_invoices": {"invoices": []},
        },
        "data_sources": {
            "store_role": "isolated_secondary" if anti_lock else "host_primary",
            "manual_upload_enabled": True,
            "anti_association_lock": anti_lock,
            "official_amazon_api_enabled": not anti_lock,
            "allow_machine_global_credentials": False,
            "erp": {
                "enabled": False,
                "provider": "none",
                "protocol": "openapi",
                "lifecycle_status": "expired_manual",
                "trial_expires_at": "",
                "base_url": "",
                "mcp_server": "",
            },
        },
        "privacy": {"sensitive_tokens": {}},
    }
    save_yaml_file(company_dir / "config.yaml", cfg_data)
    LOGGER.info("已通过 Web 向导新建公司账套：%s (%s)", company_dir.name, period)
    return {
        "company_id": cid,
        "dir_name": company_dir.name,
        "short_name": short_name,
        "legal_name": legal_name,
        "store_name": store_name,
        "period": period,
    }


def open_company_period(payload: dict[str, Any]) -> dict[str, Any]:
    """为现有公司开启新的年度/季度（如 2026Q4 或 2027Q1）：自动建齐全部站点/国内文件夹并可选切换当前结算期。"""
    workspace_root = get_workspace_root()
    company_id = str(payload["company_id"])
    period = str(payload["period"]).strip().upper()
    if not re.fullmatch(r"20\d{2}Q[1-4]", period):
        raise ValueError("期间格式须为 20XXQ1~Q4（例如 2026Q4、2027Q1）")

    companies = resolve_companies(company_id)
    if any(not is_demo_company(c) for c in companies):
        assert_commercial_write_allowed(allow_demo_company=False)

    set_as_current = bool(payload.get("set_as_current", False))
    created_count = 0

    for comp in companies:
        sites = comp.sites or [{"code": "US", "name": "美国站", "folder": "美国"}]
        for site in sites:
            s_folder = _site_folder_name(site)
            for sub in ("交易明细表", "广告费账单", "结算单(汇总报告)", "库存分类账报告", "卖家费用税务发票", "月度仓储费报告"):
                d = comp.path / "站点数据" / s_folder / sub / period
                if not d.exists():
                    d.mkdir(parents=True, exist_ok=True)
                    created_count += 1
        for dom_sub in ("银行流水", "跨境收款平台", "万里汇", "信用卡账单", "汇率资料", "采购物流发票", "报销费用发票", "工资与社保", "报关出口单证"):
            d = comp.path / "国内数据" / dom_sub / period
            if not d.exists():
                d.mkdir(parents=True, exist_ok=True)
                created_count += 1
        for extra_d in (comp.path / "站点数据" / "亚马逊官方推送" / period, comp.path / "生成报表" / period):
            if not extra_d.exists():
                extra_d.mkdir(parents=True, exist_ok=True)
                created_count += 1

        if set_as_current:
            cfg_path = comp.path / "config.yaml"
            cfg = load_yaml_file(cfg_path)
            cfg["period"] = period
            cfg["period_label"] = f"{period[:4]}年Q{period[-1]}"
            save_yaml_file(cfg_path, cfg)

    return {
        "period": period,
        "companies": [c.short_name for c in companies],
        "created_dirs_count": created_count,
        "set_as_current": set_as_current,
        "workspace": str(workspace_root),
    }


def get_backups_and_export(company_id: str = "ALL", create_zip: bool = False) -> dict[str, Any]:
    """查询 config.yaml 自动备份快照列表，并支持一键生成全工作区配置冷备 ZIP。"""
    workspace_root = get_workspace_root()
    backups = list_config_backups(company_id)
    zip_rel = ""
    if create_zip:
        zp = export_config_snapshot_zip()
        zip_rel = str(zp.resolve().relative_to(workspace_root)).replace("\\", "/")
    return {"backups": backups, "exported_zip": zip_rel}


def open_workspace_path(raw_path: str, select: bool = False) -> dict[str, str]:
    """安全调用 Windows Explorer / macOS Finder / Linux 文件管理器打开目录或定位文件。"""
    workspace_root = get_workspace_root()
    target = resolve_safe_workspace_path(raw_path)
    if not target.exists():
        target.mkdir(parents=True, exist_ok=True)
    if os.name == "win32":
        if select and target.is_file():
            subprocess.Popen(["explorer.exe", f"/select,{target}"])
        else:
            os.startfile(str(target))  # noqa: S606
    elif sys.platform == "darwin":
        if select and target.is_file():
            subprocess.Popen(["open", "-R", str(target)])
        else:
            subprocess.Popen(["open", str(target)])
    else:
        open_target = target.parent if (select and target.is_file()) else target
        if shutil.which("xdg-open"):
            subprocess.Popen(["xdg-open", str(open_target)])
    return {"opened": str(target.resolve().relative_to(workspace_root)).replace("\\", "/")}


def get_amazon_site_catalog(company_id: str) -> dict[str, Any]:
    """返回全球 20 个亚马逊预设站点字典及各公司当前已启用/自建的站点配置。"""
    workspace_root = get_workspace_root()
    companies = resolve_companies(company_id)
    configured: list[dict[str, Any]] = []
    for company in companies:
        cfg = load_yaml_file(company.path / "config.yaml")
        site_settings = cfg.get("site_settings") or {}
        sites_out: list[dict[str, Any]] = []
        for s in cfg.get("sites") or []:
            code = str(s.get("code") or "").strip().upper()
            folder = _site_folder_name(s)
            base_dir = company.path / "站点数据" / folder
            override = site_settings.get(code) or {}
            sites_out.append({
                "code": code,
                "name": str(s.get("name") or code),
                "currency": str(s.get("currency") or "USD"),
                "symbol": str(s.get("symbol") or "$"),
                "folder": folder,
                "decimal_format": str(s.get("decimal_format") or override.get("decimal_format") or "us"),
                "ad_cost_source": str(override.get("ad_cost_source") or s.get("ad_cost_source") or "transaction"),
                "enabled": bool(s.get("enabled", True)),
                "folder_exists": base_dir.exists(),
                "folder_rel_path": str(base_dir.resolve().relative_to(workspace_root)).replace("\\", "/"),
            })
        configured.append({
            "company_id": company.id,
            "company_name": company.short_name,
            "current_period": company.current_period,
            "sites": sites_out,
        })
    return {
        "presets": AMAZON_SITE_CATALOG,
        "configured_companies": configured,
    }


def upsert_company_amazon_site(payload: dict[str, Any]) -> dict[str, Any]:
    """为指定公司新增预设或自建国家站点，写回 config.yaml 并按需初始化站点子目录。"""
    workspace_root = get_workspace_root()
    company = get_company(str(payload["company_id"]))
    code = str(payload["code"]).strip().upper()
    name = str(payload["name"]).strip()
    currency = str(payload["currency"]).strip().upper()
    preset = next((p for p in AMAZON_SITE_CATALOG if p["code"] == code), None)

    raw_folder = str(payload.get("folder") or (preset["folder"] if preset else name.removesuffix("站")) or code).strip()
    safe_folder = Path(raw_folder).name
    if not safe_folder or safe_folder in {".", ".."} or any(sep in raw_folder for sep in ("/", "\\", "..")):
        raise ValueError("站点目录名不合法，不允许包含路径分隔符")

    symbol = str(payload.get("symbol") or (preset["symbol"] if preset else currency) or currency).strip()
    decimal_format = str(payload.get("decimal_format") or "us")
    ad_cost_source = str(payload.get("ad_cost_source") or "transaction")
    enabled = bool(payload.get("enabled", True))

    cfg_path = company.path / "config.yaml"
    cfg = load_yaml_file(cfg_path)
    sites = list(cfg.get("sites") or [])
    new_entry = {
        "code": code,
        "name": name,
        "currency": currency,
        "symbol": symbol,
        "folder": safe_folder,
        "decimal_format": decimal_format,
        "enabled": enabled,
    }
    replaced = False
    for idx, existing in enumerate(sites):
        if str(existing.get("code") or "").strip().upper() == code:
            merged = dict(existing)
            merged.update(new_entry)
            sites[idx] = merged
            replaced = True
            break
    if not replaced:
        sites.append(new_entry)
    cfg["sites"] = sites

    site_settings = dict(cfg.get("site_settings") or {})
    cur_setting = dict(site_settings.get(code) or {})
    cur_setting["ad_cost_source"] = ad_cost_source
    cur_setting["decimal_format"] = decimal_format
    site_settings[code] = cur_setting
    cfg["site_settings"] = site_settings
    save_yaml_file(cfg_path, cfg)

    created_dirs: list[str] = []
    period_key = str(cfg.get("period") or company.current_period or "2026Q3")
    if bool(payload.get("create_folders", True)):
        for sub in ("交易明细表", "广告费账单", "结算单(汇总报告)", "库存分类账报告", "卖家费用税务发票", "月度仓储费报告"):
            target = company.path / "站点数据" / safe_folder / sub / period_key
            if not target.exists():
                target.mkdir(parents=True, exist_ok=True)
                created_dirs.append(str(target.resolve().relative_to(workspace_root)).replace("\\", "/"))

    LOGGER.info("公司 %s 已配置站点 %s (%s / %s)", company.id, code, name, currency)
    return {
        "company_id": company.id,
        "site": new_entry,
        "created_dirs": created_dirs,
    }
