# -*- coding: utf-8 -*-
"""工作区仓储层：安全路径守卫、动态公司/跨年发现、配置快照备份读写与报表 JSON 加载。"""

from __future__ import annotations

from datetime import datetime
import json
import logging
import os
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

import yaml

from app.config import (
    COMPANY_METADATA,
    DEFAULT_YEAR,
    WORKSPACE_ROOT,
    is_quarter_period,
    is_year_period,
    quarters_for_year,
)
from app.model.entities import CompanyDescriptor

LOGGER = logging.getLogger("finance_server.repository.workspace")

COMPANY_DIR_PATTERN = re.compile(r"^(\d{2})-店铺财务汇总-(.+?)(?:-(20\d{2}))?$")
QUARTER_DIR_PATTERN = re.compile(r"^(20\d{2})Q([1-4])$")
MAX_CONFIG_BACKUPS = 20


def get_workspace_root() -> Path:
    """获取当前工作区根路径（支持测试环境通过环境变量覆盖）。"""
    env_override = os.getenv("FINANCE_WORKSPACE_ROOT")
    if env_override:
        return Path(env_override).resolve()
    return WORKSPACE_ROOT.resolve()


def resolve_safe_workspace_path(raw_path: str) -> Path:
    """校验并返回工作区白名单内的规范路径，严防路径穿越。"""
    root_resolved = get_workspace_root()
    candidate = Path(raw_path)
    if not candidate.is_absolute():
        candidate = root_resolved / candidate
    resolved = candidate.resolve()
    if not resolved.is_relative_to(root_resolved):
        raise PermissionError(f"禁止访问工作区外路径：{raw_path}")
    return resolved


def load_yaml_file(path: Path) -> dict[str, Any]:
    """安全读取 YAML 文件。"""
    if not path.exists():
        return {}
    try:
        return yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except (OSError, yaml.YAMLError) as exc:
        LOGGER.warning("读取 YAML 失败 %s: %s", path.name, exc)
        return {}


def _create_yaml_backup(path: Path) -> Path | None:
    """在改写 YAML 前自动创建带时间戳的本地快照备份，并保留最近 N 份。"""
    if not path.exists():
        return None
    try:
        backup_dir = path.parent / ".config_backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup_file = backup_dir / f"{path.stem}_{stamp}{path.suffix}.bak"
        shutil.copy2(path, backup_file)
        existing = sorted(backup_dir.glob(f"{path.stem}_*{path.suffix}.bak"))
        if len(existing) > MAX_CONFIG_BACKUPS:
            for stale in existing[:-MAX_CONFIG_BACKUPS]:
                stale.unlink(missing_ok=True)
        return backup_file
    except OSError as exc:
        LOGGER.warning("创建配置快照备份失败 %s: %s", path.name, exc)
        return None


def save_yaml_file(path: Path, data: dict[str, Any]) -> None:
    """安全写回 YAML 文件（写前自动生成快照备份防误操作）。"""
    _create_yaml_backup(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")


def list_config_backups(company_filter: str = "ALL") -> list[dict[str, Any]]:
    """列出各公司最近保留的 config.yaml 快照备份记录。"""
    root_resolved = get_workspace_root()
    companies = resolve_companies(company_filter)
    records: list[dict[str, Any]] = []
    for comp in companies:
        b_dir = comp.path / ".config_backups"
        if not b_dir.exists():
            continue
        for bf in sorted(b_dir.glob("*.bak"), reverse=True)[:10]:
            stat = bf.stat()
            records.append({
                "company_id": comp.id,
                "company_name": comp.short_name,
                "file_name": bf.name,
                "rel_path": str(bf.resolve().relative_to(root_resolved)).replace("\\", "/"),
                "size_bytes": stat.st_size,
                "created_at": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
            })
    return records


def export_config_snapshot_zip(output_dir: Path | None = None) -> Path:
    """将当前工作区所有公司的 config.yaml、人工覆写台账及 SKU 台账打包为安全配置备份 ZIP。"""
    root_resolved = get_workspace_root()
    target_dir = output_dir or (root_resolved / "finance-server" / "logs" / "backups")
    target_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    zip_path = target_dir / f"starsky_finance_config_backup_{stamp}.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for comp in list_companies():
            for rel_candidate in (
                Path("config.yaml"),
                Path("国内数据/发票人工补录覆写.json"),
                Path("国内数据/SKU成本与库存台账.json"),
                Path("国内数据/采购报关批次合规台账.json"),
            ):
                src = comp.path / rel_candidate
                if src.is_file():
                    zf.write(src, arcname=f"{comp.dir_name}/{rel_candidate.as_posix()}")
    return zip_path


def load_json_file(path: Path) -> dict[str, Any]:
    """安全读取 JSON 文件。"""
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        LOGGER.warning("读取 JSON 失败 %s: %s", path.name, exc)
        return {}


def save_json_file(path: Path, data: Any) -> None:
    """安全写入 JSON 文件。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _build_descriptor(cid: str, c_dir: Path, meta: dict[str, Any] | None) -> CompanyDescriptor:
    """完全从目录名与公司 config.yaml 构建统一公司主体描述对象（零私有硬编码）。"""
    cfg = load_yaml_file(c_dir / "config.yaml")
    fallback = meta or {}
    dir_match = COMPANY_DIR_PATTERN.match(c_dir.name)
    dir_short_fallback = dir_match.group(2).strip() if dir_match else c_dir.name

    short_name = str(
        cfg.get("company_short")
        or fallback.get("short_name")
        or cfg.get("company")
        or dir_short_fallback
    ).strip()
    legal_name = str(
        cfg.get("company_legal")
        or fallback.get("legal_name")
        or cfg.get("company")
        or short_name
    ).strip()

    return CompanyDescriptor(
        id=cid,
        dir_name=c_dir.name,
        path=c_dir,
        short_name=short_name,
        legal_name=legal_name,
        store_name=str(cfg.get("store_name") or fallback.get("store_name") or f"Store-{cid}"),
        outsourcing_city=str(cfg.get("outsourcing_city") or fallback.get("outsourcing_city") or "外包财务代账"),
        bank_name=str(cfg.get("bank_name") or fallback.get("bank_name") or "企业对公基本户"),
        handoff_mode=str(cfg.get("handoff_mode") or fallback.get("handoff_mode") or "standard"),
        current_period=str(cfg.get("period") or f"{DEFAULT_YEAR}Q3"),
        owner_name=str(cfg.get("owner_name") or "法人/股东"),
        sites=[s for s in (cfg.get("sites") or []) if s.get("enabled", True)],
    )


def list_companies() -> list[CompanyDescriptor]:
    """扫描工作区自动发现所有合规公司账套目录（如 01-店铺财务汇总-xxx）。"""
    root_resolved = get_workspace_root()
    items_by_id: dict[str, CompanyDescriptor] = {}

    for cid in sorted(COMPANY_METADATA):
        meta = COMPANY_METADATA[cid]
        c_dir = root_resolved / meta["dir_name"]
        if c_dir.exists():
            items_by_id[cid] = _build_descriptor(cid, c_dir, meta)

    if root_resolved.exists():
        for entry in sorted(root_resolved.iterdir(), key=lambda p: p.name):
            if not entry.is_dir():
                continue
            matched = COMPANY_DIR_PATTERN.match(entry.name)
            if not matched or not (entry / "config.yaml").is_file():
                continue
            cid = matched.group(1)
            if cid not in items_by_id:
                items_by_id[cid] = _build_descriptor(cid, entry, COMPANY_METADATA.get(cid))

    return [items_by_id[cid] for cid in sorted(items_by_id)]


def get_company(company_id: str) -> CompanyDescriptor:
    """按编号取得单个公司主体，未找到抛出 KeyError。"""
    for item in list_companies():
        if item.id == company_id:
            return item
    raise KeyError(f"未找到公司编号：{company_id}")


def resolve_companies(company_filter: str) -> list[CompanyDescriptor]:
    """解析 ALL 或两位数字公司编号过滤条件。"""
    if company_filter == "ALL":
        return list_companies()
    return [get_company(company_filter)]


def discover_available_years(companies: list[CompanyDescriptor] | None = None) -> list[int]:
    """动态扫描各公司报表、单据与配置文件中存在的所有业务年份（支持 2026、2027 等任意跨年扩展）。"""
    targets = companies if companies is not None else list_companies()
    years: set[int] = set()

    for comp in targets:
        m_cur = QUARTER_DIR_PATTERN.match(comp.current_period or "")
        if m_cur:
            years.add(int(m_cur.group(1)))

        m_dir = COMPANY_DIR_PATTERN.match(comp.dir_name)
        if m_dir and m_dir.group(3):
            years.add(int(m_dir.group(3)))

        report_dir = comp.path / "生成报表"
        if report_dir.exists():
            for child in report_dir.iterdir():
                if child.is_dir():
                    mq = QUARTER_DIR_PATTERN.match(child.name)
                    if mq:
                        years.add(int(mq.group(1)))

        domestic_dir = comp.path / "国内数据"
        if domestic_dir.exists():
            for cat in domestic_dir.iterdir():
                if not cat.is_dir():
                    continue
                for sub in cat.iterdir():
                    if sub.is_dir():
                        mq = QUARTER_DIR_PATTERN.match(sub.name)
                        if mq:
                            years.add(int(mq.group(1)))

        site_root = comp.path / "站点数据"
        if site_root.exists():
            for s_dir in site_root.iterdir():
                if not s_dir.is_dir():
                    continue
                for sub in s_dir.iterdir():
                    if not sub.is_dir():
                        continue
                    mq_direct = QUARTER_DIR_PATTERN.match(sub.name)
                    if mq_direct:
                        years.add(int(mq_direct.group(1)))
                    for q_dir in sub.iterdir():
                        if q_dir.is_dir():
                            mq = QUARTER_DIR_PATTERN.match(q_dir.name)
                            if mq:
                                years.add(int(mq.group(1)))

    if not years:
        years.add(DEFAULT_YEAR)
    return sorted(years)


def discover_available_periods(companies: list[CompanyDescriptor] | None = None) -> list[str]:
    """构建前端期间筛选器选项列表（单年展示 年+Q1..Q4，多年额外提供 ALL 跨年合并）。"""
    years = discover_available_years(companies)
    options: list[str] = []
    if len(years) > 1:
        options.append("ALL")
    for y in years:
        options.append(str(y))
        options.extend(quarters_for_year(y))
    return options


def resolve_target_quarters(period: str, companies: list[CompanyDescriptor] | None = None) -> tuple[str, ...]:
    """将 ALL / 2026 / 2027 / 2026Q3 等任意期间参数展开为有序季度元组。"""
    clean = (period or str(DEFAULT_YEAR)).strip()
    if is_quarter_period(clean):
        return (clean,)
    if is_year_period(clean):
        return quarters_for_year(int(clean))
    if clean == "ALL":
        years = discover_available_years(companies)
        all_qs: list[str] = []
        for y in years:
            all_qs.extend(quarters_for_year(y))
        return tuple(all_qs)
    return quarters_for_year(DEFAULT_YEAR)


def resolve_focus_quarter(period: str, companies: list[CompanyDescriptor] | None = None) -> str:
    """当单季视图（如投喂夹/交付包/报税直抄）收到年度或 ALL 参数时，智能定位当前焦点季度。"""
    clean = (period or "").strip()
    if is_quarter_period(clean):
        return clean

    targets = companies if companies is not None else list_companies()
    target_year = clean if is_year_period(clean) else ""

    for comp in targets:
        if is_quarter_period(comp.current_period):
            if not target_year or comp.current_period.startswith(target_year):
                return comp.current_period

    if target_year:
        for q in reversed(quarters_for_year(int(target_year))):
            for comp in targets:
                if find_quarter_accountant_source(comp, q) is not None:
                    return q
        return f"{target_year}Q1"

    years = discover_available_years(targets)
    return f"{years[-1]}Q3"


def is_demo_company(company: CompanyDescriptor) -> bool:
    """判断某个公司主体是否为内置免费体验演示账套。"""
    joined = f"{company.dir_name} {company.short_name} {company.legal_name} {company.store_name}"
    return any(tok in joined for tok in ("示例演示", "示例贸易", "DemoStore", "SampleStore"))


def find_quarter_accountant_source(company: CompanyDescriptor, period: str) -> Path | None:
    """按公司 vat_enabled 口径定位对应季度的终版网店收入数据源 JSON。"""
    cfg = load_yaml_file(company.path / "config.yaml")
    vat_enabled = cfg.get("vat_enabled")
    q_dir = company.path / "生成报表" / period
    if not q_dir.exists():
        return None
    label = f"{period[:4]}年Q{period[-1]}"
    patterns = (
        [f"{label}网店收入数据_终版.source.json", f"{label}网店收入数据_终版含VAT.source.json"]
        if vat_enabled is False
        else [f"{label}网店收入数据_终版含VAT.source.json", f"{label}网店收入数据_终版.source.json"]
    )
    for pattern in patterns:
        matches = sorted(q_dir.glob(pattern))
        if matches:
            return matches[0]
    return None
