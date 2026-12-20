# -*- coding: utf-8 -*-
"""双版本模式控制、离线授权信息整合、GitHub Release 检测更新与自主报税提醒中心（Service 层 · 零私有硬编码）。"""

from __future__ import annotations

import hashlib
import io
import json
import logging
import os
from pathlib import Path
import platform
import re
import stat
import subprocess
import sys
import urllib.error
import urllib.request
import zipfile
from datetime import date
from typing import Any

from app.config import APP_VERSION, SERVER_ROOT
from app.repository.workspace_repo import (
    find_quarter_accountant_source,
    get_workspace_root,
    load_json_file,
    load_yaml_file,
    resolve_companies,
    resolve_focus_quarter,
)

LOGGER = logging.getLogger("finance_server.service.tax_system")

SETTINGS_PATH = SERVER_ROOT / "logs" / "system_settings.json"
TAX_RECORDS_PATH = SERVER_ROOT / "logs" / "tax_filing_records.json"
CUSTOM_PORTALS_PATH = SERVER_ROOT / "logs" / "tax_portals_custom.json"
VALID_EDITIONS = {"internal_full", "commercial_public"}
DEFAULT_UPDATE_REPO = "wenjiany312-hub/starsky-amazon-finance-releases"

BUILTIN_TAX_PORTALS: list[dict[str, str]] = [
    {
        "id": "sz_etax",
        "title": "国家税务总局深圳市电子税务局",
        "region": "深圳企业适用",
        "url": "https://etax.shenzhen.chinatax.gov.cn:8443/",
        "desc": "增值税及附加季报、企业所得税季度预缴、资产负债表/利润表、社保费缴纳、数电票勾选与残保金申报",
    },
    {
        "id": "gd_etax",
        "title": "国家税务总局广东省电子税务局",
        "region": "广东省内（非深圳）适用",
        "url": "https://guangdong.chinatax.gov.cn/",
        "desc": "广东省内非深圳地区企业的增值税、企业所得税、印花税及财务报表网上报送",
    },
    {
        "id": "nat_etax",
        "title": "自然人电子税务局（扣缴端/Web）",
        "region": "全国统一（每月1-15日）",
        "url": "https://etax.chinatax.gov.cn/",
        "desc": "员工与法人工资薪金个人所得税每月扣缴申报（养店期 0 工资也需每月点击一次零申报）",
    },
    {
        "id": "sz_social",
        "title": "深圳社保单位网上服务系统",
        "region": "深圳社保",
        "url": "https://sipub.sz.gov.cn/hsoms/",
        "desc": "新入职参保登记、离职停保减员、缴费基数调整与单位参保明细清单打印",
    },
    {
        "id": "gsxt",
        "title": "国家企业信用信息公示系统",
        "region": "全国工商年报",
        "url": "https://www.gsxt.gov.cn/",
        "desc": "每年 1 月 1 日至 6 月 30 日填报上一年度市场监管工商年报（漏报将进经营异常名录）",
    },
]

OUTSOURCING_SOP_JOBS: list[dict[str, str]] = [
    {
        "cycle": "每月 1–15 日",
        "title": "1. 个人所得税扣缴申报（含零申报）",
        "portal": "自然人电子税务局",
        "effort": "约 5 分钟 / 家",
        "detail": "登录自然人电子税务局扣缴端确认上月工资表并提交申报。⚠ 关键：即使某公司处于养店期 0 工资、0 员工，也必须每月按期提交一次零申报，切勿误以为跟增值税一样按季管。",
    },
    {
        "cycle": "每月 15–25 日",
        "title": "2. 社保与医保扣款确认",
        "portal": "电子税务局 / 社保网办系统",
        "effort": "约 3 分钟 / 家（有人员增减约 10 分钟）",
        "detail": "如无人员入离职，无需每月操作增减员；只需核对公户余额足够，在税务局社保费模块确认银行自动批扣或手动扣缴成功即可。",
    },
    {
        "cycle": "每季 1/4/7/10 月 1–15 日",
        "title": "3. 先报财务报表（资产负债表+利润表）",
        "portal": "省市电子税务局",
        "effort": "约 10 分钟 / 家",
        "detail": "⚠ 顺序红线：必须先提交当季《资产负债表》与《利润表》，系统才允许提交增值税与企税报表！利润表与简易资产负债表可直接对照本系统「CFO 驾驶舱 / 自主报税直抄台账」。",
    },
    {
        "cycle": "每季 1/4/7/10 月 1–15 日",
        "title": "4. 小规模增值税及附加税/印花税季报",
        "portal": "省市电子税务局",
        "effort": "约 8 分钟 / 家",
        "detail": "核对当季未开票销售总额（亚马逊 Gross Sales 减退款）及附加税/购销合同印花税。小规模月≤10万/季≤30万免增值税，综试区合规零售出口可核对无票免税政策及四件套留证。",
    },
    {
        "cycle": "每季 1/4/7/10 月 1–15 日",
        "title": "5. 企业所得税季度预缴（A 类）",
        "portal": "省市电子税务局",
        "effort": "约 5 分钟 / 家",
        "detail": "填入营业收入、营业成本与利润总额。本年累计亏损则预缴税额为 0 元，如实填报可依法结转以后年度弥补亏损；小微企业优惠利润栏按系统提示自动核算。",
    },
    {
        "cycle": "每年 1–6 月",
        "title": "6. 企税年度汇算清缴（5/31前）+ 工商年报与残保金（6/30前）",
        "portal": "电子税务局 + 企业信用公示系统",
        "effort": "一年一次（约 30 分钟 / 家）",
        "detail": "5月31日前完成上年度企税汇算清缴；6月30日前提交工商年报与残保金年报（30人以下小微虽免缴，但必须点提交申报！）。",
    },
]

SELF_FILING_PITFALLS: list[dict[str, str]] = [
    {
        "id": "gross_vs_net",
        "level": "致命红线",
        "title": "误拿「万里汇净回款」当收入申报（2025–2026 涉税新规预警）",
        "risk": "平台企业涉税信息报送落地后，亚马逊按季向税局报送 Gross Sales（扣除退款后的总销售额，未扣佣金/FBA/广告）。若按净回款申报，税局系统比对差额巨大，极易收到《税收风险提示函》。",
        "fix": "使用本系统「亚马逊交付表营业收入（Gross−Refund）」作为申报收入基准，佣金/广告/采购进成本费用。",
    },
    {
        "id": "export_evidence",
        "level": "跨境合规",
        "title": "跨境电商无票出口缺少「四件套」证据链",
        "risk": "无报关单又无法说明境外销售实质时，税局系统可能误按内销征税。",
        "fix": "综试区享受无票免税或备查时，用本系统按季归档四件套：① 亚马逊交易明细 CSV、② FBA 海外仓库存与物流派送轨迹、③ 跨境平台合规结汇水单、④ 9810/报关单证。",
    },
    {
        "id": "long_zero",
        "level": "高风险",
        "title": "公户有流水却长期连续「全零申报」",
        "risk": "连续 3–6 个月全零申报但对公账户频繁收结汇或付货款，会触发金税四期异常企业风险模型，导致锁盘或实地核查。",
        "fix": "季度收入≤30万本就免增值税、亏损期企税也为 0——应当按本系统实际收入与成本如实填报「免税/微利/亏损」，既不交冤枉税又能合规留存亏损抵扣额度。",
    },
    {
        "id": "monthly_iit",
        "level": "高频漏报",
        "title": "误以为所有税都是按季报，漏掉「月度个税申报」",
        "risk": "增值税是按季报，但自然人个税扣缴必须每月 15 日前报一次（即便没人领工资也要零申报），逾期一次即留税务不良记录。",
        "fix": "开启本系统每月初节点提醒，每月 1–15 日花 5 分钟在自然人电子税务局点一遍。",
    },
    {
        "id": "report_order",
        "level": "操作卡点",
        "title": "季报未先交《财务报表》，直接点增值税提交报错",
        "risk": "电子税务局校验逻辑要求季报必须先提交资产负债表、利润表，再提交增值税和企税。",
        "fix": "严格按「1.财务报表 → 2.增值税及附加 → 3.企业所得税」三步顺序依次点击。",
    },
    {
        "id": "canbaojin_stamp",
        "level": "地区必踩",
        "title": "漏报「残保金」与「印花税」",
        "risk": "许多老板以为 1 人小微公司免征就不管了，结果年终发现残保金未点击申报产生滞纳提醒，或购销合同印花税未点季报。",
        "fix": "小微免征也必须按期进去点击「零申报/免征确认」提交一次。",
    },
    {
        "id": "private_transfer",
        "level": "资金稽查",
        "title": "公户随意转法人私卡无备注与凭证",
        "risk": "无《费用报销单》或《股东借款归还单》直接公转私，年终可能被认定为股东分红并追缴 20% 股息分红个税。",
        "fix": "公户转私务必通过本系统「报销板块/合同往来板块」匹配真实报销单或借款协议并写明转账附言。",
    },
    {
        "id": "fake_invoice",
        "level": "法律红线",
        "title": "切忌因采购缺票去「买发票」凑成本",
        "risk": "金税四期比对发票流、资金流、货物流三流一致，买票属于虚开违法行为。",
        "fix": "缺票采购走合规 1688 补票、1039 或综试区政策，切勿碰虚开发票。",
    },
]


def load_system_settings() -> dict[str, Any]:
    """读取系统持久化设置 JSON。"""
    if not SETTINGS_PATH.exists():
        return {}
    try:
        return json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        LOGGER.warning("读取系统设置文件失败: %s", exc)
        return {}


def save_system_settings(data: dict[str, Any]) -> None:
    """保存系统持久化设置 JSON。"""
    SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
    SETTINGS_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def get_edition_mode() -> str:
    """获取当前运行版本模式：internal_full（自用完整版）或 commercial_public（对外发售版）。"""
    env_val = os.getenv("FINANCE_EDITION", "").strip()
    if env_val in VALID_EDITIONS:
        return env_val
    saved = str(load_system_settings().get("edition_mode") or "internal_full").strip()
    return saved if saved in VALID_EDITIONS else "internal_full"


def set_edition_mode(mode: str) -> dict[str, Any]:
    """切换版本预览模式（用于区分自用完整版与对外发售精简版）。"""
    if mode not in VALID_EDITIONS:
        raise ValueError(f"不支持的版本模式: {mode}")
    settings = load_system_settings()
    settings["edition_mode"] = mode
    save_system_settings(settings)
    return {
        "edition_mode": mode,
        "edition_label": "自用全功能旗舰版（含自主报税研究模块）" if mode == "internal_full" else "对外 ¥299 商业发售版（专注亚马逊 · 含演示账套）",
    }


def _read_hardware_guid() -> str:
    """跨平台提取稳定硬件指纹：兼容 Windows MachineGuid、macOS IOPlatformUUID 与 Linux machine-id。"""
    if os.name == "nt":
        try:
            import winreg  # noqa: PLC0415

            access = winreg.KEY_READ | getattr(winreg, "KEY_WOW64_64KEY", 0)
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography", 0, access) as key:
                val, _ = winreg.QueryValueEx(key, "MachineGuid")
                if val:
                    return str(val).strip()
        except OSError as exc:
            LOGGER.info("读取注册表 MachineGuid 回退: %s", exc)
    elif os.uname().sysname == "Darwin" if hasattr(os, "uname") else platform.system() == "Darwin":
        try:
            import re  # noqa: PLC0415
            import subprocess  # noqa: PLC0415

            out = subprocess.check_output(
                ["ioreg", "-rd1", "-c", "IOPlatformExpertDevice"],
                text=True,
                timeout=3,
            )
            matched = re.search(r'"IOPlatformUUID"\s*=\s*"([^"]+)"', out)
            if matched:
                return matched.group(1).strip()
        except Exception as exc:
            LOGGER.info("读取 macOS IOPlatformUUID 回退: %s", exc)
    else:
        for mid_file in ("/etc/machine-id", "/var/lib/dbus/machine-id"):
            try:
                from pathlib import Path  # noqa: PLC0415

                p = Path(mid_file)
                if p.is_file():
                    txt = p.read_text(encoding="utf-8").strip()
                    if txt:
                        return txt
            except OSError:
                pass
    return f"{platform.node()}-{platform.machine()}-{platform.system()}"


def get_machine_id() -> str:
    """生成本机可读唯一硬件机器码（AMZ-XXXX-XXXX-XXXX 格式，Windows / macOS 通用）。"""
    raw = f"AMZ-LEDGER-PRO-V1:{_read_hardware_guid()}"
    digest = hashlib.sha256(raw.encode("utf-8")).hexdigest().upper()
    return f"AMZ-{digest[0:4]}-{digest[4:8]}-{digest[8:12]}-{digest[12:16]}"


def _current_app_version() -> str:
    workspace_root = get_workspace_root()
    for candidate in (workspace_root / "VERSION", workspace_root / "发布包源码" / "VERSION"):
        if candidate.exists():
            try:
                text = candidate.read_text(encoding="utf-8").strip()
                if text:
                    return text
            except OSError:
                pass
    return APP_VERSION


def get_system_license_and_version() -> dict[str, Any]:
    """返回系统版本、¥299 永久买断 Ed25519 真实离线授权状态与更新仓库设置。"""
    from app.service.license_service import get_license_status_snapshot  # noqa: PLC0415

    settings = load_system_settings()
    edition = get_edition_mode()
    lic = get_license_status_snapshot(edition)
    return {
        "version": _current_app_version(),
        "edition_mode": edition,
        "edition_label": "内部自用全功能版" if edition == "internal_full" else "对外商业发售版（¥299）",
        "machine_id": get_machine_id(),
        "pricing_model": "¥299 一机一码永久买断（专注亚马逊财务 · 含演示账套）",
        "max_devices": 2,
        "inactive_release_days": 90,
        "license_rule": "定价 ¥299 专注亚马逊卖家业财一体；内置虚构演示账套开箱可体验，正式 Ed25519 授权支持同时绑定 2 台电脑，任意设备 90 天未使用自动释放席位。",
        "license_status": lic["license_status"],
        "license_activated": lic["activated"],
        "license_tier": lic["tier"],
        "license_order_id": lic["order_id"],
        "license_bound_machines": lic["bound_machines"],
        "license_activated_at": lic["activated_at"],
        "can_create_real_company": lic["can_create_real_company"],
        "update_repo": str(settings.get("update_repo") or DEFAULT_UPDATE_REPO),
        "last_update_check": settings.get("last_update_check") or None,
    }


def _parse_semver(ver: str) -> tuple[int, ...]:
    nums = [int(x) for x in re.findall(r"\d+", ver or "0.0.0")[:4]]
    while len(nums) < 3:
        nums.append(0)
    return tuple(nums)


def _probe_latest_tag_via_web_redirect(clean_repo: str, current_ver: str) -> tuple[str, str] | None:
    """通过 GitHub Release 网页 302 重定向获取最新版本号（不消耗每小时 60 次公共 REST API 配额）。"""
    web_url = f"https://github.com/{clean_repo}/releases/latest"
    req = urllib.request.Request(
        web_url,
        headers={"User-Agent": f"StarskyAmazonFinanceSystem/{current_ver}"},
    )
    try:
        with urllib.request.urlopen(req, timeout=8) as resp:
            final_url = str(resp.geturl() or "")
            if "/releases/tag/" in final_url:
                raw_tag = final_url.rstrip("/").split("/releases/tag/", 1)[1].split("?", 1)[0]
                clean_tag = raw_tag.lstrip("vV")
                if clean_tag:
                    return clean_tag, final_url
    except Exception as exc:
        LOGGER.info("网页重定向探测 GitHub 最新版回退至 REST API: %s", exc)
    return None


def check_github_update(repo: str) -> dict[str, Any]:
    """检测指定 GitHub 仓库的最新 Release 版本并记录仓库配置（仅探测元数据，不改动数据文件）。"""
    clean_repo = repo.strip() or str(load_system_settings().get("update_repo") or DEFAULT_UPDATE_REPO)
    current_ver = _current_app_version()
    settings = load_system_settings()
    settings["update_repo"] = clean_repo

    result: dict[str, Any] = {
        "checked": True,
        "repo": clean_repo,
        "current_version": current_ver,
        "latest_version": current_ver,
        "has_update": False,
        "status": "up_to_date",
        "release_url": f"https://github.com/{clean_repo}/releases",
        "message": "",
    }

    if "/" not in clean_repo or clean_repo.startswith("your-org/"):
        result["status"] = "repo_pending"
        result["message"] = (
            "请填入 GitHub 公开更新源（格式：用户名/仓库名），发布首个 Release Tag 后即可一键检测并拉取程序更新（自动跳过本地各公司账套目录）。"
        )
        settings["last_update_check"] = result
        save_system_settings(settings)
        return result

    # 优先走免 API 限流的网页重定向探测，避免公共出口 IP 触发 GitHub REST API HTTP 403
    redirect_hit = _probe_latest_tag_via_web_redirect(clean_repo, current_ver)
    if redirect_hit is not None:
        tag, html_url = redirect_hit
        has_new = _parse_semver(tag) > _parse_semver(current_ver)
        result["latest_version"] = tag
        result["has_update"] = has_new
        result["status"] = "update_available" if has_new else "up_to_date"
        result["release_url"] = html_url
        result["message"] = (
            f"发现新版本 v{tag}（当前 v{current_ver}）！可点击右侧「一键无损在线升级」自动更新程序与界面（100% 保留全部公司账套与授权）。"
            if has_new
            else f"当前已是最新版本 v{current_ver}。"
        )
        settings["last_update_check"] = result
        save_system_settings(settings)
        return result

    api_url = f"https://api.github.com/repos/{clean_repo}/releases/latest"
    req = urllib.request.Request(
        api_url,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": f"StarskyAmazonFinanceSystem/{current_ver}",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=8) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
            tag = str(payload.get("tag_name") or "").lstrip("vV") or current_ver
            has_new = _parse_semver(tag) > _parse_semver(current_ver)
            result["latest_version"] = tag
            result["has_update"] = has_new
            result["status"] = "update_available" if has_new else "up_to_date"
            result["release_url"] = str(payload.get("html_url") or result["release_url"])
            result["message"] = (
                f"发现新版本 v{tag}（当前 v{current_ver}）！可点击右侧「一键无损在线升级」自动更新程序与界面（100% 保留全部公司账套与授权）。"
                if has_new
                else f"当前已是最新版本 v{current_ver}。"
            )
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            result["status"] = "repo_pending"
            result["message"] = f"仓库 {clean_repo} 尚未发布公开 Release（HTTP 404），发布首个版本后即可在此检测更新。"
        else:
            result["status"] = "network_warn"
            result["message"] = f"GitHub 更新源暂忙（HTTP {exc.code}），请稍后再试或直接打开 Release 发布页。"
    except (urllib.error.URLError, TimeoutError, OSError, json.JSONDecodeError) as exc:
        result["status"] = "offline"
        result["message"] = f"暂未连上 GitHub 更新源（本地离线也可正常全功能运行财务核算）：{str(exc)[:80]}"

    settings["last_update_check"] = result
    save_system_settings(settings)
    return result


SAFE_UPDATE_PREFIXES = (
    "AI技能包母本/",
    "finance-server/app/",
    "finance-web/dist/",
    "assets/",
)
SAFE_UPDATE_EXACT_FILES = {
    "VERSION",
    "README.md",
    "QUICKSTART.md",
    "产品介绍.html",
    "同步母本.py",
    "公司财务看板.py",
    "启动财务系统.py",
    "启动财务系统.pyw",
    "启动财务系统.bat",
    "启动财务系统.command",
    "卸载星空亚马逊财务系统.command",
    "安装桌面图标.py",
    "安装桌面图标.bat",
    "卸载桌面图标.bat",
    "安装依赖.bat",
    "finance-server/requirements.txt",
}


def apply_github_update(repo: str = "") -> dict[str, Any]:
    """从 GitHub Release 下载最新跨平台包并执行白名单无损覆盖升级（严格跳过所有公司账套数据目录与授权记录）。"""
    check_res = check_github_update(repo)
    clean_repo = str(check_res["repo"])
    latest_ver = str(check_res["latest_version"]).lstrip("vV")
    if not latest_ver:
        raise ValueError("未能解析到有效的远程版本号")

    zip_url = f"https://github.com/{clean_repo}/releases/download/v{latest_ver}/amazon-finance-toolkit-v{latest_ver}.zip"
    req = urllib.request.Request(
        zip_url,
        headers={"User-Agent": f"StarskyAmazonFinanceUpdater/{_current_app_version()}"},
    )
    try:
        with urllib.request.urlopen(req, timeout=90) as resp:
            zip_bytes = resp.read()
    except Exception as exc:
        raise RuntimeError(f"下载 v{latest_ver} 升级包失败（请检查网络或点击发布页链接手动下载）：{exc}") from exc

    workspace_root = get_workspace_root()
    is_source_dev_workspace = (workspace_root / "发布包源码").is_dir() and (workspace_root / "发布构建器.py").is_file()
    updated_count = 0

    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        for member in zf.infolist():
            if member.is_dir():
                continue
            parts = Path(member.filename).parts
            if len(parts) < 2:
                continue
            rel_posix = "/".join(parts[1:])
            if ".." in Path(rel_posix).parts:
                continue

            # 严禁触碰任何公司账套目录、运行日志/授权设置与私有目录
            if re.match(r"^\d{2}-店铺财务汇总-", rel_posix) or rel_posix.startswith("finance-server/logs/"):
                continue

            allowed = rel_posix in SAFE_UPDATE_EXACT_FILES or any(rel_posix.startswith(pfx) for pfx in SAFE_UPDATE_PREFIXES)
            if not allowed:
                continue

            # 若在开发者源码母仓中测试，同步把 VERSION 写回 发布包源码/VERSION
            target_path = (workspace_root / rel_posix).resolve()
            if not target_path.is_relative_to(workspace_root.resolve()):
                continue
            target_path.parent.mkdir(parents=True, exist_ok=True)
            data = zf.read(member.filename)
            target_path.write_bytes(data)
            if target_path.suffix.lower() in {".command", ".sh"} and os.name != "nt":
                target_path.chmod(target_path.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
            updated_count += 1

    if is_source_dev_workspace and (workspace_root / "VERSION").is_file():
        (workspace_root / "发布包源码" / "VERSION").write_text(latest_ver + "\n", encoding="utf-8")

    sync_script = workspace_root / "同步母本.py"
    if sync_script.is_file():
        subprocess.run(
            [sys.executable, str(sync_script)],
            cwd=str(workspace_root),
            capture_output=True,
            timeout=60,
            check=False,
        )

    refreshed = check_github_update(clean_repo)
    msg = f"已无损升级至 v{latest_ver}（共更新 {updated_count} 个引擎与前端文件，您的所有公司账套数据与激活授权 100% 完好保留）！请按 Ctrl+F5 刷新页面或重开桌面图标体验新版。"
    refreshed["message"] = msg
    settings = load_system_settings()
    settings["last_update_check"] = refreshed
    save_system_settings(settings)
    return {
        "updated_to": latest_ver,
        "updated_files": updated_count,
        "message": msg,
        "update_check": refreshed,
    }


def _next_monthly_15th(today: date) -> date:
    if today.day <= 15:
        return date(today.year, today.month, 15)
    if today.month == 12:
        return date(today.year + 1, 1, 15)
    return date(today.year, today.month + 1, 15)


def _next_quarter_15th(today: date) -> tuple[date, str]:
    quarter_months = [1, 4, 7, 10]
    for m in quarter_months:
        due = date(today.year, m, 15)
        if today <= due:
            q_label = {1: f"{today.year - 1}Q4", 4: f"{today.year}Q1", 7: f"{today.year}Q2", 10: f"{today.year}Q3"}[m]
            return due, q_label
    return date(today.year + 1, 1, 15), f"{today.year}Q4"


def _load_tax_records() -> dict[str, bool]:
    if not TAX_RECORDS_PATH.exists():
        return {}
    try:
        raw = json.loads(TAX_RECORDS_PATH.read_text(encoding="utf-8"))
        return {str(k): bool(v) for k, v in raw.items()} if isinstance(raw, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def toggle_tax_task_done(task_key: str, done: bool) -> dict[str, Any]:
    """切换并持久化保存某项报税/社保节点打卡状态。"""
    records = _load_tax_records()
    records[task_key] = done
    TAX_RECORDS_PATH.parent.mkdir(parents=True, exist_ok=True)
    TAX_RECORDS_PATH.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"task_key": task_key, "done": done}


def _load_custom_portals() -> list[dict[str, str]]:
    if not CUSTOM_PORTALS_PATH.exists():
        return []
    try:
        raw = json.loads(CUSTOM_PORTALS_PATH.read_text(encoding="utf-8"))
        return raw if isinstance(raw, list) else []
    except (OSError, json.JSONDecodeError):
        return []


def add_custom_tax_portal(title: str, url: str, region: str, desc: str) -> list[dict[str, str]]:
    """添加用户自定义的省市税务局或社保政务直达入口链接。"""
    clean_url = url.strip()
    if not (clean_url.startswith("https://") or clean_url.startswith("http://")):
        raise ValueError("网址必须以 https:// 或 http:// 开头")
    items = _load_custom_portals()
    items.append({
        "id": f"custom_{len(items) + 1}",
        "title": title.strip(),
        "region": region.strip() or "自定义地区",
        "url": clean_url,
        "desc": desc.strip() or "用户自定义税务/政务快捷直达入口",
    })
    CUSTOM_PORTALS_PATH.parent.mkdir(parents=True, exist_ok=True)
    CUSTOM_PORTALS_PATH.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
    return items


def _resolve_tax_portal_name(handoff_mode: str, outsourcing_city: str, legal_name: str) -> str:
    joined = f"{handoff_mode} {outsourcing_city} {legal_name}"
    if "shenzhen" in joined.lower() or "深圳" in joined:
        return "深圳市电子税务局"
    if "meizhou" in joined.lower() or "广东" in joined or "梅州" in joined or "广州" in joined or "佛山" in joined:
        return "广东省电子税务局"
    return "主管省市电子税务局"


def get_tax_filing_center(company_id: str, period: str) -> dict[str, Any]:
    """构建自主报税、社保提醒、官方入口、避坑清单与当季电子税务局直抄数字速查台账。"""
    workspace_root = get_workspace_root()
    companies = resolve_companies(company_id)
    today = date.today()
    month_due = _next_monthly_15th(today)
    quarter_due, quarter_target = _next_quarter_15th(today)
    month_days = (month_due - today).days
    quarter_days = (quarter_due - today).days
    records = _load_tax_records()

    current_month_tag = month_due.strftime("%Y-%m")
    tasks: list[dict[str, Any]] = []
    quick_copy_figures: list[dict[str, Any]] = []

    target_period = resolve_focus_quarter(period, companies)

    for comp in companies:
        task_defs = [
            (
                f"{comp.id}:{current_month_tag}:iit",
                comp.short_name,
                f"{current_month_tag} 月报",
                "自然人电子税务局 · 工资个税扣缴（含零申报）",
                month_due.isoformat(),
                month_days,
                "每月 1–15 日必报，0 工资也需点一次提交",
            ),
            (
                f"{comp.id}:{current_month_tag}:social",
                comp.short_name,
                f"{current_month_tag} 月扣",
                "公户社保批扣余额检查与缴费回单确认",
                month_due.isoformat(),
                month_days,
                "确认对公账户余额充足，无人员增减无需操作社保系统",
            ),
            (
                f"{comp.id}:{quarter_target}:fin_vat_cit",
                comp.short_name,
                f"{quarter_target} 季报",
                "电子税务局三联：财务报表 → 增值税及附加 → 企业所得税预缴",
                quarter_due.isoformat(),
                quarter_days,
                "按顺序先报资产负债表/利润表，再填下表直抄收入与利润",
            ),
        ]
        for key, cname, tag, title, due_str, days_left, hint in task_defs:
            tasks.append({
                "task_key": key,
                "company_name": cname,
                "cycle_tag": tag,
                "title": title,
                "due_date": due_str,
                "days_left": days_left,
                "hint": hint,
                "done": records.get(key, False),
            })

        src_path = find_quarter_accountant_source(comp, target_period)
        if not src_path:
            src_path = find_quarter_accountant_source(comp, comp.current_period)
        src = load_json_file(src_path) if src_path else {}
        cfg = load_yaml_file(comp.path / "config.yaml")
        totals = src.get("total") or src.get("totals") or {}
        income = float(totals.get("income") or 0.0)
        profit = float(totals.get("profit") or 0.0)
        total_cost = round(income - profit, 2)
        payroll_accrued = float(totals.get("labor") or totals.get("payroll") or 0.0)
        purchase_total = float(totals.get("purchase_cost") or totals.get("purchase_logistics") or 0.0)
        tax_portal = _resolve_tax_portal_name(comp.handoff_mode, comp.outsourcing_city, comp.legal_name)
        quick_copy_figures.append({
            "company_id": comp.id,
            "company_name": comp.legal_name,
            "store_name": comp.store_name,
            "period": str(src.get("period") or target_period),
            "tax_portal_name": tax_portal,
            "settled": bool(src),
            "vat_payer_type": str(cfg.get("vat_payer_type") or "小规模纳税人（按季申报）"),
            "gross_income": round(income, 2),
            "total_cost_expenses": total_cost,
            "total_profit": round(profit, 2),
            "payroll_accrued": round(payroll_accrued, 2),
            "ad_fee": round(float(totals.get("ad_fee") or 0.0), 2),
            "platform_fee": round(float(totals.get("platform_fee") or 0.0), 2),
            "purchase_logistics": round(purchase_total, 2),
            "source_file": str(src_path.resolve().relative_to(workspace_root)).replace("\\", "/") if src_path else "当前季度尚未结算",
        })

    return {
        "edition_mode": get_edition_mode(),
        "countdown": {
            "today": today.isoformat(),
            "next_monthly_due": month_due.isoformat(),
            "next_monthly_days_left": month_days,
            "next_quarter_label": quarter_target,
            "next_quarter_due": quarter_due.isoformat(),
            "next_quarter_days_left": quarter_days,
        },
        "portals": [*BUILTIN_TAX_PORTALS, *_load_custom_portals()],
        "tasks": tasks,
        "quick_copy_figures": quick_copy_figures,
        "outsourcing_sop": OUTSOURCING_SOP_JOBS,
        "pitfalls": SELF_FILING_PITFALLS,
        "cost_saving_defaults": {
            "default_companies": max(3, len(companies)),
            "annual_fee_per_company": 1800,
        },
    }
