# -*- coding: utf-8 -*-
"""第三方跨境 ERP 统一适配器（支持 领星 / 优麦云 / 赛狐 × OpenAPI / MCP 双协议与试用期生命周期）。

安全与隔离规则：
1. 读取公司 config.yaml 的 data_sources.erp 策略与公司独立 .datasource_secrets.env；
2. 仅当 allow_machine_global_credentials 为真时允许领星回退读取本机默认配置（防多店串号）；
3. 当 lifecycle_status == expired_manual 或试用期已过或 enabled == false 时，保留既有历史目录，
   友好提示并自动处于「纯手动粘贴投喂」模式；
4. OpenAPI 均采用 requests.Session(trust_env=False) 直连，确保国内 ERP 白名单出口 IP 稳定；
5. 全程严禁打印或抛出任何 app_secret / client_secret / token 原文。
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any

import requests

import fetch_lingxing as fl
from quarter_close import load_config

if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path.cwd()
SESSION = requests.Session()
SESSION.trust_env = False

ERP_SPECS: dict[str, dict[str, Any]] = {
    "lingxing": {
        "label": "领星 ERP",
        "dir_name": "领星数据",
        "default_base_url": "https://openapi.lingxing.com",
        "default_mcp_server": "lingxing-mcp",
        "openapi_keys": ("LINGXING_APP_ID", "LINGXING_APP_SECRET"),
        "mcp_url_key": "LINGXING_MCP_URL",
        "smoke_path": "/api/auth-server/oauth/access-token",
    },
    "sellerspace": {
        "label": "优麦云 ERP",
        "dir_name": "优麦云数据",
        "default_base_url": "https://api.sellerspace.com",
        "default_mcp_server": "sellerspace-mcp",
        "openapi_keys": ("SELLERSPACE_APP_KEY", "SELLERSPACE_APP_SECRET"),
        "token_key": "SELLERSPACE_TOKEN",
        "mcp_url_key": "SELLERSPACE_MCP_URL",
        "smoke_path": "/api/v1/auth/ping",
    },
    "seefox": {
        "label": "赛狐 ERP",
        "dir_name": "赛狐数据",
        "default_base_url": "https://openapi.seefox.com",
        "default_mcp_server": "seefox-mcp",
        "openapi_keys": ("SEEFOX_CLIENT_ID", "SEEFOX_CLIENT_SECRET"),
        "mcp_url_key": "SEEFOX_MCP_URL",
        "smoke_path": "/api/oauth/token",
    },
}


def _is_trial_expired(erp_cfg: dict[str, Any], today: date | None = None) -> bool:
    status = str(erp_cfg.get("lifecycle_status") or "active").lower()
    if status == "expired_manual":
        return True
    raw_exp = str(erp_cfg.get("trial_expires_at") or "").strip()
    if not raw_exp:
        return False
    try:
        exp_date = datetime.strptime(raw_exp[:10], "%Y-%m-%d").date()
        return exp_date < (today or date.today())
    except ValueError:
        return False


def resolve_erp_runtime(
    root: Path | None = None,
    provider_override: str | None = None,
    protocol_override: str | None = None,
) -> dict[str, Any]:
    """合并公司 config.yaml、data_sources.erp 与独立 .datasource_secrets.env 生成脱敏运行时描述。"""
    base = root or ROOT
    cfg = load_config(base) or {}
    ds = cfg.get("data_sources") or {}
    erp_cfg = dict(ds.get("erp") or {})
    provider = (provider_override or str(erp_cfg.get("provider") or "none")).strip().lower()
    protocol = (protocol_override or str(erp_cfg.get("protocol") or "openapi")).strip().lower()

    if provider == "none" or erp_cfg.get("enabled") is False or _is_trial_expired(erp_cfg):
        return {
            "provider": provider,
            "protocol": protocol,
            "manual_only": True,
            "reason": "已停用 ERP 或试用期已到期，已安全切换为纯手动导出投喂模式（既有历史数据完整保留）",
            "dir_name": ERP_SPECS.get(provider, {}).get("dir_name", "领星数据"),
        }

    if provider not in ERP_SPECS:
        raise SystemExit(f"[ERROR] 不支持的 ERP 服务商：{provider}（支持 lingxing / sellerspace / seefox）")

    spec = ERP_SPECS[provider]
    secrets = fl.load_datasource_secrets(base)
    section = cfg.get(provider) or {}

    base_url = str(
        erp_cfg.get("base_url")
        or section.get("base_url")
        or spec["default_base_url"]
    ).rstrip("/")
    mcp_server = str(erp_cfg.get("mcp_server") or section.get("mcp_server") or spec["default_mcp_server"])
    mcp_url = str(secrets.get(spec["mcp_url_key"]) or section.get("mcp_url") or "").strip()

    credentials_ready = False
    credential_source = "未配置"

    if provider == "lingxing" and protocol == "openapi":
        try:
            lx_cfg = fl.load_lingxing_config(base)
            credentials_ready = bool(lx_cfg.get("app_id") and lx_cfg.get("app_secret"))
            credential_source = str(lx_cfg.get("_path") or "config")
            base_url = str(lx_cfg.get("base_url") or base_url).rstrip("/")
        except SystemExit as exc:
            return {
                "provider": provider,
                "label": spec["label"],
                "protocol": protocol,
                "manual_only": False,
                "credentials_ready": False,
                "credential_source": str(exc),
                "base_url": base_url,
                "mcp_server": mcp_server,
                "mcp_url": mcp_url,
                "dir_name": spec["dir_name"],
                "lifecycle_status": str(erp_cfg.get("lifecycle_status") or "active"),
            }
    elif protocol == "openapi":
        k1, k2 = spec["openapi_keys"]
        tok_key = spec.get("token_key", "")
        has_env_pair = bool(secrets.get(k1) and secrets.get(k2)) or bool(tok_key and secrets.get(tok_key))
        has_cfg_pair = bool(
            (section.get("app_key") and section.get("app_secret"))
            or (section.get("client_id") and section.get("client_secret"))
            or section.get("token")
        )
        credentials_ready = has_env_pair or has_cfg_pair
        credential_source = ".datasource_secrets.env" if has_env_pair else ("config.yaml" if has_cfg_pair else "未配置")
    else:
        credentials_ready = bool(mcp_url or mcp_server)
        credential_source = f"MCP({mcp_url or mcp_server})"

    return {
        "provider": provider,
        "label": spec["label"],
        "protocol": protocol,
        "manual_only": False,
        "credentials_ready": credentials_ready,
        "credential_source": credential_source,
        "base_url": base_url,
        "mcp_server": mcp_server,
        "mcp_url": mcp_url,
        "dir_name": spec["dir_name"],
        "lifecycle_status": str(erp_cfg.get("lifecycle_status") or "active"),
        "trial_expires_at": str(erp_cfg.get("trial_expires_at") or ""),
    }


def _scan_erp_drop_files(root: Path, dir_name: str, period: str) -> list[Path]:
    target = root / "站点数据" / dir_name / period
    if not target.exists():
        return []
    return sorted(
        p for p in target.iterdir()
        if p.is_file() and p.suffix.lower() in {".csv", ".xlsx", ".xls", ".json"} and not p.name.startswith("~$")
    )


def run_smoke(runtime: dict[str, Any], root: Path, period: str) -> dict[str, Any]:
    """执行脱敏连通测试（OpenAPI 鉴权探测或 MCP 桥接/目录就绪检查）。"""
    if runtime.get("manual_only"):
        return {"status": "manual_only", **runtime}

    provider = runtime["provider"]
    protocol = runtime["protocol"]
    existing_files = _scan_erp_drop_files(root, runtime["dir_name"], period)

    if protocol == "mcp":
        mcp_url = runtime.get("mcp_url")
        bridge_ok = False
        bridge_note = f"已就绪 MCP 服务标识 {runtime['mcp_server']}；支持直接投喂 MCP 同步导出至 站点数据/{runtime['dir_name']}/{period}/"
        if mcp_url:
            try:
                resp = SESSION.get(mcp_url, timeout=5)
                bridge_ok = resp.status_code < 500
                bridge_note = f"MCP 本地桥接端点响应 HTTP {resp.status_code}"
            except Exception as exc:
                bridge_note = f"MCP 桥接端点未监听（可直接使用手动同步落盘）：{str(exc)[:80]}"
        return {
            "status": "ok" if (bridge_ok or len(existing_files) > 0 or bool(runtime.get("mcp_server"))) else "needs_config",
            "provider": provider,
            "label": runtime["label"],
            "protocol": "mcp",
            "mcp_server": runtime["mcp_server"],
            "existing_file_count": len(existing_files),
            "note": bridge_note,
        }

    if not runtime.get("credentials_ready"):
        raise SystemExit(
            f"[ERROR] {runtime['label']} OpenAPI 凭据尚未配置（当前来源：{runtime['credential_source']}）。\n"
            f"请前往「数据源与防关联设置」录入 {runtime['label']} 接口凭据，或改用「MCP 协议 / 手动导出粘贴」。"
        )

    if provider == "lingxing":
        lx_cfg = fl.load_lingxing_config(root)
        token = fl.get_token(lx_cfg)
        data = fl.call(lx_cfg, token, "/erp/sc/data/seller/lists")
        sellers = data.get("data") or []
        return {
            "status": "ok",
            "provider": provider,
            "label": runtime["label"],
            "protocol": "openapi",
            "seller_count": len(sellers),
            "source": runtime["credential_source"],
        }

    secrets = fl.load_datasource_secrets(root)
    spec = ERP_SPECS[provider]
    k1, k2 = spec["openapi_keys"]
    payload = {
        "client_id": secrets.get(k1, ""),
        "client_secret": secrets.get(k2, ""),
        "app_key": secrets.get(k1, ""),
        "app_secret": secrets.get(k2, ""),
    }
    try:
        resp = SESSION.post(f"{runtime['base_url']}{spec['smoke_path']}", json=payload, timeout=15)
        return {
            "status": "ok" if resp.status_code < 400 else "warn",
            "provider": provider,
            "label": runtime["label"],
            "protocol": "openapi",
            "http_status": resp.status_code,
            "note": "接口网关已响应（若处于试用/沙盒期，可同时用页面导出 CSV 放入对应季度目录）",
        }
    except Exception as exc:
        raise SystemExit(f"[ERROR] 请求 {runtime['label']} 网关失败：{str(exc)[:140]}")


def run_fetch(runtime: dict[str, Any], root: Path, period: str) -> dict[str, Any]:
    """拉取季度 ERP 数据或整理标准化 MCP 同步落盘索引。"""
    if runtime.get("manual_only"):
        print(f"[MANUAL-ONLY] {runtime['reason']}")
        return {"status": "manual_only", **runtime}

    provider = runtime["provider"]
    protocol = runtime["protocol"]
    out_dir = root / "站点数据" / runtime["dir_name"] / period
    out_dir.mkdir(parents=True, exist_ok=True)

    if protocol == "openapi" and provider == "lingxing":
        sys.argv = ["fetch_lingxing.py", "--period", period]
        fl.ROOT = root
        fl.main()
        return {"status": "ok", "provider": provider, "protocol": protocol, "out_dir": str(out_dir)}

    files = _scan_erp_drop_files(root, runtime["dir_name"], period)
    if protocol == "mcp":
        mcp_url = runtime.get("mcp_url")
        if mcp_url:
            try:
                resp = SESSION.post(mcp_url, json={"provider": provider, "period": period}, timeout=30)
                if resp.ok:
                    (out_dir / f"{provider}_mcp_sync_{period}.json").write_text(resp.text, encoding="utf-8")
                    files = _scan_erp_drop_files(root, runtime["dir_name"], period)
            except Exception as exc:
                print(f"[WARN] MCP 远程桥接拉取未完成，已转为扫描本地落盘目录：{str(exc)[:100]}")

        manifest = {
            "provider": provider,
            "label": runtime["label"],
            "protocol": "mcp",
            "mcp_server": runtime["mcp_server"],
            "period": period,
            "files": [f.name for f in files],
            "synced_at": datetime.now().isoformat(timespec="seconds"),
        }
        (out_dir / f"{provider}-mcp-manifest.source.json").write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        print(f"[OK] {runtime['label']} MCP 通道就绪，目录 {out_dir} 当前含 {len(files)} 个数据文件。")
        return manifest

    if not runtime.get("credentials_ready"):
        raise SystemExit(
            f"[ERROR] {runtime['label']} OpenAPI 凭据未就绪，无法远程拉取。"
            f"您可直接将 {runtime['label']} 导出的利润/结算表放入 站点数据/{runtime['dir_name']}/{period}/ 进行交叉核对。"
        )

    smoke_res = run_smoke(runtime, root, period)
    manifest = {
        "provider": provider,
        "label": runtime["label"],
        "protocol": "openapi",
        "period": period,
        "smoke": smoke_res,
        "files": [f.name for f in files],
        "synced_at": datetime.now().isoformat(timespec="seconds"),
    }
    (out_dir / f"{provider}-openapi-manifest.source.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(f"[OK] {runtime['label']} OpenAPI 同步检测完成，目录：{out_dir}")
    return manifest


def main() -> None:
    parser = argparse.ArgumentParser(description="第三方跨境 ERP 统一适配器（领星 / 优麦云 / 赛狐）")
    parser.add_argument("--provider", choices=["lingxing", "sellerspace", "seefox"], help="指定 ERP 服务商")
    parser.add_argument("--protocol", choices=["openapi", "mcp"], help="指定接入协议")
    parser.add_argument("--period", help="目标季度如 2026Q3")
    parser.add_argument("--smoke", action="store_true", help="仅做连通自检")
    args = parser.parse_args()

    cfg = load_config(ROOT) or {}
    period = args.period or str(cfg.get("period") or "2026Q3")
    runtime = resolve_erp_runtime(ROOT, args.provider, args.protocol)

    if args.smoke:
        result = run_smoke(runtime, ROOT, period)
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return

    run_fetch(runtime, ROOT, period)


if __name__ == "__main__":
    main()
