# -*- coding: utf-8 -*-
"""Amazon Ads API 只读拉取器：校验 profiles 就绪状态并拉取 Sponsored Products 季度广告花费。

凭据读取优先级：
1. 当前公司 config.yaml 的 ads_api 段（enabled: true）
2. 本机 ~/.starsky-antigravity/config/amazon_ads_api*.yaml 及其指向的独立 .env（逐行解析，不污染全局环境）

安全红线：
- 仅执行只读查询（profiles + Reporting v3），严禁修改任何广告出价或预算；
- 严禁打印 client_secret / refresh_token / access_token。
"""

from __future__ import annotations

import argparse
import gzip
import json
import sys
import time
from pathlib import Path
from typing import Any

import requests
import yaml

from fetch_lingxing import load_datasource_secrets, parse_env_file, quarter_bounds
from quarter_close import load_config

if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path.cwd()
SESSION = requests.Session()
LWA_TOKEN_URL = "https://api.amazon.com/auth/o2/token"
ADS_ENDPOINTS = {
    "NA": "https://advertising-api.amazon.com",
    "EU": "https://advertising-api-eu.amazon.com",
    "FE": "https://advertising-api-fe.amazon.com",
}
COUNTRY_TO_SITE = {"US": "美国", "UK": "英国", "GB": "英国", "DE": "德国", "AU": "澳洲", "JP": "日本"}


def _first_env(env_map: dict[str, str], keys: list[str]) -> str:
    for key in keys:
        if key and env_map.get(key):
            return env_map[key]
    return ""


def discover_ads_configs(root: Path | None = None) -> list[dict[str, Any]]:
    """发现可用的 Ads API 配置列表（受防关联锁保护，不暴露任何密钥原文）。"""
    root = root or ROOT
    full_cfg = load_config(root) or {}
    ds = full_cfg.get("data_sources") or {}
    if ds.get("anti_association_lock") is True or ds.get("official_amazon_api_enabled") is False:
        raise SystemExit(
            "[BLOCKED-防关联安全锁] 当前店铺已启用多店铺防关联保护锁，禁止在本机直连亚马逊官方 Ads API！"
            "请改用手动投喂广告账单或第三方 ERP 端口。"
        )

    configs: list[dict[str, Any]] = []
    company_cfg = full_cfg.get("ads_api") or {}
    if company_cfg.get("enabled"):
        configs.append({
            "name": "company_config",
            "region": str(company_cfg.get("region") or "NA").upper(),
            "country": str(company_cfg.get("expected_country") or "US").upper(),
            "profile_id": str(company_cfg.get("profile_id") or ""),
            "client_id": str(company_cfg.get("client_id") or ""),
            "client_secret": str(company_cfg.get("client_secret") or ""),
            "refresh_token": str(company_cfg.get("refresh_token") or ""),
            "source": "config.yaml",
        })

    secrets = load_datasource_secrets(root)
    if secrets.get("ADS_CLIENT_ID") and secrets.get("ADS_CLIENT_SECRET") and secrets.get("ADS_REFRESH_TOKEN"):
        configs.append({
            "name": "company_secrets_env",
            "region": str(secrets.get("ADS_REGION") or "NA").upper(),
            "country": str(secrets.get("ADS_COUNTRY") or "US").upper(),
            "profile_id": str(secrets.get("ADS_PROFILE_ID") or ""),
            "client_id": secrets["ADS_CLIENT_ID"],
            "client_secret": secrets["ADS_CLIENT_SECRET"],
            "refresh_token": secrets["ADS_REFRESH_TOKEN"],
            "source": ".datasource_secrets.env",
        })

    if not ds.get("allow_machine_global_credentials", True):
        return configs

    cfg_dir = Path.home() / ".starsky-antigravity" / "config"
    if cfg_dir.exists():
        for file in sorted(cfg_dir.glob("amazon_ads_api*.yaml")):
            try:
                raw = yaml.safe_load(file.read_text(encoding="utf-8")) or {}
            except Exception:
                continue
            cred_ref = str(raw.get("credential_file") or "").strip()
            env_map: dict[str, str] = {}
            if cred_ref:
                cred_path = Path(cred_ref)
                if not cred_path.is_absolute():
                    cred_path = (file.parent / cred_path).resolve()
                env_map = parse_env_file(cred_path)
            client_id = _first_env(env_map, [str(raw.get("client_id_env") or ""), "AMAZON_ADS_CLIENT_ID", "ADS_CLIENT_ID"])
            client_secret = _first_env(env_map, [str(raw.get("client_secret_env") or ""), "AMAZON_ADS_CLIENT_ID_SECRET", "AMAZON_ADS_CLIENT_SECRET", "ADS_CLIENT_SECRET"])
            refresh_token = _first_env(env_map, [str(raw.get("refresh_token_env") or ""), "AMAZON_ADS_REFRESH_TOKEN", "ADS_REFRESH_TOKEN"])
            profile_id = str(raw.get("profile_id") or _first_env(env_map, [str(raw.get("profile_id_env") or ""), "AMAZON_ADS_PROFILE_ID", "ADS_PROFILE_ID"]) or "")
            if not refresh_token and raw.get("token_file"):
                tf = Path(str(raw["token_file"]))
                if not tf.is_absolute():
                    tf = (file.parent / tf).resolve()
                if tf.exists():
                    try:
                        refresh_token = str(json.loads(tf.read_text(encoding="utf-8")).get("refresh_token") or "")
                    except Exception:
                        pass
            configs.append({
                "name": file.stem,
                "region": str(raw.get("region") or "NA").upper(),
                "country": str(raw.get("expected_country") or "US").upper(),
                "profile_id": profile_id,
                "client_id": client_id,
                "client_secret": client_secret,
                "refresh_token": refresh_token,
                "source": str(file),
            })
    return configs


def fetch_lwa_token(cfg: dict[str, Any]) -> str:
    resp = SESSION.post(
        LWA_TOKEN_URL,
        data={
            "grant_type": "refresh_token",
            "refresh_token": cfg["refresh_token"],
            "client_id": cfg["client_id"],
            "client_secret": cfg["client_secret"],
        },
        timeout=30,
    )
    if resp.status_code != 200:
        raise RuntimeError(f"Ads LWA 鉴权失败 HTTP {resp.status_code}")
    token = resp.json().get("access_token")
    if not token:
        raise RuntimeError("Ads LWA 响应缺少 access_token")
    return str(token)


def fetch_profiles(cfg: dict[str, Any], token: str) -> list[dict[str, Any]]:
    endpoint = ADS_ENDPOINTS.get(cfg["region"], ADS_ENDPOINTS["NA"])
    resp = SESSION.get(
        f"{endpoint}/v2/profiles",
        headers={
            "Authorization": f"Bearer {token}",
            "Amazon-Advertising-API-ClientId": cfg["client_id"],
        },
        timeout=30,
    )
    resp.raise_for_status()
    return list(resp.json() or [])


def run_smoke(configs: list[dict[str, Any]]) -> dict[str, Any]:
    if not configs:
        return {"status": "not_configured", "profiles": []}
    results: list[dict[str, Any]] = []
    for cfg in configs:
        if not (cfg["client_id"] and cfg["client_secret"] and cfg["refresh_token"]):
            results.append({"name": cfg["name"], "country": cfg["country"], "status": "needs_verification"})
            continue
        try:
            token = fetch_lwa_token(cfg)
            profiles = fetch_profiles(cfg, token)
            results.append({
                "name": cfg["name"],
                "country": cfg["country"],
                "region": cfg["region"],
                "status": "ok",
                "profile_count": len(profiles),
            })
        except Exception as exc:
            results.append({"name": cfg["name"], "country": cfg["country"], "status": "error", "detail": str(exc)[:120]})
    return {"status": "ok" if any(r.get("status") == "ok" for r in results) else "needs_verification", "items": results}


def fetch_sp_campaign_report(cfg: dict[str, Any], period_key: str, root: Path) -> Path | None:
    if not (cfg["client_id"] and cfg["client_secret"] and cfg["refresh_token"]):
        return None
    token = fetch_lwa_token(cfg)
    profile_id = cfg["profile_id"]
    if not profile_id:
        profiles = fetch_profiles(cfg, token)
        matched = next((p for p in profiles if str(p.get("countryCode", "")).upper() in {cfg["country"], "GB" if cfg["country"] == "UK" else ""}), None)
        profile_id = str((matched or profiles[0]).get("profileId")) if profiles else ""
    if not profile_id:
        raise RuntimeError(f"未找到 {cfg['country']} 可用 Advertising Profile")

    start, end = quarter_bounds(period_key)
    endpoint = ADS_ENDPOINTS.get(cfg["region"], ADS_ENDPOINTS["NA"])
    headers = {
        "Authorization": f"Bearer {token}",
        "Amazon-Advertising-API-ClientId": cfg["client_id"],
        "Amazon-Advertising-API-Scope": profile_id,
        "Content-Type": "application/vnd.createasyncreportrequest.v3+json",
    }
    payload = {
        "name": f"SP-Cost-{period_key}",
        "startDate": start.isoformat(),
        "endDate": end.isoformat(),
        "configuration": {
            "adProduct": "SPONSORED_PRODUCTS",
            "groupBy": ["campaign"],
            "columns": ["date", "campaignName", "impressions", "clicks", "cost", "purchases7d", "sales7d"],
            "reportTypeId": "spCampaigns",
            "timeUnit": "SUMMARY",
            "format": "GZIP_JSON",
        },
    }
    r = SESSION.post(f"{endpoint}/reporting/reports", headers=headers, json=payload, timeout=30)
    r.raise_for_status()
    report_id = r.json().get("reportId")
    if not report_id:
        raise RuntimeError("Ads 报表请求未返回 reportId")

    dl_url = ""
    for _ in range(30):
        poll = SESSION.get(f"{endpoint}/reporting/reports/{report_id}", headers=headers, timeout=30)
        poll.raise_for_status()
        body = poll.json()
        if body.get("status") == "COMPLETED":
            dl_url = str(body.get("url") or "")
            break
        if body.get("status") in {"FAILED", "CANCELLED"}:
            raise RuntimeError(f"Ads 报表生成失败：{body.get('status')}")
        time.sleep(2)
    if not dl_url:
        raise RuntimeError("Ads 报表生成超时，稍后可重试")

    raw_bytes = SESSION.get(dl_url, timeout=60).content
    records = json.loads(gzip.decompress(raw_bytes).decode("utf-8"))
    site_folder = COUNTRY_TO_SITE.get(cfg["country"], "美国")
    out_dir = root / "站点数据" / site_folder / "广告费账单" / period_key
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / f"AdsAPI-SP-{cfg['country']}-{period_key}.json"
    out_path.write_text(json.dumps({"period": period_key, "country": cfg["country"], "profile_id": profile_id, "records": records}, ensure_ascii=False, indent=2), encoding="utf-8")
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Amazon Ads API 只读拉取器")
    parser.add_argument("--smoke", action="store_true", help="检查配置与 profiles 连通性")
    parser.add_argument("--period", help="季度如 2026Q3")
    parser.add_argument("--country", help="指定国家代码如 US/UK")
    args = parser.parse_args()

    configs = discover_ads_configs(ROOT)
    if args.country:
        configs = [c for c in configs if c["country"] == args.country.strip().upper()]

    if args.smoke:
        summary = run_smoke(configs)
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        return

    company_cfg = load_config(ROOT) or {}
    period_key = args.period or str(company_cfg.get("period") or "")
    if not period_key:
        raise SystemExit("[ERROR] 无法确定期间，请传 --period YYYYQn")
    if not configs:
        raise SystemExit("[ERROR] 未配置 Ads API 凭据（请在 config.yaml 或 ~/.starsky-antigravity/config/ 配置）")

    for cfg in configs:
        out = fetch_sp_campaign_report(cfg, period_key, ROOT)
        if out:
            print(f"[DONE] {out}")


if __name__ == "__main__":
    main()
