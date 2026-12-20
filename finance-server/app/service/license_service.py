# -*- coding: utf-8 -*-
"""双模商业授权验证服务（Service 层）：
1. 模式 A（微信一对一纯离线激活）：直接粘贴卖家签发的 `STARSKY-PRO-<payload>.<sig>` Ed25519 离线证书，零联网永久验签；
2. 模式 B（链动小店 / 官网自动发卡激活）：买家粘贴自动发货卡密 `SSFIN-299-XXXX-XXXX-XXXX`，客户端自动向
   `starskyai.cc` 授权核销端点兑换绑定本机（Win/Mac 通用机器码）的 Ed25519 离线证书并落盘保存（支持双设备席位 + 90天闲置自动释放）。
"""

from __future__ import annotations

import base64
from datetime import datetime, timezone
import json
import logging
import os
import platform
import urllib.error
import urllib.request
from typing import Any

from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey

from app.service.tax_and_system_service import (
    get_edition_mode,
    get_machine_id,
    load_system_settings,
    save_system_settings,
)

LOGGER = logging.getLogger("finance_server.service.license")

OFFICIAL_ED25519_PUBLIC_KEY_HEX = "651c6f2c4a56da8693c988f18ec8d933bb0ec520fb26e79073edfaf0cff53ec3"
TOKEN_PREFIX = "STARSKY-PRO-"
CARD_KEY_PREFIX = "SSFIN-"
DEFAULT_LICENSE_API_BASE = "https://starskyai.cc"
MAX_DEVICES_DEFAULT = 2
INACTIVE_RELEASE_DAYS_DEFAULT = 90


def _b64url_decode(segment: str) -> bytes:
    padded = segment + "=" * ((4 - len(segment) % 4) % 4)
    return base64.urlsafe_b64decode(padded.encode("ascii"))


def _active_public_key_bytes(override_hex: str | None = None) -> bytes:
    hex_str = (override_hex or os.getenv("STARSKY_LICENSE_PUBLIC_KEY_HEX") or OFFICIAL_ED25519_PUBLIC_KEY_HEX).strip()
    return bytes.fromhex(hex_str)


def _license_api_base() -> str:
    settings = load_system_settings()
    base = (
        os.getenv("STARSKY_LICENSE_API_BASE")
        or str(settings.get("license_api_base") or DEFAULT_LICENSE_API_BASE)
    ).strip().rstrip("/")
    return base


def verify_license_token(
    license_token: str,
    current_machine_id: str | None = None,
    public_key_hex: str | None = None,
) -> dict[str, Any]:
    """离线校验 STARSKY-PRO-<payload>.<signature> 授权证书的 Ed25519 数字签名与设备绑定合法性。"""
    clean = (license_token or "").strip()
    if not clean.startswith(TOKEN_PREFIX):
        raise ValueError("授权码格式错误：离线证书须以 STARSKY-PRO- 开头，链动小店卡密须以 SSFIN- 开头")

    body = clean[len(TOKEN_PREFIX) :]
    if "." not in body:
        raise ValueError("授权码结构不完整：缺少数字签名段")

    payload_b64, sig_b64 = body.split(".", 1)
    try:
        payload_bytes = _b64url_decode(payload_b64)
        sig_bytes = _b64url_decode(sig_b64)
    except Exception as exc:
        raise ValueError("授权码编码无法解析") from exc

    pub_key = Ed25519PublicKey.from_public_bytes(_active_public_key_bytes(public_key_hex))
    try:
        pub_key.verify(sig_bytes, payload_bytes)
    except InvalidSignature as exc:
        raise ValueError("授权码数字签名校验失败，请确认授权码未被篡改") from exc

    try:
        payload = json.loads(payload_bytes.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise ValueError("授权码载荷损坏") from exc

    machines = [str(m).strip().upper() for m in (payload.get("machines") or []) if str(m).strip()]
    max_devices = int(payload.get("max_devices") or MAX_DEVICES_DEFAULT)
    if len(machines) > max_devices:
        raise ValueError(f"授权码绑定设备数超过上限（最多 {max_devices} 台）")

    machine_id = (current_machine_id or get_machine_id()).strip().upper()
    if "*" not in machines and machine_id not in machines:
        raise ValueError(f"该授权码未绑定当前电脑机器码（{machine_id}），请联系作者绑定或释放旧设备席位")

    expires_at = str(payload.get("expires_at") or "").strip()
    if expires_at:
        try:
            exp_dt = datetime.fromisoformat(expires_at)
            if exp_dt.tzinfo is None:
                exp_dt = exp_dt.replace(tzinfo=timezone.utc)
            if datetime.now(timezone.utc) > exp_dt:
                raise ValueError(f"授权码已于 {expires_at} 到期")
        except ValueError as exc:
            if "到期" in str(exc):
                raise

    return {
        "valid": True,
        "order_id": str(payload.get("order_id") or "PRO-LIFETIME"),
        "buyer": str(payload.get("buyer") or "正式买断用户"),
        "tier": str(payload.get("tier") or "pro_lifetime_299"),
        "machines": machines,
        "max_devices": max_devices,
        "inactive_release_days": int(payload.get("inactive_release_days") or INACTIVE_RELEASE_DAYS_DEFAULT),
        "issued_at": str(payload.get("issued_at") or ""),
        "expires_at": expires_at or "永久有效",
    }


def _redeem_card_key_online(card_key: str, machine_id: str) -> str:
    """将链动小店自动发货卡密（SSFIN-...）发往 starskyai.cc 授权服务核销并换回本机专属 Ed25519 离线证书。"""
    api_url = f"{_license_api_base()}/api/v1/license/redeem"
    body = json.dumps(
        {
            "card_key": card_key.strip().upper(),
            "machine_id": machine_id,
            "os_platform": f"{platform.system()}-{platform.machine()}",
        }
    ).encode("utf-8")
    req = urllib.request.Request(
        api_url,
        data=body,
        method="POST",
        headers={
            "Content-Type": "application/json",
            "User-Agent": "StarskyAmazonFinance/2.0",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=8) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
            signed_token = str(payload.get("license_token") or "").strip()
            if not signed_token:
                raise ValueError("云端核销未返回有效离线授权证书")
            return signed_token
    except urllib.error.HTTPError as exc:
        detail = ""
        try:
            err_json = json.loads(exc.read().decode("utf-8"))
            detail = str(err_json.get("detail") or err_json.get("message") or "")
        except Exception:
            pass
        raise ValueError(detail or f"卡密核销未通过（HTTP {exc.code}）") from exc
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        raise ValueError(
            "暂无法连接 starskyai.cc 卡密自动核销服务器（请检查网络，或将本机机器码发给作者微信获取 STARSKY-PRO- 纯离线授权码）。"
        ) from exc


def activate_license_token(license_input: str) -> dict[str, Any]:
    """同时支持两种授权码激活：
    1) SSFIN- 开头的链动小店预售卡密 -> 联网核销双机席位并自动换取离线 Ed25519 证书；
    2) STARSKY-PRO- 开头的离线证书 -> 纯本地 Ed25519 公钥验签直接激活。
    """
    clean_input = (license_input or "").strip()
    machine_id = get_machine_id()
    redeemed_card_key = ""

    if clean_input.upper().startswith(CARD_KEY_PREFIX):
        redeemed_card_key = clean_input.upper()
        final_token = _redeem_card_key_online(redeemed_card_key, machine_id)
    else:
        final_token = clean_input

    verified = verify_license_token(final_token, current_machine_id=machine_id)
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")

    settings = load_system_settings()
    seat_heartbeats: dict[str, str] = dict(settings.get("license_seat_heartbeats") or {})
    seat_heartbeats[machine_id] = now_iso

    settings["license_record"] = {
        "token": final_token,
        "card_key_masked": f"{redeemed_card_key[:10]}****" if redeemed_card_key else "",
        "card_key_raw": redeemed_card_key,
        "order_id": verified["order_id"],
        "buyer": verified["buyer"],
        "tier": verified["tier"],
        "machines": verified["machines"],
        "max_devices": verified["max_devices"],
        "inactive_release_days": verified["inactive_release_days"],
        "activated_at": now_iso,
        "activated_machine": machine_id,
    }
    settings["license_seat_heartbeats"] = seat_heartbeats
    save_system_settings(settings)
    LOGGER.info("本机商业授权激活成功: order=%s machine=%s", verified["order_id"], machine_id)
    return get_license_status_snapshot()


def deactivate_local_license() -> dict[str, Any]:
    """主动解绑并清除本机保存的商业授权记录（若为卡密激活则同步通知云端释放该设备席位）。"""
    settings = load_system_settings()
    rec = settings.get("license_record") or {}
    card_key = str(rec.get("card_key_raw") or "").strip()
    if card_key:
        try:
            api_url = f"{_license_api_base()}/api/v1/license/release"
            body = json.dumps({"card_key": card_key, "machine_id": get_machine_id()}).encode("utf-8")
            req = urllib.request.Request(api_url, data=body, method="POST", headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=4):
                pass
        except Exception as exc:
            LOGGER.info("云端席位释放通知跳过（本地已清除）: %s", exc)

    settings.pop("license_record", None)
    save_system_settings(settings)
    return get_license_status_snapshot()


def get_license_status_snapshot(edition_override: str | None = None) -> dict[str, Any]:
    """获取当前运行态授权快照（内部开发版免激活解锁；商业公开发行版需验签解锁真实账套创建）。"""
    edition = edition_override or get_edition_mode()
    machine_id = get_machine_id()

    if edition == "internal_full":
        return {
            "activated": True,
            "license_status": "internal_dev_unlocked",
            "tier": "internal_flagship",
            "order_id": "INTERNAL-DEV",
            "bound_machines": [machine_id],
            "activated_at": "内部旗舰版常驻授权",
            "can_create_real_company": True,
        }

    settings = load_system_settings()
    rec = settings.get("license_record") or {}
    saved_token = str(rec.get("token") or "").strip()
    if saved_token:
        try:
            verified = verify_license_token(saved_token, current_machine_id=machine_id)
            return {
                "activated": True,
                "license_status": "commercial_pro_activated",
                "tier": verified["tier"],
                "order_id": verified["order_id"],
                "bound_machines": verified["machines"],
                "activated_at": str(rec.get("activated_at") or verified["issued_at"]),
                "can_create_real_company": True,
            }
        except ValueError as exc:
            LOGGER.warning("本地保存的授权码复验未通过: %s", exc)

    return {
        "activated": False,
        "license_status": "preview_demo_unlocked",
        "tier": "demo_trial",
        "order_id": "",
        "bound_machines": [],
        "activated_at": "",
        "can_create_real_company": False,
    }


def assert_commercial_write_allowed(allow_demo_company: bool = False) -> None:
    """商业版关键写操作守卫：未激活授权码时仅允许体验内置演示公司，拦截新建真实公司账套。"""
    if allow_demo_company:
        return
    snap = get_license_status_snapshot()
    if not snap["can_create_real_company"]:
        raise PermissionError(
            "当前为 ¥299 商业发售免费体验模式（可完整浏览内置演示账套）。"
            "如需新建真实公司账套或正式投产，请在「数据源 · 授权 · 更新」页粘贴链动小店卡密（SSFIN-...）或离线授权码（STARSKY-PRO-...）完成激活。"
        )
