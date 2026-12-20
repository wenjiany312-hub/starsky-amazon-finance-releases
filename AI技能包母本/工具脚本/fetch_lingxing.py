# -*- coding: utf-8 -*-
"""领星 OpenAPI 拉取器：把领星里的店铺财务数据拉成文件，落进公司目录作交叉核对源。

拉什么（均为领星已实测可用的开放接口）：
  1. 结算汇总（回款）：/bd/sp/api/open/settlement/summary/list
     —— 每个结算单的 销售/退款/支出(含广告费)/转账 四组金额，与管道 Transfers/广告费交叉核对
  2. 结算利润报表（按 MSKU）：/basicOpen/multiplatform/profit/report/msku
     —— 每个 MSKU 的 销售额/退款/平台费/广告费/采购/头程/尾程/毛利

输出（在技能包根目录运行时）：
  站点数据/领星数据/<季度>/<站点>-结算汇总.csv + .json
  站点数据/领星数据/<季度>/<站点>-利润报表MSKU.csv + .json

凭据来源：领星连接器技能的 lingxing_config.yaml（app_id/app_secret/stores），
路径可用环境变量 LINGXING_CONFIG 覆盖。店铺→站点映射取 nickname 后缀（-US/-UK/-DE…）。

用法（在技能包根目录）：
  python 工具脚本/fetch_lingxing.py                 # 拉 config 当前季度
  python 工具脚本/fetch_lingxing.py --period 2026Q2
  python 工具脚本/fetch_lingxing.py --smoke         # 只测鉴权+店铺列表

签名/鉴权算法与 amazon-lingxing-connector 技能的 lingxing_client.py 一致
（已对照官方 SDK 核对：排序拼接→MD5大写→AES/ECB(appId为密钥)→Base64）。
"""

from __future__ import annotations

import argparse
import base64
import calendar
import csv
import hashlib
import json
import os
import re
import sys
import time
from datetime import date, datetime
from pathlib import Path
from typing import Any

import requests
import yaml
from Crypto.Cipher import AES

from quarter_close import load_config, parse_period, report_dir


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
STARSKY_LINGXING_CONFIG = Path.home() / ".starsky-antigravity" / "config" / "lingxing_config.yaml"
SKILL_LINGXING_CONFIG = Path.home() / ".agents" / "skills" / "amazon-lingxing-connector" / "lingxing_config.yaml"
DEFAULT_LINGXING_CONFIG = STARSKY_LINGXING_CONFIG if STARSKY_LINGXING_CONFIG.exists() else SKILL_LINGXING_CONFIG
PAGE_SIZE = 200

# 领星是国内服务且有 IP 白名单——必须直连，忽略系统代理，保证出口 IP 恒等于白名单登记的 IP
SESSION = requests.Session()
SESSION.trust_env = False


def parse_env_file(path: Path) -> dict[str, str]:
    """安全逐行解析 .env 文件，不污染全局 os.environ。"""
    values: dict[str, str] = {}
    if not path.exists() or not path.is_file():
        return values
    for raw in path.read_text(encoding="utf-8", errors="replace").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        values[key.strip()] = val.strip().strip('"').strip("'")
    return values


def load_datasource_secrets(root: Path | None = None) -> dict[str, str]:
    """加载公司目录下独立的 .datasource_secrets.env 凭据文件（不进 git，防串店）。"""
    base = root or ROOT
    return parse_env_file(base / ".datasource_secrets.env")


def load_lingxing_config(root: Path | None = None) -> dict:
    """凭据解析优先级：
    1) 公司 config.yaml 的 lingxing 段（产品化主路径：enabled+app_id+app_secret）
    2) 公司独立 .datasource_secrets.env（LINGXING_APP_ID / LINGXING_APP_SECRET）
    3) 环境变量 LINGXING_CONFIG 或本机连接器默认配置（受 allow_machine_global_credentials 控制，防副店串店）
    """
    root = root or ROOT
    try:
        company_cfg = load_config(root) or {}
    except Exception:
        company_cfg = {}
    section = company_cfg.get("lingxing") or {}
    if section.get("enabled") and section.get("app_id") and section.get("app_secret"):
        cfg = dict(section)
        cfg.setdefault("base_url", "https://openapi.lingxing.com")
        cfg["_path"] = str(root / "config.yaml")
        cfg["_stores"] = section.get("stores") or []
        return cfg

    secrets = load_datasource_secrets(root)
    if secrets.get("LINGXING_APP_ID") and secrets.get("LINGXING_APP_SECRET"):
        return {
            "app_id": secrets["LINGXING_APP_ID"],
            "app_secret": secrets["LINGXING_APP_SECRET"],
            "base_url": secrets.get("LINGXING_BASE_URL") or str(section.get("base_url") or "https://openapi.lingxing.com"),
            "_path": str(root / ".datasource_secrets.env"),
            "_stores": section.get("stores") or [],
        }

    ds = company_cfg.get("data_sources") or {}
    if ds.get("allow_machine_global_credentials") is False:
        raise SystemExit(
            "[BLOCKED-凭据隔离] 当前店铺禁止回退读取本机全局领星配置（防串店保护）。"
            "如需接入请在本公司「数据源与防关联设置」录入专属 ERP 凭据，或直接使用手动投喂/其他 ERP。"
        )

    path = Path(os.environ.get("LINGXING_CONFIG") or DEFAULT_LINGXING_CONFIG)
    if not path.exists():
        raise SystemExit(
            "[ERROR] 未找到领星配置。三条路任选：\n"
            "  ① 在「数据源与防关联设置」页为该公司录入领星 APP ID/Secret（写入独立 .datasource_secrets.env）\n"
            "  ② 在公司 config.yaml 的 lingxing 段填 enabled: true + app_id/app_secret/stores\n"
            f"  ③ 或用环境变量 LINGXING_CONFIG 指向配置文件（默认找 {path}）"
        )
    raw = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    cfg = raw.get("lingxing") or {}
    if not cfg.get("app_id") or not cfg.get("app_secret"):
        raise SystemExit(f"[ERROR] {path.name} 中 app_id/app_secret 为空")
    cfg["_path"] = str(path)
    cfg["_stores"] = raw.get("stores") or []
    return cfg


def get_token(cfg: dict) -> str:
    url = f"{cfg['base_url']}/api/auth-server/oauth/access-token"
    r = SESSION.post(url, params={"appId": cfg["app_id"], "appSecret": cfg["app_secret"]}, timeout=30)
    if r.status_code == 403:
        raise SystemExit(
            "403 IP 不在白名单（领星返回: %s）——去领星开放平台 open.lingxing.com 的"
            "「开发者中心 → 应用管理 → 编辑IP白名单」确认已保存本机出口 IP，保存后等 1-2 分钟再试。" % r.text.strip()[:120]
        )
    r.raise_for_status()
    data = r.json()
    if str(data.get("code")) not in ("200", "0"):
        raise SystemExit(f"[ERROR] 取 token 失败: code={data.get('code')} msg={data.get('msg')}")
    return data["data"]["access_token"]


def _aes_ecb_encrypt(text: str, key: str) -> str:
    k = key.encode("utf-8")
    if len(k) not in (16, 24, 32):
        raise SystemExit(f"[ERROR] appId 长度 {len(k)} 字节不是合法 AES 密钥长度——核对 app_id 是否复制完整")
    pad = 16 - len(text.encode()) % 16
    padded = text.encode() + bytes([pad]) * pad
    return base64.b64encode(AES.new(k, AES.MODE_ECB).encrypt(padded)).decode()


def _sign(params: dict, app_id: str) -> str:
    items = []
    for k in sorted(params):
        v = params[k]
        if v == "":
            continue
        if isinstance(v, (dict, list)):
            v = json.dumps(v, separators=(",", ":"), ensure_ascii=False, sort_keys=True)
        items.append(f"{k}={v}")
    return _aes_ecb_encrypt(hashlib.md5("&".join(items).encode()).hexdigest().upper(), app_id)


def call(cfg: dict, token: str, path: str, biz_params: dict | None = None) -> dict:
    common = {
        "app_key": cfg["app_id"],
        "access_token": token,
        "timestamp": str(int(time.time())),
    }
    sign_src = dict(biz_params or {})
    sign_src.update(common)
    common["sign"] = _sign(sign_src, cfg["app_id"])
    r = SESSION.post(f"{cfg['base_url']}{path}", params=common, json=biz_params or {}, timeout=60)
    r.raise_for_status()
    data = r.json()
    if str(data.get("code")) not in ("200", "0"):
        raise RuntimeError(f"接口 {path} 失败: code={data.get('code')} msg={data.get('msg')} body={str(data)[:200]}")
    return data


def paginate(cfg: dict, token: str, path: str, biz_params: dict, list_keys: tuple[str, ...]) -> list[dict]:
    """通用翻页：返回合并后的明细列表。list_keys 形如 ("data","list") 或 ("data","records")。"""
    rows: list[dict] = []
    offset = int(biz_params.get("offset") or 0)
    length = int(biz_params.get("length") or PAGE_SIZE)
    while True:
        params = dict(biz_params)
        params["offset"] = offset
        params["length"] = length
        data = call(cfg, token, path, params)
        node: Any = data
        for key in list_keys:
            node = (node or {}).get(key) if isinstance(node, dict) else None
        page = node or []
        rows.extend(page)
        total = int(data.get("total") or 0)
        offset += length
        if not page or (total and offset >= total) or len(page) < length:
            break
    return rows


def site_from_nickname(nickname: str) -> str:
    match = re.search(r"-([A-Za-z]{2})$", str(nickname or "").strip())
    return match.group(1).upper() if match else "未知站点"


def quarter_bounds(period_key: str) -> tuple[date, date]:
    parsed = parse_period({"period": period_key})
    if not parsed:
        raise SystemExit(f"[ERROR] 期间无法解析：{period_key}")
    year, quarter = parsed
    first_month = (quarter - 1) * 3 + 1
    start = date(year, first_month, 1)
    end = date(year, first_month + 2, calendar.monthrange(year, first_month + 2)[1])
    return start, end


def month_chunks(start: date, end: date) -> list[tuple[date, date]]:
    """结算汇总接口单次时间跨度 ≤90 天，按月切段。"""
    chunks = []
    cursor = start
    while cursor <= end:
        month_end = date(cursor.year, cursor.month, calendar.monthrange(cursor.year, cursor.month)[1])
        chunks.append((cursor, min(month_end, end)))
        cursor = date(cursor.year + (cursor.month == 12), cursor.month % 12 + 1, 1)
    return chunks


def fetch_settlements(cfg: dict, token: str, sid: int, start: date, end: date) -> list[dict]:
    rows: list[dict] = []
    for chunk_start, chunk_end in month_chunks(start, end):
        rows.extend(paginate(
            cfg, token, "/bd/sp/api/open/settlement/summary/list",
            {
                "sids": [sid],
                "dateType": 0,
                "startDate": chunk_start.strftime("%Y-%m-%d"),
                "endDate": chunk_end.strftime("%Y-%m-%d"),
            },
            ("data", "records"),
        ))
    return rows


def fetch_profit_msku(cfg: dict, token: str, sid: int, start: date, end: date) -> list[dict]:
    """亚马逊专用利润报表 /bd/profit/report/open/report/sku/list（多平台V2接口对本租户无数据）。
    日期按天双闭区间，单次最长跨 31 天 → 按月分段；sids 为数组。"""
    rows: list[dict] = []
    for chunk_start, chunk_end in month_chunks(start, end):
        rows.extend(paginate(
            cfg, token, "/bd/profit/report/open/report/sku/list",
            {
                "sids": [sid],
                "startDate": chunk_start.strftime("%Y-%m-%d"),
                "endDate": chunk_end.strftime("%Y-%m-%d"),
                "monthlyQuery": "false",  # 注意：bool 的 True/False 会导致签名校验失败（2001006），必须传字符串
                "orderStatus": "Disbursed",
            },
            ("data", "records"),
        ))
    return rows


def write_csv(path: Path, headers: list[str], rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def settlement_row(raw: dict) -> dict:
    """实测字段（2026Q2 真实数据核对）：sale.sale=销售额、refund.refund=退款（负数）、
    pay.pay=支出总额（负数）、pay.ad=广告费、pay.storage=仓储费；
    周期在 financialEventGroupStart/EndLocale；转账额 convertedTotalCurrencyAmount。"""
    sale = raw.get("sale") or {}
    refund = raw.get("refund") or {}
    pay = raw.get("pay") or {}
    transfer = raw.get("transfer") or {}
    return {
        "结算编号": raw.get("id"),
        "账单编号": raw.get("settlementId"),
        "店铺": raw.get("storeName") or raw.get("sid"),
        "状态": raw.get("processingStatus"),
        "转账状态": raw.get("fundTransferStatus"),
        "结算开始": str(raw.get("financialEventGroupStartLocale") or "")[:10],
        "结算结束": str(raw.get("financialEventGroupEndLocale") or "")[:10],
        "转账日期": str(raw.get("fundTransferDate") or "")[:10],
        "应收原币": raw.get("originalTotalCurrencyAmount") or 0,
        "应收币种": raw.get("originalTotalCurrencyCode"),
        "转账金额": raw.get("convertedTotalCurrencyAmount") or 0,
        "销售总额": sale.get("sale") or 0,
        "退款总额": refund.get("refund") or 0,
        "支出总额": pay.get("pay") or 0,
        "其中广告费": pay.get("ad") or 0,
        "其中仓储费": pay.get("storage") or 0,
        "回款金额": (transfer.get("transferAmount") or transfer.get("originalTotalCurrencyAmount")
                     or raw.get("convertedTotalCurrencyAmount") or 0),
    }


def profit_row(raw: dict) -> dict:
    """bd 利润报表实测字段：totalSalesAmount/totalSalesRefunds/platformFee/totalAdsCost/
    cgPriceTotal(采购)/cgTransportCostsTotal(头程)/grossProfit/grossRate。"""
    return {
        "结算日期": raw.get("postedDateLocale") or raw.get("postedDate"),
        "店铺": raw.get("storeName") or raw.get("sids"),
        "本地SKU": raw.get("localSku"),
        "ASIN": raw.get("asins"),
        "币种": raw.get("currencyCode"),
        "销量": raw.get("totalSalesQuantity"),
        "销售额": raw.get("totalSalesAmount"),
        "退款金额": raw.get("totalSalesRefunds"),
        "平台费": raw.get("platformFee"),
        "广告费": raw.get("totalAdsCost"),
        "FBA发货费": raw.get("fbaDeliveryFee"),
        "FBA仓储费": raw.get("totalStorageFee"),
        "采购成本": raw.get("cgPriceTotal"),
        "头程成本": raw.get("cgTransportCostsTotal"),
        "合计成本": raw.get("totalCost"),
        "毛利润": raw.get("grossProfit"),
        "毛利率": raw.get("grossRate"),
    }


def smoke(cfg: dict) -> None:
    token = get_token(cfg)
    data = call(cfg, token, "/erp/sc/data/seller/lists")
    sellers = data.get("data") or []
    print(f"[OK] 鉴权通过，店铺列表 {len(sellers)} 个：")
    for s in sellers[:10]:
        print(f"  sid={s.get('sid')} | {s.get('name') or s.get('seller_name')} | {s.get('marketplace') or s.get('country')}")


def main() -> None:
    parser = argparse.ArgumentParser(description="领星数据拉取器（结算汇总 + MSKU利润报表）")
    parser.add_argument("--period", help="如 2026Q2；不填用 config 当前期间")
    parser.add_argument("--smoke", action="store_true", help="只测鉴权与店铺列表")
    args = parser.parse_args()

    cfg = load_lingxing_config(ROOT)
    if args.smoke:
        smoke(cfg)
        return

    config = load_config(ROOT) or {}
    period_key = args.period or str(config.get("period") or "")
    if not period_key:
        raise SystemExit("[ERROR] 无法确定期间：config.yaml 缺 period，也未用 --period 指定")
    start, end = quarter_bounds(period_key)
    out_dir = ROOT / "站点数据" / "领星数据" / period_key
    stores = cfg["_stores"]
    if not stores:
        raise SystemExit(f"[ERROR] 领星配置 {cfg['_path']} 顶层没有 stores 店铺映射")

    token = get_token(cfg)
    cfg["_nickname_by_sid"] = {int(s.get("sid") or 0): str(s.get("nickname") or "") for s in stores}
    grand_settle = grand_profit = 0.0
    for store in stores:
        sid = int(store.get("sid") or 0)
        nickname = str(store.get("nickname") or "")
        site = site_from_nickname(nickname)
        print(f"—— {nickname}（sid={sid} → {site}）{start} ~ {end} ——")

        settlements = fetch_settlements(cfg, token, sid, start, end)
        settle_rows = [settlement_row(r) for r in settlements]
        settle_total = sum(float(r["转账金额"] or 0) for r in settle_rows)
        grand_settle += settle_total
        write_csv(out_dir / f"{site}-结算汇总.csv", list(settle_rows[0].keys()) if settle_rows else
                  ["结算编号", "账单编号", "店铺", "状态", "转账状态", "结算开始", "结算结束", "转账日期",
                   "应收原币", "应收币种", "转账金额", "销售总额", "退款总额", "支出总额", "其中广告费", "其中仓储费", "回款金额"],
                  settle_rows)
        (out_dir / f"{site}-结算汇总.json").write_text(
            json.dumps({"period": period_key, "sid": sid, "nickname": nickname, "range": [str(start), str(end)],
                        "count": len(settlements), "rows": settlements}, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"  [OK] 结算汇总 {len(settle_rows)} 个结算单，转账合计 {settle_total:,.2f}")

        profits = fetch_profit_msku(cfg, token, sid, start, end)
        profit_rows = [profit_row(r) for r in profits]
        profit_total = sum(float(r["毛利润"] or 0) for r in profit_rows)
        grand_profit += profit_total
        write_csv(out_dir / f"{site}-利润报表MSKU.csv", list(profit_rows[0].keys()) if profit_rows else
                  ["结算日期", "店铺", "本地SKU", "ASIN", "币种", "销量", "销售额", "退款金额", "平台费",
                   "广告费", "FBA发货费", "FBA仓储费", "采购成本", "头程成本", "合计成本", "毛利润", "毛利率"],
                  profit_rows)
        (out_dir / f"{site}-利润报表MSKU.json").write_text(
            json.dumps({"period": period_key, "sid": sid, "nickname": nickname, "range": [str(start), str(end)],
                        "count": len(profits), "rows": profits}, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"  [OK] 利润报表 {len(profit_rows)} 行 MSKU，毛利合计 {profit_total:,.2f}")

    print(f"[DONE] {out_dir}")
    print(f"[CHECK] 全店铺转账合计={grand_settle:,.2f}（对管道 Transfers） 毛利合计={grand_profit:,.2f}（领星口径，含采购/头程成本，仅供参考）")


if __name__ == "__main__":
    main()
