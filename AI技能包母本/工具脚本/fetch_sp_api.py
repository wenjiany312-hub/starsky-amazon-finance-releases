# -*- coding: utf-8 -*-
"""亚马逊 SP-API 拉取器（Beta）：拉结算报表 → 转成与手工导出同构的交易明细 CSV。

拉什么：
  Reports API 的 GET_V2_SETTLEMENT_REPORT_FLAT_FILE_V2（结算明细 TSV，
  与卖家后台「结算报告」同源）——覆盖订单/退款/服务费/仓储费等全部结算流水。

输出（在技能包根目录运行时）：
  站点数据/<站点>/交易明细表/<季度>/MonthlyUnifiedTransaction-YYYY-MM-SPAPI.csv
  + 同名 .source.json（记录报表ID、下载文档ID、未知金额类型告警，可溯源）

⚠ Beta 注意：
  - 转换按金额类型（amount-type）映射到统一交易明细的列；未知类型进 "other" 列
    并记录告警——首月务必与手工导出核对一次口径。
  - 同一月份「手工导出」与「SP-API 拉取」的文件并存会重复计入，脚本会警告。
  - 管道以列汇总计收支，税额落在独立税列（管道忽略），不进收入。

凭据（公司 config.yaml 的 sp_api 段）：
  enabled: true
  region: NA / EU / FE
  refresh_token / client_id / client_secret   # LWA 自授权应用
  aws_access_key / aws_secret_key             # IAM 用户密钥（SigV4 签名用）
  marketplace_id: ATVPDKIKX0DER
  site: 美国                                   # 站点数据/ 下的目录名

用法（在技能包根目录）：
  python 工具脚本/fetch_sp_api.py                 # 拉 config 当前季度
  python 工具脚本/fetch_sp_api.py --period 2026Q3
  python 工具脚本/fetch_sp_api.py --smoke         # 只测 LWA 鉴权
"""

from __future__ import annotations

import argparse
import csv
import gzip
import hashlib
import hmac
import io
import json
import sys
import time
import urllib.parse
from datetime import date, datetime, timezone
from pathlib import Path

import requests
import yaml

from fetch_lingxing import load_datasource_secrets, parse_env_file, quarter_bounds
from quarter_close import load_config


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
SESSION = requests.Session()

REGION_HOSTS = {
    "NA": ("sellingpartnerapi-na.amazon.com", "us-east-1"),
    "EU": ("sellingpartnerapi-eu.amazon.com", "eu-west-1"),
    "FE": ("sellingpartnerapi-fe.amazon.com", "us-west-2"),
}
LWA_TOKEN_URL = "https://api.amazon.com/auth/o2/token"
DEFAULT_REPORT_TYPE = "GET_V2_SETTLEMENT_REPORT_FLAT_FILE_V2"
POLL_INTERVAL = 10
POLL_MAX_WAIT = 600

# 统一交易明细 CSV 的列：前 13 列与手工导出一致（管道按列名读，多余列自动忽略），
# 末尾 4 个税列为 SP-API 转换专用——管道忽略税列，因此税额不进收入
COLUMNS = [
    "date/time", "settlement id", "type", "description", "total", "product sales",
    "shipping credits", "gift wrap credits", "promotional rebates", "selling fees",
    "fba fees", "other transaction fees", "other",
    "product sales tax", "shipping credits tax", "gift wrap credits tax", "promotional rebates tax",
]

# 结算报表 amount-type → 统一交易明细列（含 Refund 后缀的负数行落同一列，金额本身带负号）
AMOUNT_TYPE_COLUMN = {
    "Principal": "product sales",
    "PrincipalRefund": "product sales",
    "Tax": "product sales tax",
    "MarketplaceFacilitatorTax": "product sales tax",
    "ShippingCharge": "shipping credits",
    "ShippingChargeRefund": "shipping credits",
    "ShippingChargeTax": "shipping credits tax",
    "GiftWrapCredits": "gift wrap credits",
    "GiftWrapCreditsTax": "gift wrap credits tax",
    "PromotionalRebates": "promotional rebates",
    "PromotionalRebatesRefund": "promotional rebates",
    "PromotionalRebatesTax": "promotional rebates tax",
    "Commission": "selling fees",
    "CommissionRefund": "selling fees",
    "ServiceFee": "selling fees",
    "ServiceFeeRefund": "selling fees",
    "FulfillmentFee": "fba fees",
    "FulfillmentFeeRefund": "fba fees",
    "CommFBAPerUnit": "fba fees",
    "FBAPerUnitFulfillmentFee": "fba fees",
    "FBAStorageFee": "fba fees",
    "Rent": "other transaction fees",
    "RestockingFee": "other transaction fees",
    "ReturnShippingCharge": "other transaction fees",
    "LCStoreCreditFee": "other transaction fees",
    "Adjustment": "other",
    "Goodwill": "other",
    "LiquidationAmount": "other",
}

# 结算报表 transaction-type → 统一交易明细 type（管道按这些 type 识别 Transfer/广告等）
TRANSACTION_TYPE_MAP = {
    "Order": "Order",
    "Refund": "Refund",
    "ServiceFee": "Service Fee",
    "FBAInventoryFee": "FBA Inventory Fee",
    "Adjustment": "Adjustment",
    "Liquidation": "Liquidations",
    "Liquidations": "Liquidations",
    "Transfer": "Transfer",
    "GuaranteeClaim": "GuaranteeClaim",
    "Chargeback": "Chargeback",
}

MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


# ---------------- 配置 ----------------

def _load_starsky_sp_api_pointer() -> dict | None:
    """回退读取本机 ~/.starsky-antigravity/config/sp_api_config*.yaml（纯 LWA，免 AWS Key）。"""
    cfg_dir = Path.home() / ".starsky-antigravity" / "config"
    if not cfg_dir.exists():
        return None
    for name in ("sp_api_config.yaml", "sp_api_config_us.yaml", "sp_api_config_uk.yaml"):
        candidate = cfg_dir / name
        if not candidate.exists():
            continue
        try:
            raw = yaml.safe_load(candidate.read_text(encoding="utf-8")) or {}
        except Exception:
            continue
        cred_ref = str(raw.get("credential_file") or "").strip()
        env_map: dict[str, str] = {}
        if cred_ref:
            cred_path = Path(cred_ref)
            if not cred_path.is_absolute():
                cred_path = (candidate.parent / cred_path).resolve()
            env_map = parse_env_file(cred_path)
        client_id = env_map.get(str(raw.get("client_id_env") or "SP_CLIENT_ID"), "")
        client_secret = env_map.get(str(raw.get("client_secret_env") or "SP_CLIENT_SECRET"), "")
        refresh_token = env_map.get(str(raw.get("refresh_token_env") or "SP_REFRESH_TOKEN"), "")
        marketplace_id = env_map.get(str(raw.get("marketplace_id_env") or "SP_MARKETPLACE_ID"), "") or str(raw.get("marketplace_id") or "")
        country = str(raw.get("expected_country") or "US").upper()
        site_map = {"US": "美国", "UK": "英国", "GB": "英国", "DE": "德国", "AU": "澳洲", "JP": "日本"}
        if refresh_token and client_id and client_secret and marketplace_id:
            return {
                "enabled": True,
                "region": str(raw.get("region") or "NA").upper(),
                "refresh_token": refresh_token,
                "client_id": client_id,
                "client_secret": client_secret,
                "aws_access_key": "",
                "aws_secret_key": "",
                "marketplace_id": marketplace_id,
                "site": site_map.get(country, "美国"),
                "_source": str(candidate),
            }
    return None


def load_sp_api_config(root: Path | None = None) -> dict:
    root = root or ROOT
    company_cfg = load_config(root) or {}
    ds = company_cfg.get("data_sources") or {}
    if ds.get("anti_association_lock") is True or ds.get("official_amazon_api_enabled") is False:
        raise SystemExit(
            "[BLOCKED-防关联安全锁] 当前店铺已启用多店铺防关联保护锁，禁止在本机直连亚马逊官方 SP-API！"
            "请改用独立电脑/安全环境手工导出报表粘贴进投喂目录，或通过第三方 ERP 端口接入。"
        )

    cfg = company_cfg.get("sp_api") or {}
    if not cfg.get("enabled"):
        secrets = load_datasource_secrets(root)
        if secrets.get("SP_REFRESH_TOKEN") and secrets.get("SP_CLIENT_ID") and secrets.get("SP_CLIENT_SECRET"):
            cfg = {
                "enabled": True,
                "region": secrets.get("SP_REGION") or "NA",
                "refresh_token": secrets["SP_REFRESH_TOKEN"],
                "client_id": secrets["SP_CLIENT_ID"],
                "client_secret": secrets["SP_CLIENT_SECRET"],
                "aws_access_key": "",
                "aws_secret_key": "",
                "marketplace_id": secrets.get("SP_MARKETPLACE_ID") or "ATVPDKIKX0DER",
                "site": secrets.get("SP_SITE") or "美国",
                "_source": str(root / ".datasource_secrets.env"),
            }
        elif ds.get("allow_machine_global_credentials", True):
            fallback = _load_starsky_sp_api_pointer()
            if fallback is not None:
                cfg = fallback
    if not cfg.get("enabled"):
        raise SystemExit(
            "[ERROR] config.yaml 的 sp_api 段未启用（enabled: false），且未找到该店铺独立 SP-API 凭据或可用本机指针配置。\n"
            "请在「数据源与防关联设置」录入或填写：refresh_token / client_id / client_secret / marketplace_id / site（纯 LWA 即可）。"
        )
    missing = [k for k in ("refresh_token", "client_id", "client_secret", "marketplace_id", "site") if not str(cfg.get(k) or "").strip()]
    if missing:
        raise SystemExit(f"[ERROR] sp_api 段缺少字段：{', '.join(missing)}")
    region = str(cfg.get("region") or "NA").upper()
    if region not in REGION_HOSTS:
        raise SystemExit(f"[ERROR] sp_api.region 只支持 {'/'.join(REGION_HOSTS)}，当前 {region}")
    cfg["region"] = region
    cfg.setdefault("aws_access_key", "")
    cfg.setdefault("aws_secret_key", "")
    return cfg


# ---------------- HTTP（模块级函数，测试可 monkeypatch） ----------------

def _post(url: str, *, headers=None, data=None, json_body=None, timeout: int = 60):
    return SESSION.post(url, headers=headers, data=data, json=json_body, timeout=timeout)


def _get(url: str, *, headers=None, timeout: int = 60):
    return SESSION.get(url, headers=headers, timeout=timeout)


def _download(url: str) -> bytes:
    r = _get(url, timeout=120)
    r.raise_for_status()
    return r.content


def _retry(call, *args, **kwargs):
    """429/5xx 指数退避重试（SP-API 限流友好）。"""
    last: Exception | None = None
    for attempt in range(4):
        try:
            return call(*args, **kwargs)
        except requests.HTTPError as e:
            code = e.response.status_code if e.response is not None else 0
            if code in (429, 500, 503) and attempt < 3:
                last = e
                time.sleep(2 ** attempt + 1)
                continue
            raise
    raise last  # pragma: no cover


# ---------------- 鉴权与签名 ----------------

def lwa_token(cfg: dict) -> str:
    data = _retry(
        _post, LWA_TOKEN_URL,
        data={
            "grant_type": "refresh_token",
            "refresh_token": cfg["refresh_token"],
            "client_id": cfg["client_id"],
            "client_secret": cfg["client_secret"],
        },
    )
    if data.status_code != 200:
        raise SystemExit(f"[ERROR] LWA 取 token 失败 HTTP {data.status_code}: {data.text[:200]}")
    token = data.json().get("access_token")
    if not token:
        raise SystemExit("[ERROR] LWA 响应里没有 access_token")
    return token


def _hmac(key: bytes, msg: str) -> bytes:
    return hmac.new(key, msg.encode("utf-8"), hashlib.sha256).digest()


def sigv4_headers(method: str, url: str, body: str, region: str, access_key: str,
                  secret_key: str, lwa_access_token: str, now: datetime | None = None) -> dict:
    """AWS SigV4（service=execute-api）。返回实际要发的请求头（host 只进签名不上送）。"""
    u = urllib.parse.urlparse(url)
    host = u.hostname
    path = urllib.parse.quote(u.path or "/", safe="/-._~")
    now = now or datetime.now(timezone.utc)
    amz_date = now.strftime("%Y%m%dT%H%M%SZ")
    datestamp = now.strftime("%Y%m%d")
    payload_hash = hashlib.sha256(body.encode("utf-8")).hexdigest()

    canonical_headers = (
        f"content-type:application/json\n"
        f"host:{host}\n"
        f"x-amz-access-token:{lwa_access_token}\n"
        f"x-amz-date:{amz_date}\n"
    )
    signed_headers = "content-type;host;x-amz-access-token;x-amz-date"
    canonical_request = "\n".join([method, path, "", canonical_headers, signed_headers, payload_hash])
    scope = f"{datestamp}/{region}/execute-api/aws4_request"
    string_to_sign = "\n".join([
        "AWS4-HMAC-SHA256", amz_date, scope,
        hashlib.sha256(canonical_request.encode("utf-8")).hexdigest(),
    ])
    key = _hmac(_hmac(_hmac(_hmac(f"AWS4{secret_key}".encode(), datestamp), region), "execute-api"), "aws4_request")
    signature = hmac.new(key, string_to_sign.encode("utf-8"), hashlib.sha256).hexdigest()
    return {
        "Authorization": (f"AWS4-HMAC-SHA256 Credential={access_key}/{scope}, "
                          f"SignedHeaders={signed_headers}, Signature={signature}"),
        "x-amz-date": amz_date,
        "x-amz-access-token": lwa_access_token,
        "Content-Type": "application/json",
    }


def api_call(cfg: dict, token: str, method: str, path: str, json_body: dict | None = None) -> dict:
    host, region = REGION_HOSTS[cfg["region"]]
    url = f"https://{host}{path}"
    body = json.dumps(json_body or {}, separators=(",", ":"))
    if str(cfg.get("aws_access_key") or "").strip() and str(cfg.get("aws_secret_key") or "").strip():
        headers = sigv4_headers(method, url, body, region, cfg["aws_access_key"], cfg["aws_secret_key"], token)
    else:
        # 现代 SP-API（2023+）仅需 LWA x-amz-access-token，无需 AWS IAM SigV4
        headers = {
            "x-amz-access-token": token,
            "Content-Type": "application/json",
        }
    r = _retry(_post if method == "POST" else _get, url, headers=headers, json_body=json_body if method == "POST" else None)
    if r.status_code == 403:
        raise SystemExit(f"[ERROR] SP-API 403：核对 LWA refresh_token/权限与 IAM 密钥。响应：{r.text[:200]}")
    if r.status_code >= 400:
        raise SystemExit(f"[ERROR] SP-API {r.status_code} {path}：{r.text[:300]}")
    if not r.content:
        return {}
    return r.json()


# ---------------- 报表流程 ----------------

def create_settlement_report(cfg: dict, token: str, start: date, end: date) -> str:
    data = api_call(cfg, token, "POST", "/reports/2021-06-30/reports", {
        "reportType": str(cfg.get("report_type") or DEFAULT_REPORT_TYPE),
        "marketplaceIds": [cfg["marketplace_id"]],
        "dataStartTime": f"{start.isoformat()}T00:00:00Z",
        "dataEndTime": f"{end.isoformat()}T23:59:59Z",
    })
    report_id = data.get("reportId")
    if not report_id:
        raise SystemExit(f"[ERROR] 创建报表未返回 reportId：{str(data)[:200]}")
    return report_id


def wait_report(cfg: dict, token: str, report_id: str) -> str:
    deadline = time.time() + POLL_MAX_WAIT
    while True:
        data = api_call(cfg, token, "GET", f"/reports/2021-06-30/reports/{report_id}")
        status = str(data.get("processingStatus") or "")
        if status in ("DONE", "REPORT_COMPLETED"):
            doc_id = data.get("reportDocumentId")
            if not doc_id:
                raise SystemExit("[ERROR] 报表 DONE 但缺少 reportDocumentId")
            return str(doc_id)
        if status in ("CANCELLED", "FATAL"):
            raise SystemExit(f"[ERROR] 报表 {status}：{str(data)[:300]}")
        if time.time() > deadline:
            raise SystemExit(f"[ERROR] 等待报表超时（{POLL_MAX_WAIT}s），status={status}——稍后重跑即可续查")
        time.sleep(POLL_INTERVAL)


def download_document(cfg: dict, token: str, doc_id: str) -> bytes:
    data = api_call(cfg, token, "GET", f"/reports/2021-06-30/documents/{doc_id}")
    url = data.get("url")
    if not url:
        raise SystemExit(f"[ERROR] 文档信息缺少 url：{str(data)[:200]}")
    content = _download(url)
    if str(data.get("compressionAlgorithm") or "").upper() == "GZIP":
        content = gzip.decompress(content)
    return content


# ---------------- 结算 TSV → 统一交易明细 CSV ----------------

def parse_flat_file(content: bytes) -> list[dict]:
    text = content.decode("utf-8-sig", errors="replace")
    reader = csv.DictReader(io.StringIO(text), delimiter="\t")
    rows = []
    for raw in reader:
        raw = { (k or "").strip().lower(): (v or "").strip() for k, v in raw.items() }
        if not any(raw.values()):
            continue
        rows.append(raw)
    return rows


def _unify_date(posted: str) -> str:
    """2026-04-02 → Apr 2, 2026 12:00:00 AM（管道按这个格式识别月份）。"""
    dt = datetime.fromisoformat(posted)
    return f"{MONTH_ABBR[dt.month - 1]} {dt.day}, {dt.year} 12:00:00 AM"


def convert_rows(rows: list[dict]) -> tuple[dict[str, list[list[str]]], list[str]]:
    """结算报表行 → 按月分组的统一交易明细行。

    金额守恒：每条原始金额恰好落进一个列；未知 amount-type 落 "other" 并记录告警。
    分组粒度 = 月 × 交易类型 × 订单 × 金额说明（管道按列汇总，粒度不影响合计）。
    """
    warnings: list[str] = []
    months: dict[str, dict[tuple, dict]] = {}
    for raw in rows:
        posted = raw.get("posted-date") or raw.get("posted-date-time") or ""
        try:
            dt = datetime.fromisoformat(posted[:19])
        except ValueError:
            warnings.append(f"无法解析 posted-date，行跳过：{posted!r}")
            continue
        month_key = f"{dt.year}-{dt.month:02d}"
        tx_type_raw = raw.get("transaction-type") or ""
        tx_type = TRANSACTION_TYPE_MAP.get(tx_type_raw, tx_type_raw)
        if tx_type == "Transfer":
            continue  # 结算报表不含转账行；回款走万里汇/银行口径
        amount_type = raw.get("amount-type") or ""
        column = AMOUNT_TYPE_COLUMN.get(amount_type)
        if column is None:
            if amount_type:
                warnings.append(f"未知 amount-type {amount_type!r}（计入 other 列）")
            column = "other"
        try:
            amount = float(raw.get("amount") or 0)
        except ValueError:
            warnings.append(f"金额无法解析：{raw.get('amount')!r}")
            continue
        group_key = (tx_type, raw.get("order-id") or raw.get("shipment-id") or "",
                     raw.get("amount-description") or "")
        month = months.setdefault(month_key, {})
        group = month.setdefault(group_key, {
            "settlement": raw.get("settlement-id") or "",
            "date": _unify_date(posted),
            "desc": raw.get("amount-description") or "",
            "cols": {c: 0.0 for c in COLUMNS[4:]},
        })
        group["cols"][column] += amount

    out: dict[str, list[list[str]]] = {}
    for month_key, groups in months.items():
        lines = []
        for (tx_type, _oid, _desc), g in groups.items():
            cols = g["cols"]
            total = sum(cols.values())
            row = [g["date"], g["settlement"], tx_type, g["desc"], f"{total:.2f}"]
            row += [f"{cols[c]:.2f}" for c in COLUMNS[5:]]
            lines.append(row)
        lines.sort(key=lambda r: (r[0], r[1], r[3]))
        out[month_key] = lines
    return out, warnings


def write_month_files(base_dir: Path, months: dict[str, list[list[str]]], meta: dict) -> list[Path]:
    base_dir.mkdir(parents=True, exist_ok=True)
    written = []
    for month_key, lines in sorted(months.items()):
        path = base_dir / f"MonthlyUnifiedTransaction-{month_key}-SPAPI.csv"
        collisions = [p.name for p in base_dir.glob(f"MonthlyUnifiedTransaction-{month_key}*.csv") if not p.name.endswith("-SPAPI.csv")]
        if collisions:
            print(f"  [WARN] {month_key} 月份已有手工导出 {collisions}——两种来源并存会重复计入，请删除其一")
        with path.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(COLUMNS)
            writer.writerows(lines)
        (path.with_suffix(".source.json")).write_text(
            json.dumps({**meta, "month": month_key, "rows": len(lines)}, ensure_ascii=False, indent=2),
            encoding="utf-8")
        written.append(path)
    return written


def smoke(cfg: dict) -> None:
    token = lwa_token(cfg)
    print(f"[OK] LWA 鉴权通过（token 前 8 位 {token[:8]}…）。SP-API 链路就绪。")


def main() -> None:
    parser = argparse.ArgumentParser(description="SP-API 结算报表拉取器（Beta）")
    parser.add_argument("--period", help="如 2026Q3；不填用 config 当前期间")
    parser.add_argument("--smoke", action="store_true", help="只测 LWA 鉴权")
    args = parser.parse_args()

    cfg = load_sp_api_config(ROOT)
    if args.smoke:
        smoke(cfg)
        return

    company_cfg = load_config(ROOT) or {}
    period_key = args.period or str(company_cfg.get("period") or "")
    if not period_key:
        raise SystemExit("[ERROR] 无法确定期间：config.yaml 缺 period，也未用 --period 指定")
    start, end = quarter_bounds(period_key)
    site = str(cfg["site"])
    print(f"== SP-API 结算报表拉取 · {site} · {start} ~ {end} ==")

    token = lwa_token(cfg)
    report_id = create_settlement_report(cfg, token, start, end)
    print(f"  报表 {report_id} 已提交，等待生成…")
    doc_id = wait_report(cfg, token, report_id)
    content = download_document(cfg, token, doc_id)
    rows = parse_flat_file(content)
    months, warnings = convert_rows(rows)
    if not months:
        print("[WARN] 报表里没有可用行（该期间可能尚无结算单）")
        return
    out_dir = ROOT / "站点数据" / site / "交易明细表" / period_key
    meta = {
        "origin": "sp_api",
        "report_type": str(cfg.get("report_type") or DEFAULT_REPORT_TYPE),
        "report_id": report_id,
        "document_id": doc_id,
        "period": period_key,
        "marketplace_id": cfg["marketplace_id"],
        "warnings": warnings,
    }
    written = write_month_files(out_dir, months, meta)
    for path in written:
        print(f"  [OK] {path.relative_to(ROOT)}（{sum(1 for _ in csv.reader(open(path, encoding='utf-8-sig')))-1} 行）")
    for w in sorted(set(warnings))[:10]:
        print(f"  [WARN] {w}")
    if warnings:
        print(f"  [WARN] 告警共 {len(warnings)} 条（详见 .source.json）——Beta 转换请首月与手工导出核对")
    print(f"[DONE] {out_dir}")


if __name__ == "__main__":
    main()
