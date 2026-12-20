# -*- coding: utf-8 -*-
"""CFETS 人民币汇率中间价解析与同步确认工具。

支持：
1. 解析 国内数据/汇率资料/<季度>/ 下的《人民币汇率中间价》Excel（Sheet0）；
2. 计算各币种（USD/GBP/EUR/AUD/CAD/MXN）逐日值与月度交易日算术平均价；
3. 支持 --preview 输出结构化 JSON 预览，--apply 经用户确认后写入 config.yaml 的 rates.monthly。
"""

from __future__ import annotations

import argparse
from datetime import date, datetime
import json
import re
import sys
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

import pandas as pd
import yaml

from quarter_close import QUARTER_MONTHS, load_config, parse_period

if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path.cwd()
CFETS_HISTORY_URL = "https://www.chinamoney.com.cn/ags/ms/cm-u-bk-ccpr/CcprHisNew"
CURRENCY_COLUMNS = {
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
CFETS_EXCEL_LABELS = {
    "USD": "美元(USD/CNY)",
    "GBP": "英镑(GBP/CNY)",
    "EUR": "欧元(EUR/CNY)",
    "AUD": "澳元(AUD/CNY)",
    "CAD": "加元(CAD/CNY)",
    "JPY": "日元(JPY/CNY)",
    "SGD": "新加坡元(SGD/CNY)",
    "MXN": "墨西哥比索(MXN/CNY)",
    "AED": "阿联酋迪拉姆(AED/CNY)",
    "SAR": "沙特里亚尔(SAR/CNY)",
    "PLN": "兹罗提(PLN/CNY)",
    "SEK": "瑞典克朗(SEK/CNY)",
    "TRY": "土耳其里拉(TRY/CNY)",
    "HKD": "港元(HKD/CNY)",
}


def find_rate_files(root: Path, period_key: str) -> list[Path]:
    rate_dir = root / "国内数据" / "汇率资料" / period_key
    if not rate_dir.exists():
        return []
    return sorted(p for p in rate_dir.iterdir() if p.is_file() and p.suffix.lower() in {".xls", ".xlsx"} and not p.name.startswith("~$"))


def extract_rates_from_excel(path: Path, year: int, quarter: int) -> dict[str, Any]:
    """解析外汇局/CFETS 中间价 Excel，返回逐日记录与月度算术均值。"""
    df = pd.read_excel(path)
    if df.empty:
        return {"source_file": path.name, "daily": [], "monthly": {}}

    date_col = next((c for c in df.columns if "日期" in str(c) or "date" in str(c).lower()), df.columns[0])
    col_map: dict[str, str] = {}
    for cur, tokens in CURRENCY_COLUMNS.items():
        for col in df.columns:
            col_text = str(col).strip()
            if any(tok in col_text for tok in tokens):
                col_map[cur] = col
                break

    target_months = {f"{year}-{m:02d}" for m in QUARTER_MONTHS[quarter]}
    monthly_buckets: dict[str, dict[str, list[float]]] = {cur: {} for cur in col_map}
    daily_rows: list[dict[str, Any]] = []

    for _, row in df.iterrows():
        raw_date = row.get(date_col)
        if pd.isna(raw_date):
            continue
        parsed_dt = pd.to_datetime(raw_date, errors="coerce")
        if pd.isna(parsed_dt):
            continue
        m_key = parsed_dt.strftime("%Y-%m")
        if m_key not in target_months:
            continue
        item: dict[str, Any] = {"date": parsed_dt.strftime("%Y-%m-%d"), "month": m_key}
        for cur, col in col_map.items():
            val = pd.to_numeric(row.get(col), errors="coerce")
            if pd.isna(val) or float(val) <= 0:
                continue
            rate = float(val)
            # 外汇局 Excel 常见单位：美元/英镑/欧元为每 100 外币折算人民币，若大于 20 则除以 100
            if cur in {"USD", "GBP", "EUR", "AUD", "CAD"} and rate > 20:
                rate = round(rate / 100.0, 6)
            elif cur == "JPY" and rate > 1:
                rate = round(rate / 100.0, 6)
            item[cur] = round(rate, 4)
            monthly_buckets[cur].setdefault(m_key, []).append(rate)
        if len(item) > 2:
            daily_rows.append(item)

    monthly_summary: dict[str, dict[str, Any]] = {}
    for cur, m_dict in monthly_buckets.items():
        if not m_dict:
            continue
        monthly_summary[cur] = {}
        for m_key in sorted(m_dict):
            vals = m_dict[m_key]
            monthly_summary[cur][m_key] = {
                "avg": round(sum(vals) / len(vals), 4),
                "trading_days": len(vals),
                "min": round(min(vals), 4),
                "max": round(max(vals), 4),
            }

    return {
        "source_file": path.name,
        "daily": sorted(daily_rows, key=lambda r: r["date"]),
        "monthly": monthly_summary,
    }


def collect_quarter_rates(root: Path, period_key: str) -> dict[str, Any]:
    parsed = parse_period({"period": period_key})
    if not parsed:
        raise ValueError(f"无法解析期间：{period_key}")
    year, quarter = parsed
    files = find_rate_files(root, period_key)
    extracted = [extract_rates_from_excel(f, year, quarter) for f in files]
    merged_monthly: dict[str, dict[str, Any]] = {}
    daily: list[dict[str, Any]] = []
    sources: list[str] = []
    for item in extracted:
        sources.append(item["source_file"])
        daily.extend(item["daily"])
        for cur, months in item["monthly"].items():
            merged_monthly.setdefault(cur, {}).update(months)
    return {
        "period": period_key,
        "sources": sources,
        "monthly": merged_monthly,
        "daily": daily,
    }


def apply_rates_to_config(root: Path, period_key: str, monthly_rates: dict[str, dict[str, float]]) -> Path:
    cfg_path = root / "config.yaml"
    data = yaml.safe_load(cfg_path.read_text(encoding="utf-8")) or {}
    rates_sec = data.setdefault("rates", {})
    monthly_sec = rates_sec.setdefault("monthly", {})
    for cur, months in monthly_rates.items():
        monthly_sec.setdefault(cur, {}).update({m: round(float(v), 5 if float(v) < 0.2 else 4) for m, v in months.items()})
    cfg_path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")
    return cfg_path


def _parse_cfets_pair_rate(pair_label: str, raw_value: Any) -> tuple[str, float] | None:
    """将 CFETS 货币对名称与原始值换算为「1 单位外币折合人民币」标准中间价。"""
    text = str(pair_label or "").strip().upper()
    try:
        val = float(str(raw_value or "").replace(",", "").strip())
    except ValueError:
        return None
    if val <= 0:
        return None

    m_100 = re.match(r"^100([A-Z]{3})/CNY$", text)
    if m_100:
        return m_100.group(1), round(val / 100.0, 6)

    m_direct = re.match(r"^([A-Z]{3})/CNY$", text)
    if m_direct:
        return m_direct.group(1), round(val, 6)

    m_inverse = re.match(r"^CNY/([A-Z]{3})$", text)
    if m_inverse:
        return m_inverse.group(1), round(1.0 / val, 6)

    return None


def parse_cfets_payload(payload: dict[str, Any]) -> list[dict[str, Any]]:
    """解析中国货币网 CcprHisNew 接口响应为按日期升序排列的标准逐日汇率列表。"""
    head = list(((payload.get("data") or {}).get("head")) or [])
    records = list(payload.get("records") or [])
    rows: list[dict[str, Any]] = []
    for rec in records:
        rec_date = str(rec.get("date") or "").strip()
        values = list(rec.get("values") or [])
        if not rec_date or len(values) != len(head):
            continue
        item: dict[str, Any] = {"日期": rec_date}
        for pair_label, raw_val in zip(head, values):
            parsed = _parse_cfets_pair_rate(pair_label, raw_val)
            if not parsed:
                continue
            cur, norm_rate = parsed
            if cur in CURRENCY_COLUMNS:
                item[cur] = norm_rate
        if len(item) > 1:
            rows.append(item)
    return sorted(rows, key=lambda r: r["日期"])


def _quarter_date_bounds(year: int, quarter: int) -> tuple[date, date]:
    start_m = QUARTER_MONTHS[quarter][0]
    end_m = QUARTER_MONTHS[quarter][-1]
    start_d = date(year, start_m, 1)
    if end_m == 12:
        end_d = date(year, 12, 31)
    else:
        from datetime import timedelta
        end_d = date(year, end_m + 1, 1) - timedelta(days=1)
    return start_d, min(end_d, date.today())


def fetch_cfets_online(root: Path, period_key: str, *, timeout: int = 20) -> dict[str, Any]:
    """从中国货币网官方接口拉取指定季度的 CFETS 人民币汇率中间价并落盘留档 Excel。"""
    parsed = parse_period({"period": period_key})
    if not parsed:
        raise ValueError(f"无法解析期间：{period_key}")
    year, quarter = parsed
    start_d, end_d = _quarter_date_bounds(year, quarter)
    if start_d > end_d:
        raise ValueError(f"期间 {period_key} 起始日期 {start_d} 晚于今日 {date.today()}，尚无官方公布汇率")

    all_rows: list[dict[str, Any]] = []
    head_cols: list[str] = []
    page = 1
    while True:
        body = urllib.parse.urlencode({
            "startDate": start_d.isoformat(),
            "endDate": end_d.isoformat(),
            "pageNum": str(page),
            "pageSize": "100",
        }).encode("utf-8")
        req = urllib.request.Request(
            CFETS_HISTORY_URL,
            data=body,
            headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
                "Referer": "https://www.chinamoney.com.cn/chinese/bkccpr/",
            },
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
        if not head_cols:
            head_cols = list(((payload.get("data") or {}).get("head")) or [])
        page_rows = parse_cfets_payload(payload)
        all_rows.extend(page_rows)
        page_total = int(((payload.get("data") or {}).get("pageTotal")) or 1)
        if page >= page_total or not page_rows:
            break
        page += 1

    if not all_rows:
        raise RuntimeError(f"中国货币网未返回 {period_key} ({start_d}~{end_d}) 的汇率记录")

    # 按日期去重升序并写入标准留档 Excel，保证离线可审计、可重复提取
    deduped = {r["日期"]: r for r in all_rows}
    ordered_rows = [deduped[k] for k in sorted(deduped)]
    ordered_curs = [cur for cur in CURRENCY_COLUMNS if any(cur in r for r in ordered_rows)]
    df_rows = []
    for row in ordered_rows:
        record: dict[str, Any] = {"日期": row["日期"]}
        for cur in ordered_curs:
            record[CFETS_EXCEL_LABELS.get(cur, cur)] = row.get(cur)
        df_rows.append(record)

    rate_dir = root / "国内数据" / "汇率资料" / period_key
    rate_dir.mkdir(parents=True, exist_ok=True)
    out_path = rate_dir / f"CFETS官方在线拉取_{period_key}人民币汇率中间价.xlsx"
    pd.DataFrame(df_rows).to_excel(out_path, index=False, sheet_name="Sheet0")

    summary = collect_quarter_rates(root, period_key)
    summary["fetched_online"] = True
    summary["fetched_days"] = len(ordered_rows)
    summary["saved_file"] = str(out_path)
    summary["date_range"] = f"{start_d.isoformat()} ~ {end_d.isoformat()}"
    summary["source_url"] = CFETS_HISTORY_URL
    summary["fetched_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="CFETS 人民币汇率中间价解析与同步工具")
    parser.add_argument("--period", help="期间如 2026Q3")
    parser.add_argument("--preview", action="store_true", help="输出 JSON 预览")
    parser.add_argument("--fetch-online", action="store_true", help="从中国货币网官网在线拉取中间价并留档 Excel")
    parser.add_argument("--apply", action="store_true", help="将提取的月均汇率写入 config.yaml")
    args = parser.parse_args()

    cfg = load_config(ROOT) or {}
    period_key = args.period or str(cfg.get("period") or "")
    if not period_key:
        raise SystemExit("[ERROR] 未指定期间且 config.yaml 缺少 period")

    result = fetch_cfets_online(ROOT, period_key) if args.fetch_online else collect_quarter_rates(ROOT, period_key)
    if args.apply and result["monthly"]:
        to_write = {cur: {m: info["avg"] for m, info in months.items()} for cur, months in result["monthly"].items()}
        apply_rates_to_config(ROOT, period_key, to_write)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
