# -*- coding: utf-8 -*-
"""Create a sanitized public-share copy of this finance skill pack."""

from __future__ import annotations

import argparse
import os
import re
import shutil
import sys
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
TEXT_SUFFIXES = {".md", ".txt", ".py", ".mjs", ".yaml", ".yml", ".html", ".json"}
DATA_ROOTS = {"站点数据", "国内数据", "测试数据"}
RAW_DATA_SUFFIXES = {".csv", ".xls", ".xlsx", ".pdf", ".zip", ".png", ".jpg", ".jpeg"}
SKIP_DIRS = {"__pycache__", "node_modules", ".git", ".venv", "venv", ".mypy_cache"}
GENERATED_PRIVATE_KEYWORDS = {"国内对公流水", "信用卡", "万里汇", "财务外包交付包", "财务外包数据汇总表"}


def load_privacy_rules(config_path: Path | None = None) -> tuple[set[str], dict[str, str]]:
    """从 config.yaml 的 privacy 段读取敏感词表（唯一权威来源）。

    privacy.sensitive_tokens 支持两种写法：
    - 映射：{示例贸易: 示例贸易, SampleStore: SampleStore}  —— 键=敏感词，值=替换词
    - 列表：[示例贸易, ...] 配合 privacy.replacements 同名映射；都没有则替换为 "***"
    config 缺失时返回空表并在生成时报错——绝不在敏感词未配置的情况下打脱敏包。
    """
    path = config_path or (ROOT / "config.yaml")
    tokens: set[str] = set()
    replacements: dict[str, str] = {}
    try:
        import yaml

        config = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except Exception:
        return tokens, replacements
    privacy = config.get("privacy") or {}
    entries = privacy.get("sensitive_tokens") or []
    fallback = str(privacy.get("fallback_replacement") or "***")
    if isinstance(entries, dict):
        for token, repl in entries.items():
            token = str(token).strip()
            if token:
                tokens.add(token)
                replacements[token] = str(repl).strip() or fallback
    elif isinstance(entries, list):
        extra = privacy.get("replacements") or {}
        for token in entries:
            token = str(token).strip()
            if token:
                tokens.add(token)
                replacements[token] = str(extra.get(token) or fallback)
    return tokens, replacements


SENSITIVE_TOKENS, REPLACEMENTS = load_privacy_rules()


FINANCIAL_KEYS = (
    "income",
    "profit",
    "purchase_cost",
    "ad_fee",
    "platform_fee",
    "labor",
    "worldfirst_fee",
    "creditcard_fee",
    "vat",
    "cost_total",
    "official_net_income",
    "official_platform_fees",
    "self_income",
    "self_fee_total",
    "diff_official_net_vs_self_income",
    "diff_official_fee_vs_self_fee",
    "profit_impact",
)


def money(value: str) -> float:
    text = value.replace(",", "").replace("¥", "").replace("$", "").replace("£", "").replace("€", "").strip()
    try:
        return float(text)
    except ValueError:
        return 0.0


def anonymize_amount(value: float) -> float:
    sign = -1 if value < 0 else 1
    masked = abs(value) * 0.37 + 123.45
    return round(sign * masked, 2)


def format_amount(value: float, with_comma: bool = True) -> str:
    return f"{value:,.2f}" if with_comma else f"{value:.2f}"


def sanitize_money_strings(text: str) -> str:
    def repl_currency(match: re.Match[str]) -> str:
        symbol = match.group(1)
        amount = anonymize_amount(money(match.group(2)))
        return f"{symbol}{format_amount(amount)}"

    text = re.sub(r"([¥$£€])(-?\d[\d,]*\.\d{2})", repl_currency, text)

    def repl_comma_amount(match: re.Match[str]) -> str:
        amount = anonymize_amount(money(match.group(0)))
        return format_amount(amount)

    text = re.sub(r"(?<![\w.-])-?\d{1,3}(?:,\d{3})+\.\d{2}(?![\w.-])", repl_comma_amount, text)

    key_pattern = "|".join(re.escape(key) for key in FINANCIAL_KEYS)

    def repl_json_amount(match: re.Match[str]) -> str:
        prefix = match.group(1)
        amount = anonymize_amount(money(match.group(2)))
        return f"{prefix}{format_amount(amount, with_comma=False)}"

    return re.sub(rf'("(?:{key_pattern})"\s*:\s*)(-?\d+(?:\.\d+)?)', repl_json_amount, text)


def remove_private_report_links(text: str) -> str:
    private = r"(?:\.xlsx|\.zip|国内对公流水|信用卡|万里汇|财务外包交付包)"
    text = re.sub(rf"\s*<li>\s*<a href=\"[^\"]*{private}[^\"]*\">.*?</a>\s*</li>\s*", "\n", text, flags=re.S)
    text = re.sub(rf"<a href=\"[^\"]*{private}[^\"]*\">.*?</a>", "", text, flags=re.S)
    return text


def sanitize_text(
    text: str,
    *,
    html_file: bool = False,
    tokens: set[str] | None = None,
    replacements: dict[str, str] | None = None,
) -> str:
    if tokens is None:
        tokens = SENSITIVE_TOKENS
        token_map = REPLACEMENTS
    else:
        base = REPLACEMENTS if replacements is None else replacements
        token_map = {token: base.get(token, "***") for token in tokens}
    for old, new in token_map.items():
        if old:
            text = text.replace(old, new)
    text = re.sub(r"\b\d{3}-\d{7}-\d{7}\b", "000-0000000-0000000", text)
    text = re.sub(r"\bGB\d{9}\b", "GB000000000", text)
    text = re.sub(r"\b[A-Z0-9]{12,}\b", "SAMPLE_ID", text)
    text = re.sub(r"\b\d{8,}\b", "00000000", text)
    text = sanitize_money_strings(text)
    if html_file:
        text = remove_private_report_links(text)
    return text


def is_under(rel: Path, directory: str) -> bool:
    return bool(rel.parts) and rel.parts[0] == directory


def should_skip_dir(path: Path) -> bool:
    return path.name in SKIP_DIRS


def is_placeholder_file(path: Path) -> bool:
    name = path.name.lower()
    return path.suffix.lower() in {".txt", ".md"} and (
        "请把" in path.name or "放这里" in path.name or name.startswith("readme")
    )


def should_copy_generated_report(path: Path) -> bool:
    if path.suffix.lower() != ".html":
        return False
    return not any(keyword in path.name for keyword in GENERATED_PRIVATE_KEYWORDS)


def should_copy_file(rel: Path) -> bool:
    parts = set(rel.parts)
    if parts & SKIP_DIRS:
        return False
    suffix = rel.suffix.lower()
    if is_under(rel, "生成报表"):
        return should_copy_generated_report(rel)
    if is_under(rel, "年度数据"):
        return suffix in {".txt", ".md"}
    if rel.parts and rel.parts[0] in DATA_ROOTS:
        return is_placeholder_file(rel)
    if is_under(rel, "参考资料"):
        return suffix in {".txt", ".md", ".py"}
    if rel.parts and rel.parts[0] == "工具脚本" and (rel.name.startswith("test_") or rel.name.startswith("verify_")):
        return False
    if suffix in {".pyc", ".pyo", ".log"}:
        return False
    if suffix in RAW_DATA_SUFFIXES:
        return False
    return suffix in TEXT_SUFFIXES or suffix == ""


def copy_sanitized_file(src: Path, dst: Path, tokens: set[str], replacements: dict[str, str]) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    suffix = src.suffix.lower()
    if suffix in TEXT_SUFFIXES or suffix == "":
        text = src.read_text(encoding="utf-8", errors="ignore")
        dst.write_text(sanitize_text(text, html_file=suffix == ".html", tokens=tokens, replacements=replacements), encoding="utf-8")
    else:
        shutil.copy2(src, dst)


def write_share_notes(output_root: Path, source_root: Path) -> None:
    note = f"""# 脱敏发布说明

本目录由 `{source_root.name}` 自动生成，用于对外演示和分享。

处理规则：

- 不包含 `站点数据/`、`国内数据/`、`测试数据/` 下的真实 CSV、PDF、XLS、XLSX 原始账单。
- 不包含 `生成报表/` 下的 Excel、source.json、zip 交付包。
- 示例 HTML 报表保留页面结构，但公司名、店铺名、账号、长编号和金额已做脱敏/样例化处理。
- `请把文件放这里.txt`、README、工具脚本和 SOP 文档会保留，方便外部用户按目录放自己的数据。

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}
"""
    (output_root / "脱敏发布说明.md").write_text(note, encoding="utf-8")
    for data_dir in ["站点数据", "国内数据", "测试数据"]:
        path = output_root / data_dir / "README_脱敏说明.txt"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text("对外分享版不包含真实原始数据。请按各子目录提示放入自己的后台导出文件。\n", encoding="utf-8")
    report_note = output_root / "生成报表" / "README_脱敏说明.txt"
    report_note.parent.mkdir(parents=True, exist_ok=True)
    report_note.write_text("本目录仅保留脱敏后的 HTML 示例页面，不包含真实 Excel、source.json 或交付包。\n", encoding="utf-8")


def zip_directory(directory: Path) -> Path:
    zip_path = directory.with_suffix(".zip")
    if zip_path.exists():
        zip_path.unlink()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in sorted(directory.rglob("*")):
            if path.is_file():
                zf.write(path, path.relative_to(directory).as_posix())
    return zip_path


def audit_public_package(output_root: Path, tokens: set[str]) -> list[str]:
    issues: list[str] = []
    for path in output_root.rglob("*"):
        if not path.is_file():
            continue
        rel = path.relative_to(output_root)
        if rel.parts and rel.parts[0] in DATA_ROOTS and path.suffix.lower() in RAW_DATA_SUFFIXES:
            issues.append(f"原始数据文件未剔除: {rel}")
        if path.suffix.lower() in TEXT_SUFFIXES:
            text = path.read_text(encoding="utf-8", errors="ignore")
            for token in tokens:
                if token and token in text:
                    issues.append(f"敏感词残留: {rel} -> {token}")
                    break
    return issues


def create_public_share_package(source_root: str | Path = ROOT, output_root: str | Path | None = None) -> dict[str, Any]:
    source_root = Path(source_root).resolve()
    tokens, replacements = load_privacy_rules(source_root / "config.yaml")
    if not tokens:
        raise SystemExit(
            "[ERROR] 敏感词表为空——请先在待打包目录 config.yaml 的 privacy.sensitive_tokens "
            "配置公司名/店铺名/人名/账号等敏感词（否则会漏脱敏）。"
        )
    if output_root is None:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_root = source_root.parent / f"{source_root.name}-脱敏发布版-{stamp}"
    output_root = Path(output_root).resolve()
    if output_root.exists() and any(output_root.iterdir()):
        raise FileExistsError(f"输出目录已存在且非空，为避免覆盖请换一个目录: {output_root}")
    output_root.mkdir(parents=True, exist_ok=True)

    copied = 0
    skipped = 0
    for dirpath, dirnames, filenames in os.walk(source_root):
        current = Path(dirpath)
        rel_dir = current.relative_to(source_root)
        dirnames[:] = [name for name in dirnames if not should_skip_dir(current / name)]
        for dirname in dirnames:
            (output_root / rel_dir / dirname).mkdir(parents=True, exist_ok=True)
        for filename in filenames:
            src = current / filename
            rel = src.relative_to(source_root)
            if should_copy_file(rel):
                copy_sanitized_file(src, output_root / rel, tokens, replacements)
                copied += 1
            else:
                skipped += 1

    write_share_notes(output_root, source_root)
    issues = audit_public_package(output_root, tokens)
    if issues:
        raise RuntimeError("脱敏检查未通过:\n" + "\n".join(issues[:50]))
    zip_path = zip_directory(output_root)
    return {"output_root": output_root, "zip_path": zip_path, "copied": copied, "skipped": skipped}


def main() -> None:
    parser = argparse.ArgumentParser(description="生成对外分享脱敏版目录和 zip")
    parser.add_argument("--output", help="输出目录；不填则在父目录创建带时间戳的脱敏发布版")
    args = parser.parse_args()
    if not SENSITIVE_TOKENS:
        raise SystemExit(
            "[ERROR] 敏感词表为空——请在 config.yaml 的 privacy.sensitive_tokens 配置"
            "公司名/店铺名/人名/账号等敏感词后再生成脱敏包（否则会漏脱敏）。"
        )
    result = create_public_share_package(ROOT, args.output)
    print(f"[DONE] 脱敏目录: {result['output_root']}")
    print(f"[DONE] 压缩包: {result['zip_path']}")
    print(f"[CHECK] copied={result['copied']} skipped={result['skipped']} 敏感词={len(SENSITIVE_TOKENS)} 条")


if __name__ == "__main__":
    main()
