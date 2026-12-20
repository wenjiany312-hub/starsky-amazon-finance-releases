# -*- coding: utf-8 -*-
"""One-command runner for a full quarter report refresh.

Default usage:
    python 工具脚本/generate_all.py

Preview the command chain without running reports:
    python 工具脚本/generate_all.py --dry-run
"""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
from pathlib import Path

from quarter_close import enabled_sites, load_config


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path.cwd()
SCRIPT_DIR = ROOT / "工具脚本"


def find_node() -> str | None:
    env_node = os.environ.get("NODE_EXE")
    if env_node and Path(env_node).exists():
        return env_node
    path_node = shutil.which("node")
    if path_node:
        return path_node
    codex_node = Path.home() / ".cache" / "codex-runtimes" / "codex-primary-runtime" / "dependencies" / "node" / "bin" / "node.exe"
    if codex_node.exists():
        return str(codex_node)
    return None


def script(name: str) -> str:
    return str(SCRIPT_DIR / name)


def has_artifact_tool() -> bool:
    return (SCRIPT_DIR / "node_modules" / "@oai" / "artifact-tool").exists()


def build_commands() -> list[tuple[list[str], dict[str, str] | None, bool]]:
    config = load_config(ROOT)
    commands: list[tuple[list[str], dict[str, str] | None, bool]] = []
    for site in enabled_sites(config):
        env = {"MARKETPLACE": str(site["code"])}
        commands.append(([sys.executable, script("generate_income_table.py")], env, True))
        commands.append(([sys.executable, script("generate_q1_summary.py")], env, True))

    for name in [
        "generate_bank_html.py",
        "parse_credit_card.py",
        "generate_creditcard_html.py",
        "generate_worldfirst_html.py",
        "generate_accountant_income_data.py",
    ]:
        commands.append(([sys.executable, script(name)], None, True))

    node = find_node()
    # xlsx 构建已全部改为 openpyxl 版（不再依赖 Node/@oai/artifact-tool）；
    # build_*.mjs 仅作历史存档。
    commands.append(([sys.executable, script("build_accountant_income_workbook.py")], None, True))
    commands.append(([sys.executable, script("generate_outsourcing_data.py")], None, True))
    commands.append(([sys.executable, script("build_outsourcing_workbook.py")], None, True))
    commands.append(([sys.executable, script("generate_amazon_push_reconciliation.py")], None, True))
    commands.append(([sys.executable, script("build_amazon_push_reconciliation_workbook.py")], None, True))
    commands.append(([sys.executable, script("generate_amazon_push_version_compare.py")], None, True))
    commands.append(([sys.executable, script("generate_tax_reporting_difference_note.py")], None, True))
    commands.append(([sys.executable, script("generate_annual_dashboard.py")], None, True))

    for name in [
        "generate_quarter_close_status.py",
        "generate_handoff_zip.py",
        "generate_index.py",
        "generate_quarter_onepager.py",
    ]:
        commands.append(([sys.executable, script(name)], None, True))
    return commands


def run_command(command: list[str], extra_env: dict[str, str] | None, required: bool, dry_run: bool) -> None:
    prefix = "[RUN]" if required else "[SKIP-IF-MISSING]"
    env_text = f" env={extra_env}" if extra_env else ""
    print(f"{prefix} {' '.join(command)}{env_text}")
    if dry_run:
        return
    if not required:
        print(f"[SKIP] 缺少运行依赖：{command[0]}")
        return
    env = os.environ.copy()
    if extra_env:
        env.update(extra_env)
    subprocess.run(command, cwd=ROOT, env=env, check=True)


def main() -> None:
    parser = argparse.ArgumentParser(description="生成本季度全部财务报表")
    parser.add_argument("--dry-run", action="store_true", help="只打印命令链，不实际生成")
    args = parser.parse_args()

    for command, env, required in build_commands():
        run_command(command, env, required, args.dry_run)


if __name__ == "__main__":
    main()
