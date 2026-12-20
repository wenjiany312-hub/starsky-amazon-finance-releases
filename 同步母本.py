# -*- coding: utf-8 -*-
"""同步母本：把 AI技能包母本/ 的脚本与模板分发到各公司技能包目录，并做一致性校验。

用法（在项目根目录运行）：
    python 同步母本.py            # 分发 + 校验
    python 同步母本.py --check    # 只校验，不改动任何文件

规则：
- 脚本唯一来源是 AI技能包母本/工具脚本/，各公司目录里的 工具脚本/ 只是同步产物，禁止直接改。
- AI技能包母本/模板/ 下的模板文件分发到各公司 测试数据/ 同名文件（模板属于母本管理）。
- 公司差异全部收敛到各自的 config.yaml（站点/店铺名/交付口径/敏感词），不进脚本。
"""

from __future__ import annotations

import argparse
import hashlib
import shutil
import sys
from datetime import datetime
from pathlib import Path


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


ROOT = Path(__file__).resolve().parent
MASTER = ROOT / "AI技能包母本"
SCRIPT_EXTS = {".py", ".mjs"}
TEMPLATE_DIR = MASTER / "模板"
# 与脚本一起分发的母本文档（SOP 必须全公司一致）
DOC_FILES = ["AGENTS.md", "CLAUDE.md"]


def company_dirs() -> list[Path]:
    return sorted(
        d for d in ROOT.iterdir()
        if d.is_dir() and d.name[:2] in {"01", "02", "03", "04", "05"}
        and "店铺财务汇总" in d.name
    )


def md5(path: Path) -> str:
    return hashlib.md5(path.read_bytes()).hexdigest()


def sync(target_companies: list[Path], check_only: bool) -> bool:
    master_scripts = sorted(p for p in (MASTER / "工具脚本").iterdir() if p.suffix in SCRIPT_EXTS)
    master_templates = sorted(p for p in TEMPLATE_DIR.iterdir() if p.is_file()) if TEMPLATE_DIR.exists() else []
    ok = True
    for company in target_companies:
        print(f"—— {company.name} ——")
        script_dir = company / "工具脚本"
        script_dir.mkdir(exist_ok=True)
        for master_file in master_scripts:
            target = script_dir / master_file.name
            if check_only:
                same = target.exists() and md5(target) == md5(master_file)
                print(f"  {'[OK]  ' if same else '[DIFF]'} 工具脚本/{master_file.name}")
                ok &= same
                continue
            shutil.copy2(master_file, target)
            print(f"  [SYNC] 工具脚本/{master_file.name}")
        for master_file in master_templates:
            target = company / "测试数据" / master_file.name
            if check_only:
                same = target.exists() and md5(target) == md5(master_file)
                print(f"  {'[OK]  ' if same else '[DIFF]'} 测试数据/{master_file.name}")
                ok &= same
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(master_file, target)
            print(f"  [SYNC] 测试数据/{master_file.name}")
        for doc in DOC_FILES:
            master_doc = MASTER / doc
            if not master_doc.exists():
                continue
            target = company / doc
            if check_only:
                same = target.exists() and md5(target) == md5(master_doc)
                print(f"  {'[OK]  ' if same else '[DIFF]'} {doc}")
                ok &= same
                continue
            shutil.copy2(master_doc, target)
            print(f"  [SYNC] {doc}")
    return ok


def prune_stale_scripts(company: Path, master_scripts: list[Path], archive_root: Path, check_only: bool) -> list[Path]:
    """把公司目录里母本已不存在的同步脚本移入归档（同步产物，母本/归档均有底）。"""
    script_dir = company / "工具脚本"
    master_names = {p.name for p in master_scripts}
    stale: list[Path] = []
    if not script_dir.exists():
        return stale
    for path in sorted(script_dir.iterdir()):
        if path.is_file() and path.suffix in SCRIPT_EXTS and path.name not in master_names:
            stale.append(path)
    if check_only or not stale:
        return stale
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target_dir = archive_root / f"同步清理-{stamp}" / company.name
    target_dir.mkdir(parents=True, exist_ok=True)
    for path in stale:
        shutil.move(str(path), str(target_dir / path.name))
        print(f"  [PRUNE] 工具脚本/{path.name} → 归档（母本已无此脚本）")
    return stale


def main() -> None:
    parser = argparse.ArgumentParser(description="母本脚本分发与一致性校验")
    parser.add_argument("--check", action="store_true", help="只校验一致性，不改动文件")
    args = parser.parse_args()

    companies = company_dirs()
    if not companies:
        print("未找到任何「NN-店铺财务汇总-*」公司目录")
        sys.exit(1)
    master_scripts = sorted(p for p in (MASTER / "工具脚本").iterdir() if p.suffix in SCRIPT_EXTS)
    for company in companies:
        prune_stale_scripts(company, master_scripts, ROOT / "归档", args.check)
    consistent = sync(companies, args.check)
    if args.check:
        print("\n[RESULT] " + ("全部一致" if consistent else "存在与母本不一致的文件——请运行 python 同步母本.py 分发"))
        sys.exit(0 if consistent else 2)


if __name__ == "__main__":
    main()
