# -*- coding: utf-8 -*-
"""财务工具箱：双击即可使用的总入口菜单。

功能（菜单序号即命令行子命令，可非交互调用）：
    1/demo      运行示例演示（示例公司一键全链出报表）
    2/new       新建公司（交互向导，其余参数原样透传给 新建公司向导.py）
    3/settle    季度结算（选公司 → 全链生成报表 → 打开 index）
    4/inventory 季度数据盘点（选公司 → 缺哪些数据一目了然）
    5/dashboard 年度看板（全部公司汇总成一份 HTML）
    6/open      打开某公司的报表目录
    7/lingxing  拉取领星 ERP 数据（结算汇总+MSKU利润；需 config 的 lingxing 段）
    8/spapi     拉取亚马逊 SP-API 结算（Beta；需 config 的 sp_api 段）

用法：
    python 财务工具箱.py                 # 交互菜单
    python 财务工具箱.py demo            # 直接跑示例
    python 财务工具箱.py settle --company 01
    python 财务工具箱.py list            # 列出识别到的公司（调试用）
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
import webbrowser
from pathlib import Path


ROOT = Path(__file__).resolve().parent
DASHBOARD = ROOT / "公司财务看板.py"
WIZARD = ROOT / "新建公司向导.py"


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


def find_companies() -> list[Path]:
    """识别公司目录：名字含「店铺财务汇总」且有 config.yaml。"""
    if not ROOT.exists():
        return []
    out = [
        d for d in sorted(ROOT.iterdir())
        if d.is_dir() and "店铺财务汇总" in d.name and (d / "config.yaml").exists()
    ]
    return out


def demo_company() -> Path | None:
    for c in find_companies():
        if "示例" in c.name:
            return c
    return None


def pick_company(prefix: str | None) -> Path | None:
    companies = find_companies()
    if not companies:
        print("[错误] 未找到任何公司目录（NN-店铺财务汇总-*）。请先运行「新建公司」。")
        return None
    if prefix:
        matched = [c for c in companies if prefix in c.name or c.name.startswith(prefix)]
        if len(matched) == 1:
            return matched[0]
        if not matched:
            print(f"[错误] 没有名字包含 {prefix!r} 的公司。现有：{', '.join(c.name for c in companies)}")
            return None
        print(f"[错误] {prefix!r} 匹配到多家：{', '.join(c.name for c in matched)}，请写更长的前缀。")
        return None
    print("\n选择公司：")
    for i, c in enumerate(companies, 1):
        print(f"  {i}. {c.name}")
    while True:
        try:
            raw = input("序号（回车取消）: ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n已取消。")
            return None
        if not raw:
            return None
        if raw.isdigit() and 1 <= int(raw) <= len(companies):
            return companies[int(raw) - 1]
        print("  序号无效，请重输。")


def run(command: list[str], cwd: Path) -> bool:
    """流式执行子进程（实时看到进度），返回是否成功。"""
    result = subprocess.run(command, cwd=str(cwd))
    return result.returncode == 0


def open_path(path: Path) -> None:
    if not path.exists():
        print(f"[提示] 还没有生成 {path.name}，先跑一次「季度结算」。")
        return
    print(f"[OK] 打开 {path}")
    if os.name == "win32":
        os.startfile(str(path))  # noqa: S606
    else:
        webbrowser.open(path.resolve().as_uri())


MENU = """
============================================================
   财务工具箱  ·  亚马逊一人公司财务系统
============================================================
  [1] 运行示例演示（虚构数据，一键出全套报表）
  [2] 新建公司（向导）
  [3] 季度结算（选公司，全链生成报表）
  [4] 季度数据盘点（看还缺哪些后台数据）
  [5] 年度看板（全部公司汇总）
  [6] 打开报表目录
  [7] 拉取领星数据（结算汇总+MSKU利润；需在 config 配置）
  [8] 拉取 SP-API 结算（Beta；需在 config 配置）
  [0] 退出
------------------------------------------------------------"""


def act_demo() -> None:
    company = demo_company()
    if company is None:
        print("[错误] 未找到示例公司目录（01-店铺财务汇总-示例演示）。")
        print("       如果刚解压，请确认包完整；或先运行 run_demo.bat。")
        return
    print(f"\n→ 在示例公司 {company.name} 上运行全链生成（数据为虚构演示）...")
    if run([sys.executable, "工具脚本/generate_all.py"], company):
        open_path(company / "生成报表" / "index.html")


def act_new(extra: list[str]) -> None:
    if not WIZARD.exists():
        print("[错误] 未找到 新建公司向导.py")
        return
    run([sys.executable, str(WIZARD), *extra], ROOT)


def act_settle(prefix: str | None) -> None:
    company = pick_company(prefix)
    if company is None:
        return
    print(f"\n→ 季度结算：{company.name}")
    if run([sys.executable, "工具脚本/generate_all.py"], company):
        open_path(company / "生成报表" / "index.html")


def act_inventory(prefix: str | None) -> None:
    company = pick_company(prefix)
    if company is None:
        return
    run([sys.executable, "工具脚本/inventory_quarter_data.py"], company)


def act_api(script: str, prefix: str | None) -> None:
    """API 拉取（领星 / SP-API）：需先在公司 config.yaml 填对应段。"""
    company = pick_company(prefix)
    if company is None:
        return
    if not (company / "工具脚本" / script).exists():
        print(f"[错误] {company.name} 里没有 {script}——请先运行 同步母本.py 或重建公司目录。")
        return
    print(f"\n→ API 拉取：{company.name}")
    run([sys.executable, f"工具脚本/{script}"], company)


def act_dashboard() -> None:
    if not DASHBOARD.exists():
        print("[错误] 未找到 公司财务看板.py")
        return
    if run([sys.executable, str(DASHBOARD)], ROOT):
        open_path(ROOT / "公司财务看板.html")


def act_open(prefix: str | None) -> None:
    company = pick_company(prefix)
    if company is None:
        return
    report_dir = company / "生成报表"
    if report_dir.exists():
        open_path(report_dir)
    else:
        print(f"[提示] {company.name} 还没有 生成报表/ 目录，先跑一次「季度结算」。")


def main() -> None:
    parser = argparse.ArgumentParser(description="财务工具箱（菜单式总入口）")
    parser.add_argument("command", nargs="?", choices=["demo", "new", "settle", "inventory", "dashboard", "open", "list", "lingxing", "spapi"],
                        help="非交互执行单次动作；不填则进入菜单")
    parser.add_argument("--company", help="公司目录名前缀（settle/inventory/open 可用）")
    args, extra = parser.parse_known_args()

    if args.command == "list":
        for c in find_companies():
            print(c.name)
        return
    if args.command == "demo":
        act_demo(); return
    if args.command == "new":
        act_new(extra); return
    if args.command == "settle":
        act_settle(args.company); return
    if args.command == "inventory":
        act_inventory(args.company); return
    if args.command == "dashboard":
        act_dashboard(); return
    if args.command == "open":
        act_open(args.company); return
    if args.command == "lingxing":
        act_api("fetch_lingxing.py", args.company); return
    if args.command == "spapi":
        act_api("fetch_sp_api.py", args.company); return

    while True:
        print(MENU)
        try:
            choice = input("请选择: ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n再见。")
            return
        if choice in ("0", "q", "quit", "exit", ""):
            print("再见。")
            return
        try:
            if choice == "1":
                act_demo()
            elif choice == "2":
                act_new(extra)
            elif choice == "3":
                act_settle(args.company)
            elif choice == "4":
                act_inventory(args.company)
            elif choice == "5":
                act_dashboard()
            elif choice == "6":
                act_open(args.company)
            elif choice == "7":
                act_api("fetch_lingxing.py", args.company)
            elif choice == "8":
                act_api("fetch_sp_api.py", args.company)
            else:
                print("  无效选择。")
                continue
        except KeyboardInterrupt:
            print("\n[提示] 已取消当前操作，回到菜单。")
        try:
            input("\n回车返回菜单（Ctrl+C 退出）...")
        except (EOFError, KeyboardInterrupt):
            print("\n再见。")
            return


if __name__ == "__main__":
    main()
