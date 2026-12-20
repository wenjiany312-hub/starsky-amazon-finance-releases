# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from generate_annual_dashboard import build_annual_data  # noqa: E402
from generate_all import build_commands  # noqa: E402
from generate_index import classify  # noqa: E402


def write_json(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")


def seed_quarter(root: Path, quarter: str, income: float, profit: float, site_rows: list[dict]) -> None:
    report = root / "年度数据" / quarter / "生成报表"
    period_label = quarter.replace("Q", "年Q")
    write_json(
        report / f"{period_label}网店收入数据_终版含VAT.source.json",
        {
            "period_label": period_label,
            "rows": site_rows,
            "total": {
                "income": income,
                "purchase_cost": 100.0,
                "ad_fee": 200.0,
                "platform_fee": 300.0,
                "labor": 40.0,
                "worldfirst_fee": 5.0,
                "creditcard_fee": 6.0,
                "vat": 7.0,
                "profit": profit,
            },
        },
    )
    write_json(
        report / f"{period_label}亚马逊推送数据核对.source.json",
        {
            "period_label": period_label,
            "comparisons": [
                {
                    "marketplace": "amazon.com",
                    "site_name": "美国站",
                    "diff_official_net_vs_self_income": 10.0,
                    "diff_official_fee_vs_self_fee": -3.0,
                    "status": "REVIEW",
                }
            ],
        },
    )


class AnnualDashboardTests(unittest.TestCase):
    def test_build_annual_data_aggregates_quarters_and_sites(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            seed_quarter(
                root,
                "2026Q1",
                1000.0,
                120.0,
                [
                    {"site_code": "US", "platform": "亚马逊(美国站)", "store": "SampleStore", "income": 700.0, "profit": 90.0},
                    {"site_code": "UK", "platform": "亚马逊(英国站)", "store": "SampleStore", "income": 300.0, "profit": 30.0},
                ],
            )
            seed_quarter(
                root,
                "2026Q2",
                2000.0,
                -50.0,
                [
                    {"site_code": "US", "platform": "亚马逊(美国站)", "store": "SampleStore", "income": 1600.0, "profit": -20.0},
                    {"site_code": "DE", "platform": "亚马逊(德国站)", "store": "SampleStore", "income": 400.0, "profit": -30.0},
                ],
            )

            data = build_annual_data(root, 2026)

            self.assertEqual(data["year"], 2026)
            self.assertEqual(data["annual_total"]["income"], 3000.0)
            self.assertEqual(data["annual_total"]["profit"], 70.0)
            self.assertEqual(data["annual_total"]["profit_status"], "盈利")
            self.assertEqual([q["status"] for q in data["quarters"]], ["READY", "READY", "MISSING", "MISSING"])
            self.assertEqual(data["site_totals"]["US"]["income"], 2300.0)
            self.assertEqual(data["site_totals"]["US"]["profit"], 70.0)
            self.assertEqual(data["site_totals"]["DE"]["profit"], -30.0)
            self.assertEqual(data["push_summary"]["review_count"], 2)
            self.assertEqual(data["push_summary"]["profit_impact"], 26.0)
            self.assertEqual(data["outputs"]["html"], "2026年度经营总览.html")

    def test_build_annual_data_uses_current_root_quarter_when_no_annual_folder_exists(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            write_json(
                root / "生成报表" / "2026Q1" / "2026年Q1网店收入数据_终版含VAT.source.json",
                {
                    "period_label": "2026年Q1",
                    "rows": [{"site_code": "US", "platform": "亚马逊(美国站)", "income": 500.0, "profit": 80.0}],
                    "total": {"income": 500.0, "profit": 80.0},
                },
            )

            data = build_annual_data(root, 2026)

            self.assertEqual(data["annual_total"]["income"], 500.0)
            self.assertEqual(data["quarters"][0]["status"], "READY")
            self.assertEqual(data["quarters"][0]["source_kind"], "当前目录")

    def test_annual_dashboard_is_grouped_and_generated_before_index(self) -> None:
        command_names = [Path(command[0][1]).name for command in build_commands() if len(command[0]) > 1]

        self.assertEqual(classify("2026年度经营总览.html"), "年度经营总览")
        self.assertIn("generate_annual_dashboard.py", command_names)
        self.assertLess(command_names.index("generate_annual_dashboard.py"), command_names.index("generate_index.py"))


if __name__ == "__main__":
    unittest.main()
