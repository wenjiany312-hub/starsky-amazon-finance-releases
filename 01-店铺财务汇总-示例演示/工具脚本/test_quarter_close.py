# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from quarter_close import (  # noqa: E402
    build_handoff_manifest,
    build_quarter_close_status,
    render_index_status_panel,
)
from generate_index import classify  # noqa: E402


def write(path: Path, text: str = "ok") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


def seed_quarter_root(root: Path) -> None:
    write(
        root / "config.yaml",
        """
period: 2026Q1
period_label: 2026年Q1
sites:
  - {code: US, name: 美国站, enabled: true}
  - {code: UK, name: 英国站, enabled: true}
""".strip(),
    )
    report = root / "生成报表" / "2026Q1"
    for site in ("美国站", "英国站"):
        write(report / f"2026年Q1{site}财务汇总表.html")
        write(report / f"2026年Q1{site}分项费用汇总表.html")
    write(report / "2026年Q1国内对公流水总表.html")
    write(report / "信用卡亚马逊专项扣款看板.html")
    write(report / "信用卡亚马逊专项扣款明细.xlsx")
    write(report / "万里汇资金看板.html")
    write(report / "2026年Q1网店收入数据_终版含VAT.html")
    write(report / "2026年Q1网店收入数据_终版含VAT.xlsx")
    write(report / "2026年Q1亚马逊推送数据核对.html")
    write(report / "2026年Q1亚马逊推送数据核对.xlsx")
    write(report / "2026年Q1报送税务差异说明.html")
    write(
        report / "2026年Q1网店收入数据_终版含VAT.source.json",
        json.dumps(
            {
                "rows": [
                    {
                        "site_code": "US",
                        "platform": "亚马逊美国站",
                        "store": "SampleStore",
                        "company": "示例同义词有限公司",
                        "income": 1000.0,
                        "ad_fee": 100.0,
                        "platform_fee": 200.0,
                        "vat": 0.0,
                        "profit": 700.0,
                    },
                    {
                        "site_code": "UK",
                        "platform": "亚马逊英国站",
                        "store": "SampleStore",
                        "company": "示例同义词有限公司",
                        "income": 500.0,
                        "ad_fee": 100.0,
                        "platform_fee": 250.0,
                        "vat": 50.0,
                        "profit": 100.0,
                    },
                ],
                "total": {
                    "income": 1500.0,
                    "purchase_cost": 300.0,
                    "ad_fee": 200.0,
                    "platform_fee": 450.0,
                    "labor": 100.0,
                    "worldfirst_fee": 20.0,
                    "creditcard_fee": 30.0,
                    "vat": 50.0,
                    "profit": 350.0,
                },
            },
            ensure_ascii=False,
        ),
    )
    write(
        report / "2026年Q1亚马逊推送数据核对.source.json",
        json.dumps(
            {
                "status": "ready",
                "detail_checks": [
                    {"marketplace": "amazon.com", "status": "PASS"},
                    {"marketplace": "amazon.co.uk", "status": "PASS"},
                ],
                "comparisons": [
                    {"marketplace": "amazon.com", "status": "PASS"},
                    {"marketplace": "amazon.co.uk", "status": "REVIEW"},
                ],
            },
            ensure_ascii=False,
        ),
    )


class QuarterCloseTests(unittest.TestCase):
    def test_status_marks_six_close_sections_and_review(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            seed_quarter_root(root)

            status = build_quarter_close_status(root, now=datetime(2026, 7, 4, 18, 0))

            self.assertEqual(status["period_label"], "2026年Q1")
            self.assertEqual(status["overall_status"], "REVIEW")
            self.assertEqual(
                [section["name"] for section in status["sections"]],
                [
                    "站点财务汇总",
                    "站点分项费用",
                    "国内资金 / 费用",
                    "发给外包财务的数据",
                    "亚马逊推送数据核对",
                    "财务外包交付包",
                ],
            )
            push = next(section for section in status["sections"] if section["name"] == "亚马逊推送数据核对")
            self.assertEqual(push["status"], "REVIEW")
            self.assertIn("官方明细 2/2 PASS", push["detail"])
            self.assertIn("REVIEW 1 项", push["detail"])

            panel = render_index_status_panel(status)
            self.assertIn("季度结账状态", panel)
            self.assertIn("亚马逊推送数据核对.html", panel)
            self.assertIn("报送税务差异说明.html", panel)
            self.assertIn("需复核", panel)

    def test_business_summary_shows_store_sites_and_profit(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            seed_quarter_root(root)

            status = build_quarter_close_status(root, now=datetime(2026, 7, 4, 18, 0))
            summary = status["business_summary"]

            self.assertEqual(summary["site_count"], 2)
            self.assertEqual(summary["stores"], ["SampleStore"])
            self.assertEqual(summary["company"], "示例同义词有限公司")
            self.assertEqual(summary["accountant_total"]["income"], 1500.0)
            self.assertEqual(summary["accountant_total"]["profit"], 350.0)
            self.assertEqual(summary["accountant_total"]["profit_status"], "盈利")

            html = render_index_status_panel(status)
            self.assertIn("经营总览", html)
            self.assertIn("2 个站点", html)
            self.assertIn("净利润", html)
            self.assertIn("盈利", html)

    def test_handoff_manifest_keeps_only_formal_delivery_files(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            seed_quarter_root(root)
            write(root / "生成报表" / "2026Q1" / "2026年Q1亚马逊推送数据核对.preview.png")

            status = build_quarter_close_status(root, now=datetime(2026, 7, 4, 18, 0))
            manifest = build_handoff_manifest(root, status)

            names = [item["name"] for item in manifest]
            self.assertIn("2026年Q1网店收入数据_终版含VAT.xlsx", names)
            self.assertIn("2026年Q1国内对公流水总表.html", names)
            self.assertIn("信用卡亚马逊专项扣款明细.xlsx", names)
            self.assertIn("2026年Q1亚马逊推送数据核对.xlsx", names)
            self.assertIn("2026年Q1报送税务差异说明.html", names)
            self.assertTrue(all(".source." not in item["name"] for item in manifest))
            self.assertTrue(all(".preview" not in item["name"] for item in manifest))

    def test_tax_reporting_note_is_grouped_with_amazon_push_reports(self) -> None:
        self.assertEqual(classify("2026年Q1报送税务差异说明.html"), "亚马逊推送数据核对")


if __name__ == "__main__":
    unittest.main()
