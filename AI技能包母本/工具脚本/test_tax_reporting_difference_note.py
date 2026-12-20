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

from generate_tax_reporting_difference_note import build_note_data  # noqa: E402
from generate_all import build_commands  # noqa: E402


def write(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")


class TaxReportingDifferenceNoteTests(unittest.TestCase):
    def test_build_note_data_uses_latest_push_and_self_calculated_numbers(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            report = root / "生成报表"
            write(
                report / "2026年Q1亚马逊推送数据核对.source.json",
                {
                    "period_label": "2026年Q1",
                    "push_dir": "测试数据\\0620新推送",
                    "comparisons": [
                        {
                            "marketplace": "amazon.com",
                            "site_name": "美国站",
                            "official_net_income": 291082.12,
                            "official_platform_fees": 202981.12,
                            "self_income": 276059.99,
                            "self_fee_total": 220929.06,
                            "diff_official_net_vs_self_income": 15022.13,
                            "diff_official_fee_vs_self_fee": -17947.94,
                        }
                    ],
                },
            )
            write(
                report / "2026年Q1亚马逊推送两次版本对比.source.json",
                {
                    "income_basis_diagnosis": {
                        "official_sales_original": 43505.85,
                        "order_without_tax": 40573.84,
                        "order_sales_tax": 2932.01,
                        "order_with_tax": 43505.85,
                        "official_net_minus_self_income_original": 2150.47,
                    }
                },
            )

            data = build_note_data(root)

            self.assertEqual(data["period_label"], "2026年Q1")
            self.assertEqual(data["push_dir"], "测试数据\\0620新推送")
            self.assertEqual(data["impact_rows"][0]["impact"], 15022.13)
            self.assertEqual(data["impact_rows"][1]["impact"], -17947.94)
            self.assertEqual(data["impact_rows"][2]["impact"], 32970.07)
            self.assertEqual(data["income_basis"]["order_sales_tax"], 2932.01)

    def test_full_refresh_runs_tax_reporting_difference_note_before_status_pages(self) -> None:
        command_names = [Path(command[0][1]).name for command in build_commands() if len(command[0]) > 1]

        self.assertIn("generate_tax_reporting_difference_note.py", command_names)
        self.assertLess(
            command_names.index("generate_tax_reporting_difference_note.py"),
            command_names.index("generate_quarter_close_status.py"),
        )


if __name__ == "__main__":
    unittest.main()
