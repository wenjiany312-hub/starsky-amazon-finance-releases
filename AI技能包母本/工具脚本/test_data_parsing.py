# -*- coding: utf-8 -*-
"""核心解析函数的单元测试：交易明细提取、期间隔离审计、银行流水金额解析。"""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))


class AmazonSummaryExtractionTest(unittest.TestCase):
    """generate_income_table.extract_amazon_summary 的合成数据回归。"""

    def test_counts_income_expenses_ad_and_transfers(self) -> None:
        import generate_income_table as git

        csv_text = (
            "date/time,settlement id,type,description,total,product sales,shipping credits,"
            "gift wrap credits,promotional rebates,selling fees,fba fees,other transaction fees,other\n"
            '"Mar 1, 2026 12:00:00 PM",SET-1,Order," Sale ",10.99,9.99,1.00,0,0,0,0,0,0\n'
            '"Mar 2, 2026 12:00:00 PM",SET-2,Service Fee,"Cost of Advertising",-2.00,0,0,0,0,-2.00,0,0,0\n'
            '"Mar 3, 2026 12:00:00 PM",SET-3,Service Fee,"FBA Storage Fee",-1.50,0,0,0,0,-1.50,0,0,0\n'
            '"Mar 4, 2026 12:00:00 PM",SET-4,Transfer," Transfer to WF",-100.00,0,0,0,0,0,0,0,0\n'
        )
        with tempfile.TemporaryDirectory() as tmp:
            tx_dir = Path(tmp) / "交易明细表"
            tx_dir.mkdir()
            (tx_dir / "MonthlyUnifiedTransaction.csv").write_text(csv_text, encoding="utf-8-sig")

            original = (git.TRANSACTION_DIR, git.MONTHS, git.MONTHLY_RATE, git.AD_COST_SOURCE, git.DECIMAL_FORMAT)
            try:
                git.TRANSACTION_DIR = str(tx_dir)
                git.MONTHS = ["1", "2", "3"]
                git.MONTHLY_RATE = {"1": 7.0, "2": 7.0, "3": 7.0}
                git.AD_COST_SOURCE = "transaction"
                git.DECIMAL_FORMAT = "us"
                monthly = git.extract_amazon_summary()
            finally:
                (git.TRANSACTION_DIR, git.MONTHS, git.MONTHLY_RATE, git.AD_COST_SOURCE, git.DECIMAL_FORMAT) = original

        march = monthly["3"]
        self.assertAlmostEqual(march["income"], 10.99, places=2)
        self.assertAlmostEqual(march["ad_cost"], 2.00, places=2)
        self.assertAlmostEqual(march["expenses"], -3.50, places=2)
        self.assertAlmostEqual(march["transfers"], -100.00, places=2)
        # 1/2 月无数据
        self.assertEqual(monthly["1"]["income"], 0)
        self.assertEqual(monthly["2"]["income"], 0)

    def test_uk_sept_four_letter_abbreviation_counts_into_september(self) -> None:
        """亚马逊英国站 9 月日期为四字母缩写（"1 Sept 2026"），不得整月丢弃。"""
        import generate_income_table as git

        csv_text = (
            "date/time,settlement id,type,description,total,product sales,shipping credits,"
            "gift wrap credits,promotional rebates,selling fees,fba fees,other transaction fees,other\n"
            '"1 Sept 2026 12:00:00 AM",SET-1,Order," Sale ",10.99,9.99,1.00,0,0,0,0,0,0\n'
            '"1 Aug 2026 12:00:00 AM",SET-2,Order," Sale ",5.50,5.00,0.50,0,0,0,0,0,0\n'
        )
        with tempfile.TemporaryDirectory() as tmp:
            tx_dir = Path(tmp) / "交易明细表"
            tx_dir.mkdir()
            (tx_dir / "MonthlyUnifiedTransaction.csv").write_text(csv_text, encoding="utf-8-sig")

            original = (git.TRANSACTION_DIR, git.MONTHS, git.MONTHLY_RATE, git.AD_COST_SOURCE, git.DECIMAL_FORMAT)
            try:
                git.TRANSACTION_DIR = str(tx_dir)
                git.MONTHS = ["7", "8", "9"]
                git.MONTHLY_RATE = {"7": 7.0, "8": 7.0, "9": 7.0}
                git.AD_COST_SOURCE = "transaction"
                git.DECIMAL_FORMAT = "us"
                monthly = git.extract_amazon_summary()
            finally:
                (git.TRANSACTION_DIR, git.MONTHS, git.MONTHLY_RATE, git.AD_COST_SOURCE, git.DECIMAL_FORMAT) = original

        self.assertAlmostEqual(monthly["9"]["income"], 10.99, places=2)
        self.assertAlmostEqual(monthly["8"]["income"], 5.50, places=2)

    def test_platform_fee_follows_ad_cost_source(self) -> None:
        import generate_income_table as git

        original = git.AD_COST_SOURCE
        try:
            git.AD_COST_SOURCE = "transaction"
            self.assertAlmostEqual(git.platform_fee_amount(-100.0, 20.0), 80.0, places=2)
            git.AD_COST_SOURCE = "statement"
            self.assertAlmostEqual(git.platform_fee_amount(-100.0, 20.0), 100.0, places=2)
        finally:
            git.AD_COST_SOURCE = original


class DataDirAuditTest(unittest.TestCase):
    """quarter_close.data_dir_with_audit 的季度隔离行为。"""

    def test_quarter_dir_wins_and_base_dir_files_reported_as_strays(self) -> None:
        from quarter_close import data_dir_with_audit

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "config.yaml").write_text("period: 2026Q2\nperiod_label: 2026年Q2\n", encoding="utf-8")
            base = root / "国内数据" / "银行流水"
            (base / "2026Q2").mkdir(parents=True)
            (base / "2026Q2" / "in-quarter.xls").write_text("x", encoding="utf-8")
            (base / "stray-2026Q1.xls").write_text("x", encoding="utf-8")
            (base / "请把文件放这里.txt").write_text("说明", encoding="utf-8")

            directory, strays = data_dir_with_audit(root, "国内数据", "银行流水")

            self.assertEqual(directory, base / "2026Q2")
            self.assertEqual([p.name for p in strays], ["stray-2026Q1.xls"])

    def test_without_quarter_dir_returns_base_and_empty_strays(self) -> None:
        from quarter_close import data_dir_with_audit

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "config.yaml").write_text("period: 2026Q2\n", encoding="utf-8")
            base = root / "国内数据" / "万里汇"
            base.mkdir(parents=True)
            (base / "only-file.xlsx").write_text("x", encoding="utf-8")

            directory, strays = data_dir_with_audit(root, "国内数据", "万里汇")

            self.assertEqual(directory, base)
            self.assertEqual(strays, [])


class BankAmountParsingTest(unittest.TestCase):
    def test_parse_amount_only_counts_debits(self) -> None:
        import generate_bank_html as bank

        self.assertAlmostEqual(bank.parse_amount("-123.45"), 123.45, places=2)
        self.assertAlmostEqual(bank.parse_amount("+123.45"), 0.0, places=2)
        self.assertAlmostEqual(bank.parse_amount("123.45"), 0.0, places=2)
        self.assertAlmostEqual(bank.parse_amount(None), 0.0, places=2)

    def test_parse_positive_amount_takes_abs(self) -> None:
        import generate_bank_html as bank

        self.assertAlmostEqual(bank.parse_positive_amount("-1,234.56"), 1234.56, places=2)
        self.assertAlmostEqual(bank.parse_positive_amount("88.00"), 88.0, places=2)
        self.assertAlmostEqual(bank.parse_positive_amount(""), 0.0, places=2)

    def test_parse_signed_amount_keeps_reversal_negative(self) -> None:
        import generate_bank_html as bank

        self.assertAlmostEqual(bank.parse_signed_amount("1,476.80"), 1476.80, places=2)
        self.assertAlmostEqual(bank.parse_signed_amount("-1,476.80"), -1476.80, places=2)
        self.assertAlmostEqual(bank.parse_signed_amount(""), 0.0, places=2)
        self.assertAlmostEqual(bank.parse_signed_amount(None), 0.0, places=2)


class OutsourcingBankParsingTest(unittest.TestCase):
    """generate_outsourcing_data.parse_bank 对工行 historydetail 格式（含冲回）的回归。"""

    def test_parse_bank_reads_historydetail_and_nets_reversal(self) -> None:
        import pandas as pd

        import generate_outsourcing_data as out

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            bank_dir = root / "国内数据" / "银行流水"
            bank_dir.mkdir(parents=True)
            df = pd.DataFrame([
                ["[HISTORYDETAIL]"] + [""] * 12,
                ["凭证号", "本方账号", "对方账号", "交易时间", "借/贷", "借方发生额",
                 "贷方发生额", "对方行号", "摘要", "用途", "对方单位名称", "余额", "个性化信息"],
                ["000000000", "acc", "c1", "2026-08-05 15:25:47", "借", "1,476.80", " ",
                 "", "货代费", "", "宏达供应链（深圳）有限公司", "1,558.13", ""],
                ["000000000", "acc", "c1", "2026-08-05 15:26:01", "借", "-1,476.80", " ",
                 "", "货代费", "", "宏达供应链（深圳）有限公司", "81.33", ""],
                ["000000000", "acc", "c2", "2026-08-05 15:33:28", "借", "1,476.80", " ",
                 "", "货代费", "", "鸿达供应链（深圳）有限公司", "81.33", ""],
                ["000000000", "acc", "c3", "2026-08-05 14:11:58", "贷", " ", "786.25",
                 "991", "支付宝结算", "", "支付宝支付科技有限公司", "1,058.13", ""],
            ])
            df.to_excel(bank_dir / "historydetail1.xlsx", index=False, header=False)

            config = {"domestic_rules": {"categories": {"物流成本": ["供应链"]}}}
            rows, totals, n_files = out.parse_bank(config, root=root)

        self.assertEqual(n_files, 1)
        # 支出 3 行（含冲回），贷方收入行不进表
        self.assertEqual(len(rows), 3)
        self.assertAlmostEqual(sum(r["amount_rmb"] for r in rows), 1476.80, places=2)
        self.assertAlmostEqual(totals.get("物流成本", 0.0), 1476.80, places=2)
        # 冲回行保留负号，便于报表标注
        reversal = [r for r in rows if r["amount_rmb"] < 0]
        self.assertEqual(len(reversal), 1)
        self.assertAlmostEqual(reversal[0]["amount_rmb"], -1476.80, places=2)

    def test_parse_bank_labels_empty_payee_with_summary(self) -> None:
        import pandas as pd

        import generate_outsourcing_data as out

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            bank_dir = root / "国内数据" / "银行流水"
            bank_dir.mkdir(parents=True)
            df = pd.DataFrame([
                ["[HISTORYDETAIL]"] + [""] * 12,
                ["凭证号", "本方账号", "对方账号", "交易时间", "借/贷", "借方发生额",
                 "贷方发生额", "对方行号", "摘要", "用途", "对方单位名称", "余额", "个性化信息"],
                ["000000000", "acc", "c9", "2026-07-02 22:18:34", "借", "4.50", " ",
                 "", "跨行汇款手续费", "", None, "271.88", ""],
            ])
            df.to_excel(bank_dir / "historydetail2.xlsx", index=False, header=False)

            rows, totals, _ = out.parse_bank({"domestic_rules": {"categories": {}}}, root=root)

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["payee"], "跨行汇款手续费")
        self.assertAlmostEqual(rows[0]["amount_rmb"], 4.50, places=2)


if __name__ == "__main__":
    unittest.main()
