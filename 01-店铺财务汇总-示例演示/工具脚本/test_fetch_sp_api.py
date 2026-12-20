# -*- coding: utf-8 -*-
"""fetch_sp_api 的回归测试：签名确定性、LWA 请求、TSV→统一交易明细转换（全部 mock，不联网）。"""

from __future__ import annotations

import csv
import io
import re
import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import patch

import fetch_sp_api as sp


SIGV4_CFG = dict(refresh_token="rt", client_id="cid", client_secret="cs",
                 aws_access_key="AKIDEXAMPLE", aws_secret_key="sk",
                 marketplace_id="ATVPDKIKX0DER", site="美国", region="NA")

FIXTURE_TSV = (
    "settlement-id\tsettlement-start-date\tsettlement-end-date\tdeposit-date\ttotal-amount\tcurrency\t"
    "transaction-type\torder-id\tmerchant-order-id\tshipment-id\tmarketplace-name\tamount-type\t"
    "amount-description\tamount\tfulfilled-by\tposted-date\tposted-date-time\torder-item-code\n"
    "111-222\t2026-04-01\t2026-04-14\t2026-04-16\t90.00\tUSD\tOrder\t111-0000001-1\t\t\tAmazon.com\t"
    "Principal\tSale\t100.00\tAMAZON\t2026-04-02\t2026-04-02T12:00:00+00:00\t1\n"
    "111-222\t2026-04-01\t2026-04-14\t2026-04-16\t90.00\tUSD\tOrder\t111-0000001-1\t\t\tAmazon.com\t"
    "Commission\tCommission\t-15.00\tAMAZON\t2026-04-02\t2026-04-02T12:00:00+00:00\t1\n"
    "111-222\t2026-04-01\t2026-04-14\t2026-04-16\t90.00\tUSD\tOrder\t111-0000001-1\t\t\tAmazon.com\t"
    "MarketplaceFacilitatorTax\tSales Tax Collected\t8.00\tAMAZON\t2026-04-02\t2026-04-02T12:00:00+00:00\t1\n"
    "111-222\t2026-04-01\t2026-04-14\t2026-04-16\t-11.50\tUSD\tRefund\t111-0000001-2\t\t\tAmazon.com\t"
    "PrincipalRefund\tRefund\t-10.00\tAMAZON\t2026-04-05\t2026-04-05T12:00:00+00:00\t2\n"
    "111-222\t2026-04-01\t2026-04-14\t2026-04-16\t-50.00\tUSD\tServiceFee\t\t\t\tAmazon.com\t"
    "ServiceFee\tCost of Advertising\t-50.00\tAMAZON\t2026-04-10\t2026-04-10T12:00:00+00:00\t\n"
    "111-222\t2026-04-01\t2026-04-14\t2026-04-16\t-12.34\tUSD\tFBAInventoryFee\t\t\tFBA1\tAmazon.com\t"
    "FulfillmentFee\tFBAPerUnitFulfillmentFee\t-12.34\tAMAZON\t2026-04-11\t2026-04-11T12:00:00+00:00\t\n"
    "111-222\t2026-04-01\t2026-04-14\t2026-04-16\t-1.00\tUSD\tServiceFee\t\t\t\tAmazon.com\t"
    "WeirdFee\tMystery\t-1.00\tAMAZON\t2026-04-12\t2026-04-12T12:00:00+00:00\t\n"
    "333-444\t2026-05-01\t2026-05-14\t2026-05-16\t55.00\tUSD\tOrder\t111-0000002-1\t\t\tAmazon.com\t"
    "Principal\tSale\t55.00\tAMAZON\t2026-05-03\t2026-05-03T12:00:00+00:00\t3\n"
)


def _col_sum(rows: list[list[str]], col_name: str) -> float:
    idx = sp.COLUMNS.index(col_name)
    return sum(float(r[idx]) for r in rows)


class SigV4Tests(unittest.TestCase):
    def test_structure_and_determinism(self) -> None:
        url = "https://sellingpartnerapi-na.amazon.com/reports/2021-06-30/reports"
        now = datetime(2026, 4, 1, 12, 0, 0, tzinfo=timezone.utc)
        h = sp.sigv4_headers("POST", url, "{}", "us-east-1", "AKIDEXAMPLE", "sk", "lwa-token", now)
        self.assertTrue(h["Authorization"].startswith(
            "AWS4-HMAC-SHA256 Credential=AKIDEXAMPLE/20260401/us-east-1/execute-api/aws4_request"))
        self.assertIn("x-amz-access-token", h["Authorization"])
        self.assertEqual(h["x-amz-date"], "20260401T120000Z")
        self.assertEqual(h["x-amz-access-token"], "lwa-token")
        sig = h["Authorization"].rsplit("Signature=", 1)[1]
        self.assertTrue(re.fullmatch(r"[0-9a-f]{64}", sig))
        h2 = sp.sigv4_headers("POST", url, "{}", "us-east-1", "AKIDEXAMPLE", "sk", "lwa-token", now)
        self.assertEqual(h["Authorization"], h2["Authorization"])

    def test_signature_changes_with_body(self) -> None:
        url = "https://sellingpartnerapi-na.amazon.com/reports/2021-06-30/reports"
        now = datetime(2026, 4, 1, 12, 0, 0, tzinfo=timezone.utc)
        a = sp.sigv4_headers("POST", url, '{"a":1}', "us-east-1", "AK", "sk", "t", now)
        b = sp.sigv4_headers("POST", url, '{"a":2}', "us-east-1", "AK", "sk", "t", now)
        self.assertNotEqual(a["Authorization"], b["Authorization"])


class LwaTokenTests(unittest.TestCase):
    def test_posts_refresh_grant(self) -> None:
        class R:
            status_code = 200
            text = ""
            def json(self):
                return {"access_token": "TOKEN123"}
        with patch.object(sp, "_post", return_value=R()) as fake:
            token = sp.lwa_token(SIGV4_CFG)
        self.assertEqual(token, "TOKEN123")
        kwargs = fake.call_args.kwargs
        self.assertEqual(kwargs["data"]["grant_type"], "refresh_token")
        self.assertEqual(kwargs["data"]["refresh_token"], "rt")


class ConvertTests(unittest.TestCase):
    def setUp(self) -> None:
        self.rows = sp.parse_flat_file(FIXTURE_TSV.encode("utf-8"))
        self.months, self.warnings = sp.convert_rows(self.rows)

    def test_money_conservation_per_column(self) -> None:
        april = self.months["2026-04"]
        self.assertAlmostEqual(_col_sum(april, "product sales"), 90.00, places=2)
        self.assertAlmostEqual(_col_sum(april, "product sales tax"), 8.00, places=2)
        self.assertAlmostEqual(_col_sum(april, "selling fees"), -65.00, places=2)
        self.assertAlmostEqual(_col_sum(april, "fba fees"), -12.34, places=2)
        self.assertAlmostEqual(_col_sum(april, "other"), -1.00, places=2)

    def test_ad_row_recognized_by_pipeline_conventions(self) -> None:
        ad_rows = [r for r in self.months["2026-04"]
                   if r[2] == "Service Fee" and "Cost of Advertising" in r[3]]
        self.assertEqual(len(ad_rows), 1)
        self.assertEqual(float(ad_rows[0][4]), -50.00)

    def test_date_format_matches_pipeline_month_parser(self) -> None:
        # 管道用 "Apr 2, 2026 ..." 的第二段英文月份识别月份
        first = self.months["2026-04"][0][0]
        self.assertRegex(first, r"^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) \d{1,2}, \d{4} 12:00:00 AM$")

    def test_unknown_amount_type_goes_to_other_with_warning(self) -> None:
        self.assertTrue(any("WeirdFee" in w for w in self.warnings))

    def test_month_split(self) -> None:
        self.assertIn("2026-05", self.months)
        self.assertEqual(len(self.months["2026-05"]), 1)


class WriteAndConfigTests(unittest.TestCase):
    def test_write_month_files_utf8sig_and_collision_warning(self) -> None:
        months, warnings = sp.convert_rows(sp.parse_flat_file(FIXTURE_TSV.encode("utf-8")))
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            (base / "MonthlyUnifiedTransaction-2026-04.csv").write_text("手工导出", encoding="utf-8-sig")
            written = sp.write_month_files(base, months, {"origin": "sp_api"})
            names = sorted(p.name for p in written)
            self.assertEqual(names, ["MonthlyUnifiedTransaction-2026-04-SPAPI.csv",
                                     "MonthlyUnifiedTransaction-2026-05-SPAPI.csv"])
            with (base / names[0]).open(encoding="utf-8-sig", newline="") as f:
                header = next(csv.reader(f))
            self.assertEqual(header, sp.COLUMNS)
            source = (base / "MonthlyUnifiedTransaction-2026-04-SPAPI.source.json").read_text(encoding="utf-8")
            self.assertIn("sp_api", source)

    def test_load_config_disabled_raises(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "config.yaml").write_text("sp_api:\n  enabled: false\n", encoding="utf-8")
            with self.assertRaises(SystemExit):
                sp.load_sp_api_config(root)

    def test_load_config_missing_fields(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "config.yaml").write_text(
                "sp_api:\n  enabled: true\n  refresh_token: rt\n", encoding="utf-8")
            with self.assertRaises(SystemExit):
                sp.load_sp_api_config(root)

    def test_load_config_ok_and_region_normalized(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "config.yaml").write_text(
                "sp_api:\n  enabled: true\n  refresh_token: rt\n  client_id: c\n  client_secret: s\n"
                "  aws_access_key: ak\n  aws_secret_key: sk\n  marketplace_id: M\n  site: 美国\n"
                "  region: na\n", encoding="utf-8")
            cfg = sp.load_sp_api_config(root)
            self.assertEqual(cfg["region"], "NA")


if __name__ == "__main__":
    unittest.main()
