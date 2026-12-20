# -*- coding: utf-8 -*-
"""回归测试：官方推送 UUID CSV 解析与去重、纯 LWA SP-API 配置、Ads API 发现与汇率同步。"""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import fetch_ads_api as ads  # noqa: E402
import fetch_erp_data as erp  # noqa: E402
import fetch_lingxing as fl  # noqa: E402
import fetch_sp_api as sp  # noqa: E402
import generate_amazon_push_reconciliation as push_rec  # noqa: E402
import quarter_close as qc  # noqa: E402
import sync_exchange_rates as rates  # noqa: E402


class PushCsvReconciliationTests(unittest.TestCase):
    def test_uuid_csv_parsing_and_sha256_dedupe(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            push_dir = root / "站点数据" / "亚马逊官方推送" / "2026Q3"
            push_dir.mkdir(parents=True)

            summary_csv = (
                '"MCID\n卖家记号","Market Place\n亚马逊商城","Quarter\n季度","Company name\n公司名称",'
                '"USCC/Taxpayer Identification Number\n统一社会信用代码/纳税人识别号","Total Revenue (RMB)\n收入总额 (RMB) (a)",'
                '"Refund Amount (RMB)\n退款金额 (RMB) (b)","Net Income (RMB)\n收入净额 (RMB) (c=a-b)",'
                '"The total amount of commission and service fees paid to the platform (RMB)\n支付给平台的技术服务费合计金额 (RMB)",'
                '"Number of Transactions (Order)\n交易（订单）数量（笔）"\n'
                "M1,amazon.com,2026Q3,demo,123,1000.00,100.00,900.00,300.00,10\n"
            )
            (push_dir / "uuid-summary.csv").write_text(summary_csv, encoding="utf-8-sig")
            # 内容完全一致的 (1).csv 副本应自动去重
            (push_dir / "uuid-summary (1).csv").write_text(summary_csv, encoding="utf-8-sig")

            rev_csv = (
                "marketplace_name,account_id,activity,order_id,shipment_id,asin,ship_date,original_currency,currency_rate,total_in_original_currency,total_cny\n"
                "amazon.com,M1,Sales,o1,s1,a1,2026-08-01,USD,6.8,147.06,1000.00\n"
                "amazon.com,M1,Refund,o2,s2,a1,2026-08-02,USD,6.8,-14.71,-100.00\n"
            )
            (push_dir / "uuid-rev.csv").write_text(rev_csv, encoding="utf-8-sig")

            fee_csv = (
                "marketplace_name,account_id,order_id,fee_description,fee_description_chinese,fee_date,"
                "original_currency,currency_rate,fee_amount_in_original_currency,fee_tax_amount_in_original_currency,"
                "fee_promotion_amount_in_original_currency,fee_total_in_original_currency,fee_amount_in_cny,"
                "fee_tax_amount_in_cny,fee_promotion_amount_in_cny,fee_total_in_cny\n"
                "amazon.com,M1,o1,Referral fee,销售佣金,2026-08-01,USD,6.8,44.12,0,0,44.12,300.00,0,0,300.00\n"
            )
            (push_dir / "uuid-fee.csv").write_text(fee_csv, encoding="utf-8-sig")

            with patch.object(push_rec, "ROOT", root):
                self.assertTrue(push_rec.has_push_files(push_dir))
                summary = push_rec.read_official_summary(push_dir)
                rev_rows, rev_by_mkt = push_rec.read_official_revenue_details(push_dir)
                fee_rows, fee_by_mkt = push_rec.read_official_fee_details(push_dir)

            self.assertEqual(len(summary), 1)
            self.assertEqual(summary[0]["official_net_income"], 900.00)
            self.assertEqual(rev_by_mkt["amazon.com"]["net_cny"], 900.00)
            self.assertEqual(fee_by_mkt["amazon.com"]["fee_total_cny"], 300.00)
            self.assertEqual(len(rev_rows), 2)
            self.assertEqual(len(fee_rows), 1)


class LwaOnlySpApiTests(unittest.TestCase):
    def test_lwa_only_headers_without_aws_keys(self) -> None:
        cfg = dict(refresh_token="rt", client_id="cid", client_secret="cs",
                   marketplace_id="ATVPDKIKX0DER", site="美国", region="NA",
                   aws_access_key="", aws_secret_key="")
        class FakeResp:
            status_code = 200
            content = b'{"ok": true}'
            text = '{"ok": true}'
            def json(self):
                return {"ok": True}
        with patch.object(sp, "_get", return_value=FakeResp()) as fake_get:
            res = sp.api_call(cfg, "lwa-tok", "GET", "/reports/2021-06-30/reports")
        self.assertEqual(res, {"ok": True})
        headers = fake_get.call_args.kwargs["headers"]
        self.assertEqual(headers["x-amz-access-token"], "lwa-tok")
        self.assertNotIn("Authorization", headers)


class ExchangeRateAndAdsTests(unittest.TestCase):
    def test_extract_rates_from_excel(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            rate_dir = root / "国内数据" / "汇率资料" / "2026Q3"
            rate_dir.mkdir(parents=True)
            df = pd.DataFrame({
                "日期": ["2026-07-01", "2026-07-02"],
                "美元": [6.80, 6.78],
                "英镑": [9.10, 9.06],
            })
            df.to_excel(rate_dir / "rates.xlsx", index=False)
            data = rates.collect_quarter_rates(root, "2026Q3")
            self.assertEqual(data["monthly"]["USD"]["2026-07"]["avg"], 6.79)
            self.assertEqual(data["monthly"]["GBP"]["2026-07"]["trading_days"], 2)

    def test_ads_smoke_not_configured(self) -> None:
        res = ads.run_smoke([])
        self.assertEqual(res["status"], "not_configured")

    def test_anti_association_lock_blocks_sp_and_ads_api(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "config.yaml").write_text(
                "period: 2026Q3\ndata_sources:\n  anti_association_lock: true\n  official_amazon_api_enabled: false\n",
                encoding="utf-8",
            )
            with self.assertRaises(SystemExit) as cm_sp:
                sp.load_sp_api_config(root)
            self.assertIn("防关联", str(cm_sp.exception))
            with self.assertRaises(SystemExit) as cm_ads:
                ads.discover_ads_configs(root)
            self.assertIn("防关联", str(cm_ads.exception))

    def test_lingxing_blocks_global_fallback_for_isolated_store(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "config.yaml").write_text(
                "period: 2026Q3\ndata_sources:\n  allow_machine_global_credentials: false\n",
                encoding="utf-8",
            )
            with self.assertRaises(SystemExit) as cm:
                fl.load_lingxing_config(root)
            self.assertIn("凭据隔离", str(cm.exception))

    def test_erp_unified_adapter_providers_and_trial_expiry(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "config.yaml").write_text(
                "period: 2026Q3\ndata_sources:\n  erp:\n    enabled: true\n    provider: seefox\n    protocol: mcp\n    lifecycle_status: trial\n",
                encoding="utf-8",
            )
            rt = erp.resolve_erp_runtime(root)
            self.assertFalse(rt["manual_only"])
            self.assertEqual(rt["provider"], "seefox")
            self.assertEqual(rt["protocol"], "mcp")
            self.assertEqual(rt["dir_name"], "赛狐数据")

            (root / "config.yaml").write_text(
                "period: 2026Q3\ndata_sources:\n  erp:\n    enabled: true\n    provider: seefox\n    protocol: openapi\n    lifecycle_status: expired_manual\n",
                encoding="utf-8",
            )
            rt_exp = erp.resolve_erp_runtime(root)
            self.assertTrue(rt_exp["manual_only"])

    def test_global_and_custom_marketplace_config_resolution(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "config.yaml").write_text(
                (
                    "period: 2026Q3\n"
                    "sites:\n"
                    "  - code: IE\n"
                    "    name: 爱尔兰站\n"
                    "    currency: EUR\n"
                    "    symbol: €\n"
                    "    folder: 爱尔兰\n"
                    "    decimal_format: eu\n"
                ),
                encoding="utf-8",
            )
            jp = qc.resolve_marketplace_config(root, "JP")
            self.assertEqual(jp["currency"], "JPY")
            self.assertEqual(jp["folder"], "日本")
            ie = qc.resolve_marketplace_config(root, "IE")
            self.assertEqual(ie["name"], "爱尔兰站")
            self.assertEqual(ie["folder"], "爱尔兰")
            self.assertEqual(ie["decimal_format"], "eu")

    def test_cfets_online_payload_parsing_and_excel_save(self) -> None:
        sample_payload = {
            "data": {
                "head": ["USD/CNY", "100JPY/CNY", "CNY/MXN"],
                "pageTotal": 1,
            },
            "records": [
                {"date": "2026-07-01", "values": ["6.8000", "4.2000", "2.5000"]},
                {"date": "2026-07-02", "values": ["6.8200", "4.2200", "2.0000"]},
            ],
        }
        rows = rates.parse_cfets_payload(sample_payload)
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0]["USD"], 6.8)
        self.assertEqual(rows[0]["JPY"], 0.042)
        self.assertEqual(rows[0]["MXN"], 0.4)
        self.assertEqual(rows[1]["MXN"], 0.5)

        class _FakeResponse:
            def __init__(self, body: bytes) -> None:
                self._body = body

            def read(self) -> bytes:
                return self._body

            def __enter__(self) -> "_FakeResponse":
                return self

            def __exit__(self, *args: object) -> None:
                return None

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            raw_bytes = json.dumps(sample_payload).encode("utf-8")
            with patch.object(rates.urllib.request, "urlopen", return_value=_FakeResponse(raw_bytes)):
                summary = rates.fetch_cfets_online(root, "2026Q3")
            self.assertTrue(summary["fetched_online"])
            self.assertEqual(summary["fetched_days"], 2)
            self.assertTrue(Path(summary["saved_file"]).exists())
            self.assertAlmostEqual(summary["monthly"]["USD"]["2026-07"]["avg"], 6.81, places=4)
            self.assertAlmostEqual(summary["monthly"]["MXN"]["2026-07"]["avg"], 0.45, places=4)


if __name__ == "__main__":
    unittest.main()
