# -*- coding: utf-8 -*-
from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from create_public_share_package import create_public_share_package, sanitize_text  # noqa: E402


def write(path: Path, text: str = "ok") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


class PublicSharePackageTests(unittest.TestCase):
    def test_sanitize_text_masks_private_names_ids_and_amounts(self) -> None:
        text = "某某贸易有限公司 测试店铺A TESTMCID00001 000000000001 ¥411,262.84"

        sanitized = sanitize_text(
            text,
            tokens={"某某贸易有限公司", "测试店铺A", "员工甲"},
            replacements={"某某贸易有限公司": "示例贸易有限公司", "测试店铺A": "SampleStore", "员工甲": "张三"},
        )

        self.assertNotIn("某某贸易有限公司", sanitized)
        self.assertNotIn("测试店铺A", sanitized)
        self.assertNotIn("TESTMCID00001", sanitized)
        self.assertNotIn("000000000001", sanitized)
        self.assertNotIn("411,262.84", sanitized)
        self.assertIn("示例贸易有限公司", sanitized)
        self.assertIn("SampleStore", sanitized)

    def test_sanitize_text_without_explicit_tokens_falls_back_to_generic_masks(self) -> None:
        sanitized = sanitize_text("订单 TESTMCID00001 金额 ¥411,262.84", tokens=set(), replacements={})
        self.assertNotIn("TESTMCID00001", sanitized)
        self.assertNotIn("411,262.84", sanitized)

    def test_create_public_share_package_excludes_raw_data_and_keeps_sanitized_reports(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp) / "source"
            output = Path(tmp) / "public"
            write(root / "README.md", "店铺财务系统")
            write(
                root / "config.yaml",
                "company: 某某贸易有限公司\n工资: [员工甲]\n"
                "privacy:\n  sensitive_tokens:\n    某某贸易有限公司: 示例贸易有限公司\n"
                "    测试店铺A: SampleStore\n    员工甲: 张三\n",
            )
            write(root / "工具脚本" / "generate_all.py", "print('测试店铺A')\n")
            write(root / "工具脚本" / "test_example.py", "assert '测试店铺A'\n")
            write(root / "工具脚本" / "__pycache__" / "x.pyc", "compiled")
            write(root / "站点数据" / "美国" / "交易明细表" / "请把文件放这里.txt", "放 CSV")
            write(root / "站点数据" / "美国" / "交易明细表" / "real.csv", "测试店铺A,411262.84")
            write(root / "国内数据" / "银行流水" / "real.xls", "000000000001")
            write(root / "国内数据" / "信用卡账单" / "real.pdf", "card")
            write(root / "测试数据" / "网店收入数据Q1_终版含VAT.xlsx", "workbook")
            write(
                root / "生成报表" / "index.html",
                '<a href="2026年Q1网店收入数据_终版含VAT.xlsx">Excel</a><p>某某贸易有限公司 测试店铺A ¥411,262.84</p>',
            )
            write(root / "生成报表" / "2026年Q1网店收入数据_终版含VAT.xlsx", "real workbook")
            write(root / "生成报表" / "2026年Q1网店收入数据_终版含VAT.source.json", '{"company":"某某贸易有限公司"}')
            write(root / "生成报表" / "2026年Q1财务外包数据汇总表.html", "惠州市伟胜塑料制品有限公司")

            result = create_public_share_package(root, output)

            self.assertTrue((output / "README.md").exists())
            self.assertTrue((output / "工具脚本" / "generate_all.py").exists())
            self.assertFalse((output / "工具脚本" / "test_example.py").exists())
            self.assertFalse((output / "工具脚本" / "__pycache__" / "x.pyc").exists())
            self.assertTrue((output / "站点数据" / "美国" / "交易明细表" / "请把文件放这里.txt").exists())
            self.assertFalse((output / "站点数据" / "美国" / "交易明细表" / "real.csv").exists())
            self.assertFalse((output / "国内数据" / "银行流水" / "real.xls").exists())
            self.assertFalse((output / "国内数据" / "信用卡账单" / "real.pdf").exists())
            self.assertFalse((output / "测试数据" / "网店收入数据Q1_终版含VAT.xlsx").exists())
            self.assertFalse((output / "生成报表" / "2026年Q1网店收入数据_终版含VAT.xlsx").exists())
            self.assertFalse((output / "生成报表" / "2026年Q1网店收入数据_终版含VAT.source.json").exists())
            self.assertFalse((output / "生成报表" / "2026年Q1财务外包数据汇总表.html").exists())
            html = (output / "生成报表" / "index.html").read_text(encoding="utf-8")
            self.assertNotIn("某某贸易有限公司", html)
            self.assertNotIn("测试店铺A", html)
            self.assertIn("示例贸易有限公司", html)
            self.assertNotIn("411,262.84", html)
            self.assertNotIn(".xlsx", html)
            self.assertTrue(result["zip_path"].exists())
            with zipfile.ZipFile(result["zip_path"]) as zf:
                names = zf.namelist()
            self.assertIn("README.md", names)
            self.assertNotIn("站点数据/美国/交易明细表/real.csv", names)


if __name__ == "__main__":
    unittest.main()
