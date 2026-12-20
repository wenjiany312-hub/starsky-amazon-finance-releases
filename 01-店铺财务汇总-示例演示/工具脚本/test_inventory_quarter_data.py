# -*- coding: utf-8 -*-
"""inventory_quarter_data 的回归测试：站点目录名归一化（美国站→美国）。"""

from __future__ import annotations

import unittest

from inventory_quarter_data import count_files, site_folder


class SiteFolderTests(unittest.TestCase):
    def test_display_name_with_zhan_suffix_maps_to_data_folder(self) -> None:
        # config 常见写法：name=美国站（展示名），数据目录是 美国/
        self.assertEqual(site_folder({"name": "美国站", "code": "US"}), "美国")
        self.assertEqual(site_folder({"name": "英国站"}), "英国")

    def test_plain_name_and_folder_key(self) -> None:
        self.assertEqual(site_folder({"name": "美国"}), "美国")
        self.assertEqual(site_folder({"name": "美国站", "folder": "美国"}), "美国")

    def test_fallback_to_code_and_no_mangling(self) -> None:
        self.assertEqual(site_folder({"code": "US"}), "US")
        self.assertEqual(site_folder({}), "")


class CountFilesTests(unittest.TestCase):
    def test_counts_data_files_excluding_temp_and_dirs(self) -> None:
        import tempfile
        from pathlib import Path

        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            (base / "a.csv").write_text("x", encoding="utf-8")
            (base / "b.PDF").write_bytes(b"x")
            (base / "~$tmp.xlsx").write_bytes(b"x")  # Excel 打开时的临时文件
            (base / "note.txt").write_text("x", encoding="utf-8")  # 非数据后缀
            (base / "sub").mkdir()
            self.assertEqual(count_files(base), 2)
            self.assertEqual(count_files(base / "not-exist"), 0)


if __name__ == "__main__":
    unittest.main()
