# -*- coding: utf-8 -*-
"""fetch_lingxing 配置解析的回归测试：公司 config.yaml 优先，env/技能路径向后兼容。"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import fetch_lingxing as fl


def write(path: Path, text: str) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")
    return path


class LingxingConfigTests(unittest.TestCase):
    def test_company_config_section_takes_precedence(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            write(root / "config.yaml",
                  "period: 2026Q2\n"
                  "lingxing:\n  enabled: true\n  app_id: C123\n  app_secret: SEC\n"
                  "  stores:\n    - {sid: 1, nickname: shop-US}\n")
            with patch.dict("os.environ", {"LINGXING_CONFIG": "C:\\should\\be\\ignored.yaml"}):
                cfg = fl.load_lingxing_config(root)
        self.assertEqual(cfg["app_id"], "C123")
        self.assertEqual(cfg["base_url"], "https://openapi.lingxing.com")
        self.assertTrue(cfg["_path"].endswith("config.yaml"))
        self.assertEqual(cfg["_stores"], [{"sid": 1, "nickname": "shop-US"}])

    def test_disabled_section_falls_back_to_env_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            write(root / "config.yaml", "period: 2026Q2\nlingxing:\n  enabled: false\n")
            env_file = write(Path(tmp) / "skill.yaml",
                             "lingxing:\n  app_id: S1\n  app_secret: S2\n  base_url: https://x.example\n"
                             "stores:\n  - {sid: 9, nickname: shop-UK}\n")
            with patch.dict("os.environ", {"LINGXING_CONFIG": str(env_file)}):
                cfg = fl.load_lingxing_config(root)
        self.assertEqual(cfg["app_id"], "S1")
        self.assertEqual(cfg["_stores"], [{"sid": 9, "nickname": "shop-UK"}])

    def test_missing_everything_exits_with_guidance(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            write(root / "config.yaml", "period: 2026Q2\n")
            with patch.dict("os.environ", {}, clear=False):
                import os
                os.environ.pop("LINGXING_CONFIG", None)
                with patch.object(fl, "DEFAULT_LINGXING_CONFIG", Path(tmp) / "not-exist.yaml"):
                    with self.assertRaises(SystemExit) as cm:
                        fl.load_lingxing_config(root)
        self.assertIn("lingxing", str(cm.exception))


if __name__ == "__main__":
    unittest.main()
