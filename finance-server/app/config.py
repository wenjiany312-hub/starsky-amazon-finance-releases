# -*- coding: utf-8 -*-
"""本地财务系统后端核心配置、动态跨年期间规则与日志脱敏定义。"""

from __future__ import annotations

from datetime import date
import logging
import os
import re
from pathlib import Path
from typing import Any

APP_VERSION = "2.0.10"
WORKSPACE_ROOT = Path(os.getenv("FINANCE_WORKSPACE_ROOT", str(Path(__file__).resolve().parents[2]))).resolve()
SERVER_ROOT = Path(__file__).resolve().parents[1]
WEB_DIST_DIR = WORKSPACE_ROOT / "finance-web" / "dist"
DEFAULT_PORT = int(os.getenv("FINANCE_PORT", "18765"))
DEFAULT_YEAR = 2026
QUARTERS = ("2026Q1", "2026Q2", "2026Q3", "2026Q4")

PERIOD_PATTERN = r"^(ALL|20\d{2}|20\d{2}Q[1-4])$"
QUARTER_PATTERN = r"^20\d{2}Q[1-4]$"
YEAR_PATTERN = r"^20\d{2}$"

# NOTE: 已清空全部私有公司硬编码元数据，统一由 workspace_repo 扫描工作区目录与各公司 config.yaml 动态加载。
COMPANY_METADATA: dict[str, dict[str, Any]] = {}


def quarters_for_year(year: int | str) -> tuple[str, str, str, str]:
    """生成指定年份的四个标准季度标识。"""
    y = int(year)
    return (f"{y}Q1", f"{y}Q2", f"{y}Q3", f"{y}Q4")


def is_quarter_period(period: str) -> bool:
    """判断期间字符串是否为单季度（如 2026Q3、2027Q1）。"""
    return bool(re.fullmatch(QUARTER_PATTERN, (period or "").strip()))


def is_year_period(period: str) -> bool:
    """判断期间字符串是否为完整年度（如 2026、2027）。"""
    return bool(re.fullmatch(YEAR_PATTERN, (period or "").strip()))


def current_calendar_year() -> int:
    """获取当前日历年份（兜底不早于 DEFAULT_YEAR）。"""
    return max(DEFAULT_YEAR, date.today().year)


class SensitiveMaskFilter(logging.Filter):
    """过滤日志中的密钥、Token、私钥及敏感凭据字段，严禁明文外泄。"""

    _PATTERNS = [
        re.compile(
            r"(refresh_token|client_secret|app_secret|aws_secret_key|access_token|private_key|license_key)\s*[:=]\s*[^\s,;]+",
            re.I,
        ),
        re.compile(r"(Atzr\|[A-Za-z0-9._-]+)"),
        re.compile(r"-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----[\s\S]*?-----END [A-Z0-9 ]*PRIVATE KEY-----"),
    ]

    def filter(self, record: logging.LogRecord) -> bool:
        if isinstance(record.msg, str):
            msg = record.msg
            for pattern in self._PATTERNS:
                msg = pattern.sub(
                    lambda m: f"{m.group(1).split('=')[0].split(':')[0]}=***MASKED***" if m.lastindex else "***MASKED***",
                    msg,
                )
            record.msg = msg
        return True


def setup_logging() -> logging.Logger:
    """初始化后端日志系统。"""
    log_dir = SERVER_ROOT / "logs"
    log_dir.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("finance_server")
    if not logger.handlers:
        logger.setLevel(logging.INFO)
        formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s")
        stream_handler = logging.StreamHandler()
        stream_handler.setFormatter(formatter)
        stream_handler.addFilter(SensitiveMaskFilter())
        file_handler = logging.FileHandler(log_dir / "server.log", encoding="utf-8")
        file_handler.setFormatter(formatter)
        file_handler.addFilter(SensitiveMaskFilter())
        logger.addHandler(stream_handler)
        logger.addHandler(file_handler)
    return logger
