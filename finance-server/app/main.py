# -*- coding: utf-8 -*-
"""FastAPI 本地财务系统应用入口（含本地回环 Origin 防跨站安全护栏与动态公司报表预览托管）。"""

from __future__ import annotations

from collections.abc import Awaitable, Callable
import ipaddress
import logging
import os
import re

from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles

from app.api.routes import router as api_router
from app.config import APP_VERSION, WEB_DIST_DIR, setup_logging
from app.repository.workspace_repo import get_company

setup_logging()
logger = logging.getLogger("finance_server")

# NOTE: 仅允许本机回环与家庭局域网网段访问，防止监听 0.0.0.0 时暴露给非信任网段（如 WSL/代理虚拟网卡或公共 Wi-Fi）。
ALLOWED_CIDRS_RAW = os.getenv("FINANCE_ALLOWED_CIDRS", "127.0.0.1/32,::1/128,192.168.3.0/24")
ALLOWED_NETWORKS: tuple[ipaddress.IPv4Network | ipaddress.IPv6Network, ...] = tuple(
    ipaddress.ip_network(cidr.strip(), strict=False)
    for cidr in ALLOWED_CIDRS_RAW.split(",")
    if cidr.strip()
)


def _is_client_ip_allowed(host: str | None) -> bool:
    """
    校验客户端来源 IP 是否位于允许访问的白名单网段内（兼容进程内 TestClient）
    """
    if not host:
        return False
    if host == "testclient":
        return True
    try:
        ip_obj = ipaddress.ip_address(host)
    except ValueError:
        return False
    # 兼容双栈监听下 IPv4 映射为 ::ffff:192.168.3.x 的来源地址
    if isinstance(ip_obj, ipaddress.IPv6Address) and ip_obj.ipv4_mapped is not None:
        ip_obj = ip_obj.ipv4_mapped
    return any(ip_obj in network for network in ALLOWED_NETWORKS)


ALLOWED_LOCAL_ORIGIN_RE = re.compile(
    r"^https?://(127\.0\.0\.1|localhost|testserver|192\.168\.3\.\d{1,3})(:\d+)?$",
    re.I,
)

app = FastAPI(title="星空亚马逊财务系统", version=APP_VERSION)

app.add_middleware(
    CORSMiddleware,
    allow_origin_regex=r"^https?://(127\.0\.0\.1|localhost|192\.168\.3\.\d{1,3})(:\d+)?$",
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.middleware("http")
async def enforce_local_origin_guard(request: Request, call_next):
    """阻断外部网页利用浏览器跨站向本机或局域网写接口发起 CSRF 请求。"""
    if request.method in {"POST", "PUT", "PATCH", "DELETE"}:
        origin = (request.headers.get("origin") or "").strip()
        if origin and origin.lower() != "null" and not ALLOWED_LOCAL_ORIGIN_RE.match(origin):
            return JSONResponse(
                status_code=403,
                content={"detail": f"安全拦截：拒绝非本机来源的跨站写操作请求 ({origin})"},
            )
    return await call_next(request)


@app.middleware("http")
async def enforce_lan_allowlist(
    request: Request,
    call_next: Callable[[Request], Awaitable[Response]],
) -> Response:
    """
    应用层网段白名单守卫：仅放行本机与家庭局域网请求（位于 CORS 与 Origin 守卫最外层）
    """
    client_host = request.client.host if request.client else None
    if not _is_client_ip_allowed(client_host):
        logger.warning("Blocked unauthorized client IP: %s path=%s", client_host, request.url.path)
        return JSONResponse(
            status_code=403,
            content={"detail": "Forbidden: only localhost and home LAN (192.168.3.0/24) are allowed."},
        )
    return await call_next(request)


app.include_router(api_router)


@app.get("/reports/{company_id}/{report_subpath:path}")
def serve_company_report(company_id: str, report_subpath: str):
    """动态安全托管任意已存在或新创建公司的 生成报表/ 静态文件（无需重启后端即支持新公司）。"""
    try:
        company = get_company(company_id)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail="未找到对应公司报表目录") from exc

    report_root = (company.path / "生成报表").resolve()
    if not report_root.exists():
        raise HTTPException(status_code=404, detail="该公司尚未生成报表")

    target = (report_root / report_subpath).resolve()
    if not target.is_relative_to(report_root):
        raise HTTPException(status_code=403, detail="禁止越界访问报表目录外文件")
    if target.is_dir():
        index_html = target / "index.html"
        if index_html.is_file():
            return FileResponse(index_html)
        raise HTTPException(status_code=404, detail="目录无默认索引文件")
    if not target.is_file():
        raise HTTPException(status_code=404, detail="报表文件不存在")
    return FileResponse(target)


if (WEB_DIST_DIR / "assets").exists():
    app.mount("/assets", StaticFiles(directory=str(WEB_DIST_DIR / "assets")), name="web_assets")


@app.get("/{full_path:path}")
def serve_frontend(full_path: str):
    """托管 React 构建产物并支持前端单页路由回退。"""
    if full_path.startswith("api/") or full_path.startswith("reports/"):
        raise HTTPException(status_code=404, detail="Not Found")
    index_file = WEB_DIST_DIR / "index.html"
    if index_file.exists():
        candidate = (WEB_DIST_DIR / full_path).resolve()
        if full_path and candidate.is_file() and candidate.is_relative_to(WEB_DIST_DIR.resolve()):
            return FileResponse(candidate)
        return FileResponse(index_file)
    return {"message": "前端尚未构建，请运行 npm run build 后刷新", "api_docs": "/docs"}
