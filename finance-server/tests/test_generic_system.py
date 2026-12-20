# -*- coding: utf-8 -*-
"""星空亚马逊财务系统 v2.0 · 通用商业版全栈回归测试套件（零私有数据依赖，随发布包一起冒烟校验）。"""

from __future__ import annotations

import base64
import json
from pathlib import Path
import sys

from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
from fastapi.testclient import TestClient
import pytest

SERVER_ROOT = Path(__file__).resolve().parents[1]
if str(SERVER_ROOT) not in sys.path:
    sys.path.insert(0, str(SERVER_ROOT))

from app.main import app  # noqa: E402
from app.service.tax_and_system_service import get_machine_id  # noqa: E402

client = TestClient(app)


def _sign_test_license(priv: Ed25519PrivateKey, payload: dict) -> str:
    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    sig = priv.sign(raw)
    b64_p = base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=")
    b64_s = base64.urlsafe_b64encode(sig).decode("ascii").rstrip("=")
    return f"STARSKY-PRO-{b64_p}.{b64_s}"


def test_health_context_and_csrf_guard() -> None:
    """校验健康探针、动态上下文与本地回环跨站写请求拦截。"""
    h = client.get("/api/v1/health")
    assert h.status_code == 200
    assert h.json()["status"] == "ok"

    ctx = client.get("/api/v1/context")
    assert ctx.status_code == 200
    payload = ctx.json()
    assert len(payload["companies"]) >= 1
    assert any(p.startswith("20") for p in payload["periods"])

    csrf_blocked = client.post(
        "/api/v1/system/edition",
        json={"edition_mode": "commercial_public"},
        headers={"Origin": "https://malicious-site.example.com"},
    )
    assert csrf_blocked.status_code == 403


def test_cfo_cockpit_and_cross_year_queries() -> None:
    """校验 CFO 经营中枢（双轨利润、90天现金流、资产负债恒等轧平、8维雷达）及 2027 跨年期间支持。"""
    cfo = client.get("/api/v1/cfo/cockpit?company=ALL&period=2026")
    assert cfo.status_code == 200
    body = cfo.json()
    assert body["balance_sheet_lite"]["balanced"] is True
    assert len(body["health_radar"]["items"]) == 8
    assert len(body["cash_runway"]["projection_90d"]) == 4

    # 验证 2027 年度与 2027Q1 及 ALL 跨年参数绝不报 422
    for future_period in ("2027", "2027Q1", "ALL"):
        r_ov = client.get(f"/api/v1/dashboard/overview?company=ALL&period={future_period}")
        assert r_ov.status_code == 200
        r_cfo = client.get(f"/api/v1/cfo/cockpit?company=ALL&period={future_period}")
        assert r_cfo.status_code == 200


def test_ed25519_offline_license_and_isolated_v2_workflows(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """在隔离临时工作区中端到端测试：Ed25519 授权闸门 -> 新建公司向导 -> 开启 2027Q1 -> 拖拽上传归档 -> 异常票补录 -> SKU 经营毛利 -> 配置备份。"""
    import app.service.tax_and_system_service as tax_svc  # noqa: PLC0415

    # 将工作区与系统设置重定向到 tmp_path，确保不污染真实目录
    monkeypatch.setenv("FINANCE_WORKSPACE_ROOT", str(tmp_path))
    monkeypatch.setenv("FINANCE_EDITION", "commercial_public")
    monkeypatch.setattr(tax_svc, "SETTINGS_PATH", tmp_path / "system_settings.json")

    # 生成内存临时 Ed25519 密钥对用于离线签名验签测试
    priv = Ed25519PrivateKey.generate()
    pub_hex = priv.public_key().public_bytes(
        encoding=serialization.Encoding.Raw,
        format=serialization.PublicFormat.Raw,
    ).hex()
    monkeypatch.setenv("STARSKY_LICENSE_PUBLIC_KEY_HEX", pub_hex)

    # 1. 未激活商业授权时，拦截新建真实公司账套（403）
    blocked_create = client.post(
        "/api/v1/companies/create",
        json={
            "company_short": "星辰跨境",
            "company_legal": "深圳市星辰跨境电子商务有限公司",
            "store_name": "StarBrandUS",
            "site_codes": ["US", "JP"],
            "period": "2026Q4",
        },
    )
    assert blocked_create.status_code == 403

    # 2. 校验错误机器码与篡改签名均被拒绝（400）
    wrong_machine_tok = _sign_test_license(
        priv,
        {"order_id": "ORD-BAD", "machines": ["AMZ-0000-0000-0000-0000"], "max_devices": 2},
    )
    assert client.post("/api/v1/system/license/activate", json={"license_token": wrong_machine_tok}).status_code == 400
    assert client.post("/api/v1/system/license/activate", json={"license_token": wrong_machine_tok[:-4] + "AAAA"}).status_code == 400

    # 3. 签发绑定本机机器码（双机位）的合法 Ed25519 授权码并激活成功
    my_machine = get_machine_id()
    valid_tok = _sign_test_license(
        priv,
        {
            "order_id": "ORD-299-TEST",
            "buyer": "测试卖家",
            "machines": [my_machine, "AMZ-SECOND-PC02-8888"],
            "max_devices": 2,
            "inactive_release_days": 90,
        },
    )
    act = client.post("/api/v1/system/license/activate", json={"license_token": valid_tok})
    assert act.status_code == 200
    assert act.json()["data"]["activated"] is True

    # 4. 激活后通过 Web 向导新建公司账套 + 开启 2027Q1 跨年季度
    created = client.post(
        "/api/v1/companies/create",
        json={
            "company_short": "星辰跨境",
            "company_legal": "深圳市星辰跨境电子商务有限公司",
            "store_name": "StarBrandUS",
            "site_codes": ["US", "JP"],
            "period": "2026Q4",
        },
    )
    assert created.status_code == 200
    cid = created.json()["data"]["company_id"]

    open_2027 = client.post(
        "/api/v1/companies/open-period",
        json={"company_id": cid, "period": "2027Q1", "set_as_current": False},
    )
    assert open_2027.status_code == 200
    ctx_after = client.get("/api/v1/context").json()
    assert "2027" in ctx_after["periods"] and "2027Q1" in ctx_after["periods"]

    # 5. 智能拖拽多文件上传（自动分类 CSV + 扫描空白 PDF + SHA-256 重复拦截）
    tx_csv = "date/time,type,order id,sku,description,quantity,product sales,selling fees,fba fees,total\n2026-10-15,Order,111-222,SKU-A01,Pet Mat,10,250.00,-37.50,-45.00,167.50\n".encode("utf-8")
    blank_pdf = b"%PDF-1.4\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF"
    up1 = client.post(
        "/api/v1/feeding/upload",
        data={"company_id": cid, "period": "2026Q4"},
        files=[
            ("files", ("2026Q4_US_transactions.csv", tx_csv, "text/csv")),
            ("files", ("scan_unknown_invoice.pdf", blank_pdf, "application/pdf")),
        ],
    )
    assert up1.status_code == 200
    assert up1.json()["data"]["saved_count"] == 2

    # 重复上传同一份 CSV 自动按 SHA-256 跳过
    up_dup = client.post(
        "/api/v1/feeding/upload",
        data={"company_id": cid, "period": "2026Q4"},
        files=[("files", ("2026Q4_US_transactions.csv", tx_csv, "text/csv"))],
    )
    assert up_dup.status_code == 200
    assert up_dup.json()["data"]["duplicate_skipped_count"] == 1

    # 6. 空白扫描 PDF 自动进入异常票据待确认队列，在线人工补录后立即生效
    rq = client.get(f"/api/v1/feeding/review-queue?company={cid}&period=2026Q4").json()
    assert rq["pending_count"] == 1
    pending_path = rq["pending_items"][0]["file_path"]

    ov_res = client.post(
        "/api/v1/feeding/overrides",
        json={
            "company_id": cid,
            "file_path": pending_path,
            "invoice_date": "2026-10-20",
            "vendor": "东莞市优品塑胶科技有限公司",
            "invoice_no": "26442000009988776655",
            "amount_tax_included": 6800.00,
            "category": "进货成本",
        },
    )
    assert ov_res.status_code == 200
    proc_after = client.get(f"/api/v1/ledgers/procurement?company={cid}&period=2026Q4").json()
    assert proc_after["summary"]["invoice_total"] == 6800.0

    # 7. CFO 驾驶舱自动从交易明细发现 SKU-A01，保存 SKU 单价与库存后算出期末库存货值
    cfo_init = client.get(f"/api/v1/cfo/cockpit?company={cid}&period=2026Q4").json()
    discovered_skus = cfo_init["dual_track_profit"]["company_sku_ledgers"][0]["items"]
    assert any(s["sku"] == "SKU-A01" and s["sold_qty"] == 10 for s in discovered_skus)

    save_sku = client.post(
        "/api/v1/cfo/sku-inventory",
        json={
            "company_id": cid,
            "current_cash_override": 50000.0,
            "in_transit_payout_estimate": 12000.0,
            "items": [
                {
                    "sku": "SKU-A01",
                    "product_name": "Pet Mat",
                    "site_name": "美国",
                    "unit_purchase_cost": 25.0,
                    "unit_head_freight": 8.0,
                    "sold_qty": 10,
                    "fba_on_hand_qty": 100,
                    "in_transit_qty": 50,
                }
            ],
        },
    )
    assert save_sku.status_code == 200
    cfo_after = client.get(f"/api/v1/cfo/cockpit?company={cid}&period=2026Q4").json()
    assert cfo_after["dual_track_profit"]["ending_inventory_value"] == 4950.0  # (25+8)*(100+50)
    assert cfo_after["dual_track_profit"]["operating_track"]["sold_cogs"] == 330.0  # (25+8)*10
    assert cfo_after["balance_sheet_lite"]["balanced"] is True

    # 8. 五证合一批次合规台账保存与 5/5 闭环校验
    batch_save = client.post(
        "/api/v1/ledgers/logistics/batches",
        json={
            "company_id": cid,
            "period": "2026Q4",
            "batch_title": "2026Q4 美站首批海运头程",
            "fba_shipment_id": "FBA18ABC999",
            "export_mode": "9810跨境电商B2B出口",
            "contract_ref": "XC-202610-01",
            "contract_status": "已拟定存档(未盖章)",
            "purchase_vendor": "东莞市优品塑胶科技有限公司",
            "purchase_invoice_no": "26442000009988776655",
            "purchase_amount": 6800.00,
            "logistics_vendor": "深圳市通达国际货运代理有限公司",
            "logistics_invoice_no": "26442000001122334455",
            "logistics_amount": 1850.00,
            "has_customs_declaration": True,
            "has_packing_invoice": True,
            "has_fba_receipt": True,
        },
    )
    assert batch_save.status_code == 200
    assert batch_save.json()["data"]["batch"]["completeness_count"] == 5

    # 9. 一键导出配置冷备快照 ZIP
    bk = client.post("/api/v1/system/backups/export", json={"company_id": cid, "create_zip": True})
    assert bk.status_code == 200
    assert bk.json()["data"]["exported_zip"].endswith(".zip")
