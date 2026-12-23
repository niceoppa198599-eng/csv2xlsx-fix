"""Tests for the optional local Flask Web UI."""

from __future__ import annotations

import io

import openpyxl
import pytest

flask = pytest.importorskip("flask")

from csv2xlsx_fix.web import create_app  # noqa: E402


class TestWebUI:
    def test_index_and_health(self) -> None:
        app = create_app(max_mb=5)
        client = app.test_client()

        resp = client.get("/")
        assert resp.status_code == 200
        assert "csv2xlsx-fix" in resp.get_data(as_text=True)

        health = client.get("/health")
        assert health.status_code == 200
        data = health.get_json()
        assert data["status"] == "ok"
        assert data["max_mb"] == 5.0

    def test_upload_convert_and_download_xlsx(self) -> None:
        app = create_app(max_mb=5)
        client = app.test_client()

        csv_bytes = "编号,姓名,部门\r\n00123,示例甲,财务部\r\n".encode("gbk")
        resp = client.post(
            "/convert",
            data={"file": (io.BytesIO(csv_bytes), "report.csv")},
            content_type="multipart/form-data",
            headers={"X-Requested-With": "fetch"},
        )
        assert resp.status_code == 200
        assert resp.headers["X-CSV2XLSX-Format"] == "csv"
        assert resp.headers["X-CSV2XLSX-Encoding"] == "gbk"
        assert resp.headers["X-CSV2XLSX-Rows"] == "2"

        wb = openpyxl.load_workbook(io.BytesIO(resp.data))
        ws = wb.active
        assert ws["A2"].value == "00123"
        assert ws["B2"].value == "示例甲"
        wb.close()

    def test_rejects_oversized_upload(self) -> None:
        app = create_app(max_mb=0.1)  # ~100 KB
        client = app.test_client()

        big_bytes = b"a,b\n" + (b"1,2\n" * 40000)
        resp = client.post(
            "/convert",
            data={"file": (io.BytesIO(big_bytes), "big.csv")},
            content_type="multipart/form-data",
            headers={"X-Requested-With": "fetch"},
        )
        assert resp.status_code == 413
        assert "上限" in resp.get_json()["error"]

    def test_rejects_missing_file(self) -> None:
        app = create_app(max_mb=5)
        client = app.test_client()
        resp = client.post("/convert", headers={"X-Requested-With": "fetch"})
        assert resp.status_code == 400
