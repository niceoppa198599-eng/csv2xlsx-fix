"""Tests for CSV, HTML, XLSX, ODS, and OLE parsers."""

from __future__ import annotations

import io
import zipfile

import pytest

from csv2xlsx_fix.exceptions import LibreOfficeNotFoundError
from csv2xlsx_fix.parsers import (
    parse_csv_bytes,
    parse_html_bytes,
    parse_ods_bytes,
    parse_ole_via_libreoffice,
)


class TestHtmlParser:
    def test_multi_table_with_gbk_and_spans(self) -> None:
        html = """<!DOCTYPE html>
<html>
<head><style>td { color: red; }</style><script>var x = 1;</script></head>
<body>
  <table data-sheet-name="汇总表">
    <tr><th colspan="2">基本信息</th><th>数量</th></tr>
    <tr><td rowspan="2">华东区</td><td>00123</td><td>10</td></tr>
    <tr><td>00124</td><td>20</td></tr>
  </table>
  <table>
    <caption>明细表</caption>
    <tr><td>产品A<br>批次01</td><td>99.5</td></tr>
  </table>
</body>
</html>
"""
        res = parse_html_bytes(html.encode("gbk"))
        assert res.encoding == "gbk"
        assert len(res.sheets) == 2

        s1 = res.sheets[0]
        assert s1.name == "汇总表"
        assert s1.rows[0] == ["基本信息", "", "数量"]
        assert s1.rows[1] == ["华东区", "00123", "10"]
        assert s1.rows[2] == ["", "00124", "20"]

        s2 = res.sheets[1]
        assert s2.name == "明细表"
        assert s2.rows[0] == ["产品A\n批次01", "99.5"]


class TestCsvParser:
    def test_parses_quoted_commas_and_bom(self) -> None:
        raw = '编号,名称,备注\n00123,"商品,含逗号",正常\n'.encode("utf-8-sig")
        res = parse_csv_bytes(raw, sheet_name="订单")
        assert res.encoding == "utf-8-sig"
        assert res.delimiter == ","
        assert res.sheets[0].rows == [
            ["编号", "名称", "备注"],
            ["00123", "商品,含逗号", "正常"],
        ]


class TestOdsParser:
    def test_parses_repeated_cells_and_preserves_leading_zero_string(self) -> None:
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as zf:
            zf.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
            zf.writestr(
                "content.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"'
                ' xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"'
                ' xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">'
                "<office:body><office:spreadsheet>"
                '<table:table table:name="第一页">'
                "<table:table-row>"
                '<table:table-cell office:value-type="string"><text:p>00123</text:p></table:table-cell>'
                '<table:table-cell office:value-type="float" office:value="42"><text:p>42</text:p></table:table-cell>'
                '<table:table-cell table:number-columns-repeated="2000"/>'
                "</table:table-row>"
                '<table:table-row table:number-rows-repeated="5000"><table:table-cell/></table:table-row>'
                "</table:table>"
                "</office:spreadsheet></office:body></office:document-content>",
            )
        res = parse_ods_bytes(buf.getvalue())
        assert len(res.sheets) == 1
        assert res.sheets[0].name == "第一页"
        assert res.sheets[0].rows == [["00123", 42]]


class TestLibreOfficeMissing:
    def test_raises_clear_error_when_libreoffice_missing(self, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setattr("csv2xlsx_fix.parsers.find_libreoffice", lambda: None)
        with pytest.raises(LibreOfficeNotFoundError) as exc_info:
            parse_ole_via_libreoffice(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 32, "legacy.xls")
        msg = str(exc_info.value)
        assert "LibreOffice" in msg
        assert "apt install" in msg
        assert "brew install" in msg
