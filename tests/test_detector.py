"""Tests for magic-byte format detection, encoding detection, and delimiter detection."""

from __future__ import annotations

import io
import zipfile

import openpyxl
import pytest

from csv2xlsx_fix.detector import (
    OLE_MAGIC,
    detect_delimiter,
    detect_encoding,
    detect_format,
)
from csv2xlsx_fix.exceptions import EncodingDetectionError, UnsupportedFormatError


def _make_xlsx_bytes() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["标题", "数值"])
    ws.append(["测试", 123])
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _make_minimal_ods_bytes() -> bytes:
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
            '<table:table table:name="测试表">'
            '<table:table-row><table:table-cell office:value-type="string"><text:p>00123</text:p></table:table-cell></table:table-row>'
            "</table:spreadsheet></office:body></office:document-content>",
        )
    return buf.getvalue()


class TestMagicFormatDetection:
    def test_detects_ole_magic_regardless_of_extension(self) -> None:
        raw = OLE_MAGIC + b"\x00" * 64
        assert detect_format(raw, filename="fake.csv") == "ole"
        assert detect_format(raw, filename="report.et") == "ole"
        assert detect_format(raw, filename="report.xls") == "ole"

    def test_detects_xlsx_magic_even_with_csv_extension(self) -> None:
        raw = _make_xlsx_bytes()
        assert detect_format(raw, filename="misnamed.csv") == "xlsx"

    def test_detects_ods_magic(self) -> None:
        raw = _make_minimal_ods_bytes()
        assert detect_format(raw, filename="sheet.ods") == "ods"

    def test_detects_html_disguised_as_xls(self) -> None:
        html = "<html><body><table><tr><th>编号</th><th>姓名</th></tr><tr><td>001</td><td>张三</td></tr></table></body></html>"
        assert detect_format(html.encode("gbk"), filename="export.xls") == "html"
        assert detect_format(html.encode("utf-8"), filename="export.xls") == "html"

    def test_detects_plain_csv_even_with_xls_extension(self) -> None:
        csv_data = "编号,姓名,金额\n001,张三,100\n".encode("gbk")
        assert detect_format(csv_data, filename="actually_csv.xls") == "csv"

    def test_rejects_pdf_and_png_and_random_zip(self) -> None:
        with pytest.raises(UnsupportedFormatError):
            detect_format(b"%PDF-1.7\n...", filename="doc.csv")
        with pytest.raises(UnsupportedFormatError):
            detect_format(b"\x89PNG\r\n\x1a\n" + b"\x00" * 20, filename="img.xls")

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as zf:
            zf.writestr("hello.txt", "world")
        with pytest.raises(UnsupportedFormatError):
            detect_format(buf.getvalue(), filename="archive.xlsx")


class TestEncodingDetection:
    def test_utf8_with_bom(self) -> None:
        raw = "编号,姓名,部门\n001,张三,研发部\n".encode("utf-8-sig")
        res = detect_encoding(raw)
        assert res.encoding == "utf-8-sig"
        assert not res.had_errors

    def test_utf8_without_bom(self) -> None:
        raw = "订单编号,客户姓名,商品名称,备注\n00123,李四,笔记本电脑,北京市朝阳区\n".encode("utf-8")
        res = detect_encoding(raw)
        assert res.encoding == "utf-8"
        assert not res.had_errors

    def test_gbk_chinese(self) -> None:
        raw = "订单编号,客户姓名,商品名称,收货地址,备注\n00123,王五,机械键盘,上海市浦东新区,含税发票\n".encode("gbk")
        res = detect_encoding(raw)
        assert res.encoding == "gbk"
        assert not res.had_errors

    def test_big5_traditional_chinese(self) -> None:
        raw = (
            "產品編號,產品名稱,倉庫地點,庫存數量,財務報表備註\n"
            "00701,無線鍵盤,台灣台北倉庫,45,營運部門審核完成\n"
            "00702,光學滑鼠,高雄營業中心,120,採購清單確認\n"
        ).encode("big5")
        res = detect_encoding(raw)
        assert res.encoding == "big5"
        assert not res.had_errors

    def test_manual_encoding_override_and_error(self) -> None:
        raw = "编号,名称\n001,测试\n".encode("gbk")
        assert detect_encoding(raw, preferred_encoding="gbk").encoding == "gbk"
        with pytest.raises(EncodingDetectionError):
            detect_encoding(raw, preferred_encoding="utf-8")
        with pytest.raises(EncodingDetectionError):
            detect_encoding(raw, preferred_encoding="not-a-real-codec")


class TestDelimiterDetection:
    def test_detects_comma_tab_semicolon_pipe(self) -> None:
        assert detect_delimiter("a,b,c\n1,2,3\n4,5,6\n") == ","
        assert detect_delimiter("a\tb\tc\n1\t2\t3\n4\t5\t6\n") == "\t"
        assert detect_delimiter("a;b;c\n1;2;3\n4;5;6\n") == ";"
        assert detect_delimiter("a|b|c\n1|2|3\n4|5|6\n") == "|"

    def test_manual_delimiter_override(self) -> None:
        assert detect_delimiter("a,b,c\n1,2,3\n", preferred_delimiter=";") == ";"
        assert detect_delimiter("a,b,c\n", preferred_delimiter="tab") == "\t"
        assert detect_delimiter("a,b,c\n", preferred_delimiter=r"\t") == "\t"
