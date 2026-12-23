"""Tests for conservative type inference, sheet name handling, and XLSX output."""

from __future__ import annotations

import io

import openpyxl

from csv2xlsx_fix.parsers import SheetData
from csv2xlsx_fix.writer import coerce_cell_value, sanitize_sheet_name, write_xlsx_bytes


class TestConservativeTyping:
    def test_preserves_leading_zeros_as_text(self) -> None:
        for sample in ("00123", "01", "0000", "-007", "-0", "00.5"):
            val, force_text = coerce_cell_value(sample, from_text=True)
            assert val == sample
            assert isinstance(val, str)
            assert force_text is True

    def test_converts_clean_short_numbers(self) -> None:
        assert coerce_cell_value("0", from_text=True) == (0, False)
        assert coerce_cell_value("12345", from_text=True) == (12345, False)
        assert coerce_cell_value("-42", from_text=True) == (-42, False)
        assert coerce_cell_value("0.5", from_text=True) == (0.5, False)
        assert coerce_cell_value("-19.95", from_text=True) == (-19.95, False)

    def test_keeps_long_ids_dates_scientific_and_symbols_as_text(self) -> None:
        cases = [
            "13800138000",          # 11-digit phone number
            "6222021234567890123",  # 19-digit bank card
            "110101199001011234",   # 18-digit ID
            "2026-01-05",           # date
            "3-4",                  # grade/floor
            "1E5",                  # scientific-like part code
            "+8613800138000",       # '+' prefixed
            "1,234.56",             # comma formatted
            "98.5%",                # percentage
            "true",                 # boolean-like string
        ]
        for sample in cases:
            val, _ = coerce_cell_value(sample, from_text=True)
            assert val == sample
            assert isinstance(val, str)

    def test_all_text_mode(self) -> None:
        val, force_text = coerce_cell_value("123", from_text=True, all_text=True)
        assert val == "123"
        assert force_text is True


class TestSheetNameSanitization:
    def test_deduplicates_and_sanitizes_sheet_names(self) -> None:
        used: set[str] = set()
        assert sanitize_sheet_name("销售/汇总:2026*", used) == "销售_汇总_2026_"
        assert sanitize_sheet_name("销售/汇总:2026*", used) == "销售_汇总_2026__2"
        assert sanitize_sheet_name("销售/汇总:2026*", used) == "销售_汇总_2026__3"
        assert sanitize_sheet_name("", used) == "Sheet"
        assert sanitize_sheet_name("sheet", used) == "sheet_2"

    def test_truncates_over_31_chars_with_unique_suffix(self) -> None:
        used: set[str] = set()
        long_name = "超长工作表名称" * 10
        n1 = sanitize_sheet_name(long_name, used)
        n2 = sanitize_sheet_name(long_name, used)
        assert len(n1) <= 31
        assert len(n2) <= 31
        assert n1 != n2


class TestXlsxWriter:
    def test_writes_multisheet_preserves_leading_zeros_and_formula_like_csv_text(self) -> None:
        sheets = [
            SheetData(
                name="订单",
                rows=[
                    ["编号", "手机", "数量", "公式样文本"],
                    ["00123", "13800000001", "5", "=SUM(A1:A2)"],
                ],
                from_text=True,
            ),
            SheetData(name="订单", rows=[["第二表", "0009"]], from_text=True),
        ]
        xlsx_bytes, names, total_rows = write_xlsx_bytes(sheets)
        assert names == ["订单", "订单_2"]
        assert total_rows == 3

        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        assert wb.sheetnames == ["订单", "订单_2"]
        ws = wb["订单"]
        assert ws["A2"].value == "00123"
        assert isinstance(ws["A2"].value, str)
        assert ws["A2"].number_format == "@"
        assert ws["B2"].value == "13800000001"
        assert isinstance(ws["B2"].value, str)
        assert ws["C2"].value == 5
        assert isinstance(ws["C2"].value, int)
        # Formula-like string from CSV stays string type, not formula
        assert ws["D2"].value == "=SUM(A1:A2)"
        assert ws["D2"].data_type == "s"
        wb.close()
