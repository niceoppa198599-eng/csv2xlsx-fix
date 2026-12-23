"""Parsers for CSV/TSV text, HTML tables, XLSX workbooks, ODS spreadsheets, and OLE (.xls/.et) via LibreOffice."""

from __future__ import annotations

import csv
import io
import os
import re
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

import openpyxl

from .detector import detect_delimiter, detect_encoding
from .exceptions import LibreOfficeConversionError, LibreOfficeNotFoundError

# OpenDocument namespaces
_ODS_NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
}

_X_NAME_RE = re.compile(r"<x:Name>(.*?)</x:Name>", re.IGNORECASE | re.DOTALL)


@dataclass
class SheetData:
    """Intermediate representation of a worksheet."""

    name: str
    rows: list[list[Any]]
    # True when cells came from untyped text (CSV/HTML) and should go through conservative inference
    from_text: bool = True


@dataclass
class ParseResult:
    """Result returned by format parsers."""

    sheets: list[SheetData]
    encoding: str | None = None
    delimiter: str | None = None
    warnings: list[str] | None = None


def parse_csv_bytes(
    data: bytes,
    sheet_name: str = "Sheet1",
    preferred_encoding: str | None = None,
    preferred_delimiter: str | None = None,
) -> ParseResult:
    """Parse plain text CSV/TSV bytes into a single SheetData."""
    enc_res = detect_encoding(data, preferred_encoding=preferred_encoding)
    warnings: list[str] = []
    if enc_res.had_errors:
        warnings.append(
            f"检测到无法严格解码的字节，已使用 {enc_res.encoding}（替换非法字符）兜底读取"
        )
        text = data.decode(enc_res.encoding, errors="replace")
    else:
        text = data.decode(enc_res.encoding, errors="strict")

    # Strip stray leading BOM if user explicitly passed 'utf-8' on a BOM file
    if text.startswith("\ufeff"):
        text = text[1:]

    delimiter = detect_delimiter(text, preferred_delimiter=preferred_delimiter)

    rows: list[list[str]] = []
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    for row in reader:
        rows.append(row)

    return ParseResult(
        sheets=[SheetData(name=sheet_name or "Sheet1", rows=rows, from_text=True)],
        encoding=enc_res.encoding,
        delimiter=delimiter,
        warnings=warnings or None,
    )


class _HtmlTableParser(HTMLParser):
    """Stdlib HTML parser extracting one or more <table> elements with colspan/rowspan support."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.tables: list[tuple[str | None, list[list[str]]]] = []
        self._table_stack: list[dict[str, Any]] = []
        self._skip_depth: int = 0
        self._in_caption: bool = False
        self._caption_buf: list[str] = []

    def _current_table(self) -> dict[str, Any] | None:
        return self._table_stack[-1] if self._table_stack else None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag = tag.lower()
        if tag in ("script", "style"):
            self._skip_depth += 1
            return
        if self._skip_depth > 0:
            return

        attr_map = {k.lower(): (v or "") for k, v in attrs}

        if tag == "table":
            name = (
                attr_map.get("data-sheet-name")
                or attr_map.get("title")
                or attr_map.get("id")
                or None
            )
            self._table_stack.append(
                {
                    "name": name,
                    "grid": {},  # (row_idx, col_idx) -> str
                    "row_idx": -1,
                    "col_idx": 0,
                    "max_col": 0,
                    "in_cell": False,
                    "cell_buf": [],
                    "cell_rowspan": 1,
                    "cell_colspan": 1,
                }
            )
            return

        tbl = self._current_table()
        if tbl is None:
            return

        if tag == "caption":
            self._in_caption = True
            self._caption_buf = []
        elif tag == "tr":
            # Close any unclosed cell from malformed HTML
            if tbl["in_cell"]:
                self._finish_cell(tbl)
            tbl["row_idx"] += 1
            tbl["col_idx"] = 0
        elif tag in ("td", "th"):
            if tbl["in_cell"]:
                self._finish_cell(tbl)
            if tbl["row_idx"] < 0:
                tbl["row_idx"] = 0
            # Advance past any cells already occupied by a previous rowspan
            while (tbl["row_idx"], tbl["col_idx"]) in tbl["grid"]:
                tbl["col_idx"] += 1
            tbl["in_cell"] = True
            tbl["cell_buf"] = []
            tbl["cell_rowspan"] = self._parse_span(attr_map.get("rowspan"))
            tbl["cell_colspan"] = self._parse_span(attr_map.get("colspan"))
        elif tag == "br" and tbl["in_cell"]:
            tbl["cell_buf"].append("\n")

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag in ("script", "style"):
            if self._skip_depth > 0:
                self._skip_depth -= 1
            return
        if self._skip_depth > 0:
            return

        tbl = self._current_table()
        if tbl is None:
            return

        if tag == "caption" and self._in_caption:
            self._in_caption = False
            cap = "".join(self._caption_buf).strip()
            if cap:
                tbl["name"] = cap
        elif tag in ("td", "th") and tbl["in_cell"]:
            self._finish_cell(tbl)
        elif tag == "tr":
            if tbl["in_cell"]:
                self._finish_cell(tbl)
        elif tag == "table":
            if tbl["in_cell"]:
                self._finish_cell(tbl)
            finished = self._table_stack.pop()
            rows = self._grid_to_rows(finished)
            if rows:
                self.tables.append((finished["name"], rows))

    def handle_data(self, data: str) -> None:
        if self._skip_depth > 0:
            return
        if self._in_caption:
            self._caption_buf.append(data)
            return
        tbl = self._current_table()
        if tbl is not None and tbl["in_cell"]:
            tbl["cell_buf"].append(data)

    @staticmethod
    def _parse_span(raw: str | None) -> int:
        if not raw:
            return 1
        try:
            val = int(raw.strip())
            return max(1, min(val, 200))
        except ValueError:
            return 1

    @staticmethod
    def _finish_cell(tbl: dict[str, Any]) -> None:
        raw_text = "".join(tbl["cell_buf"]).replace("\r\n", "\n").replace("\r", "\n")
        # Normalize spaces around newlines while keeping intentional line breaks
        lines = [re.sub(r"[ \t]+", " ", part).strip() for part in raw_text.split("\n")]
        text = "\n".join(lines).strip()

        r0 = tbl["row_idx"]
        c0 = tbl["col_idx"]
        rspan = tbl["cell_rowspan"]
        cspan = tbl["cell_colspan"]

        for dr in range(rspan):
            for dc in range(cspan):
                val = text if (dr == 0 and dc == 0) else ""
                tbl["grid"][(r0 + dr, c0 + dc)] = val

        tbl["col_idx"] = c0 + cspan
        tbl["max_col"] = max(tbl["max_col"], tbl["col_idx"])
        tbl["in_cell"] = False
        tbl["cell_buf"] = []

    @staticmethod
    def _grid_to_rows(tbl: dict[str, Any]) -> list[list[str]]:
        grid = tbl["grid"]
        if not grid:
            return []
        max_r = max(r for r, _ in grid)
        max_c = max(c for _, c in grid)
        rows: list[list[str]] = []
        for r in range(max_r + 1):
            row = [grid.get((r, c), "") for c in range(max_c + 1)]
            rows.append(row)
        return rows


def parse_html_bytes(
    data: bytes,
    preferred_encoding: str | None = None,
) -> ParseResult:
    """Parse HTML-table-based .xls/.html bytes into one or more SheetData objects."""
    enc_res = detect_encoding(data, preferred_encoding=preferred_encoding)
    warnings: list[str] = []
    if enc_res.had_errors:
        warnings.append(
            f"HTML 文件存在无法严格解码的字节，已使用 {enc_res.encoding}（替换非法字符）读取"
        )
        text = data.decode(enc_res.encoding, errors="replace")
    else:
        text = data.decode(enc_res.encoding, errors="strict")

    if text.startswith("\ufeff"):
        text = text[1:]

    # Extract optional Excel XML worksheet names if exported by Office/WPS HTML
    excel_names = [m.strip() for m in _X_NAME_RE.findall(text) if m.strip()]

    parser = _HtmlTableParser()
    parser.feed(text)
    parser.close()

    sheets: list[SheetData] = []
    for idx, (tbl_name, rows) in enumerate(parser.tables):
        name = tbl_name
        if not name and idx < len(excel_names):
            name = excel_names[idx]
        if not name:
            name = f"Sheet{idx + 1}"
        sheets.append(SheetData(name=name, rows=rows, from_text=True))

    if not sheets:
        sheets.append(SheetData(name="Sheet1", rows=[], from_text=True))
        warnings.append("HTML 文件中未解析到有效表格行")

    return ParseResult(
        sheets=sheets,
        encoding=enc_res.encoding,
        delimiter=None,
        warnings=warnings or None,
    )


def parse_xlsx_bytes(data: bytes) -> ParseResult:
    """Read an existing .xlsx file into normalized SheetData objects."""
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    sheets: list[SheetData] = []
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows: list[list[Any]] = []
            for row in ws.iter_rows(values_only=True):
                rows.append(list(row))
            # Trim trailing completely empty rows
            while rows and all(cell is None or cell == "" for cell in rows[-1]):
                rows.pop()
            sheets.append(SheetData(name=sheet_name, rows=rows, from_text=False))
    finally:
        wb.close()

    if not sheets:
        sheets.append(SheetData(name="Sheet1", rows=[], from_text=False))

    return ParseResult(sheets=sheets, encoding="utf-8", delimiter=None)


def _extract_ods_cell_text(cell_el: ET.Element) -> str:
    """Extract paragraph text from an ODS table-cell element."""
    paragraphs: list[str] = []
    for p in cell_el.findall("text:p", _ODS_NS):
        paragraphs.append("".join(p.itertext()))
    return "\n".join(paragraphs)


def parse_ods_bytes(data: bytes) -> ParseResult:
    """Parse an OpenDocument Spreadsheet (.ods) using pure stdlib zipfile + ElementTree."""
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        content_xml = zf.read("content.xml")

    root = ET.fromstring(content_xml)
    spreadsheet = root.find(".//office:spreadsheet", _ODS_NS)
    if spreadsheet is None:
        return ParseResult(
            sheets=[SheetData(name="Sheet1", rows=[], from_text=False)],
            encoding="utf-8",
            warnings=["ODS 文件中未找到工作表节点"],
        )

    sheets: list[SheetData] = []
    for idx, table_el in enumerate(spreadsheet.findall("table:table", _ODS_NS)):
        name = table_el.get(f"{{{_ODS_NS['table']}}}name") or f"Sheet{idx + 1}"
        rows: list[list[Any]] = []

        for row_el in table_el.findall("table:table-row", _ODS_NS):
            row_repeat = int(row_el.get(f"{{{_ODS_NS['table']}}}number-rows-repeated") or "1")
            row_values: list[Any] = []
            for child in row_el:
                local = child.tag.split("}")[-1]
                if local not in ("table-cell", "covered-table-cell"):
                    continue
                col_repeat = int(
                    child.get(f"{{{_ODS_NS['table']}}}number-columns-repeated") or "1"
                )
                val_type = child.get(f"{{{_ODS_NS['office']}}}value-type")
                text_val = _extract_ods_cell_text(child)

                cell_val: Any
                if val_type in ("float", "currency", "percentage"):
                    raw_num = child.get(f"{{{_ODS_NS['office']}}}value")
                    if raw_num is not None and val_type == "float":
                        try:
                            fval = float(raw_num)
                            cell_val = int(fval) if fval.is_integer() and abs(fval) < 1e10 else fval
                        except ValueError:
                            cell_val = text_val
                    else:
                        cell_val = text_val if text_val else raw_num
                elif val_type == "string":
                    cell_val = text_val
                else:
                    cell_val = text_val if text_val != "" else None

                # Avoid expanding huge trailing empty repeated columns (LibreOffice writes e.g. 1024)
                if cell_val is None or cell_val == "":
                    row_values.extend([None] * min(col_repeat, 512))
                else:
                    row_values.extend([cell_val] * min(col_repeat, 1024))

            # Trim trailing empty cells in row
            while row_values and (row_values[-1] is None or row_values[-1] == ""):
                row_values.pop()

            if not row_values:
                # Avoid expanding huge trailing empty repeated rows
                if row_repeat > 100:
                    continue
                for _ in range(row_repeat):
                    rows.append([])
            else:
                for _ in range(min(row_repeat, 10000)):
                    rows.append(list(row_values))

        # Trim trailing empty rows
        while rows and all(c is None or c == "" for c in rows[-1]):
            rows.pop()

        sheets.append(SheetData(name=name, rows=rows, from_text=False))

    if not sheets:
        sheets.append(SheetData(name="Sheet1", rows=[], from_text=False))

    return ParseResult(sheets=sheets, encoding="utf-8", delimiter=None)


def find_libreoffice() -> str | None:
    """Locate the LibreOffice (`soffice` / `libreoffice`) executable if installed."""
    for cmd in ("soffice", "libreoffice"):
        found = shutil.which(cmd)
        if found:
            return found

    # Common OS-specific installation paths
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for path in candidates:
        if os.path.isfile(path):
            return path
    return None


def parse_ole_via_libreoffice(
    data: bytes,
    original_filename: str = "input.xls",
    timeout: int = 120,
) -> ParseResult:
    """Convert binary OLE .xls/.et files via headless LibreOffice and read resulting XLSX."""
    soffice = find_libreoffice()
    if not soffice:
        raise LibreOfficeNotFoundError(
            "检测到二进制 OLE 表格（.xls/.et），需要本机安装 LibreOffice 进行兜底转换，但未找到 soffice/libreoffice 命令。\n"
            "请按系统安装后重试：\n"
            "  - Ubuntu/Debian: sudo apt update && sudo apt install -y libreoffice-calc\n"
            "  - macOS:         brew install --cask libreoffice\n"
            "  - Windows:       winget install TheDocumentFoundation.LibreOffice（或访问 https://www.libreoffice.org/download/）"
        )

    suffix = Path(original_filename).suffix.lower()
    if suffix not in (".xls", ".et", ".xlt"):
        suffix = ".xls"

    with tempfile.TemporaryDirectory(prefix="csv2xlsx_lo_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        in_file = tmp_path / f"source{suffix}"
        out_dir = tmp_path / "out"
        profile_dir = tmp_path / "profile"
        out_dir.mkdir()
        profile_dir.mkdir()
        in_file.write_bytes(data)

        profile_uri = profile_dir.resolve().as_uri()
        cmd = [
            soffice,
            "--headless",
            "--nologo",
            "--nodefault",
            "--norestore",
            f"-env:UserInstallation={profile_uri}",
            "--convert-to",
            "xlsx",
            "--outdir",
            str(out_dir),
            str(in_file),
        ]

        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=timeout,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise LibreOfficeConversionError(
                f"LibreOffice 转换超时（>{timeout}秒）: {original_filename}"
            ) from exc
        except OSError as exc:
            raise LibreOfficeConversionError(
                f"启动 LibreOffice 失败: {exc}"
            ) from exc

        converted = out_dir / "source.xlsx"
        if proc.returncode != 0 or not converted.is_file():
            detail = (proc.stderr or proc.stdout or "").strip()
            raise LibreOfficeConversionError(
                f"LibreOffice 转换失败（退出码 {proc.returncode}）: {detail or '未生成输出 xlsx 文件'}"
            )

        xlsx_bytes = converted.read_bytes()

    result = parse_xlsx_bytes(xlsx_bytes)
    result.encoding = "binary(OLE->LibreOffice)"
    return result
