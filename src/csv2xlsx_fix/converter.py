"""High-level conversion orchestration."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from .detector import detect_format
from .exceptions import UnsupportedFormatError
from .parsers import (
    ParseResult,
    parse_csv_bytes,
    parse_html_bytes,
    parse_ods_bytes,
    parse_ole_via_libreoffice,
    parse_xlsx_bytes,
)
from .writer import write_xlsx_bytes


@dataclass
class ConversionResult:
    """Summary of a completed file or byte conversion."""

    input_name: str
    output_path: Path | None
    detected_format: str
    detected_encoding: str | None
    detected_delimiter: str | None
    sheet_names: list[str]
    total_rows: int
    warnings: list[str] = field(default_factory=list)
    xlsx_bytes: bytes = field(default=b"", repr=False)


def default_output_path(input_path: Path, output_dir: Path | None = None) -> Path:
    """Compute default non-overwriting output filename: '<stem>_Excel版.xlsx'."""
    parent = output_dir if output_dir is not None else input_path.parent
    candidate = parent / f"{input_path.stem}_Excel版.xlsx"
    # Never overwrite the input file if someone somehow named their input '*_Excel版.xlsx'
    if candidate.resolve() == input_path.resolve():
        candidate = parent / f"{input_path.stem}_Excel版_fixed.xlsx"
    return candidate


def convert_bytes(
    data: bytes,
    filename: str = "input.csv",
    encoding: str | None = None,
    delimiter: str | None = None,
    all_text: bool = False,
) -> ConversionResult:
    """Convert raw file bytes into standard Unicode .xlsx bytes."""
    fmt = detect_format(data, filename=filename)
    stem = Path(filename).stem or "Sheet1"

    parse_res: ParseResult
    if fmt == "csv":
        parse_res = parse_csv_bytes(
            data,
            sheet_name=stem,
            preferred_encoding=encoding,
            preferred_delimiter=delimiter,
        )
    elif fmt == "html":
        parse_res = parse_html_bytes(data, preferred_encoding=encoding)
    elif fmt == "xlsx":
        parse_res = parse_xlsx_bytes(data)
    elif fmt == "ods":
        parse_res = parse_ods_bytes(data)
    elif fmt == "ole":
        parse_res = parse_ole_via_libreoffice(data, original_filename=filename)
    else:
        raise UnsupportedFormatError(f"不支持的文件格式: {fmt}")

    xlsx_bytes, sheet_names, total_rows = write_xlsx_bytes(
        parse_res.sheets,
        all_text=all_text,
    )

    return ConversionResult(
        input_name=filename,
        output_path=None,
        detected_format=fmt,
        detected_encoding=parse_res.encoding,
        detected_delimiter=parse_res.delimiter,
        sheet_names=sheet_names,
        total_rows=total_rows,
        warnings=list(parse_res.warnings or []),
        xlsx_bytes=xlsx_bytes,
    )


def convert_file(
    input_path: str | Path,
    output_path: str | Path | None = None,
    encoding: str | None = None,
    delimiter: str | None = None,
    all_text: bool = False,
) -> ConversionResult:
    """Convert a local file on disk to a standard Unicode .xlsx file."""
    src = Path(input_path)
    if not src.exists():
        raise FileNotFoundError(f"输入文件不存在: {src}")
    if not src.is_file():
        raise IsADirectoryError(f"输入路径不是文件: {src}")

    if output_path is None:
        dst = default_output_path(src)
    else:
        dst = Path(output_path)
        if dst.exists() and dst.is_dir():
            dst = default_output_path(src, output_dir=dst)

    if dst.resolve() == src.resolve():
        raise ValueError(f"输出路径不能覆盖原输入文件: {dst}")

    data = src.read_bytes()
    result = convert_bytes(
        data,
        filename=src.name,
        encoding=encoding,
        delimiter=delimiter,
        all_text=all_text,
    )

    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_bytes(result.xlsx_bytes)
    result.output_path = dst
    return result
