"""Command-line interface for csv2xlsx-fix."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Sequence

from . import __version__
from .converter import ConversionResult, convert_file, default_output_path
from .exceptions import Csv2XlsxError


def _format_delimiter(delim: str | None) -> str:
    if delim is None:
        return "-"
    mapping = {
        ",": "',' (逗号)",
        "\t": "'\\t' (制表符)",
        ";": "';' (分号)",
        "|": "'|' (竖线)",
    }
    return mapping.get(delim, repr(delim))


def _print_summary(src: Path, result: ConversionResult) -> None:
    enc_display = result.detected_encoding or "-"
    parts = [
        f"[OK] {src} -> {result.output_path}",
        f"格式: {result.detected_format}",
        f"编码: {enc_display}",
    ]
    if result.detected_format == "csv":
        parts.append(f"分隔符: {_format_delimiter(result.detected_delimiter)}")
    parts.append(f"Sheet: {len(result.sheet_names)} ({', '.join(result.sheet_names)})")
    parts.append(f"行数: {result.total_rows}")
    print(" | ".join(parts))

    for warn in result.warnings:
        print(f"  [WARN] {warn}", file=sys.stderr)


def build_parser() -> argparse.ArgumentParser:
    """Construct CLI argument parser."""
    parser = argparse.ArgumentParser(
        prog="csv2xlsx-fix",
        description=(
            "将 CSV / 网页表格冒充的 .xls / 二进制 .xls(.et) / .ods / .xlsx "
            "本地转换为标准 Unicode .xlsx，解决中文乱码与前导零丢失问题。"
        ),
    )
    parser.add_argument(
        "inputs",
        nargs="*",
        help="一个或多个输入文件路径（支持批量转换）",
    )
    parser.add_argument(
        "-o",
        "--output",
        default=None,
        help="输出文件路径（单文件）或输出目录（批量模式）；默认输出为「原名_Excel版.xlsx」",
    )
    parser.add_argument(
        "-e",
        "--encoding",
        default=None,
        help="手动指定文本编码（如 gbk、gb18030、utf-8、utf-8-sig、big5），覆盖自动识别",
    )
    parser.add_argument(
        "-d",
        "--delimiter",
        default=None,
        help="手动指定 CSV 分隔符（如 ','、';'、'|'、'\\t' 或 'tab'），覆盖自动识别",
    )
    parser.add_argument(
        "--all-text",
        action="store_true",
        help="将所有单元格按文本写入，不做任何数字类型推断",
    )
    parser.add_argument(
        "--web",
        action="store_true",
        help="启动本地 Web UI（需安装可选依赖 pip install '.[web]'，默认仅监听 127.0.0.1）",
    )
    parser.add_argument(
        "--host",
        default="127.0.0.1",
        help="Web UI 监听地址（默认 127.0.0.1，仅本机访问）",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=5000,
        help="Web UI 监听端口（默认 5000）",
    )
    parser.add_argument(
        "--max-mb",
        type=float,
        default=20.0,
        help="Web UI 单文件上传大小上限，单位 MB（默认 20）",
    )
    parser.add_argument(
        "-V",
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    """CLI entry point returning process exit code."""
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.web:
        try:
            from .web import run_web_server
        except ImportError as exc:
            print(
                f"[ERROR] 启动 Web UI 需要可选依赖 Flask：{exc}\n"
                "请先安装：pip install '.[web]' 或 pip install 'csv2xlsx-fix[web]'",
                file=sys.stderr,
            )
            return 1
        try:
            run_web_server(host=args.host, port=args.port, max_mb=args.max_mb)
        except Exception as exc:  # pragma: no cover - runtime server guard
            print(f"[ERROR] Web UI 启动失败：{exc}", file=sys.stderr)
            return 1
        return 0

    if not args.inputs:
        parser.print_help(sys.stderr)
        return 2

    input_paths = [Path(p) for p in args.inputs]
    output_arg = Path(args.output) if args.output else None

    if len(input_paths) > 1 and output_arg is not None:
        if output_arg.suffix.lower() == ".xlsx" and not output_arg.is_dir():
            print(
                "[ERROR] 批量转换多个输入文件时，-o/--output 必须是输出目录，不能是单个 .xlsx 文件。",
                file=sys.stderr,
            )
            return 2
        output_arg.mkdir(parents=True, exist_ok=True)

    succeeded = 0
    failed = 0

    for src in input_paths:
        try:
            if output_arg is None:
                dst = default_output_path(src)
            elif len(input_paths) > 1 or (output_arg.exists() and output_arg.is_dir()):
                dst = default_output_path(src, output_dir=output_arg)
            else:
                dst = output_arg

            result = convert_file(
                src,
                output_path=dst,
                encoding=args.encoding,
                delimiter=args.delimiter,
                all_text=args.all_text,
            )
            _print_summary(src, result)
            succeeded += 1
        except (Csv2XlsxError, OSError, ValueError) as exc:
            print(f"[FAIL] {src}: {exc}", file=sys.stderr)
            failed += 1

    if len(input_paths) > 1:
        print(f"汇总：成功 {succeeded} 个，失败 {failed} 个。")

    return 0 if failed == 0 else 1


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
