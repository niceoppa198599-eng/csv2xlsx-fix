"""csv2xlsx-fix: Convert CSV/WPS/HTML-xls/XLS/ODS/XLSX files into clean Unicode XLSX."""

from .converter import ConversionResult, convert_bytes, convert_file
from .detector import detect_delimiter, detect_encoding, detect_format
from .exceptions import (
    Csv2XlsxError,
    EncodingDetectionError,
    LibreOfficeConversionError,
    LibreOfficeNotFoundError,
    UnsupportedFormatError,
)

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "ConversionResult",
    "Csv2XlsxError",
    "EncodingDetectionError",
    "LibreOfficeConversionError",
    "LibreOfficeNotFoundError",
    "UnsupportedFormatError",
    "convert_bytes",
    "convert_file",
    "detect_delimiter",
    "detect_encoding",
    "detect_format",
]
