"""Custom exception hierarchy for csv2xlsx-fix."""


class Csv2XlsxError(Exception):
    """Base exception for all csv2xlsx-fix errors."""


class UnsupportedFormatError(Csv2XlsxError):
    """Raised when the input file format cannot be recognized or supported."""


class EncodingDetectionError(Csv2XlsxError):
    """Raised when text encoding cannot be decoded reliably."""


class LibreOfficeNotFoundError(Csv2XlsxError):
    """Raised when LibreOffice is required for OLE .xls/.et conversion but not installed."""


class LibreOfficeConversionError(Csv2XlsxError):
    """Raised when LibreOffice fails to convert an input file."""
