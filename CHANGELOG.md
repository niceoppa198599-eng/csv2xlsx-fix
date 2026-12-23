# Changelog

All notable changes to this project will be documented in this file.

## [0.1.0] - 2026-12-23

### Added
- Magic-byte file format detection (`csv`, `html`, `xlsx`, `ods`, `ole`) independent of filename extensions.
- Chinese character frequency scoring encoding detector supporting UTF-8 (with/without BOM), GBK/GB18030, and Big5, plus `--encoding` override.
- Automatic delimiter detection for comma (`,`), tab (`\t`), semicolon (`;`), and pipe (`|`), plus `--delimiter` override.
- Conservative cell type inference that preserves leading-zero identifiers (e.g. `00123`), 11+ digit phone/ID/card numbers, date strings, and formula-like CSV text, plus `--all-text` mode.
- Multi-sheet support for HTML multi-table exports, `.xlsx`, and `.ods`, with automatic Excel sheet name sanitization and deduplication.
- LibreOffice headless fallback for binary OLE `.xls`/`.et` files with actionable installation instructions when LibreOffice is absent.
- `csv2xlsx-fix` CLI supporting single and batch conversions without overwriting source files (`<原名>_Excel版.xlsx`).
- Optional local-only Flask Web UI (`pip install ".[web]"`), binding to `127.0.0.1` by default, configurable max upload size, immediate temp file cleanup, and no authentication gate.
- Synthetic example generator (`examples/generate_examples.py`) and pytest test suite (`tests/`).
