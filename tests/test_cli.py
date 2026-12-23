"""End-to-end tests for CLI, converter orchestration, and optional LibreOffice OLE conversion."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

import openpyxl
import pytest

from csv2xlsx_fix.cli import main as cli_main
from csv2xlsx_fix.converter import convert_file


class TestCliEndToEnd:
    def test_single_file_default_output_and_content(self, tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
        src = tmp_path / "orders.csv"
        src.write_bytes(
            "订单号,姓名,金额,日期\r\n00123,张示例,99.5,2026-01-05\r\n".encode("gbk")
        )

        rc = cli_main([str(src)])
        assert rc == 0

        expected_out = tmp_path / "orders_Excel版.xlsx"
        assert expected_out.is_file()
        assert src.is_file()  # Original untouched

        stdout = capsys.readouterr().out
        assert "格式: csv" in stdout
        assert "编码: gbk" in stdout
        assert "行数: 2" in stdout

        wb = openpyxl.load_workbook(expected_out)
        ws = wb.active
        assert ws["A2"].value == "00123"
        assert ws["B2"].value == "张示例"
        assert ws["C2"].value == 99.5
        assert ws["D2"].value == "2026-01-05"
        wb.close()

    def test_batch_conversion_to_output_dir(self, tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
        f1 = tmp_path / "a.csv"
        f2 = tmp_path / "b.xls"
        f1.write_bytes("编号;名称\n001;中文甲\n".encode("utf-8"))
        f2.write_bytes(
            "<html><body><table><tr><td>编号</td><td>名称</td></tr><tr><td>002</td><td>中文乙</td></tr></table></body></html>".encode("gbk")
        )
        out_dir = tmp_path / "converted"

        rc = cli_main([str(f1), str(f2), "-o", str(out_dir)])
        assert rc == 0
        assert (out_dir / "a_Excel版.xlsx").is_file()
        assert (out_dir / "b_Excel版.xlsx").is_file()

        out = capsys.readouterr().out
        assert "成功 2 个，失败 0 个" in out

    def test_nonzero_exit_on_missing_file_or_bad_args(self, tmp_path: Path) -> None:
        assert cli_main([]) == 2
        assert cli_main([str(tmp_path / "nonexistent.csv")]) == 1

        f1 = tmp_path / "one.csv"
        f2 = tmp_path / "two.csv"
        f1.write_text("a,b\n1,2\n", encoding="utf-8")
        f2.write_text("a,b\n3,4\n", encoding="utf-8")
        # Batch with single .xlsx target should fail with code 2
        assert cli_main([str(f1), str(f2), "-o", str(tmp_path / "single.xlsx")]) == 2

    def test_multisheet_xlsx_normalization(self, tmp_path: Path) -> None:
        src = tmp_path / "multi.xlsx"
        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "人员"
        ws1.append(["工号", "姓名"])
        ws1.append(["0001", "示例甲"])
        ws2 = wb.create_sheet("部门")
        ws2.append(["代码", "名称"])
        ws2.append(["01", "技术部"])
        wb.save(src)
        wb.close()

        dst = tmp_path / "out.xlsx"
        res = convert_file(src, dst)
        assert res.detected_format == "xlsx"
        assert res.sheet_names == ["人员", "部门"]

        wb_out = openpyxl.load_workbook(dst)
        assert wb_out.sheetnames == ["人员", "部门"]
        assert wb_out["人员"]["A2"].value == "0001"
        assert wb_out["部门"]["B2"].value == "技术部"
        wb_out.close()

    @pytest.mark.skipif(
        not (shutil.which("soffice") or shutil.which("libreoffice")),
        reason="LibreOffice is not installed on this host",
    )
    def test_real_ole_xls_and_ods_conversion_with_libreoffice(self, tmp_path: Path) -> None:
        # Generate a genuine OLE .xls and .ods from an .xlsx using LibreOffice
        seed = tmp_path / "seed.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "中文表"
        ws.append(["编号", "名称", "金额"])
        ws.append(["00123", "测试项目", 88.5])
        wb.save(seed)
        wb.close()

        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        assert soffice is not None
        with tempfile.TemporaryDirectory() as prof:
            profile_uri = Path(prof).resolve().as_uri()
            for ext in ("xls", "ods"):
                proc = subprocess.run(
                    [
                        soffice,
                        "--headless",
                        "--nologo",
                        "--nodefault",
                        "--norestore",
                        f"-env:UserInstallation={profile_uri}",
                        "--convert-to",
                        ext,
                        "--outdir",
                        str(tmp_path),
                        str(seed),
                    ],
                    capture_output=True,
                    text=True,
                    check=True,
                )
                assert proc.returncode == 0

        # Verify real OLE .xls path
        xls_path = tmp_path / "seed.xls"
        assert xls_path.read_bytes().startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1")
        out_xls = tmp_path / "from_ole.xlsx"
        res_xls = convert_file(xls_path, out_xls)
        assert res_xls.detected_format == "ole"
        wb1 = openpyxl.load_workbook(out_xls)
        assert wb1["中文表"]["A2"].value == "00123"
        assert wb1["中文表"]["B2"].value == "测试项目"
        wb1.close()

        # Verify real .ods path (pure Python parser)
        ods_path = tmp_path / "seed.ods"
        out_ods = tmp_path / "from_ods.xlsx"
        res_ods = convert_file(ods_path, out_ods)
        assert res_ods.detected_format == "ods"
        wb2 = openpyxl.load_workbook(out_ods)
        assert wb2["中文表"]["A2"].value == "00123"
        assert wb2["中文表"]["B2"].value == "测试项目"
        wb2.close()
