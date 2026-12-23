#!/usr/bin/env python3
"""Generate completely synthetic example files for testing and demonstration.

All names, numbers, orders, and records are 100% fictional.
Usage:
    python3 examples/generate_examples.py [--outdir examples/sample_files]
"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import tempfile
from pathlib import Path

import openpyxl


def generate_examples(outdir: Path) -> list[Path]:
    """Create synthetic sample files covering major real-world garbled-encoding scenarios."""
    outdir.mkdir(parents=True, exist_ok=True)
    created: list[Path] = []

    # 1. GBK CSV (comma-separated, leading zeros, 11-digit synthetic phone, date strings)
    gbk_csv = outdir / "01_gbk_orders.csv"
    gbk_content = (
        "订单编号,商品编码,客户姓名,联系电话,下单日期,数量,单价,备注\r\n"
        "0001023,00458,示例用户甲,13800000001,2026-01-05,2,99.5,华东仓发货\r\n"
        "0001024,00009,示例用户乙,13900000002,2026-01-06,10,12.8,含税发票\r\n"
        "0001025,08812,示例用户丙,13700000003,3-4,1,1200,楼层3-4勿误转日期\r\n"
    )
    gbk_csv.write_bytes(gbk_content.encode("gbk"))
    created.append(gbk_csv)

    # 2. UTF-8 without BOM CSV (the #1 cause of garbled Chinese in Windows Excel)
    utf8_csv = outdir / "02_utf8_no_bom_employees.csv"
    utf8_content = (
        "工号,姓名,部门,城市,入职日期,基本工资,工牌编号\n"
        "00101,张示例,研发部,北京,2024-03-15,15000,000881\n"
        "00102,李样例,财务部,上海,2023-08-01,12500.5,000882\n"
        "00103,王测试,运营部,深圳,2025-11-20,11800,000883\n"
    )
    utf8_csv.write_bytes(utf8_content.encode("utf-8"))
    created.append(utf8_csv)

    # 3. Big5 CSV (Traditional Chinese, semicolon-separated)
    big5_csv = outdir / "03_big5_semicolon_inventory.csv"
    big5_content = (
        "產品編號;產品名稱;倉庫地點;庫存數量;單位\r\n"
        "00701;無線鍵盤;台北倉;45;組\r\n"
        "00702;光學滑鼠;高雄倉;120;個\r\n"
        "00703;螢幕支架;台中倉;18;組\r\n"
    )
    big5_csv.write_bytes(big5_content.encode("big5"))
    created.append(big5_csv)

    # 4. HTML table disguised as .xls (classic ERP/bank/backend export, multi-table + GBK)
    html_xls = outdir / "04_html_disguised.xls"
    html_content = """<!DOCTYPE html>
<html>
<head><meta charset="gbk"><title>模拟系统导出报表</title></head>
<body>
  <table data-sheet-name="销售汇总">
    <tr><th>门店编号</th><th>门店名称</th><th>订单数</th><th>销售额</th></tr>
    <tr><td>001</td><td>示例一店</td><td>35</td><td>8920.5</td></tr>
    <tr><td>002</td><td>示例二店</td><td>42</td><td>10340</td></tr>
  </table>
  <table data-sheet-name="销售汇总">
    <tr><th>区域代码</th><th>区域名称</th><th>备注</th></tr>
    <tr><td>010</td><td>北方示例区</td><td>重名Sheet自动去重测试</td></tr>
  </table>
</body>
</html>
"""
    html_xls.write_bytes(html_content.encode("gbk"))
    created.append(html_xls)

    # 5. Tab-separated UTF-8 txt
    tsv_txt = outdir / "05_tab_separated.txt"
    tsv_content = (
        "序号\t快递单号\t收件城市\t重量kg\n"
        "01\t0099123456789012\t杭州\t1.25\n"
        "02\t0099123456789013\t成都\t2.5\n"
    )
    tsv_txt.write_bytes(tsv_content.encode("utf-8"))
    created.append(tsv_txt)

    # 6. Multi-sheet XLSX (for normalization rewrite verification)
    multi_xlsx = outdir / "06_multisheet_source.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "人员名单"
    ws1.append(["编号", "姓名", "部门"])
    ws1.append(["0001", "赵示例", "产品部"])
    ws1.append(["0002", "钱示例", "设计部"])
    ws2 = wb.create_sheet(title="预算明细")
    ws2.append(["科目代码", "科目名称", "金额"])
    ws2.append(["0101", "办公用品", 3500])
    ws2.append(["0102", "差旅费用", 8200.5])
    wb.save(multi_xlsx)
    wb.close()
    created.append(multi_xlsx)

    # 7. Optional real OLE .xls & .ods via LibreOffice if installed on this machine
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        with tempfile.TemporaryDirectory(prefix="csv2xlsx_gen_") as tmp_dir:
            profile_uri = (Path(tmp_dir) / "profile").resolve().as_uri()
            for fmt, target_name in (("xls", "07_real_ole_sample.xls"), ("ods", "08_real_ods_sample.ods")):
                proc = subprocess.run(
                    [
                        soffice,
                        "--headless",
                        "--nologo",
                        "--nodefault",
                        "--norestore",
                        f"-env:UserInstallation={profile_uri}",
                        "--convert-to",
                        fmt,
                        "--outdir",
                        tmp_dir,
                        str(multi_xlsx),
                    ],
                    capture_output=True,
                    text=True,
                    check=False,
                )
                generated = Path(tmp_dir) / f"{multi_xlsx.stem}.{fmt}"
                if proc.returncode == 0 and generated.is_file():
                    dest = outdir / target_name
                    shutil.copy2(generated, dest)
                    created.append(dest)

    return created


def main() -> None:
    parser = argparse.ArgumentParser(description="生成 csv2xlsx-fix 合成演示样例文件")
    parser.add_argument(
        "--outdir",
        default=str(Path(__file__).resolve().parent / "sample_files"),
        help="样例输出目录（默认 examples/sample_files）",
    )
    args = parser.parse_args()
    files = generate_examples(Path(args.outdir))
    print(f"已生成 {len(files)} 个合成样例文件到 {args.outdir}:")
    for f in files:
        print(f"  - {f.name}")


if __name__ == "__main__":
    main()
