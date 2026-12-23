# csv2xlsx-fix

[![Tests](https://github.com/niceoppa198599-eng/csv2xlsx-fix/actions/workflows/tests.yml/badge.svg)](https://github.com/niceoppa198599-eng/csv2xlsx-fix/actions/workflows/tests.yml)

本地运行的表格防乱码转换工具：把「WPS 里正常、Excel 打开乱码」的 CSV / 伪 `.xls` / `.xls` / `.ods` / `.xlsx` 统一转换为标准 Unicode `.xlsx`，并保留 `00123` 等前导零编号。

> **English Summary:** `csv2xlsx-fix` is a local, offline-first CLI (and optional Flask Web UI) tool that detects true spreadsheet formats via magic bytes and identifies Chinese text encodings (UTF-8 without BOM, UTF-8-BOM, GBK/GB18030, Big5) using common-character frequency scoring. It rewrites CSV, HTML-disguised `.xls`, OLE `.xls`/`.et` (via LibreOffice), `.ods`, and `.xlsx` files into standard Unicode `.xlsx` so Microsoft Excel opens Chinese text cleanly without garbling or stripping leading zeros like `00123`. Your files never leave your computer.

---

## 为什么会出现「WPS 正常、Excel 乱码」？

1. **无 BOM 的 UTF-8 CSV**：很多系统（ERP、后台导出、Python/MySQL）默认导出 UTF-8（无 BOM）的 `.csv`。WPS 会主动猜 UTF-8，而 Windows 版 Excel 双击打开无 BOM 的 CSV 时默认按系统区域编码（简体中文 Windows 为 GBK/CP936）解码，导致中文全部变成乱码（如 `涓枃`）。
2. **网页表格冒充 `.xls`**：不少老旧后台或银行/财务系统导出的 `.xls` 本质上是 GBK 或 UTF-8 编码的 HTML `<table>` 网页，Excel 打开时会弹安全警告，或因编码/格式解析异常产生乱码与串列。
3. **前导零被吞、长编号变科学计数法**：Excel 直接打开文本 CSV 时会把 `00123` 吞成 `123`、把 11 位手机号和 18 位身份证号转成 `1.38E+10` 甚至丢失末尾精度、把 `3-4` 误转为日期 `3月4日`。

**本工具的解决思路**：不靠扩展名猜格式，而是先按**文件魔数（Magic Bytes）**识别真实格式，再用**常用汉字频率评分法**识别文本编码（UTF-8 / GBK / GB18030 / Big5），最后通过 `openpyxl` 统一重写为标准 Unicode `.xlsx`（内部 UTF-8 XML，Excel 不再猜编码），并对前导零和长编号按文本格式写入。

---

## 支持格式一览

| 真实格式 | 常见扩展名 | 识别方式 | 处理方式 | 验证状态 |
| --- | --- | --- | --- | --- |
| 纯文本分隔表格 | `.csv` `.txt` `.tsv` | 文本内容 + 自动分隔符（`,` / `Tab` / `;` / `\|`） | 常用字频率判编码 → 标准 `.xlsx` | 已实测（UTF-8 无 BOM / UTF-8-BOM / GBK / Big5） |
| 网页表格冒充 Excel | `.xls` `.html` `.htm` | HTML `<table>`/`<tr>`/`<td>` 特征 | 内置解析器（支持多表、colspan/rowspan）→ `.xlsx` | 已实测（GBK / UTF-8 多表） |
| 标准 Excel | `.xlsx` | ZIP 魔数 + `xl/workbook.xml` | `openpyxl` 多 Sheet 规范化重写 | 已实测 |
| OpenDocument 表格 | `.ods` | ZIP 魔数 + OpenDocument mimetype | 内置纯 Python 解析重写（无需 LibreOffice） | 已实测 |
| 二进制 OLE Excel | `.xls` | OLE2 魔数 `D0 CF 11 E0 A1 B1 1A E1` | 本机 LibreOffice 无头转换 → 规范化 `.xlsx` | 已实测（依赖本机 LibreOffice） |
| WPS 原生表格 | `.et` | OLE2 魔数 `D0 CF 11 E0 A1 B1 1A E1` | 走 OLE 路径交由本机 LibreOffice 兜底转换 | **未验证**（尚未用 WPS 原生 `.et` 样本实测） |

---

## 安装

需要 Python 3.9 及以上版本。

### 1. 仅安装 CLI（核心依赖仅 `openpyxl`）

```bash
cd csv2xlsx-fix
pip install .
```

### 2. 同时安装可选的本地 Web UI（增加 `Flask`）

```bash
cd csv2xlsx-fix
pip install ".[web]"
```

### 3. 开发与测试依赖

```bash
pip install -e ".[dev]"
```

---

## CLI 快速开始

### 单个文件转换（默认输出「原名_Excel版.xlsx」，不覆盖原文件）

```bash
csv2xlsx-fix 订单导出.csv
# 输出：订单导出_Excel版.xlsx
```

### 指定输出文件路径

```bash
csv2xlsx-fix 订单导出.csv -o ./output/清洗后订单.xlsx
```

### 批量转换多个文件到指定目录

```bash
csv2xlsx-fix a.csv b.xls c.txt -o ./output_dir/
```

### 手动指定编码或分隔符（覆盖自动识别）

```bash
csv2xlsx-fix export.csv --encoding gbk --delimiter ";"
csv2xlsx-fix data.txt -e big5 -d tab
```

### 全部按文本写入（关闭保守数字推断）

```bash
csv2xlsx-fix raw_ids.csv --all-text
```

### 生成合成样例并体验

```bash
python3 examples/generate_examples.py
csv2xlsx-fix examples/sample_files/* -o /tmp/csv2xlsx_demo
```

---

## 类型推断规则（保守策略）

为避免 Excel 常见的「好心办坏事」，本工具对 CSV/HTML 文本采用**宁可保留文本、不可误转**的保守推断规则：

- **强制保留为文本（`@`）**：
  - 带前导零的数字串：`00123`、`01`、`-007`、`00.5`
  - 11 位及以上的纯数字：手机号（`13800000001`）、快递单号、银行卡号、身份证号
  - 日期/类似日期文本：`2026-01-05`、`2026/1/5`、`3-4`
  - 科学计数法样编码：`1E5`、`2e04`
  - 带 `+` 号、千分位逗号、货币符号、百分号、布尔词：`+86138...`、`1,234.56`、`98.5%`、`true`
  - CSV/HTML 中以 `=` 开头的字符串（防止被当成公式执行）
- **转为数值**：
  - 不带前导零且不超过 10 位的纯整数（如 `0`、`42`、`-1200`）
  - 不带前导零、小数位不超过 6 位、总位数不超过 15 位的纯小数（如 `0.5`、`99.5`、`-19.95`）
- 如需完全不做数字转换，传入 `--all-text` 即可。

---

## 可选本地 Web UI

安装 `pip install ".[web]"` 后，可直接启动本机网页界面：

```bash
csv2xlsx-fix --web
# 默认监听 http://127.0.0.1:5000 （仅本机可访问，无密码门）
```

常用参数：

```bash
csv2xlsx-fix --web --port 5050 --max-mb 30
```

- 仅默认绑定回环地址 `127.0.0.1`，不对外暴露端口。
- 每次转换使用独立临时目录，转换完成读取输出后**立即删除临时文件**。
- 单文件上传上限可通过 `--max-mb` 或环境变量 `CSV2XLSX_MAX_MB` 配置（默认 20 MB）。

---

## 二进制 `.xls` / `.et` 的 LibreOffice 兜底说明

纯文本 CSV、HTML 冒充的 `.xls`、`.xlsx`、`.ods` **均不需要 LibreOffice**，纯 Python 即可完成。

仅当文件魔数为二进制 OLE2（老版二进制 `.xls` 或 WPS `.et`）时，工具会调用本机 `soffice` / `libreoffice` 无头转换。若未安装 LibreOffice，程序会明确报错并退出非 0 状态码（绝不静默失败），同时给出安装提示：

- **Ubuntu / Debian**：`sudo apt update && sudo apt install -y libreoffice-calc`
- **macOS**：`brew install --cask libreoffice`
- **Windows**：`winget install TheDocumentFoundation.LibreOffice`（或从 [libreoffice.org](https://www.libreoffice.org/download/) 下载）

---

## 隐私与安全说明

- **100% 本机离线运行**：不联网、不遥测、不上传任何表格内容到第三方在线转换网站。
- **不覆盖源文件**：默认输出 `<原名>_Excel版.xlsx`，并禁止 `-o` 指向原输入文件路径。
- **适合敏感数据**：财务对账单、员工名单、订单流水等敏感表格可安心在本机完成转换。

---

## 路线图（Roadmap）

- [ ] 补充真实 WPS `.et` 样本验证与兼容性测试
- [ ] 支持 SpreadsheetML (XML 2003 `.xml`/`.xls`) 格式解析
- [ ] 支持目录递归批量转换与进度条显示
- [ ] 可选导出列宽/冻结首行/表头加粗样式模板

---

## 贡献方式

欢迎提交 Issue 和 Pull Request！本地开发与测试流程：

```bash
pip install -e ".[dev]"
pytest -v
```

请确保 PR 中不包含任何真实客户数据、密钥或部署配置，并为新功能补充对应的合成样例单元测试。

## License

MIT License © 2026 niceoppa198599-eng
