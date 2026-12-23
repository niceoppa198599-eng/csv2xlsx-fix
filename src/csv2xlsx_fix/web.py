"""Optional local-only Flask Web UI for csv2xlsx-fix (binds 127.0.0.1 by default, no auth gate)."""

from __future__ import annotations

import io
import os
import tempfile
from pathlib import Path
from urllib.parse import quote

try:
    from flask import Flask, jsonify, make_response, request, send_file
    from werkzeug.exceptions import RequestEntityTooLarge
except ImportError as exc:  # pragma: no cover
    raise ImportError(
        "未安装 Flask。请运行 `pip install '.[web]'` 后再启动 Web UI。"
    ) from exc

from . import __version__
from .converter import convert_file
from .exceptions import Csv2XlsxError

_INDEX_HTML = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>csv2xlsx-fix 本地表格防乱码转换</title>
  <style>
    :root {
      --bg: #f5f7fa;
      --card: #ffffff;
      --text: #1f2937;
      --muted: #6b7280;
      --accent: #2563eb;
      --accent-hover: #1d4ed8;
      --border: #d1d5db;
      --ok-bg: #ecfdf5;
      --ok-fg: #065f46;
      --err-bg: #fef2f2;
      --err-fg: #991b1b;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC",
        "Microsoft YaHei", sans-serif;
      background: var(--bg);
      color: var(--text);
      padding: 32px 16px;
    }
    .container {
      max-width: 640px;
      margin: 0 auto;
      background: var(--card);
      border-radius: 12px;
      padding: 28px;
      box-shadow: 0 4px 20px rgba(0, 0, 0, 0.06);
    }
    h1 { margin: 0 0 8px; font-size: 22px; }
    .subtitle { margin: 0 0 18px; color: var(--muted); font-size: 14px; line-height: 1.5; }
    .badge {
      display: inline-block;
      background: #eff6ff;
      color: #1e40af;
      font-size: 12px;
      padding: 4px 10px;
      border-radius: 999px;
      margin-bottom: 18px;
    }
    .dropzone {
      border: 2px dashed var(--border);
      border-radius: 10px;
      padding: 28px 16px;
      text-align: center;
      cursor: pointer;
      transition: border-color 0.2s, background 0.2s;
      margin-bottom: 18px;
    }
    .dropzone.dragover { border-color: var(--accent); background: #eff6ff; }
    .dropzone input[type="file"] { display: none; }
    .file-name { margin-top: 8px; font-size: 14px; font-weight: 600; color: var(--accent); }
    .grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 12px;
      margin-bottom: 14px;
    }
    label { display: block; font-size: 13px; color: var(--muted); margin-bottom: 4px; }
    select {
      width: 100%;
      padding: 8px 10px;
      border: 1px solid var(--border);
      border-radius: 6px;
      font-size: 14px;
      background: #fff;
    }
    .checkbox-row {
      display: flex;
      align-items: center;
      gap: 8px;
      font-size: 14px;
      margin-bottom: 18px;
    }
    .checkbox-row label { margin: 0; color: var(--text); font-size: 14px; }
    button {
      width: 100%;
      padding: 11px 16px;
      border: none;
      border-radius: 8px;
      background: var(--accent);
      color: #fff;
      font-size: 15px;
      font-weight: 600;
      cursor: pointer;
    }
    button:hover { background: var(--accent-hover); }
    button:disabled { opacity: 0.6; cursor: not-allowed; }
    .status {
      margin-top: 16px;
      padding: 12px 14px;
      border-radius: 8px;
      font-size: 13px;
      line-height: 1.5;
      display: none;
      white-space: pre-wrap;
    }
    .status.ok { display: block; background: var(--ok-bg); color: var(--ok-fg); }
    .status.err { display: block; background: var(--err-bg); color: var(--err-fg); }
    .footer {
      margin-top: 20px;
      font-size: 12px;
      color: var(--muted);
      border-top: 1px solid #e5e7eb;
      padding-top: 12px;
    }
  </style>
</head>
<body>
  <div class="container">
    <h1>csv2xlsx-fix 本地表格防乱码转换</h1>
    <p class="subtitle">
      将 CSV、网页表格冒充的 .xls、二进制 .xls/.et、.ods、.xlsx 统一转为标准 Unicode .xlsx，
      Excel 打开不乱码，自动保留 00123 等前导零编号。
    </p>
    <div class="badge">纯本机离线处理 · 临时文件用完即删 · 上限 __MAX_MB__ MB</div>

    <form id="convertForm" method="post" action="/convert" enctype="multipart/form-data">
      <div class="dropzone" id="dropzone">
        <div>点击选择文件，或拖拽表格文件到这里</div>
        <div style="font-size: 12px; color: #6b7280; margin-top: 4px;">
          支持 .csv / .txt / .tsv / .xls / .et / .ods / .xlsx
        </div>
        <div class="file-name" id="fileName"></div>
        <input type="file" id="fileInput" name="file" required />
      </div>

      <div class="grid">
        <div>
          <label for="encoding">文本编码（默认自动识别）</label>
          <select id="encoding" name="encoding">
            <option value="">自动识别（UTF-8 / GBK / Big5）</option>
            <option value="gbk">GBK</option>
            <option value="gb18030">GB18030</option>
            <option value="utf-8">UTF-8</option>
            <option value="utf-8-sig">UTF-8 (带 BOM)</option>
            <option value="big5">Big5 (繁体)</option>
          </select>
        </div>
        <div>
          <label for="delimiter">CSV 分隔符（默认自动识别）</label>
          <select id="delimiter" name="delimiter">
            <option value="">自动识别（, / Tab / ; / |）</option>
            <option value=",">逗号 (,)</option>
            <option value="tab">制表符 (Tab)</option>
            <option value=";">分号 (;)</option>
            <option value="|">竖线 (|)</option>
          </select>
        </div>
      </div>

      <div class="checkbox-row">
        <input type="checkbox" id="allText" name="all_text" value="1" />
        <label for="allText">全部单元格按文本写入（不做任何数字类型推断）</label>
      </div>

      <button type="submit" id="submitBtn">转换为标准 .xlsx 并下载</button>
    </form>

    <div id="statusBox" class="status"></div>

    <div class="footer">
      csv2xlsx-fix v__VERSION__ · 本地工具，文件不会离开你的电脑。
    </div>
  </div>

  <script>
    const dropzone = document.getElementById("dropzone");
    const fileInput = document.getElementById("fileInput");
    const fileName = document.getElementById("fileName");
    const form = document.getElementById("convertForm");
    const submitBtn = document.getElementById("submitBtn");
    const statusBox = document.getElementById("statusBox");

    dropzone.addEventListener("click", () => fileInput.click());
    dropzone.addEventListener("dragover", (e) => {
      e.preventDefault();
      dropzone.classList.add("dragover");
    });
    dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
    dropzone.addEventListener("drop", (e) => {
      e.preventDefault();
      dropzone.classList.remove("dragover");
      if (e.dataTransfer.files.length > 0) {
        fileInput.files = e.dataTransfer.files;
        fileName.textContent = e.dataTransfer.files[0].name;
      }
    });
    fileInput.addEventListener("change", () => {
      fileName.textContent = fileInput.files.length > 0 ? fileInput.files[0].name : "";
    });

    form.addEventListener("submit", async (e) => {
      e.preventDefault();
      if (!fileInput.files.length) return;
      statusBox.className = "status";
      statusBox.textContent = "";
      submitBtn.disabled = true;
      submitBtn.textContent = "转换中...";

      try {
        const resp = await fetch("/convert", {
          method: "POST",
          body: new FormData(form),
          headers: { "X-Requested-With": "fetch" }
        });
        if (!resp.ok) {
          const errData = await resp.json().catch(() => ({ error: "转换失败（HTTP " + resp.status + "）" }));
          statusBox.className = "status err";
          statusBox.textContent = errData.error || "转换失败";
          return;
        }
        const blob = await resp.blob();
        const orig = fileInput.files[0].name;
        const stem = orig.replace(/\\.[^.]+$/, "") || "output";
        const outName = stem + "_Excel版.xlsx";

        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = outName;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);

        const fmt = resp.headers.get("X-CSV2XLSX-Format") || "-";
        const enc = resp.headers.get("X-CSV2XLSX-Encoding") || "-";
        const sheets = resp.headers.get("X-CSV2XLSX-Sheets") || "-";
        const rows = resp.headers.get("X-CSV2XLSX-Rows") || "-";
        statusBox.className = "status ok";
        statusBox.textContent =
          "转换完成，已开始下载：" + outName +
          "\\n识别格式：" + fmt + " | 编码：" + enc + " | Sheet 数：" + sheets + " | 总行数：" + rows;
      } catch (err) {
        statusBox.className = "status err";
        statusBox.textContent = "请求失败：" + err;
      } finally {
        submitBtn.disabled = false;
        submitBtn.textContent = "转换为标准 .xlsx 并下载";
      }
    });
  </script>
</body>
</html>
"""


def _wants_json() -> bool:
    return (
        request.headers.get("X-Requested-With") == "fetch"
        or "application/json" in request.headers.get("Accept", "")
    )


def create_app(max_mb: float | None = None) -> Flask:
    """Create the local-only Flask Web UI application."""
    if max_mb is None:
        env_val = os.environ.get("CSV2XLSX_MAX_MB", "20")
        try:
            max_mb = float(env_val)
        except ValueError:
            max_mb = 20.0
    max_mb = max(0.1, float(max_mb))

    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = int(max_mb * 1024 * 1024)
    app.config["CSV2XLSX_MAX_MB"] = max_mb

    @app.errorhandler(RequestEntityTooLarge)
    def handle_file_too_large(_err: RequestEntityTooLarge):
        msg = f"文件大小超过上限（最大允许 {max_mb:g} MB）。可通过 --max-mb 或 CSV2XLSX_MAX_MB 调整。"
        if _wants_json():
            return jsonify({"error": msg}), 413
        return msg, 413

    @app.get("/")
    def index():
        html = _INDEX_HTML.replace("__MAX_MB__", f"{max_mb:g}").replace("__VERSION__", __version__)
        return html, 200, {"Content-Type": "text/html; charset=utf-8"}

    @app.get("/health")
    def health():
        return jsonify({"status": "ok", "version": __version__, "max_mb": max_mb})

    @app.post("/convert")
    def convert_endpoint():
        if "file" not in request.files:
            msg = "未收到上传文件（表单字段名应为 file）。"
            return (jsonify({"error": msg}), 400) if _wants_json() else (msg, 400)

        upload = request.files["file"]
        if not upload or not upload.filename:
            msg = "请先选择要转换的表格文件。"
            return (jsonify({"error": msg}), 400) if _wants_json() else (msg, 400)

        original_name = Path(upload.filename).name
        encoding = (request.form.get("encoding") or "").strip() or None
        delimiter = (request.form.get("delimiter") or "").strip() or None
        all_text = request.form.get("all_text") in ("1", "true", "on", "yes")

        # Temporary directory ensures input & output files are deleted immediately after conversion
        try:
            with tempfile.TemporaryDirectory(prefix="csv2xlsx_web_") as tmp_dir:
                tmp_path = Path(tmp_dir)
                in_path = tmp_path / original_name
                out_name = f"{Path(original_name).stem}_Excel版.xlsx"
                out_path = tmp_path / out_name
                upload.save(str(in_path))

                result = convert_file(
                    in_path,
                    output_path=out_path,
                    encoding=encoding,
                    delimiter=delimiter,
                    all_text=all_text,
                )
                xlsx_bytes = out_path.read_bytes()
        except (Csv2XlsxError, ValueError, OSError) as exc:
            msg = str(exc)
            return (jsonify({"error": msg}), 400) if _wants_json() else (msg, 400)

        response = make_response(
            send_file(
                io.BytesIO(xlsx_bytes),
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                as_attachment=True,
                download_name=out_name,
            )
        )
        # RFC 5987 UTF-8 filename header for clean Chinese download filenames across browsers
        encoded_name = quote(out_name)
        response.headers["Content-Disposition"] = (
            f"attachment; filename=\"converted.xlsx\"; filename*=UTF-8''{encoded_name}"
        )
        response.headers["X-CSV2XLSX-Format"] = result.detected_format
        response.headers["X-CSV2XLSX-Encoding"] = result.detected_encoding or "-"
        response.headers["X-CSV2XLSX-Sheets"] = str(len(result.sheet_names))
        response.headers["X-CSV2XLSX-Rows"] = str(result.total_rows)
        return response

    return app


def run_web_server(host: str = "127.0.0.1", port: int = 5000, max_mb: float = 20.0) -> None:
    """Start the local Flask development server (defaults to loopback 127.0.0.1 only)."""
    app = create_app(max_mb=max_mb)
    print(f"csv2xlsx-fix Web UI 已启动：http://{host}:{port} （仅本地使用，单文件上限 {max_mb:g} MB）")
    app.run(host=host, port=port, debug=False)
