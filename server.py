from __future__ import annotations

import argparse
import cgi
import io
import json
import mimetypes
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from bom_compare import DEFAULT_LEFT, DEFAULT_RIGHT, compare_sources, is_excel_html_bytes, rows_to_csv


ROOT = Path(__file__).resolve().parent
STATIC_ROOT = ROOT / "static"
OOXML_MAGIC_PREFIX = b"PK"
OLE_EXCEL_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
SUPPORTED_EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
LEGACY_EXCEL_EXTENSIONS = {".xls", ".xlt"}


def parse_bool(value: str | None, default: bool = True) -> bool:
    if value is None:
        return default
    return value.lower() in {"1", "true", "yes", "on"}


class BomCompareHandler(BaseHTTPRequestHandler):
    server_version = "BomCompare/1.0"

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/defaults":
            self.send_json(
                {
                    "left": str(DEFAULT_LEFT),
                    "right": str(DEFAULT_RIGHT),
                    "leftExists": DEFAULT_LEFT.exists(),
                    "rightExists": DEFAULT_RIGHT.exists(),
                }
            )
            return

        if parsed.path == "/api/compare":
            query = parse_qs(parsed.query)
            wire_scale = parse_bool(query.get("wireScale", query.get("wireScaleToMm", ["true"]))[0])
            try:
                result = compare_sources(wire_scale_to_mm=wire_scale)
                self.send_json(result)
            except Exception as exc:  # noqa: BLE001
                self.send_json({"error": str(exc)}, status=400)
            return

        self.serve_static(parsed.path)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/save-csv":
            self.handle_save_csv()
            return

        if parsed.path != "/api/compare":
            self.send_error(404)
            return

        try:
            form = cgi.FieldStorage(
                fp=self.rfile,
                headers=self.headers,
                environ={
                    "REQUEST_METHOD": "POST",
                    "CONTENT_TYPE": self.headers.get("Content-Type", ""),
                    "CONTENT_LENGTH": self.headers.get("Content-Length", "0"),
                },
            )
            wire_scale = parse_bool(get_form_value(form, "wireScale"), True)

            left_source, left_name = get_file_or_default(form, "leftFile", DEFAULT_LEFT, "BOM核对")
            right_source, right_name = get_file_or_default(form, "rightFile", DEFAULT_RIGHT, "XP BOM")

            result = compare_sources(
                left_source,
                right_source,
                wire_scale_to_mm=wire_scale,
                left_name=left_name,
                right_name=right_name,
            )
            self.send_json(result)
        except Exception as exc:  # noqa: BLE001
            self.send_json({"error": str(exc)}, status=400)

    def handle_save_csv(self) -> None:
        try:
            content_length = int(self.headers.get("Content-Length", "0") or 0)
            if content_length <= 0:
                raise ValueError("没有收到可导出的CSV内容。")
            payload = json.loads(self.rfile.read(content_length).decode("utf-8"))
            file_name = sanitize_filename(str(payload.get("fileName", "bom_material_compare.csv")))
            rows = payload.get("rows")
            if isinstance(rows, list):
                if not rows:
                    raise ValueError("当前页面没有可导出的对比结果。")
                csv_text = "\ufeff" + rows_to_csv(rows)
            else:
                csv_text = str(payload.get("csv", ""))
            if not csv_text:
                raise ValueError("没有收到可导出的CSV内容。")

            save_path = choose_csv_save_path(file_name)
            if not save_path:
                self.send_json({"status": "cancelled"})
                return

            output = Path(save_path)
            output.write_bytes(csv_text.encode("utf-8"))
            if output.stat().st_size == 0:
                raise ValueError("CSV内容为空，未完成导出。")
            self.send_json({"status": "saved", "path": str(save_path), "bytes": output.stat().st_size})
        except Exception as exc:  # noqa: BLE001
            self.send_json({"error": str(exc)}, status=400)

    def serve_static(self, request_path: str) -> None:
        if request_path in {"", "/"}:
            request_path = "/index.html"
        relative = request_path.lstrip("/")
        target = (STATIC_ROOT / relative).resolve()
        if not str(target).startswith(str(STATIC_ROOT.resolve())) or not target.exists() or target.is_dir():
            self.send_error(404)
            return

        content = target.read_bytes()
        mime_type = mimetypes.guess_type(target.name)[0] or "application/octet-stream"
        if mime_type.startswith("text/") or mime_type in {"application/javascript", "application/json"}:
            mime_type += "; charset=utf-8"
        self.send_response(200)
        self.send_header("Content-Type", mime_type)
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def send_json(self, payload: dict, status: int = 200) -> None:
        content = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def log_message(self, format: str, *args) -> None:  # noqa: A002
        print("%s - %s" % (self.address_string(), format % args))


def get_form_value(form: cgi.FieldStorage, name: str) -> str | None:
    if name not in form:
        return None
    item = form[name]
    if isinstance(item, list):
        item = item[0]
    return item.value if isinstance(item.value, str) else None


def sanitize_filename(file_name: str) -> str:
    cleaned = "".join("_" if char in '<>:"/\\|?*' else char for char in file_name).strip()
    return cleaned or "bom_material_compare.csv"


def choose_csv_save_path(file_name: str) -> str:
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError("当前环境无法打开系统保存窗口，将改用浏览器默认下载。") from exc

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    root.update()
    try:
        return filedialog.asksaveasfilename(
            parent=root,
            title="保存CSV文件",
            initialfile=file_name,
            defaultextension=".csv",
            filetypes=[("CSV文件", "*.csv"), ("所有文件", "*.*")],
        )
    finally:
        root.destroy()


def get_file_or_default(
    form: cgi.FieldStorage,
    name: str,
    default_path: Path,
    default_name: str,
) -> tuple[Path | io.BytesIO, str]:
    if name not in form:
        return default_path, default_name
    item = form[name]
    if isinstance(item, list):
        item = item[0]
    if not item.filename:
        return default_path, default_name
    data = item.file.read()
    if not data:
        return default_path, default_name
    validate_excel_upload(item.filename, data)
    buffer = io.BytesIO(data)
    buffer.name = item.filename
    return buffer, item.filename


def validate_excel_upload(filename: str, data: bytes) -> None:
    suffix = Path(filename).suffix.lower()
    if is_excel_html_bytes(data):
        return

    if data.startswith(OLE_EXCEL_MAGIC) or suffix in LEGACY_EXCEL_EXTENSIONS:
        raise ValueError(f"{filename} 是旧版 .xls Excel 格式，当前环境不能直接读取。请在 Excel/WPS 中另存为 .xlsx 后再上传。")

    if suffix and suffix not in SUPPORTED_EXCEL_EXTENSIONS:
        raise ValueError(f"{filename} 不是支持的 Excel 工作簿格式。请上传 .xlsx 文件。")

    if not data.startswith(OOXML_MAGIC_PREFIX):
        raise ValueError(f"{filename} 内容不是标准 .xlsx 工作簿。请确认不是 CSV、网页表格或损坏文件，并在 Excel/WPS 中另存为 .xlsx 后再上传。")


def main() -> None:
    parser = argparse.ArgumentParser(description="BOM material comparison website")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    args = parser.parse_args()

    server = ThreadingHTTPServer((args.host, args.port), BomCompareHandler)
    print(f"Serving BOM comparison site at http://{args.host}:{args.port}")
    server.serve_forever()


if __name__ == "__main__":
    main()
