from __future__ import annotations

import cgi
import tempfile
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from formatter import apply_rules, parse_rules

HTML = """<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <title>论文 DOCX 格式化工具</title>
  <style>
    body { font-family: Arial, sans-serif; margin: 40px; max-width: 760px; }
    .card { border: 1px solid #ddd; border-radius: 8px; padding: 24px; }
    .field { margin-bottom: 16px; }
    label { display: block; margin-bottom: 8px; font-weight: bold; }
    button { padding: 10px 16px; cursor: pointer; }
  </style>
</head>
<body>
  <h1>论文 DOCX 格式化工具</h1>
  <p>上传原始论文 + 格式要求文件（.docx），返回格式化后的 .docx。</p>
  <div class="card">
    <form method="post" enctype="multipart/form-data" action="/format">
      <div class="field">
        <label>原始论文（.docx）</label>
        <input type="file" name="source" accept=".docx" required />
      </div>
      <div class="field">
        <label>格式要求文件（.docx）</label>
        <input type="file" name="requirements" accept=".docx" required />
      </div>
      <button type="submit">开始格式化</button>
    </form>
  </div>
</body>
</html>
"""


class Handler(BaseHTTPRequestHandler):
    def _html(self, code: int, body: str) -> None:
        self.send_response(code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.end_headers()
        self.wfile.write(body.encode("utf-8"))

    def do_GET(self) -> None:  # noqa: N802
        if self.path == "/":
            self._html(HTTPStatus.OK, HTML)
            return
        self._html(HTTPStatus.NOT_FOUND, "<h1>404</h1>")

    def do_POST(self) -> None:  # noqa: N802
        if self.path != "/format":
            self._html(HTTPStatus.NOT_FOUND, "<h1>404</h1>")
            return

        form = cgi.FieldStorage(
            fp=self.rfile,
            headers=self.headers,
            environ={"REQUEST_METHOD": "POST", "CONTENT_TYPE": self.headers.get("Content-Type", "")},
        )

        source = form["source"] if "source" in form else None
        requirements = form["requirements"] if "requirements" in form else None
        if not source or not requirements:
            self._html(HTTPStatus.BAD_REQUEST, "<h1>缺少文件</h1>")
            return

        src_name = getattr(source, "filename", "")
        req_name = getattr(requirements, "filename", "")
        if not src_name.endswith(".docx") or not req_name.endswith(".docx"):
            self._html(HTTPStatus.BAD_REQUEST, "<h1>仅支持 .docx</h1>")
            return

        with tempfile.TemporaryDirectory() as td:
            tdp = Path(td)
            source_path = tdp / "source.docx"
            req_path = tdp / "requirements.docx"
            output_path = tdp / "formatted.docx"

            source_path.write_bytes(source.file.read())
            req_path.write_bytes(requirements.file.read())

            rules = parse_rules(req_path)
            apply_rules(source_path, output_path, rules)
            data = output_path.read_bytes()

        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        self.send_header("Content-Disposition", 'attachment; filename="formatted.docx"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)


def run(host: str = "0.0.0.0", port: int = 8000) -> None:
    server = ThreadingHTTPServer((host, port), Handler)
    print(f"Serving on http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    run()
