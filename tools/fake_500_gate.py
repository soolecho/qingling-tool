# -*- coding: utf-8 -*-
"""假网关：专门复现「请求头配好了，接口回 500」那一步（内网 EOMS 的现场）。

    python tools/fake_500_gate.py 18111            # 一直 500（Tomcat 错误页）
    python tools/fake_500_gate.py 18111 form-only  # 只有表单能过，JSON 一律 500

用来验打包后的 exe：错误页要翻成人话、要会自动换发法，而不是甩一屏 CSS。
"""
import json
import sys
from http.server import BaseHTTPRequestHandler, HTTPServer

TOMCAT = """<!DOCTYPE html><html lang="zh"><head><title>HTTP Status 500 – Internal Server Error</title>
<style type="text/css">body {font-family:Tahoma,Arial,sans-serif;} h1, h2, h3, b {color:white;background-color:#525D76;} h1 {font-size:22px;} h2 {font-size:16px;} h3 {font-size:14px;} p {font-size:12px;} a {color:black;} .line {height:1px;background-color:#525D76;border:none;}</style></head>
<body><h1>HTTP Status 500 – Internal Server Error</h1><hr class="line" />
<p><b>Message</b> &nbsp;平台 KPI 报表服务内部错误</p><p><b>Description</b> &nbsp;The server encountered an unexpected condition that prevented it from fulfilling the request.</p>
<h3>Caused by:</h3><pre>java.lang.NullPointerException
\tat com.eoms.report.PlatformKpi.run(PlatformKpi.java:118)
</pre><hr class="line" /><p style="font-size:12px"><a href="https://tomcat.apache.org/">Apache Tomcat/9.0.65</a></p></body></html>"""

MODE = sys.argv[2] if len(sys.argv) > 2 else "always-500"


class H(BaseHTTPRequestHandler):
    def _json(self):
        data = [{"reportId": "1", "FLOW_NO": "F001", "NAME": "装机"},
                {"reportId": "1", "FLOW_NO": "F002", "NAME": "移机"}]
        out = json.dumps({"title": {"FLOW_NO": "工单编号", "NAME": "名称"},
                          "data": {"totalCount": len(data), "root": data}},
                         ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)

    def _html(self):
        out = TOMCAT.encode("utf-8")
        self.send_response(500)
        self.send_header("Content-Type", "text/html;charset=utf-8")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n:
            self.rfile.read(n)
        form = "x-www-form-urlencoded" in (self.headers.get("Content-Type") or "")
        if MODE == "form-only" and form:
            return self._json()
        return self._html()

    def do_GET(self):
        return self._html()

    def log_message(self, *a):
        pass


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 18111
    print("fake 500 gate on 127.0.0.1:%d (mode=%s)" % (port, MODE), flush=True)
    HTTPServer(("127.0.0.1", port), H).serve_forever()
