# -*- coding: utf-8 -*-
"""假网关：验证翻页进度 + 月初 1 号「本月→上月」开关。

用法：python fake_gate_roll.py 18200
  · 按 start/limit 偏移翻页，每页 20 条，共 45 条（第 3 页只有 5 条）
  · 把收到的 body 原样回显在响应 JSON 的 echo 字段里，方便断言时间
"""
import json
import sys
from http.server import BaseHTTPRequestHandler, HTTPServer

TOTAL = 45


def rows(start, limit):
    n = min(limit, TOTAL - start)
    return [{"id": "R%03d" % (start + i), "name": "行%d" % (start + i)}
            for i in range(max(0, n))]


class H(BaseHTTPRequestHandler):
    def do_POST(self):
        ln = int(self.headers.get("Content-Length") or 0)
        try:
            body = json.loads(self.rfile.read(ln) or b"{}")
        except Exception:
            body = {}
        start = int(body.get("start") or 0)
        limit = int(body.get("limit") or 20)
        out = {"code": 0, "msg": "ok",
               "data": {"totalCount": TOTAL, "root": rows(start, limit),
                        "echo": body}}
        raw = json.dumps(out, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json;charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def log_message(self, *a):
        pass


if __name__ == "__main__":
    HTTPServer(("127.0.0.1", int(sys.argv[1])), H).serve_forever()
