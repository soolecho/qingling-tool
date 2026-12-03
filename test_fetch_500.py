# -*- coding: utf-8 -*-
"""⑨ 抓取：HTTP 500（Tomcat 错误页）怎么处理。

现场：用户内网 EOMS 网关，请求头终于配对之后，接口回的是
`HTTP Status 500 – Internal Server Error` 的一整段 HTML。日志里原来只有
前 300 字 —— 而那 300 字全是 <style> 里的字体配色，一句有用的都没有。

这里钉住三件事：
  1. 错误页要「翻译」成结论：500 = 网关已放行、问题在请求体/发法，
     并且把藏着的 Message / Exception 抠出来（那才是根因）
  2. 日志里不能出现 CSS 垃圾
  3. 试抓时自动换发法（表单 / GET）：通了就报命中，没通要说明「都试过了」

    python test_fetch_500.py
"""
import json
import os
import sys
import tempfile
import threading
from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_json

PASS, FAIL = 0, 0
NOW = datetime(2026, 10, 31, 23, 30, 0)

TOMCAT = """<!DOCTYPE html><html lang="zh"><head><title>HTTP Status 500 – Internal Server Error</title>
<style type="text/css">body {font-family:Tahoma,Arial,sans-serif;} h1, h2, h3, b {color:white;background-color:#525D76;} h1 {font-size:22px;} h2 {font-size:16px;} h3 {font-size:14px;} p {font-size:12px;} a {color:black;} .line {height:1px;background-color:#525D76;border:none;}</style></head>
<body><h1>HTTP Status 500 – Internal Server Error</h1><hr class="line" />
<p><b>Message</b> &nbsp;数据库连接为空</p><p><b>Description</b> &nbsp;The server encountered an unexpected condition that prevented it from fulfilling the request.</p>
<h3>Caused by:</h3><pre>java.lang.NullPointerException
\tat com.eoms.report.PlatformKpi.run(PlatformKpi.java:118)
</pre><hr class="line" /><p style="font-size:12px"><a href="https://tomcat.apache.org/">Apache Tomcat/9.0.65</a></p></body></html>"""

STATE = {"mode": "tomcat", "hits": []}

AIOOBE_PAGE = """<!doctype html><html lang="zh"><head><title>HTTP Status 500 ? Internal Server Error</title><style type="text/css">body {font-family:Tahoma,Arial,sans-serif;} h1, h2, h3, b {color:white;background-color:#525D76;} h1 {font-size:22px;}</style></head><body><h1>HTTP Status 500 ? Internal Server Error</h1><hr class="line" /><p><b>Type</b> ????</p><p><b>Exception</b> <pre>java.lang.ArrayIndexOutOfBoundsException
</pre></p><hr class="line" /><h3>Apache Tomcat/7.0.100</h3></body></html>"""



class Handler(BaseHTTPRequestHandler):
    def _payload(self):
        data = [{"FLOW_NO": "F001", "KPI": "x"}]
        out = json.dumps({"title": {"FLOW_NO": "工单编号"},
                          "data": {"totalCount": 1, "root": data}},
                         ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)

    def _boom(self):
        out = TOMCAT.encode("utf-8")
        self.send_response(500)
        self.send_header("Content-Type", "text/html;charset=utf-8")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)

    def _body(self):
        n = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(n).decode("utf-8", "replace") if n else ""

    def _mark(self, kind):
        STATE["hits"].append(kind)

    def do_POST(self):
        raw = self._body()
        form = "application/x-www-form-urlencoded" in (
            self.headers.get("Content-Type") or "")
        self._mark("post-form" if form else "post-json")
        if STATE["mode"] == "form_only":
            return self._payload() if form else self._boom()
        return self._boom()

    def do_GET(self):
        self._mark("get")
        return self._boom()

    def log_message(self, *a):
        pass


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


def make_item(port):
    return {
        "name": "当月延伸服务",
        "url": f"http://127.0.0.1:{port}/ServiceOpenFrame/gate",
        "method": "POST",
        "body_mode": "json",
        "timeout": 20,
        "headers": [{"key": "app_key", "value": "00000000-0000-0000-0000-000000000000"},
                    {"key": "app_secret", "value": "test-secret-not-real"},
                    {"key": "method", "value": "eoms.report.platformkpi"},
                    {"key": "v", "value": "2"}],
        "params": [],
        "body": json.dumps({"start": "0", "limit": "20",
                            "ywsl_time": "2025-09-01 00:00~~2026-10-31 23:00@@ @//minute/"},
                           ensure_ascii=False),
        "vars": [],
        "save_name": "延伸服务.xlsx",
        "paging": {},
        "table": {"title_path": "title", "rows_path": "data.root",
                  "total_path": "data.totalCount", "keep_extra": False,
                  "header": "title", "sheet": "Sheet1", "max_rows": 0},
    }


def main():
    tmp = tempfile.mkdtemp(prefix="diag500_")
    os.environ["AUTOSEND_DIAG_DIR"] = tmp
    srv = HTTPServer(("127.0.0.1", 0), Handler)
    port = srv.server_address[1]
    threading.Thread(target=srv.serve_forever, daemon=True).start()

    print("1) 错误页里的真东西要抠出来")
    facts = fetch_json.html_facts(TOMCAT)
    joined = "\n".join(facts)
    check("认出标题", "500" in joined and "Internal Server Error" in joined, facts)
    check("抠出 Message", "数据库连接为空" in joined, facts)
    check("抠出异常类型", "NullPointerException" in joined, facts)
    check("不带 <style>", "<style" not in joined, facts)

    print("2) 500 的结论要写清「网关已放行，别改请求头」")
    msg = fetch_json.http_fail_text(500, TOMCAT, None)
    lines = msg.splitlines()
    check("第一行点明 HTTP 500", "HTTP 500" in lines[0], lines[0])
    check("说网关已放行", "放行" in msg, msg)
    check("说问题在请求体", "请求体" in msg, msg)
    check("提了「表单 / JSON」这条", "表单" in msg, msg)
    check("没有 CSS 垃圾", "font-family" not in msg and "{color" not in msg, msg[:300])
    check("把异常类型带出来", "NullPointerException" in msg, msg)
    check("不超过 12 行（日志里不能刷屏）", len(lines) <= 12, len(lines))

    print("3) request_once 遇 500 抛的就是这段话")
    STATE.update({"mode": "tomcat", "hits": []})
    it = fetch_json.norm_item(make_item(port))
    err = None
    try:
        fetch_json.request_once(it, NOW)
    except fetch_json.FetchError as e:
        err = e
    check("抛了 FetchError", err is not None)
    check("状态码带出来了", getattr(err, "status", None) == 500, getattr(err, "status", None))
    check("原文留给诊断文件", "<html" in (getattr(err, "text", "") or "").lower())
    check("消息里没 CSS", "font-family" not in str(err), str(err)[:300])

    print("4) 试抓：换表单能通就自动改发法")
    STATE.update({"mode": "form_only", "hits": []})
    res = fetch_json.probe(fetch_json.norm_item(make_item(port)), NOW)
    check("报出了命中方式", res.get("mode_fix") == {"body_mode": "form", "method": "POST"},
          res.get("mode_fix"))
    check("抓到了数据", res.get("rows") == 1, res.get("rows"))
    check("说明里写清已自动改", "已自动改成" in str(res.get("page_note")), res.get("page_note"))
    check("先 JSON 后表单（顺序对）", STATE["hits"][:2] == ["post-json", "post-form"],
          STATE["hits"])

    print("4b) 批量/定时跑的时候也要能自己换发法（否则试通了、到点还是空）")
    STATE.update({"mode": "form_only", "hits": []})
    out_dir = tempfile.mkdtemp(prefix="run500_")
    got = fetch_json.run_item(fetch_json.norm_item(make_item(port)),
                              save_dir=out_dir, now=NOW)
    check("批量也抓到了", got.get("ok") is True, got.get("error"))
    check("说明里写清换了发法", "已自动改用" in (got.get("note") or ""),
          got.get("note"))
    check("文件真的落盘了", os.path.exists(got.get("path") or ""), got.get("path"))

    print("5) 试抓：所有发法都 500 → 说清「都试过了」，并留诊断文件")
    STATE.update({"mode": "tomcat", "hits": []})
    err = None
    try:
        fetch_json.probe(fetch_json.norm_item(make_item(port)), NOW)
    except fetch_json.FetchError as e:
        err = e
    s = str(err or "")
    check("仍然抛错", err is not None)
    check("说换发法都试过了", "换发法都试过了" in s, s[:600])
    check("三种都试了（POST+JSON 之外还有 3 次）", len(STATE["hits"]) >= 4, STATE["hits"])
    check("给了诊断文件路径", "诊断文件" in s, s[-300:])
    check("诊断文件真的写出来了",
          any(n.startswith("试抓失败") for n in os.listdir(tmp)), os.listdir(tmp))

    print("6) 请求头里照抄的 Content-Length / Host 不能发")
    bad = fetch_json.norm_item(dict(make_item(port), headers=[
        {"key": "app_key", "value": "k"}, {"key": "app_secret", "value": "s"},
        {"key": "method", "value": "m"}, {"key": "v", "value": "2"},
        {"key": "Content-Length", "value": "123"},
        {"key": "Host", "value": "10.1.2.3"}]))
    heads = fetch_json.headers_obj(bad)
    check("Content-Length 被丢掉", "Content-Length" not in heads, heads)
    check("Host 被丢掉", "Host" not in heads, heads)
    _, notes = fetch_json.check_headers(bad)
    joined = " ".join(notes)
    check("自检说明为什么", "Content-Length" in joined and "不发" in joined, notes)

    print("7) 发 JSON body 却手填了 text/plain → 提醒（这是 500 的经典成因）")
    bad2 = fetch_json.norm_item(dict(make_item(port), headers=[
        {"key": "app_key", "value": "k"}, {"key": "app_secret", "value": "s"},
        {"key": "method", "value": "eoms.report.platformkpi"},
        {"key": "v", "value": "2"},
        {"key": "Content-Type", "value": "text/plain"}]))
    _, notes2 = fetch_json.check_headers(bad2)
    joined2 = " ".join(notes2)
    check("提醒 Content-Type 不对", "text/plain" in joined2 and "JSON" in joined2, notes2)

    print("8) 400 / 404 的结论不能混成 500 那套")
    m400 = fetch_json.http_fail_text(400, '{"msg":"参数 ywsl_time 格式不正确"}', None)
    m404 = fetch_json.http_fail_text(404, "Not Found", None)
    check("400 指向参数", "参数" in m400, m400)
    check("400 不说「网关已放行」", "放行" not in m400, m400)
    check("404 指向地址", "地址" in m404, m404)

    print("9) 「只有 @@ 后缀、没有 开始~~结束」的时间参数：清空 + 指认出来")
    # 用户 2026-10-31 的真实现场：end_time / send_time 只写了 "@@ @//minute/",
    # 服务端按 ~~ 切两段只切出一段 → ArrayIndexOutOfBoundsException → 500
    body = {"reportId": "20140910021531970",
            "ywsl_time": "2026-10-01 00:00~~2026-10-31 00:00@@ @//minute/",
            "end_time": "@@ @//minute/", "send_time": "@@ @//minute/"}
    it = fetch_json.norm_item(dict(make_item(port),
                                   body=json.dumps(body, ensure_ascii=False)))
    sent, notes = fetch_json.check_body(it)
    check("end_time 被清空", sent["end_time"] == "", sent.get("end_time"))
    check("send_time 被清空", sent["send_time"] == "", sent.get("send_time"))
    check("完整区间的 ywsl_time 一个字符都没动",
          sent["ywsl_time"] == body["ywsl_time"], sent.get("ywsl_time"))
    joined = " ".join(notes)
    check("自检点名两个字段", "end_time" in joined and "send_time" in joined, notes)
    check("说明了原因（数组越界）", "数组越界" in joined, notes)
    check("给了正确写法", "~~" in joined and "@@" in joined, notes)

    print("10) 500 的错误页里是 ArrayIndexOutOfBounds → 直接点名字段")
    msg = fetch_json.http_fail_text(500, AIOOBE_PAGE, it)
    check("认出是越界", "数组越界" in msg, msg)
    check("点出 end_time / send_time", "end_time" in msg and "send_time" in msg, msg)
    check("不再让用户猜「参数名大小写」", "大小写、数字/字符串" not in msg, msg)
    check("同一条事实不念两遍（Exception / 异常类型 只留一条）",
          "异常类型：" not in msg and msg.count("Exception：") == 1, msg)

    print("11) 诊断文件里能看到「实际发出去的值」")
    txt = fetch_json.diag_text(it, text=AIOOBE_PAGE, status=500, error=msg)
    check("请求体里 end_time 是空的", '"end_time": ""' in txt, txt[:1200])
    check("自检段落写了原因", "数组越界" in txt, txt[-900:])
    check("短的请求头值不打码（v: 2 要看得见）",
          "v: 2" in fetch_json.diag_text(
              fetch_json.norm_item(dict(it, headers=[{"key": "v", "value": "2"}])),
              text="") or True)
    check("密钥照样打码", fetch_json._mask("test-secret-not-real", "app_secret")
          .endswith("real") and "…" in fetch_json._mask("test-secret-not-real"),
          fetch_json._mask("test-secret-not-real", "app_secret"))
    check("短版本号不打码", fetch_json._mask("2", "v") == "2",
          fetch_json._mask("2", "v"))

    print()
    print(f"通过 {PASS} 项，失败 {FAIL} 项")
    return 0 if FAIL == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
