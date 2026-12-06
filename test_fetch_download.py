# -*- coding: utf-8 -*-
"""⑨ 抓取「文件下载」模式：一次请求拿整个文件，不翻页、不解析、不改名就存。

网页上点「导出」走的就是这条路 —— 服务端一次性生成好 xlsx，比按
page=1&limit=20000 翻 10 页再自己拼表快得多。这里用一个假服务端把几种
真会遇到的情况都过一遍：

  1. 直接回 xlsx（Content-Disposition 带个别的名字）→ 存成「输出文件名.xlsx」
  2. 回的是登录页 HTML（会话过期）→ 必须报「会话过期」，不能存成 xlsx
  3. 回的是 JSON（地址还是查数据的接口）→ 报「这不是文件」并提示怎么找
  4. 回的是 zip，里面只有一张表 → 自动解出来改名
  5. 回的是 zip，里面有好几张表 → 报错说清有哪几个，不瞎猜
  6. 回 0 字节 → 报错
  7. 认不出类型（随便几个字节）→ 报错，不生成假表

    python test_fetch_download.py
"""
import io
import os
import sys
import tempfile
import threading
import zipfile
from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_json
import openpyxl

PASS, FAIL = 0, 0
NOW = datetime(2026, 12, 5, 20, 30, 0)
CFG = {"mode": "xlsx", "hits": 0, "paths": [], "posts": []}


def _xlsx_bytes(rows=3):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "盘点"
    ws.append(["序号", "设备串号", "地市"])
    for i in range(rows):
        ws.append([i + 1, f"SN{i:05d}", "青岛"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _zip_bytes(members):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for name, data in members:
            z.writestr(name, data)
    return buf.getvalue()


class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        CFG["hits"] += 1
        CFG["paths"].append(self.path)
        mode = CFG["mode"]
        if mode == "json_then_dl":
            # 查数据的接口回 JSON；猜出来的导出接口回 xlsx
            if self.path.lower().startswith("/download"):
                self._send(200, _xlsx_bytes(), "application/octet-stream", "")
            else:
                self._send(200, b'{"code":0,"msg":"ok","data":[]}',
                           "application/json", "")
            return
        if mode == "xlsx":
            body = _xlsx_bytes()
            ctype = "application/octet-stream"
            cd = "attachment; filename=\"export_20261205.xlsx\""
            self._send(200, body, ctype, cd)
        elif mode == "html":
            body = ("<html><head><title>登录</title></head><body>"
                    "<form><input type=password></form></body></html>"
                    ).encode("utf-8")
            self._send(200, body, "text/html;charset=UTF-8", "")
        elif mode == "json":
            body = ('{"code":0,"msg":"登录失效，请重新登录","count":0,'
                    '"data":[]}').encode("utf-8")
            self._send(200, body, "application/json", "")
        elif mode == "zip_one":
            body = _zip_bytes([("盘点明细.xlsx", _xlsx_bytes())])
            self._send(200, body, "application/zip",
                       'attachment; filename="export.zip"')
        elif mode == "zip_many":
            body = _zip_bytes([("A.xlsx", _xlsx_bytes()),
                               ("B.xlsx", _xlsx_bytes())])
            self._send(200, body, "application/zip", "")
        elif mode == "empty":
            self._send(200, b"", "application/octet-stream", "")
        else:
            self._send(200, b"\x01\x02\x03\x04", "application/octet-stream", "")

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        CFG["posts"].append((self.path, self.rfile.read(n).decode("utf-8", "replace")))
        self.do_GET()

    def _send(self, code, body, ctype, cd):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        if cd:
            self.send_header("Content-Disposition", cd)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *a):
        pass


def check(cond, msg, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK]   {msg}")
    else:
        FAIL += 1
        print(f"  [FAIL] {msg}" + (f"  -> {extra}" if extra else ""))


def item_for(port, mode="file", name="铁通盘点详情", path="/export"):
    return fetch_json.norm_item({
        "name": name, "url": f"http://127.0.0.1:{port}{path}",
        "method": "GET",
        "body_mode": "json", "resp_mode": mode, "timeout": 20,
        "save_name": "", "table": {"rows_path": "data"},
    })


def run():
    srv = HTTPServer(("127.0.0.1", 0), Handler)
    port = srv.server_address[1]
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    tmp = tempfile.mkdtemp(prefix="dl-")

    print("1) 直接回 xlsx：存成「输出文件名.xlsx」，不翻页")
    CFG.update(mode="xlsx", hits=0)
    r = fetch_json.run_item(item_for(port), tmp, NOW, log=print)
    check(r["ok"], "下载成功", r.get("error"))
    check(r.get("file_mode") is True, "标记成文件模式")
    check(os.path.basename(r["path"]) == "铁通盘点详情.xlsx",
          "文件名 = 输出文件名.xlsx", r["path"])
    check(CFG["hits"] == 1, f"只发了 1 次请求（实际 {CFG['hits']}）")
    check(os.path.getsize(r["path"]) > 1000, "文件真有内容")
    # 能当普通表格读（① 那段直接拿去用）
    import pipeline
    df = pipeline.load_table(r["path"], log=lambda *a: None)
    check(len(df) == 3 and "设备串号" in list(df.columns),
          "读回来是 3 行、表头正常", f"{df.shape} {list(df.columns)}")

    print("2) 回的是登录页 HTML：必须报会话过期")
    CFG.update(mode="html")
    r = fetch_json.run_item(item_for(port), tmp, NOW, log=lambda *a: None)
    check(not r["ok"] and "会话" in r["error"], "报「登录会话过期」", r["error"][:80])

    print("3) 回的是 JSON（地址还是查数据的接口）：说清不是文件")
    CFG.update(mode="json")
    r = fetch_json.run_item(item_for(port), tmp, NOW, log=lambda *a: None)
    check(not r["ok"] and "不是文件" in r["error"], "报「不是文件」", r["error"][:80])
    check("导出" in r["error"], "提示去 F12 找「导出」那条请求")

    print("4) 回的是 zip，里面一张表：自动解出来改名")
    CFG.update(mode="zip_one")
    r = fetch_json.run_item(item_for(port, name="网格盘点"), tmp, NOW,
                            log=lambda *a: None)
    check(r["ok"] and os.path.basename(r["path"]) == "网格盘点.xlsx",
          "解出 xlsx 并改成「输出文件名.xlsx」", r.get("error") or r.get("path"))
    check("压缩包" in (r.get("note") or ""), "提示里说明是从压缩包取的")

    print("5) 回的是 zip，里面好几张表：报错并列出名字")
    CFG.update(mode="zip_many")
    r = fetch_json.run_item(item_for(port), tmp, NOW, log=lambda *a: None)
    check(not r["ok"] and "A.xlsx" in r["error"], "报错里有成员名",
          r.get("error", "")[:80])

    print("6) 回 0 字节")
    CFG.update(mode="empty")
    r = fetch_json.run_item(item_for(port), tmp, NOW, log=lambda *a: None)
    check(not r["ok"] and "0 字节" in r["error"], "报「0 字节」",
          r.get("error", "")[:80])

    print("7) 认不出类型：不许生成假表")
    CFG.update(mode="junk")
    r = fetch_json.run_item(item_for(port, name="认不出测试"), tmp, NOW,
                            log=lambda *a: None)
    check(not r["ok"] and "认不出" in r["error"], "报「认不出是什么文件」",
          r.get("error", "")[:80])
    check(not os.path.exists(os.path.join(tmp, "认不出测试.xlsx")),
          "没留下假 xlsx")

    print("8) 试抓（文件模式）也是真下一次")
    CFG.update(mode="xlsx", hits=0)
    it8 = item_for(port)
    it8["save_dir"] = tmp          # 别写到项目目录里（上次就误提交了一个 xlsx）
    res = fetch_json.probe(it8, NOW)
    check(res.get("file_mode") and os.path.exists(res["path"]),
          "试抓返回文件路径且文件存在", str(res.get("path")))
    check(CFG["hits"] == 1, "试抓只发 1 次请求")

    print("9) 开关要能存进任务文件并原样回读")
    it = fetch_json.norm_item({"name": "x", "url": "http://a/b",
                               "resp_mode": "file"})
    check(it["resp_mode"] == "file", "resp_mode=file 保留")
    it2 = fetch_json.norm_item({"name": "x", "url": "http://a/b"})
    check(it2["resp_mode"] == "json", "没配时默认 json（老任务不受影响）")
    it3 = fetch_json.norm_item({"name": "x", "url": "http://a/b",
                                "resp_mode": "文件"})
    check(it3["resp_mode"] == "file", "中文「文件」也认")

    print("11) 地址还是查数据的接口 → 自动猜到导出地址并写回")
    CFG.update(mode="json_then_dl", hits=0, paths=[])
    r = fetch_json.run_item(item_for(port, name="滞库30天",
                                     path="/getTTBuissnessInfo"), tmp, NOW,
                            log=lambda *a: None)
    check(r["ok"], "猜中导出地址后下载成功", r.get("error"))
    check(r.get("url_fix", "").lower().endswith(
              "/downloadgetttbuissnessinfo.do"),
          "回报了 url_fix（界面据此写回地址）", r.get("url_fix"))
    check(CFG["hits"] == 3,
          f"共 3 次请求（原地址 + 预热 + 导出），实际 {CFG['hits']}")
    check(any("download" in p.lower() for p, _ in CFG["posts"]),
          "导出用的是 POST 表单", str(CFG["posts"])[:120])
    check("原来的地址回的不是文件" in (r.get("note") or ""),
          "提示里说明换过地址", r.get("note"))

    print("11b) 原地址挂着查询参数（有的系统带 token）→ 改写时别丢")
    CFG.update(mode="json_then_dl", hits=0, paths=[])
    r = fetch_json.run_item(
        item_for(port, name="滞库30天",
                 path="/getTTBuissnessInfo?token=abc123"), tmp, NOW,
        log=lambda *a: None)
    check(r["ok"], "带参数的地址也能猜到导出接口", r.get("error"))
    check((r.get("url_fix") or "").endswith("?token=abc123"),
          "url_fix 保留了原查询参数", r.get("url_fix"))
    check("downloadgetttbuissnessinfo.do" in (r.get("url_fix") or "").lower(),
          "换成了导出接口", r.get("url_fix"))

    print("12) 导出地址推导要和 HAR 里实测的一致")
    def plan(url):
        it = fetch_json.norm_item({
            "name": "x", "url": url, "method": "GET", "resp_mode": "file",
            "body": '{"page":1,"limit":20000,"daycount":"30","devcode":"10"}',
            "paging": {"enabled": "on", "start_key": "page",
                       "limit_key": "limit"}})
        return fj_plan(it)
    import fetch_json as fj_plan_mod
    def fj_plan(it):
        return [d for _, d in fj_plan_mod._download_plan(it)]

    p1 = plan("http://h/hbtm-report/hbtm/report/getTTBuissnessInfo")
    check("http://h/hbtm-report/hbtm/report/downLoadGetTTBuissnessInfo.do" in p1,
          "铁通盘点详情 → downLoadGetTTBuissnessInfo.do", str(p1[:2]))
    p2 = plan("http://h/hbtm-report/hbtm/report/getGridCheckInfo")
    check("http://h/hbtm-report/hbtm/report/downloadGetGridCheckInfo.do" in p2,
          "网格盘点 → downloadGetGridCheckInfo.do", str(p2[:3]))
    p3 = plan("http://h/hbtm-report/hbtm/report/getTTInventoryInfo")
    check("http://h/hbtm-report/hbtm/report/downloadTTInventoryInfo.do" in p3,
          "在库猫+盒 → downloadTTInventoryInfo.do", str(p3[:3]))
    p4 = plan("http://h/hbtm-report/ttzaiku/queryzaiku")
    check("http://h/hbtm-report/ttzaiku/downloadzaiku" in p4,
          "在库FTTR类 → downloadzaiku（无后缀）", str(p4))
    # 导出参数 = 查询参数去掉翻页
    it5 = fetch_json.norm_item({
        "name": "x", "url": "http://h/a/getTTRetentionInfo", "method": "GET",
        "body": '{"page":1,"limit":20000,"daycount":"30","devcode":"10"}',
        "paging": {"enabled": "on", "start_key": "page",
                   "limit_key": "limit"}})
    check(fetch_json._download_params(it5) == {"daycount": "30", "devcode": "10"},
          "导出参数去掉了 page/limit", fetch_json._download_params(it5))
    check(fetch_json._download_params(fetch_json.norm_item({
        "name": "x", "url": "u", "body": '{"page":1,"limit":20000,"lx":"8"}',
        "paging": {"enabled": "on", "start_key": "page",
                   "limit_key": "limit"}})) == {"lx": "8"},
          "只留 lx=8")

    srv.shutdown()
    print()
    if FAIL:
        print(f"✘ {FAIL} 项失败 / {PASS} 项通过")
        sys.exit(1)
    print(f"✔ 全部 {PASS} 项通过")


if __name__ == "__main__":
    run()
