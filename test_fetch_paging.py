# -*- coding: utf-8 -*-
"""⑨ 抓取：分页（"start":"0","limit":"20" 这种）必须一页页取全。

用户的模板就是这个形状，limit=20 —— 只请求一次等于「拿 20 行去生成整月通报」，
而成品看着完全正常，这种错最难发现。所以这里把几种真会遇到的接口行为都测一遍：

  1. 正常分页（45 条 / 每页 20 → 3 页）
  2. 接口不认 start（每页都返回同一批）→ 第二页就得停，不能死循环
  3. 中途某页 500 → 保留前面已经取到的，别把整表废掉
  4. 关掉分页 / 模板里没有 start、limit → 只请求一次
  5. totalCount 比一页小 → 一页就够

    python test_fetch_paging.py
"""
import json
import os
import sys
import threading
from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_json

PASS, FAIL = 0, 0
NOW = datetime(2026, 10, 31, 18, 30, 0)

STATE = {"rows": 45, "ignore_start": False, "fail_from": None, "hits": []}


class Handler(BaseHTTPRequestHandler):
    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(n).decode("utf-8", "replace")
        try:
            body = json.loads(raw or "{}")
        except Exception:
            body = {}
        STATE["hits"].append(body)
        start = int(body.get("start") or 0)
        limit = int(body.get("limit") or 20)
        if STATE["fail_from"] is not None and start >= STATE["fail_from"]:
            self.send_response(500)
            self.end_headers()
            self.wfile.write(b"boom")
            return
        if STATE["ignore_start"]:
            start = 0
        total = STATE["rows"]
        data = [{"FLOW_NO": f"F{i:03d}"} for i in range(start,
                                                        min(start + limit,
                                                            total))]
        payload = {"title": {"FLOW_NO": "工单编号"},
                   "data": {"totalCount": total, "root": data}}
        out = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)

    def do_GET(self):
        # 页号式接口的样子（如 hbtm 报表 ?page=1&limit=100&daycount=15）：
        # 返回 {"code":"0","count":"N","data":[...]}，count 是字符串
        from urllib.parse import urlparse, parse_qs
        q = {k: v[0] for k, v in
             parse_qs(urlparse(self.path).query).items()}
        STATE["hits"].append(q)
        page = int(q.get("page") or 1)
        limit = int(q.get("limit") or 20)
        total = STATE["rows"]
        start = (page - 1) * limit
        data = [{"串码": f"S{i:03d}", "地市": "烟台"}
                for i in range(start, min(start + limit, total))]
        payload = {"code": "0", "count": str(total), "data": data}
        out = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)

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


def make_item(port, body=None, paging=None):
    return {
        "name": "分页表",
        "url": f"http://127.0.0.1:{port}/gate",
        "method": "POST",
        "body_mode": "json",
        "timeout": 20,
        "headers": [{"key": "Content-Type", "value": "application/json"}],
        "params": [],
        "body": json.dumps(body if body is not None else
                           {"start": "0", "limit": "20", "reportId": "1"},
                           ensure_ascii=False),
        "vars": [],
        "save_name": "分页表.xlsx",
        "paging": paging or {},
        "table": {"title_path": "title", "rows_path": "data.root",
                  "total_path": "data.totalCount", "keep_extra": False,
                  "header": "title", "sheet": "Sheet1", "max_rows": 0},
    }


def reset(**kw):
    STATE.update({"rows": 45, "ignore_start": False, "fail_from": None,
                  "hits": []})
    STATE.update(kw)


def main():
    srv = HTTPServer(("127.0.0.1", 0), Handler)
    port = srv.server_address[1]
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    fetch_json._sleep = lambda s: None      # 重试/补抓的等待别真等

    print("1) 正常分页：45 条 / 每页 20 → 3 页全取到")
    reset()
    it = fetch_json.norm_item(make_item(port))
    plan = fetch_json.page_plan(it)
    check("自动认出要翻页", plan["on"] is True, plan)
    check("每页条数取模板里的 limit", plan["size"] == 20, plan["size"])
    payload, pages, note = fetch_json.fetch_all(it, NOW)
    heads, cols, rows = json_cfg_parse(payload, it)
    check("翻了 3 页", pages == 3, pages)
    check("45 行全取到", len(rows) == 45, len(rows))
    check("没有告警", note == "", note)
    check("请求了 3 次", len(STATE["hits"]) == 3, len(STATE["hits"]))
    check("第 2 次带 start=20", str(STATE["hits"][1].get("start")) == "20",
          STATE["hits"][1].get("start"))
    check("start 保持原类型（模板是字符串）",
          isinstance(STATE["hits"][1].get("start"), str),
          type(STATE["hits"][1].get("start")))
    check("行号连续（F000…F044）",
          str(rows[0][0]) == "F000" and str(rows[-1][0]) == "F044",
          (rows[0][0], rows[-1][0]))
    check("不带重复行", len({str(r[0]) for r in rows}) == 45)

    print("2) 接口不认 start：第二页就停，不死循环")
    reset(ignore_start=True)
    it = fetch_json.norm_item(make_item(port))
    payload, pages, note = fetch_json.fetch_all(it, NOW)
    _, _, rows = json_cfg_parse(payload, it)
    check("只请求了 2 次", len(STATE["hits"]) == 2, len(STATE["hits"]))
    check("只留第一页 20 行", len(rows) == 20, len(rows))
    check("告警说清是「没按 start 翻页」", "没按 start 翻页" in note, note)

    print("3) 第 3 页 500：保住前两页，整表不废")
    reset(fail_from=40)
    it = fetch_json.norm_item(make_item(port))
    payload, pages, note = fetch_json.fetch_all(it, NOW)
    _, _, rows = json_cfg_parse(payload, it)
    check("拿到 40 行（前两页）", len(rows) == 40, len(rows))
    # 文案 2026-11-01 统一成「数据不完整：第 x 页…」（缺页绝不再静默）
    check("告警提示有页失败", "数据不完整" in note and "没取到" in note, note)

    print("4) 关掉分页 / 模板里没有 start、limit")
    reset()
    it = fetch_json.norm_item(make_item(port, paging={"enabled": "off"}))
    _, pages, why = fetch_json.fetch_all(it, NOW)
    check("off 只请求一次", len(STATE["hits"]) == 1, len(STATE["hits"]))
    check("off 理由说得出来", "关掉" in why, why)

    reset()
    it = fetch_json.norm_item(make_item(port, body={"reportId": "1"}))
    plan = fetch_json.page_plan(it)
    check("模板没 start/limit → 不翻", plan["on"] is False, plan)
    check("理由点名缺的键", "start" in plan["why"], plan["why"])

    print("5) 数量比一页还少 → 一页就够")
    reset(rows=10)
    it = fetch_json.norm_item(make_item(port))
    payload, pages, note = fetch_json.fetch_all(it, NOW)
    _, _, rows = json_cfg_parse(payload, it)
    check("只请求 1 次", len(STATE["hits"]) == 1, len(STATE["hits"]))
    check("10 行", len(rows) == 10, len(rows))

    print("6) 空数据：不翻、不报错")
    reset(rows=0)
    it = fetch_json.norm_item(make_item(port))
    payload, pages, note = fetch_json.fetch_all(it, NOW)
    _, _, rows = json_cfg_parse(payload, it)
    check("没数据就是 0 行", len(rows) == 0, len(rows))
    check("没白翻第 2 页", len(STATE["hits"]) == 1, len(STATE["hits"]))

    print("7) 自定义参数名（pageNo / pageSize）")
    reset(rows=45)
    it = fetch_json.norm_item(make_item(
        port, body={"pageNo": 1, "pageSize": 20},
        paging={"start_key": "pageNo", "limit_key": "pageSize", "size": 20}))
    plan = fetch_json.page_plan(it)
    check("认自定义参数名", plan["on"] and plan["start_key"] == "pageNo", plan)
    # pageNo 是页码不是偏移：这里只验「按 size 递增」的行为一致，不深究语义
    check("每页 20", plan["size"] == 20, plan["size"])

    print("8) max_pages 上限保护（auto_max=False：上限就是上限）")
    reset(rows=1000)
    it = fetch_json.norm_item(make_item(port, paging={"max_pages": 2}))
    payload, pages, note = fetch_json.fetch_all(it, NOW, auto_max=False)
    _, _, rows = json_cfg_parse(payload, it)
    check("最多 2 页", pages == 2, pages)
    check("40 行", len(rows) == 40, len(rows))
    check("告警说到了上限", "上限" in note, note)

    print("8b) total 超出上限 → 自动抬高（auto_max=True），全取到")
    reset(rows=1000)
    it = fetch_json.norm_item(make_item(port, paging={"max_pages": 2}))
    payload, pages, note = fetch_json.fetch_all(it, NOW)
    _, _, rows = json_cfg_parse(payload, it)
    check("1000 行全取到", len(rows) == 1000, len(rows))
    check("没有缺数告警", note == "", note)

    print("9) 页号式接口（GET ?page=1&limit=20，count 是字符串）")
    reset(rows=45)
    it = fetch_json.norm_item({
        "name": "页号表", "url": f"http://127.0.0.1:{port}/gate",
        "method": "GET", "body_mode": "json", "timeout": 20,
        "headers": [], "params": [{"key": "page", "value": "1"},
                                  {"key": "limit", "value": "20"},
                                  {"key": "daycount", "value": "15"}],
        "body": "", "vars": [], "save_name": "页号表.xlsx",
        "paging": {"enabled": "on", "start_key": "page",
                   "start_from": 1, "start_step": 1},
        "table": {"rows_path": "data", "total_path": "count",
                  "keep_extra": False, "header": "title",
                  "sheet": "Sheet1", "max_rows": 0},
    })
    plan = fetch_json.page_plan(it)
    check("开了就翻（on 不看模板里有没有 start）", plan["on"] is True, plan)
    check("why 里说明是页号式", "页号式" in plan["why"], plan["why"])
    payload, pages, note = fetch_json.fetch_all(it, NOW)
    _, cols9, rows = json_cfg_parse(payload, it)
    check("翻了 3 页", pages == 3, pages)
    check("45 行全取到", len(rows) == 45, len(rows))
    check("没有告警", note == "", note)
    check("请求了 3 次", len(STATE["hits"]) == 3, len(STATE["hits"]))
    check("第 1 页 page=1", STATE["hits"][0].get("page") == "1",
          STATE["hits"][0])
    check("第 2 页 page=2", STATE["hits"][1].get("page") == "2",
          STATE["hits"][1])
    check("第 3 页 page=3", STATE["hits"][2].get("page") == "3",
          STATE["hits"][2])
    check("limit 每页都带 20", all(h.get("limit") == "20"
                                  for h in STATE["hits"]))
    check("字符串 count 也能认出总数（45 条就停）",
          len(STATE["hits"]) == 3, len(STATE["hits"]))
    check("行号连续（S000…S044）",
          str(rows[0][0]) == "S000" and str(rows[-1][0]) == "S044",
          (rows[0][0], rows[-1][0]))
    check("中文键直接当表头", "串码" in cols9, cols9)

    srv.shutdown()
    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


def json_cfg_parse(payload, it):
    import json_report
    return json_report.parse(payload, it["table"])


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    sys.exit(main())
