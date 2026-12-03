# -*- coding: utf-8 -*-
"""⑨ 抓取：坏时间字段（只有 `@@` 后缀）怎么处理 —— 两种服务端脾气。

2026-11-01 14:25 的真实事故：4 张报表共用同一接口，只有「当月全量」0 行。
当时的判断是「这张报表把空串当成筛一个空区间」，于是加了「0 行就删字段重发」。
后来查清：真正原因是那天是 11 月 1 日、月初开关没勾 → 查的是 11 月当月
（才过 14 小时，没数据）。**0 行就是没数据，不是参数被拒。**

所以现在的规则收紧了：
  1. 置空 → 0 行：**不重发**，直接返回 0 行 + 日志提示检查「月初按上月算」。
     绝不能删字段 —— 删掉 = 对该条件彻底不筛，会把全量历史拉回来，
     看着有数据、其实不是这个时间段的，比报「没数据」危险得多。
  2. 置空 → 500（报表要求字段必须存在、空串非法）：才换成删字段再试。
  3. 置空就有数据：一次就够，别画蛇添足。

    python test_fetch_blank_drop.py
"""
import json
import os
import sys
import threading
from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_json
import json_report

PASS, FAIL = 0, 0
NOW = datetime(2026, 11, 1, 14, 25, 0)

# mode: "blank_empty" 置空回空数组 / "blank_500" 置空回 500 / "ok" 置空也有数据
STATE = {"mode": "blank_empty", "hits": [], "rows": 7}


class Handler(BaseHTTPRequestHandler):
    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(n).decode("utf-8", "replace")
        try:
            body = json.loads(raw or "{}")
        except Exception:
            body = {}
        STATE["hits"].append(body)

        has_end = "end_time" in body
        is_blank = has_end and body.get("end_time") == ""
        if STATE["mode"] == "blank_500" and is_blank:
            self.send_response(500)
            self.end_headers()
            self.wfile.write(b"boom")
            return
        if STATE["mode"] == "blank_empty" and is_blank:
            data = []                    # 空串被当成「筛一个空区间」
        else:
            data = [{"FLOW_NO": "F%03d" % i} for i in range(STATE["rows"])]
        start = int(body.get("start") or 0)
        limit = int(body.get("limit") or 20)
        payload = {"title": {"FLOW_NO": "工单编号"},
                   "data": {"totalCount": len(data),
                            "root": data[start:start + limit]}}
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


def make_item(port):
    # end_time 只有 @@ 后缀 —— 就是用户配置里那个样子
    body = {"start": "0", "limit": "20", "reportId": "1",
            "end_time": "@@ @//minute/", "send_time": "@@ @//minute/"}
    return {
        "name": "当月全量",
        "url": f"http://127.0.0.1:{port}/gate",
        "method": "POST",
        "body_mode": "json",
        "timeout": 20,
        "headers": [{"key": "Content-Type", "value": "application/json"}],
        "params": [],
        "body": json.dumps(body, ensure_ascii=False),
        "vars": [],
        "save_name": "当月全量.xlsx",
        "paging": {},
        "table": {"title_path": "title", "rows_path": "data.root",
                  "total_path": "data.totalCount", "keep_extra": False,
                  "header": "title", "sheet": "Sheet1", "max_rows": 0},
    }


def reset(mode):
    STATE.update({"mode": mode, "hits": [], "rows": 7})


def main():
    srv = HTTPServer(("127.0.0.1", 0), Handler)
    port = srv.server_address[1]
    threading.Thread(target=srv.serve_forever, daemon=True).start()

    print("1) body_obj：默认置空，blank=False 是删掉字段")
    it = fetch_json.norm_item(make_item(port))
    b_blank = fetch_json.body_obj(it, NOW)
    check("默认把坏值清成空串", b_blank.get("end_time") == "", b_blank)
    check("send_time 同样清掉", b_blank.get("send_time") == "", b_blank)
    b_drop = fetch_json.body_obj(it, NOW, blank=False)
    check("blank=False 时字段整个不见了", "end_time" not in b_drop, b_drop)
    check("send_time 也被删掉", "send_time" not in b_drop, b_drop)
    check("别的参数一个没动", b_drop.get("reportId") == "1", b_drop)

    print("2) 置空 → 0 行：就是没数据，不许偷偷删字段拉全量")
    reset("blank_empty")
    logs = []
    payload, pages, note = fetch_json.fetch_all(it, NOW, log=logs.append)
    heads, cols, rows = json_report.parse(payload, it["table"], {})
    check("拿到的是 0 行（而不是靠删字段换来的数据）", len(rows) == 0, len(rows))
    check("只发了一次首页请求", len(STATE["hits"]) == 1, len(STATE["hits"]))
    check("发出去的是置空版", STATE["hits"][0].get("end_time") == "",
          STATE["hits"][0].get("end_time"))
    check("没有删字段重发", not any("删掉它们" in x for x in logs), logs)
    check("日志提示去查「月初按上月算」",
          any("月初按上月算" in x for x in logs), logs)
    check("页数没被多算", pages == 1, pages)

    print("3) 置空 → 500：同样要换成删字段")
    reset("blank_500")
    logs = []
    try:
        payload, pages, note = fetch_json.fetch_all(it, NOW, log=logs.append)
        ok, err = True, ""
    except Exception as e:
        ok, err = False, "%s: %s" % (type(e).__name__, e)
    check("没有抛 FetchError", ok, err)
    if ok:
        _h, _c, rows = json_report.parse(payload, it["table"], {})
        check("500 之后也拿到了数据", len(rows) == 7, len(rows))
        check("第二次请求删了字段", "end_time" not in STATE["hits"][1],
              STATE["hits"][1])

    print("4) 置空本来就有数据：别多此一举再发一次")
    reset("ok")
    payload, pages, note = fetch_json.fetch_all(it, NOW)
    _h, _c, rows = json_report.parse(payload, it["table"], {})
    check("一次请求就够", len(STATE["hits"]) == 1, len(STATE["hits"]))
    check("数据正常", len(rows) == 7, len(rows))
    check("note 不会瞎提示", "删掉字段" not in note, note)

    print("5) 没有坏字段的表：行为完全不变")
    it2 = fetch_json.norm_item(dict(make_item(port), body=json.dumps(
        {"start": "0", "limit": "20", "reportId": "1",
         "end_time": "2026-11-01 00:00~~2026-11-01 23:59@@ @//minute/"},
        ensure_ascii=False)))
    reset("ok")
    fetch_json.fetch_all(it2, NOW)
    check("只发一次", len(STATE["hits"]) == 1, len(STATE["hits"]))
    check("完整区间原样发出",
          STATE["hits"][0].get("end_time", "").startswith("2026-11-01 00:00"),
          STATE["hits"][0].get("end_time"))

    srv.shutdown()
    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 0 if FAIL == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
