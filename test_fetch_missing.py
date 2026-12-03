# -*- coding: utf-8 -*-
"""⑨ 抓取：某页反复失败时，绝不能让「缺了行的表」当成正常表出去。

用户 2026-11-01 提的问题：翻页时如果某页连续失败会被跳过，后面接着取，
最后照样生成一张表 —— 看着正常，其实少了几页行，拿去算通报全是错的，
而且只有翻日志才发现。

这里把三层保护都测一遍：
  1. 每页多试几次 + 整轮翻完再回头补抓（补回来的页插回原位置）
  2. 补不回来 → 明确判定「数据不完整」，写进 note / stat，不再静默
  3. 按「缺页处理」三档走：拒收（不出文件）/ 照常生成但提醒 / 只记日志

    python test_fetch_missing.py
"""
import json
import os
import shutil
import sys
import tempfile
import threading
from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_json

PASS, FAIL = 0, 0
NOW = datetime(2026, 11, 1, 9, 0, 0)

# always: 这些 start 每次都 500；once: 只第一次 500（模拟「抖一下」）
STATE = {"rows": 45, "always": set(), "once": set(), "hits": [],
         "no_total": False}


class Handler(BaseHTTPRequestHandler):
    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(n).decode("utf-8", "replace")
        try:
            body = json.loads(raw or "{}")
        except Exception:
            body = {}
        start = int(body.get("start") or 0)
        limit = int(body.get("limit") or 20)
        STATE["hits"].append(start)
        if start in STATE["always"]:
            return self._boom()
        if start in STATE["once"]:
            STATE["once"].discard(start)
            return self._boom()
        total = STATE["rows"]
        data = [{"FLOW_NO": f"F{i:03d}"} for i in range(
            start, min(start + limit, total))]
        payload = {"title": {"FLOW_NO": "工单编号"},
                   "data": {"root": data}}
        if not STATE["no_total"]:
            payload["data"]["totalCount"] = total
        out = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)

    def _boom(self):
        self.send_response(500)
        self.end_headers()
        self.wfile.write(b"boom")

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


def make_item(port, paging=None, save_dir=""):
    return {
        "name": "装机工单",
        "url": f"http://127.0.0.1:{port}/gate",
        "method": "POST",
        "body_mode": "json",
        "timeout": 20,
        "headers": [{"key": "Content-Type", "value": "application/json"}],
        "params": [],
        "body": json.dumps({"start": "0", "limit": "20", "reportId": "1"}),
        "vars": [],
        "save_name": "装机工单.xlsx",
        "save_dir": save_dir,
        "paging": paging or {},
        "table": {"title_path": "title", "rows_path": "data.root",
                  "total_path": "data.totalCount", "keep_extra": False,
                  "header": "title", "sheet": "Sheet1", "max_rows": 0},
    }


def reset(**kw):
    STATE.update({"rows": 45, "always": set(), "once": set(), "hits": [],
                  "no_total": False})
    STATE.update(kw)


def read_first_col(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    vals = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:          # 表头
            continue
        if row and row[0] not in (None, ""):
            vals.append(str(row[0]))
    wb.close()
    return vals


def main():
    srv = HTTPServer(("127.0.0.1", 0), Handler)
    port = srv.server_address[1]
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    fetch_json._sleep = lambda s: None      # 别真等

    print("1) 默认值：拒收 + 每页试 3 次 + 补抓 2 轮")
    pg = fetch_json.norm_paging({})
    check("默认缺页拒收", pg["on_incomplete"] == "abort", pg["on_incomplete"])
    check("默认每页试 3 次", pg["page_retry"] == 3, pg["page_retry"])
    check("默认补抓 2 轮", pg["missing_retry"] == 2, pg["missing_retry"])
    check("「只提醒」认得出",
          fetch_json.norm_paging({"on_incomplete": "只提醒"})["on_incomplete"]
          == "warn")
    check("「只记日志」认得出",
          fetch_json.norm_paging({"on_incomplete": "日志"})["on_incomplete"]
          == "ignore")
    check("乱填按最安全的拒收",
          fetch_json.norm_paging({"on_incomplete": "xxx"})["on_incomplete"]
          == "abort")
    check("试 0 次夹到 1（不能一次都不请求）",
          fetch_json.norm_paging({"page_retry": 0})["page_retry"] == 1)

    print("2) 某页一直 500：判定不完整，说清缺哪几页")
    reset(always={20})
    it = fetch_json.norm_item(make_item(port))
    stat = {}
    logs = []
    payload, pages, note = fetch_json.fetch_all(it, NOW, log=logs.append,
                                                stat=stat)
    check("complete=False", stat["complete"] is False, stat)
    check("缺的页号是第 2 页", stat["missing"] == [2], stat["missing"])
    check("note 里写明缺页", "第 2 页" in note, note)
    check("note 里写明差多少条", "差 20 条" in note, note)
    check("日志说在补抓", any("补抓" in x for x in logs), logs)
    # 第 2 页缺了 20 行；第 3 页是最后一页（5 行）→ 停了，所以 25 行
    check("缺一页就是少 20 行（不是 0 行也不是全有）", stat["rows"] == 25,
          stat["rows"])

    print("3) 拒收模式：不出文件，错误里说清原因")
    d = tempfile.mkdtemp(prefix="qlmiss_")
    try:
        reset(always={20})
        r = fetch_json.run_item(fetch_json.norm_item(
            make_item(port, {"on_incomplete": "abort"}, save_dir=d)), d, NOW)
        check("ok=False", r["ok"] is False, r.get("error"))
        check("错误里说「数据不完整」", "数据不完整" in r["error"], r["error"])
        check("错误里点名第 2 页", "第 2 页" in r["error"], r["error"])
        check("错误里给出办法（重跑/改设置）",
              "重跑" in r["error"], r["error"])
        check("目录里没有生成文件（不流出错表）",
              not [x for x in os.listdir(d) if x.endswith(".xlsx")],
              os.listdir(d))

        print("4) 提醒模式：生成文件，但明确标记「缺数」")
        reset(always={20})
        d2 = tempfile.mkdtemp(prefix="qlmiss_")
        r = fetch_json.run_item(fetch_json.norm_item(
            make_item(port, {"on_incomplete": "warn"}, save_dir=d2)), d2, NOW)
        check("ok=True（先出一份能用）", r["ok"] is True, r.get("error"))
        check("incomplete=True（前端能标红）", r["incomplete"] is True, r)
        check("note 写着别当完整数据用", "别当完整数据用" in r["note"], r["note"])
        check("文件生成了", os.path.exists(r["path"]), r["path"])
        cols = read_first_col(r["path"])
        check("文件里确实少一页（25 行）", len(cols) == 25, len(cols))

        print("5) 不处理模式：照旧生成，不标 incomplete")
        reset(always={20})
        d3 = tempfile.mkdtemp(prefix="qlmiss_")
        r = fetch_json.run_item(fetch_json.norm_item(
            make_item(port, {"on_incomplete": "ignore"}, save_dir=d3)), d3, NOW)
        check("ok=True", r["ok"] is True, r.get("error"))
        check("不标 incomplete", r["incomplete"] is False, r)
        check("note 里仍留了缺页说明（日志能查到）",
              "数据不完整" in r["note"], r["note"])
    finally:
        for x in (d,):
            shutil.rmtree(x, ignore_errors=True)

    print("6a) 抖一下：同一页重试就能救回来")
    reset(once={20})
    it = fetch_json.norm_item(make_item(port))
    stat = {}
    payload, pages, note = fetch_json.fetch_all(it, NOW, stat=stat)
    check("complete=True（不算缺页）", stat["complete"] is True, stat)
    check("45 行一行不少", stat["rows"] == 45, stat["rows"])
    check("没走补抓（靠页内重试就成功了）", stat["repaired"] == 0,
          stat["repaired"])
    check("没有告警", note == "", note)

    print("6b) 整页先失败、回头补抓救回来：位置要对")
    reset(once={20})
    it = fetch_json.norm_item(make_item(port, {"page_retry": 1}))
    stat = {}
    payload, pages, note = fetch_json.fetch_all(it, NOW, stat=stat)
    check("complete=True", stat["complete"] is True, stat)
    check("补回 1 页", stat["repaired"] == 1, stat["repaired"])
    check("45 行一行不少", stat["rows"] == 45, stat["rows"])
    check("没有告警", note == "", note)
    import json_report
    _, _, rows = json_report.parse(payload, it["table"])
    flat = [str(r[0]) for r in rows]
    check("补回来的页在原来的位置（顺序不乱）",
          flat == [f"F{i:03d}" for i in range(45)], flat[:5])

    print("7) 接口不报 totalCount：也不能装作没事")
    reset(always={20}, no_total=True)
    it = fetch_json.norm_item(make_item(port))
    stat = {}
    payload, pages, note = fetch_json.fetch_all(it, NOW, stat=stat)
    check("没有 totalCount 也判不完整", stat["complete"] is False, stat)
    check("note 里仍说清缺第 2 页", "第 2 页" in note, note)

    print("8) 关掉补抓：missing_retry=0 就只试一遍")
    reset(always={20})
    it = fetch_json.norm_item(make_item(port, {"missing_retry": 0,
                                               "page_retry": 1}))
    stat = {}
    fetch_json.fetch_all(it, NOW, stat=stat)
    hits_20 = [x for x in STATE["hits"] if x == 20]
    check("第 2 页只请求了 1 次（没有补抓）", len(hits_20) == 1, hits_20)
    check("仍然判不完整", stat["complete"] is False, stat)

    print("9) 批量：缺数的表进 incomplete 汇总，日志点名")
    reset(always={20})
    d4 = tempfile.mkdtemp(prefix="qlmiss_")
    try:
        cfg = {"fetch": {"enabled": True, "save_dir": d4, "fail_task": True,
                         "items": [make_item(port, {"on_incomplete": "warn"},
                                             save_dir=d4)]}}
        logs = []
        b = fetch_json.run_batch(cfg, log=logs.append, now=NOW)
        check("批量算成功（文件出了）", b["ok"] is True, b["errors"])
        check("incomplete 里点了名", b["incomplete"] == ["装机工单"],
              b["incomplete"])
        check("日志里有一句汇总",
              any("缺数生成" in x for x in logs), logs)
        check("warn_text 能拿去发提醒",
              "数据不完整" in fetch_json.warn_text(b), fetch_json.warn_text(b))
    finally:
        shutil.rmtree(d4, ignore_errors=True)

    print("10) 拒收 → 批量算失败：流水线停在这，不拿缺数的表往下走")
    reset(always={20})
    d5 = tempfile.mkdtemp(prefix="qlmiss_")
    try:
        cfg = {"fetch": {"enabled": True, "save_dir": d5, "fail_task": True,
                         "items": [make_item(port, {"on_incomplete": "abort"},
                                             save_dir=d5)]}}
        b = fetch_json.run_batch(cfg, log=lambda s: None, now=NOW)
        check("批量 ok=False（会拦下后面的生成/上传）", b["ok"] is False, b)
        check("paths 是空的（没有文件能交给下一步）", b["paths"] == [],
              b["paths"])
        check("失败原因里点名这张表和「数据不完整」",
              any("装机工单" in e and "数据不完整" in e
                  for e in b["errors"]), b["errors"])
        check("拒收不算「生成了但缺数」", b["incomplete"] == [],
              b["incomplete"])
        check("目录里仍然没有文件",
              not [x for x in os.listdir(d5) if x.endswith(".xlsx")],
              os.listdir(d5))
    finally:
        shutil.rmtree(d5, ignore_errors=True)

    srv.shutdown()
    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    sys.exit(main())
