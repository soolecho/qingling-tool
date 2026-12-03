# -*- coding: utf-8 -*-
"""⑨ 抓取：一个任务多个表（本项目要四个源表）—— 全链路测试。

在本地起一个假的 EOMS 接口（POST JSON），跑真实的多表下载，
再验证界面上的增删改序、配置落盘、失败判定。

跑法：python test_fetch_multi.py
"""
import json
import os
import shutil
import sys
import tempfile
import threading
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

PASS = FAIL = 0


def check(name, ok, extra=""):
    global PASS, FAIL
    if ok:
        PASS += 1
        print(f"  ✔ {name}")
    else:
        FAIL += 1
        print(f"  ✘ {name}   {extra}")


# ------------------------------------------------------------------ 假接口

SAMPLE = os.path.join(HERE, "_samples", "eoms_platformkpi.json")
with open(SAMPLE, "r", encoding="utf-8") as f:
    BASE = json.load(f)

ROWS_BY_REPORT = {
    "1": 2,      # 装机工单
    "2": 1,      # 超5天
    "3": 2,      # 待归档
    "4": 1,      # 外勤
}
HITS = []


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(n).decode("utf-8") if n else "{}"
        try:
            body = json.loads(raw)
        except Exception:
            body = {}
        HITS.append({"path": self.path, "body": body,
                     "auth": self.headers.get("X-Test-Auth")})
        if self.path.startswith("/bad"):
            self.send_response(500)
            self.end_headers()
            self.wfile.write(b"boom")
            return
        if self.headers.get("X-Test-Auth") != "ok":
            self.send_response(403)
            self.end_headers()
            self.wfile.write(b"no auth")
            return
        rid = str(body.get("reportid") or "")
        nrows = ROWS_BY_REPORT.get(rid, 2)
        out = json.loads(json.dumps(BASE))
        out["data"]["root"] = BASE["data"]["root"][:nrows]
        # 每个表第一行的工单号带上 reportid，便于验证「没串表」
        for i, r in enumerate(out["data"]["root"]):
            r["FLOW_NO"] = f"R{rid}-{i + 1}"
        data = json.dumps(out, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)


def serve():
    srv = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    th = threading.Thread(target=srv.serve_forever, daemon=True)
    th.start()
    return srv, srv.server_address[1]


def main():
    import fetch_json
    import openpyxl

    print("1) 多表下载：一个任务 4 个表")
    srv, port = serve()
    tmp = tempfile.mkdtemp(prefix="qlfetch_")
    try:
        base = f"http://127.0.0.1:{port}"
        items = []
        for i, (name, rid) in enumerate(
                (("装机工单", "1"), ("超5天", "2"), ("待归档", "3"),
                 ("外勤", "4")), 1):
            items.append({
                "name": name,
                "url": base + "/ServiceOpenFrame/gate",
                "params": [
                    {"key": "app_key", "value": "APPKEY"},
                    {"key": "method", "value": "eoms.report.platformkpi"},
                    {"key": "v", "value": "2"},
                    {"key": "reportid", "value": rid},
                    {"key": "beginTime", "value": "{{本月首日}} 00:00:00"},
                ],
                "headers": [{"key": "X-Test-Auth", "value": "ok"},
                            {"key": "Content-Type", "value": "application/json"}],
            })
        cfg = {"fetch": {"enabled": True, "save_dir": tmp, "items": items}}
        logs = []
        b = fetch_json.run_batch(cfg, log=logs.append)
        check("整批成功", b["ok"] is True, b.get("errors"))
        check("4 个表都下下来了", b["done"] == 4, b["done"])
        check("产出 4 个文件", len(b["paths"]) == 4, b["paths"])
        names = sorted(os.path.basename(p) for p in b["paths"])
        check("文件名各不相同", len(set(names)) == 4, names)
        check("文件名用了抓取项名字",
              names == sorted(["装机工单.xlsx", "超5天.xlsx",
                               "待归档.xlsx", "外勤.xlsx"]), names)
        check("接口被调了 4 次", len(HITS) == 4, len(HITS))
        check("请求头原样带上",
              all(h["auth"] == "ok" for h in HITS), HITS[:1])
        b1 = [h["body"] for h in HITS if str(h["body"].get("reportid")) == "1"][0]
        check("参数按配置发出去", b1.get("method") == "eoms.report.platformkpi", b1)
        check("时间占位符在发送前替换成真值",
              str(b1.get("beginTime", "")).startswith(
                  datetime.now().strftime("%Y-%m-01")), b1.get("beginTime"))

        print("   每个文件的内容对不对")
        for p, want in zip(b["paths"], ("1", "2", "3", "4")):
            wb = openpyxl.load_workbook(p)
            ws = wb.active
            head = [ws.cell(1, c).value for c in range(1, 4)]
            first = ws.cell(2, 1).value
            check(f"{os.path.basename(p)} 有中文表头",
                  head[0] not in (None, "") and ws.max_column >= 80,
                  f"{head} cols={ws.max_column}")
            check(f"{os.path.basename(p)} 是表 {want} 的数据",
                  str(first).startswith(f"R{want}-"), first)
            wb.close()

        print("2) 失败判定：一个表挂了，整批算失败")
        HITS.clear()
        bad = json.loads(json.dumps(cfg))
        bad["fetch"]["items"][2]["url"] = base + "/bad"
        b2 = fetch_json.run_batch(bad, log=lambda s: None)
        check("整批标失败", b2["ok"] is False)
        check("成功 3 个 / 失败 1 个",
              (b2["done"], b2["failed"]) == (3, 1), (b2["done"], b2["failed"]))
        txt = fetch_json.fail_text(b2)
        check("失败摘要指出是哪张表", "待归档" in txt, txt)
        check("失败摘要带状态码", "500" in txt, txt)

        print("3) 鉴权/地址不对也要说清楚")
        b3 = fetch_json.run_batch(
            {"fetch": {"enabled": True, "save_dir": tmp,
                       "items": [{"name": "鉴权错", "url": base + "/gate",
                                  "params": [{"key": "reportid", "value": "1"}],
                                  "headers": [{"key": "X-Test-Auth",
                                               "value": "wrong"}]}]}},
            log=lambda s: None)
        check("403 判失败", b3["ok"] is False, b3)
        check("提示里带 403", "403" in fetch_json.fail_text(b3),
              fetch_json.fail_text(b3))

        print("4) 关掉抓取 = 一条都不跑")
        off = {"fetch": {"enabled": False, "items": items, "save_dir": tmp}}
        n_before = len(HITS)
        b4 = fetch_json.run_batch(off, log=lambda s: None)
        check("skipped=True", b4["skipped"] is True and b4["ok"] is True, b4)
        check("没有发请求", len(HITS) == n_before, (n_before, len(HITS)))

        print("5) 重名 / 空行 / 顺序")
        dup = {"fetch": {"enabled": True, "save_dir": tmp, "items": [
            {"name": "同名", "url": base + "/gate"},
            {"name": "同名", "url": base + "/gate"},
            {"name": "空行", "url": ""},
        ]}}
        check("重名能查出来",
              fetch_json.dup_names(dup) == ["同名.xlsx"],
              fetch_json.dup_names(dup))
        check("没填地址的空行不算一项",
              len(fetch_json.active_items(dup)) == 2,
              fetch_json.active_items(dup))
        names = fetch_json.saved_names(dup, datetime(2026, 10, 31, 9, 0))
        check("输出文件名默认 = 名字.xlsx", names[:1] == ["同名.xlsx"], names)

        print("6) 文件名占位符 + 非法字符")
        it = fetch_json.norm_item({"name": "x", "save_name": "装机{today}"})
        check("{today} 换成日期",
              fetch_json.out_name(it, datetime(2026, 10, 31)) ==
              "装机2026-10-31.xlsx",
              fetch_json.out_name(it, datetime(2026, 10, 31)))
        it3 = fetch_json.norm_item({"name": "x", "save_name": "月报{{本月}}"})
        check("双花括号也能用",
              fetch_json.out_name(it3, datetime(2026, 10, 31)) == "月报2026-10.xlsx",
              fetch_json.out_name(it3, datetime(2026, 10, 31)))
        it2 = fetch_json.norm_item({"name": "y", "save_name": "a/b:c*.xlsx"})
        check("非法字符被替换",
              "/" not in fetch_json.out_name(it2)
              and ":" not in fetch_json.out_name(it2),
              fetch_json.out_name(it2))

        print("7) 配置落盘：4 个表原样存进任务文件")
        import task_store
        task_store.TASKS_DIR = os.path.join(tmp, "tasks")
        task_store.BASE_DIR = tmp
        path, cfg2 = task_store.create_task("四源表")
        cfg2["fetch"] = fetch_json.norm_cfg(cfg)
        task_store.write_task(path, cfg2)
        back = task_store.read_task(path)
        check("落盘后 items 还是 4 个",
              len(back["fetch"]["items"]) == 4, len(back["fetch"]["items"]))
        check("enabled 和 save_dir 都在",
              back["fetch"]["enabled"] is True
              and back["fetch"]["save_dir"] == tmp,
              back["fetch"]["save_dir"])
        check("请求头/参数没丢",
              len(back["fetch"]["items"][0]["headers"]) == 2
              and len(back["fetch"]["items"][0]["params"]) == 5,
              back["fetch"]["items"][0])
        check("解析设置补齐了默认值",
              back["fetch"]["items"][0]["table"]["rows_path"] == "data.root",
              back["fetch"]["items"][0]["table"])

        print("8) 界面：⑨ 抓取页能配多个表")
        from PyQt6.QtWidgets import QApplication
        import main as app_main
        app = QApplication.instance() or QApplication([])
        task_store.TASKS_DIR = os.path.join(tmp, "tasks2")
        task_store.write_task(task_store.task_path("四源表"), back)
        win = app_main.MainWindow()
        win.resize(1200, 860)
        win.show()
        app.processEvents()
        check("导航 10 项（多了⑨ 抓取、⑩ 站点登录）", win.nav.count() == 10,
              win.nav.count())
        check("⑨ 在最后一项",
              win.nav.item(8).text().endswith("抓取"),
              win.nav.item(8).text())
        win.nav.setCurrentRow(8)
        app.processEvents()
        check("切到抓取页不空白", win.stack.currentIndex() == 8)
        check("列表里 4 个表",
              win.tbl_fetch.rowCount() == 4, win.tbl_fetch.rowCount())
        check("第 1 行输出文件名", win.tbl_fetch.item(0, 2).text() == "装机工单.xlsx",
              win.tbl_fetch.item(0, 2).text())
        check("总开关已回显", win.ck_fetch_on.isChecked() is True)
        check("下载目录已回显", win.ed_fetch_dir.text() == tmp,
              win.ed_fetch_dir.text())

        print("   选中不同行 → 明细跟着换")
        win.tbl_fetch.selectRow(1)
        app.processEvents()
        check("第 2 项名字回显", win.ed_fetch_name.text() == "超5天",
              win.ed_fetch_name.text())
        body1 = win.txt_fetch_body.toPlainText()
        check("老配置的参数自动铺成 JSON",
              '"reportid": "2"' in body1.replace("'", '"'), body1[:200])
        check("请求体里带着占位符原文",
              "{{本月首日}}" in body1, body1[:200])
        check("请求头表格回显 2 行", win.tbl_fh.rowCount() == 2,
              win.tbl_fh.rowCount())

        print("   加一个表 / 复制 / 上移 / 删除")
        win._on_fetch_add()
        app.processEvents()
        check("加完 5 行", win.tbl_fetch.rowCount() == 5,
              win.tbl_fetch.rowCount())
        check("新行默认没地址", win.ed_fetch_url.text() == "", win.ed_fetch_url.text())
        win._on_fetch_del()
        app.processEvents()
        check("删完 4 行", win.tbl_fetch.rowCount() == 4, win.tbl_fetch.rowCount())
        win.tbl_fetch.selectRow(0)
        app.processEvents()
        win._on_fetch_dup()
        app.processEvents()
        check("复制成 5 行", win.tbl_fetch.rowCount() == 5,
              win.tbl_fetch.rowCount())
        check("副本名字带 -副本",
              win.tbl_fetch.item(1, 1).text() == "装机工单-副本",
              win.tbl_fetch.item(1, 1).text())
        check("副本不会跟原件写同一个文件",
              win.tbl_fetch.item(1, 2).text() == "装机工单-副本.xlsx",
              win.tbl_fetch.item(1, 2).text())
        win._on_fetch_move(1)
        app.processEvents()
        check("下移后副本在第 3 行",
              win.tbl_fetch.item(2, 1).text() == "装机工单-副本",
              [win.tbl_fetch.item(r, 1).text()
               for r in range(win.tbl_fetch.rowCount())])
        win.tbl_fetch.selectRow(2)
        app.processEvents()
        win._on_fetch_del()
        app.processEvents()
        check("删回 4 行", win.tbl_fetch.rowCount() == 4, win.tbl_fetch.rowCount())

        print("   界面 → 配置 → 落盘")
        got = win._fetch_config()
        check("_fetch_config 拿到 4 项", len(got["items"]) == 4, len(got["items"]))
        check("界面改的值能收进配置",
              got["items"][2]["name"] == "待归档", got["items"][2]["name"])

        print("   请求体就是那段 JSON：改了立刻生效")
        win.tbl_fetch.selectRow(2)
        app.processEvents()
        win.txt_fetch_body.setPlainText(
            '{"reportid":"3","pageSize":5000,"beginTime":"{{本月首日}} 00:00:00"}')
        app.processEvents()
        got3 = win._fetch_config()["items"][2]
        check("body 落进配置", '"reportid":"3"' in got3["body"].replace(" ", ""),
              got3["body"])
        pre = fetch_json.preview(got3)
        check("预览里 body 用的是新内容", '"pageSize": 5000' in pre, pre[-200:])
        check("预览里占位符已换成日期",
              '"beginTime": "2026-11-01 00:00:00"' in pre
              or '"beginTime": "' + datetime.now().strftime("%Y-%m-01") in pre,
              pre[-200:])

        print("   格式化 / 校验")
        win.txt_fetch_body.setPlainText('{"a":1,"b":[2,3]}')
        win._on_fetch_format_json()
        app.processEvents()
        check("格式化后有多行缩进",
              "\n  " in win.txt_fetch_body.toPlainText(),
              win.txt_fetch_body.toPlainText())
        win._on_fetch_check_json()
        win.txt_fetch_body.setPlainText('{"a":1,}')
        win._on_fetch_check_json()
        app.processEvents()
        check("坏 JSON 不会被格式化动坏",
              '{"a":1,}' in win.txt_fetch_body.toPlainText(),
              win.txt_fetch_body.toPlainText())
        win.txt_fetch_body.setPlainText(
            '{"reportid":"3","beginTime":"{{本月首日}} 00:00:00"}')
        app.processEvents()

        cfg5 = win._collect_config()
        check("_collect_config 里也有 fetch", "fetch" in cfg5)
        back2 = task_store.read_task(win.task_path)
        check("保存后磁盘上还是 4 个表",
              len(back2["fetch"]["items"]) == 4, len(back2["fetch"]["items"]))

        print("9) 抓取失败 → 整个任务失败（不会拿旧文件凑一份错的）")
        bad_cfg = json.loads(json.dumps(cfg5))
        bad_cfg["fetch"]["fail_task"] = True
        bad_cfg["fetch"]["items"] = [{"name": "挂掉的表", "url": base + "/bad",
                                       "headers": [{"key": "X-Test-Auth",
                                                    "value": "ok"}],
                                       "save_dir": tmp}]
        err = ""
        try:
            win._run_with_fetch(bad_cfg, lambda s: None, lambda p: None, True)
        except Exception as e:
            err = str(e)
        check("抛出 PipelineError", "抓取失败" in err, err[:120])
        check("错误里点名是哪张表", "挂掉的表" in err, err[:120])

        print("10) 不勾「失败算任务失败」→ 继续往下跑")
        bad_cfg["fetch"]["fail_task"] = False
        bad_cfg["template"] = {"path": "", "sheets": []}
        err2 = ""
        try:
            win._run_with_fetch(bad_cfg, lambda s: None, lambda p: None, True)
        except Exception as e:
            err2 = str(e)
        check("不再因为抓取失败停下", "抓取失败" not in err2, err2[:120])
        check("而是败在后面的模板检查", "模板" in err2, err2[:120])

        win.close()
    finally:
        srv.shutdown()
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n结果：{PASS} 项通过，{FAIL} 项失败")
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
