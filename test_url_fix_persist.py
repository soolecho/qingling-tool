# -*- coding: utf-8 -*-
"""文件下载模式：程序自己猜出来的导出地址，要能存下来。

用户看到的日志：
    [1/10] 铁通盘点详情 提示：原来的地址回的不是文件，已自动改用导出接口
    downLoadGetTTBuissnessInfo.do（点一次保存就定下来了）

问题是「开始处理」跑的是 Worker 线程 + staticmethod，压根不碰界面，
所以这句承诺之前并没兑现 —— 配置没改，下次还得再猜一遍。这里验的是：

  1. 跑完流水线后，猜中的地址会写回 _fetch_items
  2. 会写进任务 json（重开还是导出地址）
  3. 界面上的「接口地址」跟着变
  4. 已经是这条地址就不重复改（幂等）
  5. batch 里名字对不上时不动别人
  6. 「全部抓一遍」的结果按名字对行（不是按顺序 —— run_batch 只返回
     启用中的项，顺序和全部项的下标不是一回事）

    python test_url_fix_persist.py
"""
import json
import os
import sys
import tempfile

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


OLD = "http://site.example.com:8999/hbtm-report/getTTBuissnessInfo.do"
NEW = "http://site.example.com:8999/hbtm-report/downLoadGetTTBuissnessInfo.do"


def main():
    import task_store
    from PyQt6.QtWidgets import QApplication
    import main as app_main
    import fetch_json

    tmp = tempfile.mkdtemp(prefix="qlfix_")
    real_batch = fetch_json.run_batch
    real_pipe = app_main.run_pipeline
    try:
        task_store.TASKS_DIR = os.path.join(tmp, "tasks")
        task_store.BASE_DIR = tmp
        name = "导出地址回写"
        cfg = task_store.new_task_data(name)
        cfg["fetch"] = {
            "enabled": True, "save_dir": tmp, "fail_task": True,
            "items": [
                {"name": "铁通盘点详情", "url": OLD, "resp_mode": "file",
                 "save_name": "铁通盘点详情.xlsx"},
                # 没勾启用：run_batch 不会返回它，但下标不能因此错位
                {"name": "网格盘点", "url": "http://x/getGridCheckInfo.do",
                 "enabled": False},
                {"name": "在库猫+盒", "url": "http://x/getTTInventoryInfo.do",
                 "resp_mode": "file"},
            ]}
        task_store.write_task(task_store.task_path(name), cfg)

        app = QApplication.instance() or QApplication([])
        win = app_main.MainWindow()
        win.resize(1260, 900)
        win.show()
        app.processEvents()
        win.nav.setCurrentRow(8)
        for _ in range(3):
            app.processEvents()

        print("1) 「开始处理」跑完，猜中的地址记下来")
        fake_items = [
            {"name": "铁通盘点详情", "ok": True, "path": os.path.join(tmp, "a.xlsx"),
             "rows": 0, "cols": 0, "total": None, "pages": 1, "error": "",
             "note": "", "diag": "", "incomplete": False, "file_mode": True,
             "bytes": 12345, "ext": ".xlsx", "url_fix": NEW},
            {"name": "在库猫+盒", "ok": True, "path": os.path.join(tmp, "b.xlsx"),
             "rows": 10, "cols": 3, "total": 10, "pages": 1, "error": "",
             "note": "", "diag": "", "incomplete": False, "file_mode": False,
             "bytes": 0, "ext": ".xlsx", "url_fix": ""},
        ]

        def fake_run_batch(cfg2, log=print, now=None):
            return {"ok": True, "skipped": False, "items": fake_items,
                    "paths": [i["path"] for i in fake_items], "errors": [],
                    "incomplete": [], "done": 2, "failed": 0,
                    "save_dir": tmp}

        fetch_json.run_batch = fake_run_batch
        app_main.run_pipeline = lambda c, log=print, progress=None: {
            "row_count": 10, "images": [],
            "output_xlsx": os.path.join(tmp, "out.xlsx")}

        win._run_with_retry(cfg, lambda s: None, lambda p: None, True)
        pend = list(getattr(win, "_pending_url_fix", []) or [])
        check("只记了真猜中的那一条", pend == [("铁通盘点详情", NEW)], pend)

        print("2) 主线程收尾：写回配置 + 界面 + 落盘")
        win._apply_pending_url_fix()
        check("_fetch_items 里的地址变了",
              win._fetch_items[0].get("url") == NEW, win._fetch_items[0].get("url"))
        check("别的项没被顺手动",
              win._fetch_items[2].get("url") == "http://x/getTTInventoryInfo.do",
              win._fetch_items[2].get("url"))
        disk = task_store.read_task(task_store.task_path(name))
        check("任务 json 里存成导出地址",
              (disk["fetch"]["items"][0] or {}).get("url") == NEW,
              (disk["fetch"]["items"][0] or {}).get("url"))
        check("没启用的那项原样不动",
              (disk["fetch"]["items"][1] or {}).get("url")
              == "http://x/getGridCheckInfo.do",
              (disk["fetch"]["items"][1] or {}).get("url"))
        check("界面「接口地址」跟着变", win.ed_fetch_url.text() == NEW,
              win.ed_fetch_url.text())
        check("待办清空了（不会重复跑）",
              not (getattr(win, "_pending_url_fix", None) or []))

        print("3) 已经是这条地址 → 不重复改、不重复落盘")
        before = open(task_store.task_path(name), "r", encoding="utf-8").read()
        win._pending_url_fix = [("铁通盘点详情", NEW)]
        win._apply_pending_url_fix()
        after = open(task_store.task_path(name), "r", encoding="utf-8").read()
        check("内容没变（幂等）", before == after)
        check("地址还是新的", win._fetch_items[0].get("url") == NEW)

        print("4) batch 里名字对不上 → 谁都不动")
        win._pending_url_fix = [("不存在的表", "http://x/whatever.do")]
        win._apply_pending_url_fix()
        check("A 项没被动", win._fetch_items[0].get("url") == NEW)
        check("C 项没被动",
              win._fetch_items[2].get("url") == "http://x/getTTInventoryInfo.do")

        print("5) 「全部抓一遍」按名字对行（顺序会错位）")
        win._fetch_last = {}
        win._on_fetch_all_ok({
            "ok": True, "done": 2, "failed": 0, "save_dir": tmp,
            "items": [fake_items[0], fake_items[1]]})
        check("A（第 1 行）拿到结果", str(win._fetch_last.get(0) or "").startswith("✔"),
              win._fetch_last)
        check("B（没启用，第 2 行）没被写", 1 not in win._fetch_last, win._fetch_last)
        check("C（第 3 行）拿到结果", str(win._fetch_last.get(2) or "").startswith("✔"),
              win._fetch_last)
        check("文件下载那条显示的是大小不是行数",
              "KB" in str(win._fetch_last.get(0) or ""), win._fetch_last.get(0))

        win.close()
    finally:
        fetch_json.run_batch = real_batch
        app_main.run_pipeline = real_pipe
        import shutil
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    if FAIL:
        print(f"✘ {FAIL} 项失败 / {PASS} 项通过")
        sys.exit(1)
    print(f"✔ 全部 {PASS} 项通过")


if __name__ == "__main__":
    main()
