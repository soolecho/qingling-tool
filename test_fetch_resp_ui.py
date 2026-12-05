# -*- coding: utf-8 -*-
"""⑨ 抓取「响应处理 = 文件下载」的界面开关 + 落盘。

用户的要求：「增加一个开关测试一下，通过下载去处理表，下载完之后自动
改成我们要对应的文件名」。所以这里验的是：

  1. 选中项上有这个下拉，默认是「接口数据」
  2. 切成「文件下载」→ 写进任务文件，重开界面原样回来
  3. 切过去时日志会说清「翻页/表头路径不再使用、文件名会改成什么」
  4. 默认（老任务没这个键）仍然是「接口数据」，行为不变

    python test_fetch_resp_ui.py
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


def main():
    import task_store
    from PyQt6.QtWidgets import QApplication
    import main as app_main

    tmp = tempfile.mkdtemp(prefix="qlresp_")
    try:
        task_store.TASKS_DIR = os.path.join(tmp, "tasks")
        task_store.BASE_DIR = tmp
        name = "下载开关演示"
        cfg = task_store.new_task_data(name)
        cfg["fetch"] = {"enabled": True, "save_dir": tmp, "fail_task": True,
                        "items": [{"name": "铁通盘点详情",
                                   "url": "http://127.0.0.1:1/export",
                                   "body": json.dumps({"page": 1, "limit": 20000}),
                                   "save_name": "铁通盘点详情.xlsx"}]}
        task_store.write_task(task_store.task_path(name), cfg)

        app = QApplication.instance() or QApplication([])
        win = app_main.MainWindow()
        win.resize(1260, 900)
        win.show()
        app.processEvents()
        win.nav.setCurrentRow(8)
        for _ in range(3):
            app.processEvents()

        print("1) 老任务（没这个键）默认就是「接口数据」")
        check("下拉存在", hasattr(win, "cmb_fetch_resp"))
        check("默认 json", win.cmb_fetch_resp.currentData() == "json",
              win.cmb_fetch_resp.currentData())
        win._fetch_sync_detail()
        check("配置里写成 json",
              win._fetch_items[0].get("resp_mode") == "json",
              win._fetch_items[0].get("resp_mode"))

        print("2) 切成「文件下载」→ 内存 + 落盘")
        win.cmb_fetch_resp.setCurrentIndex(1)
        app.processEvents()
        check("内存里是 file", win._fetch_items[0].get("resp_mode") == "file",
              win._fetch_items[0].get("resp_mode"))
        win._collect_config()
        task_store.write_task(task_store.task_path(name), win._collect_config())
        disk = task_store.read_task(task_store.task_path(name))
        check("磁盘上 resp_mode=file",
              (disk["fetch"]["items"][0] or {}).get("resp_mode") == "file",
              disk["fetch"]["items"][0].get("resp_mode"))

        print("3) 切过去时日志说清「文件名会改成什么」")
        logs = "\n".join(getattr(win, "_run_lines", []) or [])
        if not logs and hasattr(win, "log_view"):
            logs = win.log_view.toPlainText()
        check("提到「文件下载」", "文件下载" in logs, logs[-200:])
        check("提到存盘会改名成「铁通盘点详情.xlsx」",
              "铁通盘点详情.xlsx" in logs, logs[-300:])

        print("4) 重开界面原样回显")
        win.close()
        win2 = app_main.MainWindow()
        win2.resize(1260, 900)
        win2.show()
        app.processEvents()
        win2.nav.setCurrentRow(8)
        for _ in range(3):
            app.processEvents()
        check("重开后还是「文件下载」",
              win2.cmb_fetch_resp.currentData() == "file",
              win2.cmb_fetch_resp.currentData())

        print("5) 再切回「接口数据」也能存回去")
        win2.cmb_fetch_resp.setCurrentIndex(0)
        app.processEvents()
        win2._collect_config()
        task_store.write_task(task_store.task_path(name), win2._collect_config())
        disk = task_store.read_task(task_store.task_path(name))
        check("磁盘上又变回 json",
              (disk["fetch"]["items"][0] or {}).get("resp_mode") == "json",
              disk["fetch"]["items"][0].get("resp_mode"))
        win2.close()
    finally:
        import shutil
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    if FAIL:
        print(f"✘ {FAIL} 项失败 / {PASS} 项通过")
        sys.exit(1)
    print(f"✔ 全部 {PASS} 项通过")


if __name__ == "__main__":
    main()
