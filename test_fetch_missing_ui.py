# -*- coding: utf-8 -*-
"""⑨ 抓取：缺页处理（拒收 / 提醒 / 只记日志）的界面 + 落盘。

用户 2026-11-01 的问题：某页连续失败会被跳过，最后表照样生成、数据却是缺的。
界面上必须能选「补完还缺页怎么办」，而且跟其它设置一样：改了要存进
tasks/*.task.json，重开原样回来；老配置打开也不能自己变。

    python test_fetch_missing_ui.py
"""
import json
import os
import shutil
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


BODY = {"start": "0", "limit": "20", "reportId": "20140910021531970"}


def open_nav8(app_main, app):
    win = app_main.MainWindow()
    win.resize(1260, 900)
    win.show()
    app.processEvents()
    win.nav.setCurrentRow(8)
    for _ in range(3):
        app.processEvents()
    return win


def main():
    import task_store
    from PyQt6.QtWidgets import QApplication
    import main as app_main

    tmp = tempfile.mkdtemp(prefix="qlmissui_")
    try:
        task_store.TASKS_DIR = os.path.join(tmp, "tasks")
        task_store.BASE_DIR = tmp
        name = "缺页演示"
        cfg = task_store.new_task_data(name)
        cfg["fetch"] = {"enabled": True, "save_dir": tmp, "fail_task": True,
                        "items": [{"name": "延伸服务",
                                   "url": "http://127.0.0.1:1/gate",
                                   "body": json.dumps(BODY, ensure_ascii=False,
                                                      indent=2),
                                   "headers": [{"key": "Content-Type",
                                                "value": "application/json"}]}]}
        task_store.write_task(task_store.task_path(name), cfg)

        app = QApplication.instance() or QApplication([])
        win = open_nav8(app_main, app)

        print("1) 默认值：既不出错表，也不会一次失败就丢数据")
        check("每页最多试 3 次", win.sp_fetch_ptry.value() == 3,
              win.sp_fetch_ptry.value())
        check("翻完再补抓 2 轮", win.sp_fetch_prepair.value() == 2,
              win.sp_fetch_prepair.value())
        check("缺页默认拒收", win.cmb_fetch_missing.currentData() == "abort",
              win.cmb_fetch_missing.currentData())
        check("小字标着「缺页拒收」", "拒收" in win.lbl_fetch_page.text(),
              win.lbl_fetch_page.text())

        print("2) 改成 5 次 / 不补抓 / 只提醒 → 内存与磁盘都要对")
        win.sp_fetch_ptry.setValue(5)
        app.processEvents()
        win.sp_fetch_prepair.setValue(0)
        app.processEvents()
        win.cmb_fetch_missing.setCurrentIndex(1)      # 照常生成，但提醒
        app.processEvents()
        check("小字跟着变成「只提醒」", "只提醒" in win.lbl_fetch_page.text(),
              win.lbl_fetch_page.text())
        got = win._fetch_items[0]["paging"]
        check("内存里 5/0/warn",
              got["page_retry"] == 5 and got["missing_retry"] == 0
              and got["on_incomplete"] == "warn", got)

        task_store.write_task(task_store.task_path(name), win._collect_config())
        dp = (task_store.read_task(task_store.task_path(name))
              ["fetch"]["items"][0].get("paging") or {})
        check("磁盘上 page_retry=5", dp.get("page_retry") == 5, dp)
        check("磁盘上 missing_retry=0", dp.get("missing_retry") == 0, dp)
        check("磁盘上 on_incomplete=warn", dp.get("on_incomplete") == "warn", dp)

        print("3) 重开界面 → 原样回显（不许自己变回默认）")
        win.close()
        win2 = open_nav8(app_main, app)
        check("重开后还是 5 次", win2.sp_fetch_ptry.value() == 5,
              win2.sp_fetch_ptry.value())
        check("重开后还是「不补」", win2.sp_fetch_prepair.value() == 0,
              win2.sp_fetch_prepair.value())
        check("重开后还是「只提醒」",
              win2.cmb_fetch_missing.currentData() == "warn",
              win2.cmb_fetch_missing.currentData())

        print("4) 再存一次也不该漂移（老坑：每次保存被默认值盖掉）")
        win2._collect_config()
        task_store.write_task(task_store.task_path(name),
                              win2._collect_config())
        dp2 = (task_store.read_task(task_store.task_path(name))
               ["fetch"]["items"][0].get("paging") or {})
        check("二次保存后仍然是 5/0/warn",
              dp2.get("page_retry") == 5 and dp2.get("missing_retry") == 0
              and dp2.get("on_incomplete") == "warn", dp2)

        print("5) 老任务文件（没有这三个键）→ 显示默认，存一次就补齐")
        name2 = "老配置"
        old = task_store.new_task_data(name2)
        old["fetch"] = {"enabled": True, "save_dir": tmp, "fail_task": True,
                        "items": [{"name": "老项", "url": "",
                                   "body": json.dumps(BODY),
                                   "paging": {"enabled": "auto", "size": 0,
                                              "max_pages": 200}}]}
        task_store.write_task(task_store.task_path(name2), old)
        win2.close()
        win3 = open_nav8(app_main, app)       # 默认会读最后打开的任务
        win3._fetch_items = [old["fetch"]["items"][0]]
        win3._fill_fetch_detail(0)
        app.processEvents()
        check("老配置显示默认 3 次", win3.sp_fetch_ptry.value() == 3,
              win3.sp_fetch_ptry.value())
        check("老配置显示默认 2 轮", win3.sp_fetch_prepair.value() == 2,
              win3.sp_fetch_prepair.value())
        check("老配置显示默认拒收",
              win3.cmb_fetch_missing.currentData() == "abort",
              win3.cmb_fetch_missing.currentData())
        win3._fetch_sync_detail()
        p3 = win3._fetch_items[0]["paging"]
        check("补齐三个键（不会留空）",
              p3.get("page_retry") == 3 and p3.get("missing_retry") == 2
              and p3.get("on_incomplete") == "abort", p3)

        win3.close()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n结果：通过 {PASS} 项，失败 {FAIL} 项")
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
