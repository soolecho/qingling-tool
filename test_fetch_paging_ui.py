# -*- coding: utf-8 -*-
"""⑨ 抓取：分页设置的界面 + 落盘（用户要求「所有功能都要能存进配置文件」）。

模板里有 "start":"0","limit":"20" 时，界面要能一眼看出「这一项会翻页、
每页 20 条」，改完之后必须写进 tasks/*.task.json，重开原样回来。

    python test_fetch_paging_ui.py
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


BODY = {
    "start": "0",
    "limit": "20",
    "reportId": "20140910021531970",
    "city_name,=": "青岛",
    "form_state,in": "运行中",
    "ywsl_time": "2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/",
}


def main():
    import task_store
    from PyQt6.QtWidgets import QApplication
    import main as app_main
    import fetch_json as fj

    tmp = tempfile.mkdtemp(prefix="qlpage_")
    try:
        task_store.TASKS_DIR = os.path.join(tmp, "tasks")
        task_store.BASE_DIR = tmp
        name = "分页演示"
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
        win = app_main.MainWindow()
        win.resize(1260, 900)
        win.show()
        app.processEvents()
        win.nav.setCurrentRow(8)
        for _ in range(3):
            app.processEvents()

        print("1) 打开就自动认出要翻页")
        check("分页下拉默认是「自动」",
              win.cmb_fetch_page.currentData() == "auto",
              win.cmb_fetch_page.currentData())
        check("每页条数默认「按模板」", win.sp_fetch_psize.value() == 0,
              win.sp_fetch_psize.value())
        hint = win.lbl_fetch_page.text()
        check("小字说明会翻页、每页 20", "会翻页" in hint and "20" in hint, hint)

        print("2) 改成每页 50、最多 3 页 → 写进配置")
        win.sp_fetch_psize.setValue(50)
        app.processEvents()
        win.sp_fetch_pmax.setValue(3)
        app.processEvents()
        win.cmb_fetch_page.setCurrentIndex(1)      # 翻页
        app.processEvents()
        hint2 = win.lbl_fetch_page.text()
        check("小字跟着变成 50", "50" in hint2, hint2)
        win._fetch_sync_detail()
        got = win._fetch_items[0]["paging"]
        check("内存里是 on/50/3",
              got["enabled"] == "on" and got["size"] == 50
              and got["max_pages"] == 3, got)

        win._collect_config()
        task_store.write_task(task_store.task_path(name), win._collect_config())
        disk = task_store.read_task(task_store.task_path(name))
        dp = disk["fetch"]["items"][0].get("paging") or {}
        check("磁盘上 paging.enabled=on", dp.get("enabled") == "on", dp)
        check("磁盘上 size=50", dp.get("size") == 50, dp)
        check("磁盘上 max_pages=3", dp.get("max_pages") == 3, dp)
        check("参数名也存了",
              dp.get("start_key") == "start" and dp.get("limit_key") == "limit",
              dp)

        print("3) 重开界面 → 原样回显")
        win.close()
        win2 = app_main.MainWindow()
        win2.resize(1260, 900)
        win2.show()
        app.processEvents()
        win2.nav.setCurrentRow(8)
        for _ in range(3):
            app.processEvents()
        check("重开后方式还是「翻页」",
              win2.cmb_fetch_page.currentData() == "on",
              win2.cmb_fetch_page.currentData())
        check("重开后每页 50", win2.sp_fetch_psize.value() == 50,
              win2.sp_fetch_psize.value())
        check("重开后最多 3 页", win2.sp_fetch_pmax.value() == 3,
              win2.sp_fetch_pmax.value())

        print("4) 选「不翻」→ 小字说清原因")
        win2.cmb_fetch_page.setCurrentIndex(2)
        app.processEvents()
        check("不翻页时有说明", "不翻页" in win2.lbl_fetch_page.text(),
              win2.lbl_fetch_page.text())
        win2._fetch_sync_detail()
        check("配置里是 off", win2._fetch_items[0]["paging"]["enabled"] == "off",
              win2._fetch_items[0]["paging"])

        print("5) 预览请求里带上分页计划")
        txt = fj.preview(fj.norm_item({
            "url": "http://x/gate",
            "body": json.dumps({"start": "0", "limit": "20"}),
            "paging": {"enabled": "off"}}))
        check("预览里有「分页:」一行", "分页:" in txt, txt.splitlines()[:4])

        win2.close()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n结果：通过 {PASS} 项，失败 {FAIL} 项")
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
