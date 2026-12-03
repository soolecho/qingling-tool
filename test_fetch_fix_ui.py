# -*- coding: utf-8 -*-
"""⑨ 抓取：「修好请求头」按钮 + 网关参数记住。

真实场景（用户实测）：请求头被填成一行

    {"0f1e2d3c-…0554": "test-…"}      ← 左边是 app_key 的值

EOMS 网关回 {"ResultInfo":"api_not_exist"}，看着像「接口没数据」。
这里测：按钮在 → 点一下拆成四行 → 记住 method/v → 新加抓取项自动带上。

    python test_fetch_fix_ui.py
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


GUID = "00000000-0000-0000-0000-000000000000"
SECRET = "test-secret-not-real"

BODY = {
    "start": "0", "limit": "20", "reportId": "20140910021531970",
    "city_name,=": "青岛", "form_state,in": "运行中",
    "ywsl_time": "2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/",
}


def main():
    import task_store
    import app_settings
    from PyQt6.QtWidgets import QApplication
    import main as app_main

    tmp = tempfile.mkdtemp(prefix="qlfix_")
    old_settings = app_settings.SETTINGS_PATH
    try:
        task_store.TASKS_DIR = os.path.join(tmp, "tasks")
        task_store.BASE_DIR = tmp
        app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

        name = "修头演示"
        cfg = task_store.new_task_data(name)
        cfg["fetch"] = {
            "enabled": True, "save_dir": tmp, "fail_task": True,
            "items": [{"name": "全量运行表", "url": "http://127.0.0.1:1/gate",
                       "body": json.dumps(BODY, ensure_ascii=False, indent=2),
                       # 就是这么填错的：参数名列里放的是 app_key 的值
                       "headers": [{"key": GUID, "value": SECRET}]}],
        }
        task_store.write_task(task_store.task_path(name), cfg)

        app = QApplication.instance() or QApplication([])
        win = app_main.MainWindow()
        win.resize(1260, 900)
        win.show()
        app.processEvents()
        win.nav.setCurrentRow(8)
        for _ in range(3):
            app.processEvents()

        print("1) 按钮在，点一下就拆成四行")
        check("有「修好请求头」按钮",
              hasattr(win, "btn_fix_headers")
              and "修好" in win.btn_fix_headers.text(),
              getattr(win, "btn_fix_headers", None))
        win.btn_fix_headers.click()
        app.processEvents()
        rows = win._read_pairs(win.tbl_fh)
        got = {p["key"]: p["value"] for p in rows}
        check("表里变成四行", len(rows) == 4 and got.get("app_key") == GUID, rows)
        check("app_secret 是原来那个值", got.get("app_secret") == SECRET, got)
        check("method / v 先占位空着",
              "method" in got and "v" in got, list(got))

        print("2) 填好 method 后记住 → 新加抓取项自动带上")
        win.tbl_fh.item(2, 1).setText("eoms.report.platformkpi")
        win.tbl_fh.item(3, 1).setText("2")
        app.processEvents()
        win._remember_gate_headers()
        saved = {p["key"]: p["value"] for p in app_settings.gate_headers()}
        check("程序设置里记住了四行",
              saved.get("method") == "eoms.report.platformkpi"
              and saved.get("v") == "2", saved)

        win._on_fetch_add()
        app.processEvents()
        new_rows = win._read_pairs(win.tbl_fh)
        new_got = {p["key"]: p["value"] for p in new_rows}
        check("新抓取项自动带上网关参数",
              new_got.get("app_key") == GUID
              and new_got.get("method") == "eoms.report.platformkpi",
              new_got)

        print("3) 已经对了再点，不动它")
        before = [(p["key"], p["value"]) for p in win._read_pairs(win.tbl_fh)]
        win._on_fix_headers()
        app.processEvents()
        after = [(p["key"], p["value"]) for p in win._read_pairs(win.tbl_fh)]
        check("原样不变", before == after, (before, after))

        print("4) 落盘：改成四行后存进任务配置")
        win._on_fetch_detail_changed()
        disk = win._collect_config()
        heads = disk["fetch"]["items"][1]["headers"]
        check("第 2 个抓取项存的是四行",
              [h["key"] for h in heads][:4]
              == ["app_key", "app_secret", "method", "v"],
              [h["key"] for h in heads])

        win.close()
    finally:
        app_settings.SETTINGS_PATH = old_settings
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(HERE)
    sys.exit(main())
