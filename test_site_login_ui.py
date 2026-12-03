# -*- coding: utf-8 -*-
"""⑩ 站点登录 UI 测试：分组存在、账号密码回显、抓取项「站点会话」存取。

全部离线：会话文件指到临时目录，不发任何网络请求。
运行：python test_site_login_ui.py
"""
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import app_paths
import site_login
import task_store

PASS, FAIL = 0, 0


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


def main():
    tmp = tempfile.mkdtemp(prefix="qlsiteui_")
    old_base = app_paths.base_dir
    old_tasks = task_store.TASKS_DIR
    old_base_ts = task_store.BASE_DIR
    app_paths.base_dir = lambda: tmp
    task_store.BASE_DIR = tmp
    task_store.TASKS_DIR = os.path.join(tmp, "tasks")
    os.makedirs(task_store.TASKS_DIR, exist_ok=True)
    try:
        from PyQt6.QtWidgets import QApplication
        app = QApplication.instance() or QApplication([])

        import main as M
        cfg = task_store.read_task(None) if hasattr(task_store, "read_task") \
            else {}
        win = M.MainWindow()
        win.show()
        app.processEvents()

        # ---- 1. 分组存在
        check("站点登录分组存在", hasattr(win, "ed_site_base"))
        check("抓取项站点会话下拉存在", hasattr(win, "cmb_fetch_site"))
        check("默认未登录提示", win.lbl_site_status.text() == "未登录",
              win.lbl_site_status.text())

        # ---- 2. 抓取项默认「不使用」，落盘是空串
        win._fetch_sync_detail()
        it = win._fetch_items[win._fetch_sel]
        check("默认 site_session 为空", it.get("site_session") == "",
              repr(it.get("site_session")))

        # ---- 3. 模拟已登录站点 → 界面回显 + 下拉有候选
        site_login.upsert_site("http://report.example.com:8999", "liuruiju",
                               "pw123",
                               [{"name": "CASTGC", "value": "TGT-1",
                                 "domain": "report.example.com", "path": "/cas/"}])
        win._fill_site_login()
        # 真实流程里登录成功会刷新下拉（_on_site_login_ok），这里同款刷新
        win._refresh_site_choices()
        check("回显站点地址",
              "report.example.com:8999" in win.ed_site_base.text(),
              win.ed_site_base.text())
        check("回显账号", win.ed_site_user.text() == "liuruiju")
        check("回显密码", win.ed_site_pwd.text() == "pw123")
        check("状态是已登录提示", "上次登录" in win.lbl_site_status.text(),
              win.lbl_site_status.text())
        labels = [win.cmb_fetch_site.itemText(i)
                  for i in range(win.cmb_fetch_site.count())]
        check("下拉里有（不使用）", any("不使用" in t for t in labels), labels)
        check("下拉里有站点（不带未登录标记）",
              any(t.startswith("report.example.com:8999")
                  and "未登录" not in t for t in labels), labels)

        # ---- 4. 选中站点 → 抓取项存的是地址；换回不使用 → 存空串
        idx = win.cmb_fetch_site.findText("report.example.com:8999")
        check("能选中站点项", idx > 0, str(idx))
        win.cmb_fetch_site.setCurrentIndex(idx)
        win._fetch_sync_detail()
        it = win._fetch_items[win._fetch_sel]
        check("抓取项存下站点地址",
              it.get("site_session") == "report.example.com:8999",
              repr(it.get("site_session")))
        win.cmb_fetch_site.setCurrentIndex(0)
        win._fetch_sync_detail()
        it = win._fetch_items[win._fetch_sel]
        check("换回不使用存空串", it.get("site_session") == "",
              repr(it.get("site_session")))

        # ---- 5. 手敲一个没登录过的地址也能存（还没登录先配抓取项的场景）
        win.cmb_fetch_site.setEditText("report.example.com:8999")
        win._fetch_sync_detail()
        it = win._fetch_items[win._fetch_sel]
        check("手敲地址也落进配置",
              it.get("site_session") == "report.example.com:8999")

        # ---- 5b. 「登录失效」要弹登录框：识别 + 目标站点 + 对话框预填
        check("会话失效文本 → 要弹登录框",
              win._need_site_login(
                  "fetch_json.FetchError: 站点 report.example.com:8999 的登录会话已失效"
                  "（大票根过期）。请打开软件「站点登录」重新登录一次"))
        check("建会话失败文本 → 也要弹",
              win._need_site_login("应用会话没能建立：CAS换票 HTTP 200"))
        check("抓取侧的登录态文案 → 也要弹",
              win._need_site_login(
                  "→ 这是站点登录态失效，不是请求体或数据行路径的问题。"))
        check("普通业务失败 → 不弹登录框",
              not win._need_site_login("抓取失败：文件不存在 D:\\x.xlsx"))
        check("没配站点时也能识别", not win._need_site_login(""))

        b, u, p = win._site_login_target()
        check("弹窗登录能猜到站点和账号",
              "report.example.com:8999" in (b or "") and u == "liuruiju"
              and p == "pw123", (b, u, p))
        dlg = M.SiteLoginDialog(win, b, u, p, reason="测试")
        check("登录弹窗预填了站点/账号/密码",
              "report.example.com:8999" in dlg.ed_base.text()
              and dlg.ed_user.text() == "liuruiju"
              and dlg.ed_pwd.text() == "pw123")
        check("登录弹窗默认没有结果", dlg.entry() == {})
        dlg.close()

        # ---- 5c. 弹窗登录成功 → 自动续跑刚失败的那一步
        called = []
        win._retry_after_login = lambda: called.append(1)
        win._site_login_tries = 0
        old_dlg = M.SiteLoginDialog

        class FakeDlg:
            def __init__(self, *a, **kw):
                pass

            def exec(self):
                return M.QDialog.DialogCode.Accepted

            def entry(self):
                return {"base": "http://report.example.com:8999",
                        "username": "liuruiju", "login_time": "2026-12-03 08:00"}

        M.SiteLoginDialog = FakeDlg
        try:
            handled = win._maybe_site_login(
                "SiteLoginError: 站点 report.example.com:8999 的登录会话已失效（大票根过期）")
            app.processEvents()
            app.processEvents()
            check("登录失效 → 弹窗处理并自动续跑", handled and called == [1],
                  f"handled={handled} called={called}")
            check("续跑后连弹计数 +1", win._site_login_tries == 1,
                  str(win._site_login_tries))
            check("普通错误不弹登录框",
                  win._maybe_site_login("抓取失败：文件不存在") is False)
            check("第 2 次仍会弹（还没到上限）",
                  win._maybe_site_login("登录会话已失效") is True)
            win._site_login_tries = 2
            check("连弹 2 次后不再弹登录框",
                  win._maybe_site_login("登录会话已失效") is False)
        finally:
            M.SiteLoginDialog = old_dlg
            win._site_login_tries = 0
            win._retry_after_login = None

        # ---- 6. 未登录的站点在下拉里带（未登录）标记
        site_login.save_credentials("http://eoms.example.com:11081", "other", "x")
        win._refresh_site_choices()
        labels = [win.cmb_fetch_site.itemText(i)
                  for i in range(win.cmb_fetch_site.count())]
        check("未登录站点带标记",
              any(t.startswith("eoms.example.com:11081") and "未登录" in t
                  for t in labels), labels)

        # ---- 7. 切任务后站点分组还在（重建界面）
        td = task_store.new_task_data("另一个任务")
        other = task_store.task_path("另一个任务")
        task_store.write_task(other, td)
        win._open_task(other)
        app.processEvents()
        check("切任务后站点分组还在", hasattr(win, "ed_site_base")
              and win.lbl_site_status is not None)
        check("切任务后账号还回显", win.ed_site_user.text() == "liuruiju",
              win.ed_site_user.text())

        win._really_quit = True
        win.close()
    finally:
        app_paths.base_dir = old_base
        task_store.BASE_DIR = old_base_ts
        task_store.TASKS_DIR = old_tasks
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    print(f"通过 {PASS} / 失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
