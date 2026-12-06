# -*- coding: utf-8 -*-
"""登录态过期 → 自动弹登录框（点「开始处理」/「试抓一次」/「全部抓一遍」）。

用户报的现象：「它只是在日志里提示你大票已经过期，需要在登录那里登录」——
也就是**该弹的框没弹**。根因有两个：

  1. 界面判「是不是会话过期」只认几句老原文（「登录会话已失效」…），
     抓取那边后加的文案（「站点会话没有生效」「导出接口回的是网页…」）
     一个字都不沾 → 判不出来，只往日志里写红字。
  2. 「试抓一次」「全部抓一遍」两条失败路径压根没调 _maybe_site_login。

这里两边都验：判据本身 + 三条路径真的会弹（用假对话框，不联网）。

    python test_site_login_expired.py
"""
import os
import shutil
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

PASS, FAIL = 0, 0


def check(name, ok, extra=""):
    global PASS, FAIL
    if ok:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name}   {extra}")


# 各条路径真实会吐出来的失败原文（原文照抄代码里的 f-string）
DEAD = {
    "site_login 大票根过期":
        "站点 report.example.com:8999 的登录已失效（大票根过期），没法给"
        "「/hbtm-report/」建会话。请打开软件「站点登录」重新登录一次"
        "（账号 kf001）。过程：调用页 HTTP 200",
    "site_login 应用会话没建成":
        "站点 report.example.com:8999 的「/hbtm-report/」应用会话没能建立"
        "（只登门户不够，报表是另一个应用）。过程：调用页 HTTP 200。"
        "请打开软件「站点登录」重新登录，并确认抓取项的「站点会话」"
        "填的是 report.example.com:8999",
    "fetch_json 没登录过":
        "站点会话没有生效：http://report.example.com:8999/hbtm-report/"
        "getTTRetentionInfo 没有已登录的同站点会话。请打开软件「站点登录」"
        "登录 http://report.example.com:8999 后，再保存任务重试",
    "fetch_json 导出回了登录页":
        "导出接口回的是网页，不是文件 —— 十有八九是登录会话过期了"
        "（服务端把你 302 回登录页）。\n"
        "→ 去「⑩ 站点登录」重新登录一次，再点「试抓一次」",
    "fetch_json 网页当 JSON":
        "· 状态码是 200，但回来的是一张网页而不是 JSON —— 网关把请求"
        "转去了登录页/错误页（登录态没带上），或者地址指向的不是接口",
    "fetch_json 接口明说":
        "这个地址回的是 JSON 数据，不是文件（接口说：登录失效）。",
    "整批失败摘要":
        "抓取失败 1 个表：\n· [7/9] 滞库30天 失败：站点 report.example.com:8999 "
        "的登录会话已失效（大票根过期）。",
    "英文":
        "HTTP 200 but returned login page: session expired, please login again",
}

# 这些**不能**弹登录框，否则用户会被莫名其妙的对话框拦住
ALIVE = {
    "文件不存在": "抓取失败：文件不存在 D:\\源表\\7月.xlsx",
    "请求超时": "请求发不出去：timed out（地址 http://10.0.0.1:8080/x，超时 180 秒）",
    "500 服务端异常": "HTTP 500：网关后面那个服务抛了空指针，看请求体",
    "不是 JSON": "返回的内容不是 JSON。开头 300 字：<html>502 Bad Gateway</html>",
    "数据行路径不对": "响应里没有能当数据行的数组：多半是请求被接口拒了",
    "空": "",
}


def main():
    import site_login
    print("\n[1] 判据 site_login.looks_login_expired")
    for k, v in DEAD.items():
        check("该弹：" + k, site_login.looks_login_expired(v))
    for k, v in ALIVE.items():
        check("不该弹：" + k, not site_login.looks_login_expired(v))

    tmp = tempfile.mkdtemp(prefix="qlsiteexp_")
    import app_paths
    import task_store
    old_base = app_paths.base_dir
    old_base_ts = task_store.BASE_DIR
    old_tasks = task_store.TASKS_DIR
    app_paths.base_dir = lambda: tmp
    task_store.BASE_DIR = tmp
    task_store.TASKS_DIR = os.path.join(tmp, "tasks")
    os.makedirs(task_store.TASKS_DIR, exist_ok=True)
    try:
        from PyQt6.QtWidgets import QApplication
        app = QApplication.instance() or QApplication([])

        import main as M
        win = M.MainWindow()
        win.show()
        app.processEvents()

        print("\n[2] 界面 _need_site_login 认得出这些原文")
        for k, v in DEAD.items():
            check("认得出：" + k, win._need_site_login(v))
        for k, v in ALIVE.items():
            check("不误判：" + k, not win._need_site_login(v))

        print("\n[3] 弹窗逻辑：假对话框 + 记下「续跑哪一步」")
        popped = []
        old_dlg = M.SiteLoginDialog

        class FakeDlg:
            accept = True

            def __init__(self, parent, base="", user="", pwd="", reason=""):
                popped.append(reason)

            def exec(self):
                return (M.QDialog.DialogCode.Accepted if FakeDlg.accept
                        else M.QDialog.DialogCode.Rejected)

            def entry(self):
                return {"base": "http://report.example.com:8999",
                        "username": "kf001", "login_time": "2026-12-03 09:00"}

        M.SiteLoginDialog = FakeDlg
        try:
            # ---- 3a 试抓失败 → 弹 + 自动重试「试抓一次」这一步
            called = []
            win._site_login_tries = 0
            win._retry_after_login = None
            win._fetch_items = [{"name": "滞库30天", "url":
                                 "http://report.example.com:8999/hbtm-report/"
                                 "getTTRetentionInfo", "site_session": "",
                                 "enabled": True}]
            win._fetch_sel = 0
            win.btn_fetch_probe = getattr(win, "btn_fetch_probe", None)
            win._on_fetch_probe = lambda: called.append("probe")
            win._on_fetch_probe_clicked()
            check("点「试抓一次」把续跑入口指到试抓", win._retry_after_login
                  is not None and win._retry_after_login == win._on_fetch_probe)
            called.clear()          # 点的这一下会跑一次，别跟「自动重试」混一起

            popped.clear()
            win._maybe_site_login = M.MainWindow._maybe_site_login.__get__(win)
            win._on_fetch_probe_fail(DEAD["fetch_json 没登录过"])
            app.processEvents()
            app.processEvents()
            check("试抓失败（没登录过）→ 弹了登录框", len(popped) == 1,
                  str(popped))
            check("登录成功后自动重试试抓", called == ["probe"], str(called))
            # 抓取项原本没选站点：登录成功要顺手补上，否则请求还是不带 Cookie
            check("顺手把站点补进抓取项",
                  win._fetch_items[0].get("site_session")
                  == "report.example.com:8999",
                  repr(win._fetch_items[0].get("site_session")))

            # ---- 3b 普通失败不弹
            before = len(popped)
            win._on_fetch_probe_fail(ALIVE["文件不存在"])
            app.processEvents()
            check("试抓普通失败不弹登录框", len(popped) == before, str(popped))

            # ---- 3c 全部抓一遍失败（会话过期排在第 7 条）也要弹
            popped.clear()
            called.clear()
            win._on_fetch_all = lambda: called.append("all")
            win._on_fetch_all_clicked()
            check("点「全部抓一遍」把续跑入口指到这一批",
                  win._retry_after_login is win._on_fetch_all)
            called.clear()
            items = [{"ok": False, "error": "文件不存在 a.xlsx"},
                     {"ok": False, "error": "文件不存在 b.xlsx"},
                     {"ok": False, "error": "文件不存在 c.xlsx"},
                     {"ok": False, "error": "文件不存在 d.xlsx"},
                     {"ok": False, "error": "文件不存在 e.xlsx"},
                     {"ok": False, "error": "文件不存在 f.xlsx"},
                     {"ok": False, "error": DEAD["site_login 大票根过期"]},
                     {"ok": True, "rows": 10, "cols": 5}]
            batch = {"ok": False, "failed": 7, "done": 1, "items": items,
                     "errors": [x["error"] for x in items if not x["ok"]],
                     "save_dir": tmp}
            win._on_fetch_all_ok(batch)
            app.processEvents()
            app.processEvents()
            check("会话过期排在第 7 条也能弹（fail_text 只给 6 条）",
                  len(popped) == 1, str(popped))
            check("登录成功后自动重抓整批", called == ["all"], str(called))

            # ---- 3d 整批抛异常那条路
            popped.clear()
            win._on_fetch_all_fail("SiteLoginError: 站点 x 的登录会话已失效")
            app.processEvents()
            check("整批抛异常也弹登录框", len(popped) == 1, str(popped))

            # ---- 3e 「开始处理」：异常消息只留前 6 条（不再把 10 条重复
            #         列两遍），第 7 条才是过期 → 靠 _pending_fetch_err 仍判得出
            import fetch_json as FJ
            import pipeline as PL
            real_batch = FJ.run_batch
            dead = DEAD["site_login 大票根过期"]
            FJ.run_batch = lambda *a, **k: {
                "ok": False, "failed": 7, "done": 0, "save_dir": tmp,
                "items": [{"ok": False, "name": f"表{i + 1}",
                           "error": ("文件不存在" if i < 6 else dead)}
                          for i in range(7)],
                "errors": ["文件不存在"] * 6 + [dead],
                "paths": [], "incomplete": []}
            win._pending_fetch_err = ""
            try:
                win._run_with_fetch({"fetch": {"fail_task": True}},
                                    lambda s: None, lambda p: None, True)
                check("抓取全失败要抛 PipelineError", False, "没抛")
            except PL.PipelineError as e:
                msg = str(e)
                check("异常消息里不再重复列 10 条（过期那条不在里面）",
                      "大票根过期" not in msg, msg[:80])
                check("但提一句还有几个没列", "还有 1 个没列" in msg, msg[-80:])
                check("全量清单另存一份给判据用",
                      "大票根过期" in (win._pending_fetch_err or ""),
                      (win._pending_fetch_err or "")[:60])
                check("合并后仍判得出会话过期", win._need_site_login(msg),
                      msg[:60])
                check("定时任务那条路同样不重复列全（run_once 已改成只留摘要）",
                      "还有" in FJ.fail_text({"failed": 7, "errors": ["x"] * 7}),
                      FJ.fail_text({"failed": 7, "errors": ["x"] * 7}))
            finally:
                FJ.run_batch = real_batch
                win._pending_fetch_err = ""

            # ---- 3f 连弹 2 次后放弃，别死循环
            popped.clear()
            FakeDlg.accept = False
            win._site_login_tries = 2
            win._on_fetch_probe_fail(DEAD["site_login 大票根过期"])
            app.processEvents()
            check("连弹 2 次后不再弹", len(popped) == 0, str(popped))
            check("放弃时有日志说明", any("不再弹登录框" in x
                                          for x in win._run_lines))
            FakeDlg.accept = True
            win._site_login_tries = 0
        finally:
            M.SiteLoginDialog = old_dlg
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
