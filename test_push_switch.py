# -*- coding: utf-8 -*-
"""企业微信发送 / 明道云上传 的启用开关 + run_pipeline 参数错位回归测试。

跑法：python test_push_switch.py
"""
import copy
import json
import os
import sys
import tempfile
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.getcwd())

from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import notify
import run_once
import task_store
import main as app_main
from defaults import DEFAULT_CONFIG

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def seed(tmp, name="开关测试"):
    zdir = os.path.join(tmp, "zips")
    os.makedirs(zdir, exist_ok=True)
    # 模板文件得真实存在：新增了「模板不存在就不让跑」的前置检查，
    # 用假路径会在这里被拦下，测不到 Worker 传参
    tpl = os.path.join(tmp, "tpl.xlsx")
    with open(tpl, "wb") as f:
        f.write(b"fake")
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    cfg["name"] = name
    cfg["zip"].update({"mode": "folder", "dir": zdir, "min_age_sec": 0})
    cfg["template"].update({"path": tpl,
                            "output_dir": os.path.join(tmp, "out")})
    p = task_store.task_path(name)
    task_store.write_task(p, cfg)
    return p


def main():
    tmp = tempfile.mkdtemp(prefix="qlswitch_")
    task_store.TASKS_DIR = os.path.join(tmp, "tasks")
    task_store.BASE_DIR = tmp
    notify.LOGS_DIR = os.path.join(tmp, "logs")
    app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")
    os.makedirs(task_store.TASKS_DIR, exist_ok=True)

    shown = []
    for fn in ("information", "warning", "critical", "question"):
        setattr(QMessageBox, fn,
                staticmethod(lambda *a, **k: shown.append(a[2] if len(a) > 2 else "")))

    path = seed(tmp)
    app = QApplication([])
    win = app_main.MainWindow(path)
    app.processEvents()

    print("1) 老任务文件（没有开关字段）按「启用」处理")
    chk("企业微信开关默认勾上", win.ck_wc_enabled.isChecked())
    chk("明道云上传开关默认勾上", win.ck_md_enabled.isChecked())
    chk("按钮初始可用", win.btn_wecom.isEnabled() and win.btn_md.isEnabled())

    print("2) 关掉企业微信：设置灰化 + 按钮禁用 + 落盘")
    win.ck_wc_enabled.setChecked(False)
    app.processEvents()
    chk("表单区被灰掉", not win.w_wc_body.isEnabled())
    chk("发送按钮禁用", not win.btn_wecom.isEnabled())
    cfg = win._collect_config()
    chk("配置里 enabled=False", cfg["wecom"]["enabled"] is False,
        cfg["wecom"].get("enabled"))
    chk("关企业微信不影响明道云按钮", win.btn_md.isEnabled())
    chk("关企业微信不影响跑任务按钮", win.btn_run.isEnabled())

    print("3) 关掉明道云上传：上传内容灰化 + 按钮禁用 + 落盘")
    win.ck_md_enabled.setChecked(False)
    app.processEvents()
    chk("上传内容被灰掉", not win.map_box.isEnabled())
    chk("上传按钮禁用", not win.btn_md.isEnabled())
    cfg = win._collect_config()
    chk("配置里 push_enabled=False", cfg["mingdao"]["push_enabled"] is False,
        cfg["mingdao"].get("push_enabled"))
    chk("接口授权区仍可用（回拉比对要用）", win.ed_md_base.isEnabled())
    chk("回拉比对开关仍可用", win.ck_pre_pull.isEnabled())

    print("4) 重新勾上：按钮恢复")
    win.ck_wc_enabled.setChecked(True)
    win.ck_md_enabled.setChecked(True)
    app.processEvents()
    chk("企业微信按钮恢复", win.btn_wecom.isEnabled())
    chk("明道云按钮恢复", win.btn_md.isEnabled())
    chk("配置里都变回 True",
        win._collect_config()["wecom"]["enabled"] is True
        and win._collect_config()["mingdao"]["push_enabled"] is True)

    print("5) 任务在跑时开关被灰住，跑完按开关恢复")
    win._set_busy(True)
    chk("跑任务时三个按钮都禁用",
        not win.btn_run.isEnabled() and not win.btn_wecom.isEnabled()
        and not win.btn_md.isEnabled())
    win.ck_wc_enabled.setChecked(False)
    win._set_busy(False)
    chk("跑完后：跑任务按钮恢复", win.btn_run.isEnabled())
    chk("跑完后：关掉的企业微信保持禁用", not win.btn_wecom.isEnabled())
    chk("跑完后：明道云恢复", win.btn_md.isEnabled())
    win.ck_wc_enabled.setChecked(True)

    print("6) 关闭状态下点「发送」，不发网络请求只提示")
    win.last_result = {"output_xlsx": os.path.join(tmp, "out", "x.xlsx"),
                       "images": [], "row_count": 1}
    calls = []

    class FakeRobot:
        def __init__(self, *a, **k):
            calls.append("robot")
            raise AssertionError("不应该真的发")

    import wecom_push
    real_robot = wecom_push.WecomRobot
    wecom_push.WecomRobot = FakeRobot
    shown.clear()
    win.ck_wc_enabled.setChecked(False)
    win._on_push_wecom()
    app.processEvents()
    chk("没有发出请求", not calls, calls)
    chk("给了明确提示", any("关闭" in str(t) for t in shown), shown)
    win.ck_wc_enabled.setChecked(True)
    wecom_push.WecomRobot = real_robot

    print("7) run_once.push_result 尊重开关")
    res = {"output_xlsx": os.path.join(tmp, "out", "x.xlsx"),
           "images": ["a.png"], "row_count": 3}
    hits = []

    class FakeMod:
        @staticmethod
        def WecomRobot(*a, **k):
            class R:
                def push(self, **kw):
                    hits.append("wecom")
                    return True
            return R()

        @staticmethod
        def push(cfg, path, log=print):
            hits.append("mingdao")
            return "ok"

    fake_wc = type(sys)("wecom_push")
    fake_wc.WecomRobot = FakeMod.WecomRobot
    fake_md = type(sys)("mingdao_push")
    fake_md.push = FakeMod.push
    sys.modules["wecom_push"] = fake_wc
    sys.modules["mingdao_push"] = fake_md
    logs = []
    try:
        off = {"wecom": {"enabled": False, "key": "k"},
               "mingdao": {"push_enabled": False, "worksheet_id": "ws"}}
        run_once.push_result(off, res, log=logs.append)
        chk("都关时两个都不发", not hits, hits)
        chk("日志说明了原因",
            any("已关闭" in x for x in logs), logs)

        on = {"wecom": {"enabled": True, "key": "k"},
              "mingdao": {"push_enabled": True, "worksheet_id": "ws"}}
        hits.clear()
        run_once.push_result(on, res, log=logs.append)
        chk("都开时两个都发", hits == ["wecom", "mingdao"], hits)

        old = {"wecom": {"key": "k"}, "mingdao": {"worksheet_id": "ws"}}
        hits.clear()
        run_once.push_result(old, res, log=logs.append)
        chk("老任务文件（没这两个键）照旧发", hits == ["wecom", "mingdao"], hits)
    finally:
        sys.modules.pop("wecom_push", None)
        sys.modules.pop("mingdao_push", None)

    print("8) 回归：Worker 给 run_pipeline 的第一个参数必须是配置字典")
    got = {}

    def spy_pipeline(cfg, log=print, progress=None):
        got["cfg"] = cfg
        log("假装跑流水线")
        time.sleep(0.05)
        return {"output_xlsx": os.path.join(tmp, "out", "x.xlsx"),
                "images": [], "row_count": 1}

    real_pipeline = app_main.run_pipeline
    app_main.run_pipeline = spy_pipeline
    try:
        os.makedirs(os.path.join(tmp, "zips"), exist_ok=True)
        with open(os.path.join(tmp, "zips", "a.zip"), "wb") as f:
            f.write(b"PK\x03\x04fake")
        win._on_run_pipeline()
        deadline = time.time() + 8
        while time.time() < deadline and "cfg" not in got:
            app.processEvents()
            time.sleep(0.02)
        chk("第一个参数是 dict（不是 log.emit）",
            isinstance(got.get("cfg"), dict), type(got.get("cfg")))
        chk("字典里带 zip/template/wecom/mingdao",
            isinstance(got.get("cfg"), dict)
            and all(k in got["cfg"] for k in
                    ("zip", "template", "wecom", "mingdao")),
            list((got.get("cfg") or {}).keys())[:8])
        chk("开关值真的传进了流水线配置",
            (got.get("cfg") or {}).get("wecom", {}).get("enabled") is True
            and (got.get("cfg") or {}).get("mingdao", {}).get("push_enabled")
            is True)
    finally:
        app_main.run_pipeline = real_pipeline

    print()
    if FAILED:
        print(f"失败 {len(FAILED)} 项：" + "、".join(FAILED))
    else:
        print("全部通过")
    try:
        win.close()
    except Exception:
        pass
    return 1 if FAILED else 0


if __name__ == "__main__":
    sys.exit(main())
