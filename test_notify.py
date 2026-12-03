# -*- coding: utf-8 -*-
"""执行结果通知 + 程序设置的单元测试（不联网、不弹界面）。

    python test_notify.py
"""
import json
import os
import shutil
import sys
import tempfile
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import app_settings
import notify
import power
from defaults import DEFAULT_NOTIFY_TEXT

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
    tmp = tempfile.mkdtemp(prefix="qlnotify_")
    notify.LOGS_DIR = os.path.join(tmp, "logs")
    app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

    print("1) 配置默认值与开关")
    n = notify.norm({})
    check("缺省时托盘通知开启", n["tray"]["enabled"] is True)
    check("缺省时失败常驻开启", n["failure_window"]["enabled"] is True)
    check("缺省时结果企微关闭", n["wecom"]["enabled"] is False)
    check("缺省时 ✕ 收托盘", n["tray"]["close_to_tray"] is True)
    n2 = notify.norm({"tray": {"enabled": False, "on_ok": False},
                      "wecom": {"key": "abc"}})
    check("用户值覆盖默认", n2["tray"]["enabled"] is False)
    check("未写的键补默认", n2["tray"]["on_failed"] is True)
    check("部分段落也能合并", n2["wecom"]["key"] == "abc")
    sub = {"enabled": True, "on_ok": False, "on_failed": True,
           "on_skipped": False}
    check("success 按 on_ok", notify.enabled_for(sub, "ok") is False)
    check("failed 按 on_failed", notify.enabled_for(sub, "failed") is True)
    check("timeout 归到失败", notify.enabled_for(sub, "timeout") is True)
    check("skipped 按 on_skipped", notify.enabled_for(sub, "skipped") is False)
    check("未启用时一律不发", notify.enabled_for({"enabled": False}, "ok") is False)

    print("2) 文本渲染")
    check("45 秒", notify.fmt_duration(45) == "45秒", notify.fmt_duration(45))
    check("95 秒", notify.fmt_duration(95) == "1分35秒", notify.fmt_duration(95))
    check("3725 秒", notify.fmt_duration(3725) == "1小时02分",
          notify.fmt_duration(3725))
    check("非法值不崩", notify.fmt_duration("x") == "—")
    tb = "Traceback (most recent call last):\n  File 'a.py'\nValueError: 压缩包损坏"
    check("错误摘要取最后一行", notify.first_line(tb) == "ValueError: 压缩包损坏",
          notify.first_line(tb))

    ok_info = {"status": "ok", "task": "全量工单",
               "time": "2026-10-26 08:30:00", "duration": 95,
               "rows": 10918, "images": ["1.png", "2.png", "3.png"],
               "output": r"D:\out\通报表-已更新.xlsx"}
    text = notify.build_text({}, ok_info)
    check("成功文本含状态", "成功" in text, text)
    check("成功文本含任务名", "全量工单" in text, text)
    check("成功文本含行数/截图", "10918 行 / 3 张截图" in text, text)
    check("成功文本含成品文件名", "通报表-已更新.xlsx" in text, text)
    check("成功文本含耗时", "1分35秒" in text, text)

    fail_info = {"status": "failed", "task": "全量工单",
                 "time": "2026-10-26 08:30:00", "duration": 12, "error": tb}
    ftext = notify.build_text({}, fail_info)
    check("失败文本含状态", "失败" in ftext, ftext)
    check("失败文本含原因", "压缩包损坏" in ftext, ftext)
    check("失败文本不含 traceback 全文", "File 'a.py'" not in ftext, ftext)

    skip_info = {"status": "skipped", "task": "T", "duration": 1,
                 "error": "压缩包未更新"}
    stext = notify.build_text({}, skip_info)
    check("跳过文本含原因", "压缩包未更新" in stext, stext)

    custom = notify.build_text({"wecom": {"title": "我的标题",
                                          "text": "{title}|{task}|{status}|{unknown}"}},
                               ok_info)
    check("自定义模板生效", custom.startswith("我的标题|全量工单|成功"), custom)
    check("未知占位符原样保留", "{unknown}" in custom, custom)
    bad = notify.build_text({"wecom": {"text": "{title} {bad_placeholder}"}}, ok_info)
    check("模板写错不抛异常", isinstance(bad, str) and bad, bad)

    check("多行压成一行",
          notify.one_line("a\n\nb  \nc") == "a · b · c", notify.one_line("a\n\nb\nc"))
    check("超长截断", notify.one_line("x" * 500, 20).endswith("…"))

    print("3) 发送门禁（不联网）")
    state, _ = notify.send_result({"wecom": {"enabled": False}}, ok_info)
    check("未启用 → off", state == "off", state)
    state, detail = notify.send_result({"wecom": {"enabled": True, "key": ""}},
                                       ok_info)
    check("没填 key → off", state == "off", (state, detail))
    state, detail = notify.send_result(
        {"wecom": {"enabled": True, "key": "k", "on_ok": False}}, ok_info)
    check("成功但设置不通知 → skip", state == "skip", (state, detail))
    state, detail = notify.send_result(
        {"wecom": {"enabled": True, "key": "k", "on_failed": False}}, fail_info)
    check("失败但设置不通知 → skip", state == "skip", (state, detail))

    print("4) 失败日志落盘")
    check("文件名去掉非法字符",
          notify.safe_name('a<b>c:d/e\\f|g?h*i') == "abcdefghi",
          notify.safe_name('a<b>c:d/e\\f|g?h*i'))
    lines = ["[08:30:00] 开始", "[08:30:01] 解压完成", "[08:30:02] 出错"]
    path = notify.write_log("全量工单", "failed", tb, lines,
                            extra={"耗时": "12秒"})
    check("日志文件已生成", bool(path) and os.path.exists(path), path)
    body = open(path, encoding="utf-8").read()
    check("日志含任务名", "全量工单" in body)
    check("日志含完整 traceback", "File 'a.py'" in body, body[:200])
    check("日志含运行日志", "解压完成" in body)
    check("日志含附加信息", "耗时：12秒" in body)
    check("落在 logs 目录", os.path.dirname(path) == notify.LOGS_DIR)

    print("5) 程序锁")
    check("初始未设置密码", app_settings.has_password() is False)
    check("未设密码时启用锁返回假", app_settings.set_lock_enabled(True) is False)
    check("设置密码成功", app_settings.set_password("Abc12345", "问管理员") is True)
    check("锁已启用", app_settings.lock_enabled() is True)
    check("密码正确", app_settings.verify("Abc12345") is True)
    check("密码错误", app_settings.verify("abc12345") is False)
    check("空密码不通过", app_settings.verify("") is False)
    check("提示语保存", app_settings.lock_hint() == "问管理员",
          app_settings.lock_hint())
    raw = open(app_settings.SETTINGS_PATH, encoding="utf-8").read()
    check("文件里没有明文密码", "Abc12345" not in raw)
    check("存的是 pbkdf2 哈希", json.loads(raw)["lock"]["hash"] != "")
    check("关闭锁后仍保留密码可再启用",
          app_settings.set_lock_enabled(False) and app_settings.has_password())
    check("关闭后 lock_enabled 为假", app_settings.lock_enabled() is False)
    check("改密码后旧密码失效",
          app_settings.set_password("newpass") and
          app_settings.verify("Abc12345") is False and
          app_settings.verify("newpass") is True)
    check("清除密码", app_settings.clear_password() and
          app_settings.has_password() is False)

    print("6) 防休眠设置")
    ps = app_settings.prevent_sleep()
    check("默认开启防休眠", ps["enabled"] is True, ps)
    check("默认不强制屏幕常亮", ps["keep_display"] is False)
    app_settings.set_prevent_sleep(True, True)
    ps2 = app_settings.prevent_sleep()
    check("keep_display 落盘", ps2["keep_display"] is True, ps2)
    app_settings.set_prevent_sleep(False, False)
    check("关闭后落盘", app_settings.prevent_sleep()["enabled"] is False)
    if power.available():
        check("keep_awake 调用成功", power.keep_awake() is True)
        check("allow_sleep 调用成功", power.allow_sleep() is True)
    else:
        print("  [skip] 非 Windows，跳过防休眠调用")

    print("7) 设置文件损坏时的兜底")
    with open(app_settings.SETTINGS_PATH, "w", encoding="utf-8") as f:
        f.write("{不是合法 json")
    check("损坏也不抛异常", app_settings.load()["prevent_sleep"]["enabled"] is True)
    check("损坏时按未设密码处理", app_settings.has_password() is False)

    shutil.rmtree(tmp, ignore_errors=True)
    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc()
        sys.exit(2)
