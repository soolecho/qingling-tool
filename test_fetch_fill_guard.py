# -*- coding: utf-8 -*-
"""⑨ 抓取：回填时不能把「还没填完的默认值」写回配置。

现场 bug（2026-11-01 15:00）：用户把「每页 500」和「月初按上月算」设好、
保存也成功，但每次重载/切任务回来就变回 0 和不勾，再保存就把 0 写进磁盘。

根因：`_fill_fetch_detail` 回填控件时用布尔标记 `_fetch_filling` 防回写。
回填途中会嵌套触发别的回填函数（改名字 → 刷新列表那一行），内层收尾时把
标记置回 False，外层后面几个控件（每页条数、月初/今日开关）的 setValue /
setChecked 就被当成「用户改动」处理，拿界面上的旧默认值覆盖了配置。

修法：改成计数 `_fetch_fill_depth`（_fill_begin / _fill_end），嵌套安全。

    python test_fetch_fill_guard.py
"""
import json
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication

import task_store

_fail = []


def check(name, ok, got=None):
    print(("  ✔ " if ok else "  ✘ ") + name + ("" if ok else f"  → {got!r}"))
    if not ok:
        _fail.append(name)


def make_cfg():
    """一个「各项都特意改过」的抓取项，默认值全都不一样。"""
    return {
        "schedule": {"enabled": False, "times": ["08:30"]},
        "fetch": {
            "enabled": True,
            "fail_task": True,
            "items": [{
                # 名字故意和默认「抓取项」不同：回填时会 setText → 触发嵌套
                "name": "当月全量",
                "save_name": "当月全量.xlsx",
                "url": "http://127.0.0.1:1/gate",
                "method": "POST",
                "body_mode": "json",
                "timeout": 45,
                "headers": [{"key": "app_key", "value": "k", "checked": True}],
                "params": [],
                "body": '{"a": 1}',
                "vars": [{"key": "ywsl_time", "mode": "time",
                          "value": "{{本月首日}} 00:00~~{{今日}} 0:00@@@MINUTE",
                          "options": []}],
                "table": {"title_path": "title", "rows_path": "data.root",
                          "total_path": "data.totalCount", "keep_extra": True,
                          "header": "title", "sheet": "S1", "max_rows": 1234},
                "paging": {"enabled": "on", "start_key": "begin",
                           "limit_key": "count", "size": 500,
                           "max_pages": 777},
                "month_rollover": True,
                "today_rollover": True,
                "rollover_day": 5,
                "serial_col": True,
                "enabled": True,
            }],
        },
    }


def main():
    app = QApplication.instance() or QApplication([])
    import main as M
    M.task_store.set_last_task = lambda p: None      # 别改用户的「上次任务」

    tmp = tempfile.mkdtemp(prefix="fillguard_")
    path = os.path.join(tmp, "回填测试.task.json")
    cfg = make_cfg()
    task_store.write_task(path, task_store.read_task_from_dict(cfg, path))

    win = M.MainWindow()
    win._log = lambda s: None
    win._open_task(path)

    print("1) 第一次打开：界面要等于磁盘")
    check("每页条数 = 500", win.sp_fetch_psize.value() == 500,
          win.sp_fetch_psize.value())
    check("最多页数 = 777", win.sp_fetch_pmax.value() == 777,
          win.sp_fetch_pmax.value())
    check("分页方式是「强制翻」", win.cmb_fetch_page.currentData() == "on",
          win.cmb_fetch_page.currentData())
    check("月初按上月算 = 勾", win.ck_fetch_mprev.isChecked())
    check("上月口径截止 = 5 号", win.sp_fetch_rday.value() == 5,
          win.sp_fetch_rday.value())
    check("今日 1 号用上月 = 勾", win.ck_fetch_tprev.isChecked())
    check("补序号 = 勾", win.ck_fetch_serial.isChecked())
    check("自动日期原样回显",
          win._fetch_vars and "本月首日" in win._fetch_vars[0].get("value", ""),
          win._fetch_vars)
    check("_fetch_items 里的值也没被改",
          win._fetch_items[0]["paging"]["size"] == 500,
          win._fetch_items[0]["paging"])

    print("2) 切到别的任务再切回来（= 重新加载）")
    other = task_store.task_path("_回填测试_临时")
    task_store.write_task(other, task_store.read_task_from_dict(
        {"schedule": {"enabled": False}}, other))
    win._open_task(other)
    win._open_task(path)
    check("切回来后每页还是 500", win.sp_fetch_psize.value() == 500,
          win.sp_fetch_psize.value())
    check("切回来后月开关还是勾着", win.ck_fetch_mprev.isChecked())
    check("切回来后今日开关还是勾着", win.ck_fetch_tprev.isChecked())
    check("切回来后截止还是 5 号", win.sp_fetch_rday.value() == 5,
          win.sp_fetch_rday.value())

    print("3) 点「保存任务」：磁盘不能被改回默认")
    import io
    before = json.load(io.open(path, encoding="utf-8"))
    win._on_task_save()
    after = json.load(io.open(path, encoding="utf-8"))
    a = after["fetch"]["items"][0]
    check("每页 500 还在", a["paging"]["size"] == 500, a["paging"])
    check("start/limit 键名没被重置",
          a["paging"]["start_key"] == "begin"
          and a["paging"]["limit_key"] == "count", a["paging"])
    check("月初开关还在", a.get("month_rollover") is True, a.get("month_rollover"))
    check("今日开关还在", a.get("today_rollover") is True, a.get("today_rollover"))
    check("截止 5 号还在", a.get("rollover_day") == 5, a.get("rollover_day"))
    check("序号开关还在", a.get("serial_col") is True, a.get("serial_col"))
    check("自动日期还在", "本月首日" in (a["vars"][0]["value"] if a["vars"] else ""),
          a["vars"])
    check("最多取数 1234 还在", a["table"]["max_rows"] == 1234, a["table"])
    # 只比「实质内容」：补默认值（save_dir: "" 之类）不算改动
    diff = task_store.diff_cfg(before["fetch"], after["fetch"])
    # 2026-11-01 新增的缺页控制三键：老任务文件里没有它们，第一次保存会补上
    # 默认值 —— 这是一次性迁移，不是「用户设置被改回默认」。补上之后必须稳定
    # （test_fetch_missing_ui 里专门验了「再存一次不漂移」）。
    NEW_KEYS = ("paging.page_retry", "paging.missing_retry",
                "paging.on_incomplete", "rollover_day",
                "paging.start_from", "paging.start_step")
    real = [d for d in diff
            if not (d[1] is None and any(d[0].endswith(k) for k in NEW_KEYS))]
    check("保存前后 fetch 段没有实质变化（只允许补新键）", real == [], real)

    print("4) 真的手动改一下，要能生效（别把保护做成只读）")
    win.sp_fetch_psize.setValue(800)
    win._on_task_save()
    after = json.load(io.open(path, encoding="utf-8"))
    check("改成 800 能写进磁盘",
          after["fetch"]["items"][0]["paging"]["size"] == 800,
          after["fetch"]["items"][0]["paging"])

    try:
        task_store.delete_task(other)
    except Exception:
        pass
    import shutil
    shutil.rmtree(tmp, ignore_errors=True)

    print()
    if _fail:
        print(f"✘ {len(_fail)} 项失败：" + "、".join(_fail))
        return 1
    print("✔ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
