# -*- coding: utf-8 -*-
"""⑨ 抓取：「可变字段」—— JSON 模板贴一次，时间和选项在界面上改。

用户的原话是「主要改的是时间字段，还有在途工单这种选项」，
所以这里要保证两件事：
  1. 模板原文一个字都不用动，跑的时候由程序把值盖进去；
  2. 时间字段是「跑的那一刻才算」，不是配的时候算一次就写死。

跑法：python test_fetch_vars_ui.py
"""
import copy
import json
import os
import shutil
import sys
import tempfile
from datetime import datetime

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


NOW = datetime(2026, 10, 31, 10, 52, 3)

TEMPLATE = {
    "app_key": "00000000-0000-0000-0000-000000000000",
    "app_secret": "test-secret-not-real",
    "method": "eoms.report.platformkpi",
    "v": "2",
    "reportid": "1",
    "beginTime": "{{本月首日}} 00:00:00",
    "endTime": "{{本月末日}} 23:59:59",
    "status": "全部",
    "pageSize": 20,
    "ext": {"scope": "A"},
}


def main():
    import fetch_vars as fv
    import fetch_json as fj

    print("1) 时间预设（首日/末日能叠在偏移后面）")
    check("本月+1月首日", fv.expand("{{本月+1月首日}}", NOW) == "2026-11-01",
          fv.expand("{{本月+1月首日}}", NOW))
    check("本月+1月末日", fv.expand("{{本月+1月末日}}", NOW) == "2026-11-30",
          fv.expand("{{本月+1月末日}}", NOW))
    check("上月-1月末日", fv.expand("{{上月-1月末日}}", NOW) == "2026-08-31",
          fv.expand("{{上月-1月末日}}", NOW))
    check("本月首日 00:00:00 带后缀",
          fv.expand("{{本月首日}} 00:00:00", NOW) == "2026-10-01 00:00:00",
          fv.expand("{{本月首日}} 00:00:00", NOW))
    check("老写法不受影响", fv.expand("{{上月末日}}", NOW) == "2026-09-30",
          fv.expand("{{上月末日}}", NOW))
    check("今日 仍然对", fv.expand("{{今日}}", NOW) == "2026-10-31",
          fv.expand("{{今日}}", NOW))
    check("不认识的占位符原样留着",
          fv.expand("{{瞎写的}}", NOW) == "{{瞎写的}}")
    check("预设表里有「本月最后一天 23:59:59」",
          any(e == "{{本月末日}} 23:59:59" for _l, e in fv.PRESETS))

    print("2) 从请求体猜「哪些字段会变」")
    guess = fj.guess_vars(TEMPLATE)
    keys = [g["key"] for g in guess]
    check("抽到时间字段", "beginTime" in keys and "endTime" in keys, keys)
    check("抽到状态/编号", "status" in keys and "reportid" in keys, keys)
    check("不会把 app_key / method / v 塞进来",
          not ({"app_key", "app_secret", "method", "v"} & set(keys)), keys)
    bt = next(g for g in guess if g["key"] == "beginTime")
    check("带占位符的时间字段 → 方式是 time", bt["mode"] == "time", bt)
    check("原值原样带过来（模板不用改）",
          bt["value"] == "{{本月首日}} 00:00:00", bt["value"])

    print("3) apply_vars：盖值 + 类型不乱")
    body = copy.deepcopy(TEMPLATE)
    got = fj.apply_vars(body, [
        {"key": "reportid", "mode": "text", "value": "2"},
        {"key": "status", "mode": "option", "value": "在途工单",
         "options": ["全部", "在途工单"]},
        {"key": "pageSize", "mode": "text", "value": "5000"},
        {"key": "ext.scope", "mode": "text", "value": "B"},
    ], NOW)
    check("reportid 变成 2", got["reportid"] == "2", got["reportid"])
    check("reportid 还是字符串（模板里就是字符串）",
          isinstance(got["reportid"], str), type(got["reportid"]).__name__)
    check("status 盖成在途工单", got["status"] == "在途工单", got["status"])
    check("pageSize 仍是数字", got["pageSize"] == 5000
          and isinstance(got["pageSize"], int), got["pageSize"])
    check("嵌套字段 a.b 能改", got["ext"]["scope"] == "B", got["ext"])
    check("没配的字段原样", got["app_key"] == TEMPLATE["app_key"])
    check("原 body 没被改坏", body["reportid"] == "1", body["reportid"])

    print("4) body_obj：模板 + 可变字段 = 真正发出去的东西")
    item = {"url": "http://x/gate", "body": json.dumps(TEMPLATE, ensure_ascii=False),
            "vars": [{"key": "beginTime", "mode": "time",
                      "value": "{{上月首日}} 00:00:00"},
                     {"key": "reportid", "mode": "text", "value": "3"}]}
    sent = fj.body_obj(item, NOW)
    check("时间字段按「跑的那一刻」算", sent["beginTime"] == "2026-09-01 00:00:00",
          sent["beginTime"])
    check("没配的 endTime 走模板占位符", sent["endTime"] == "2026-10-31 23:59:59",
          sent["endTime"])
    check("reportid 被盖", sent["reportid"] == "3", sent["reportid"])
    check("同一个模板换个月算出来的不一样",
          fj.body_obj(item, datetime(2026, 11, 5))["beginTime"] == "2026-10-01 00:00:00",
          fj.body_obj(item, datetime(2026, 11, 5))["beginTime"])

    print("5) norm_vars：脏数据也吃得下")
    nv = fj.norm_vars([
        {"key": "", "value": "x"},
        {"key": "a", "mode": "乱写", "value": 1},
        {"key": "b", "mode": "option", "value": "在途", "options": "全部|在途"},
        "不是字典",
    ])
    check("空字段名丢掉", len(nv) == 2, nv)
    check("非法方式退回固定值", nv[0]["mode"] == "text", nv[0])
    check("数字值转成字符串", nv[0]["value"] == "1", nv[0]["value"])
    check("候选值字符串能拆开", nv[1]["options"] == ["全部", "在途"], nv[1])

    print("6) 界面：⑨ 抓取页配可变字段")
    import task_store
    from PyQt6.QtWidgets import QApplication, QComboBox, QLineEdit
    import main as app_main

    tmp = tempfile.mkdtemp(prefix="qlfv_")
    try:
        task_store.TASKS_DIR = os.path.join(tmp, "tasks")
        task_store.BASE_DIR = tmp
        cfg = task_store.new_task_data("可变字段演示")
        cfg["fetch"] = {"enabled": True, "save_dir": tmp, "fail_task": True,
                        "items": [{"name": "装机工单",
                                   "url": "http://eoms.example.com:11081/"
                                          "ServiceOpenFrame/gate",
                                   "body": json.dumps(TEMPLATE,
                                                      ensure_ascii=False,
                                                      indent=2),
                                   "headers": [{"key": "Content-Type",
                                                "value": "application/json"}]}]}
        task_store.write_task(task_store.task_path("可变字段演示"), cfg)

        app = QApplication.instance() or QApplication([])
        win = app_main.MainWindow()
        win.resize(1260, 900)
        win.show()
        app.processEvents()
        win.nav.setCurrentRow(8)
        for _ in range(3):
            app.processEvents()

        check("请求体贴进来了", '"reportid"' in win.txt_fetch_body.toPlainText())
        check("一开始没有可变字段", len(win._fetch_vars) == 0,
              len(win._fetch_vars))

        win._on_fv_extract()
        app.processEvents()
        got_keys = [v["key"] for v in win._fetch_vars]
        check("提取后表里有 4 行", len(got_keys) == 4, got_keys)
        check("表控件也是 4 行", win.tbl_fv.rowCount() == 4,
              win.tbl_fv.rowCount())
        check("没有把 app_key 提出来", "app_key" not in got_keys, got_keys)

        row_bt = got_keys.index("beginTime")
        combo = win.tbl_fv.cellWidget(row_bt, 2)
        check("时间字段的值控件是下拉", isinstance(combo, QComboBox),
              type(combo).__name__)
        check("下拉里有「本月第一天」", any(
            combo.itemText(i) == "本月第一天" for i in range(combo.count())),
            [combo.itemText(i) for i in range(combo.count())][:5])

        print("   在下拉里选「本月第一天」→ 存的是表达式")
        idx = next(i for i in range(combo.count())
                   if combo.itemText(i) == "本月第一天")
        combo.setCurrentIndex(idx)
        combo.activated.emit(idx)
        app.processEvents()
        check("值变成 {{本月首日}} 且时分秒没丢",
              win._fetch_vars[row_bt]["value"] == "{{本月首日}} 00:00:00",
              win._fetch_vars[row_bt]["value"])
        check("照当前日期能算出真值",
              win._fetch_vars[row_bt]["value"] != win._fv_preview(
                  win._fetch_vars[row_bt]))

        print("   把 status 候选值补全 → 下拉可选「在途工单」")
        row_st = got_keys.index("status")
        ed = win.tbl_fv.cellWidget(row_st, 3)
        check("候选值控件是输入框", isinstance(ed, QLineEdit),
              type(ed).__name__)
        ed.setText("全部|在途工单|已归档")
        ed.editingFinished.emit()
        app.processEvents()
        st_combo = win.tbl_fv.cellWidget(row_st, 2)
        texts = [st_combo.itemText(i) for i in range(st_combo.count())]
        check("候选值三个都在", texts == ["全部", "在途工单", "已归档"], texts)
        st_combo.setCurrentIndex(1)
        st_combo.activated.emit(1)
        app.processEvents()
        check("status 存成在途工单",
              win._fetch_vars[row_st]["value"] == "在途工单",
              win._fetch_vars[row_st]["value"])

        print("   加一行 / 删一行")
        n0 = len(win._fetch_vars)
        win._on_fv_add()
        app.processEvents()
        check("加了一行", len(win._fetch_vars) == n0 + 1, len(win._fetch_vars))
        win.tbl_fv.selectRow(n0)
        win._on_fv_del()
        app.processEvents()
        check("又删回去了", len(win._fetch_vars) == n0, len(win._fetch_vars))

        print("   落盘 → 回读")
        win._fetch_sync_detail()
        full = win._collect_config()
        task_store.write_task(task_store.task_path("可变字段演示"), full)
        disk = task_store.read_task(task_store.task_path("可变字段演示"))
        dv = disk["fetch"]["items"][0]["vars"]
        check("vars 落盘 4 条", len(dv) == 4, dv)
        check("时间字段落盘是表达式（时分秒跟着留下）",
              next(v for v in dv if v["key"] == "beginTime")["value"]
              == "{{本月首日}} 00:00:00",
              [v for v in dv if v["key"] == "beginTime"])
        check("选项落盘带候选值",
              next(v for v in dv if v["key"] == "status")["options"]
              == ["全部", "在途工单", "已归档"],
              [v for v in dv if v["key"] == "status"])

        print("   重开界面 → 原样回显")
        win2 = app_main.MainWindow()
        win2.resize(1200, 860)
        win2.show()
        app.processEvents()
        win2.nav.setCurrentRow(8)
        for _ in range(3):
            app.processEvents()
        check("重开后 4 行还在", len(win2._fetch_vars) == 4, len(win2._fetch_vars))
        check("重开后表控件 4 行", win2.tbl_fv.rowCount() == 4,
              win2.tbl_fv.rowCount())
        bt2 = [i for i, v in enumerate(win2._fetch_vars)
               if v["key"] == "beginTime"][0]
        c2 = win2.tbl_fv.cellWidget(bt2, 2)
        check("重开后时间框显示表达式",
              c2.currentText() == "{{本月首日}} 00:00:00", c2.currentText())
        check("重开后方式还是「时间」",
              win2.tbl_fv.cellWidget(bt2, 1).currentData() == "time",
              win2.tbl_fv.cellWidget(bt2, 1).currentData())

        print("   真正发出去的内容（预览请求）")
        it = win2._fetch_items[0]
        sent = fj.body_obj(it, NOW)
        check("预览里 beginTime 已算成 2026-10-01 00:00:00",
              sent["beginTime"] == "2026-10-01 00:00:00", sent["beginTime"])
        check("预览里 status = 在途工单", sent["status"] == "在途工单",
              sent["status"])
        check("预览里 reportid = 1（没配就不动）", sent["reportid"] == "1",
              sent["reportid"])
        print("   时间下拉里能选「自定义时间」（日期 + 几点几分）")
        c2_items = [(c2.itemText(i), c2.itemData(i)) for i in range(c2.count())]
        check("有「自定义时间」这一项",
              any(d == "__custom__" for _t, d in c2_items), c2_items[-3:])
        check("with_time 拼得对",
              fv.with_time("{{本月首日}}", 8, 30, 0) == "{{本月首日}} 08:30:00",
              fv.with_time("{{本月首日}}", 8, 30, 0))
        check("拼出来的能算成真值",
              fv.expand(fv.with_time("{{本月首日}}", 8, 30, 0), NOW)
              == "2026-10-01 08:30:00",
              fv.expand(fv.with_time("{{本月首日}}", 8, 30, 0), NOW))
        check("「几点到几点」两条字段都配得出来",
              fv.expand(fv.with_time("{{今日}}", 8, 0, 0), NOW) == "2026-10-31 08:00:00"
              and fv.expand(fv.with_time("{{今日}}", 18, 0, 0), NOW)
              == "2026-10-31 18:00:00")

        print("   导入一个 JSON 模板文件 → 换掉请求体并自动提取字段")
        import PyQt6.QtWidgets as QW
        tpl2 = {"app_key": "K2", "method": "eoms.report.other",
                "v": "2", "reportid": "7",
                "startDate": "2026-10-01 00:00:00",
                "endDate": "2026-10-31 23:59:59",
                "orderState": "在途工单"}
        tpl_path = os.path.join(tmp, "模板B.json")
        with open(tpl_path, "w", encoding="utf-8") as f:
            json.dump(tpl2, f, ensure_ascii=False, indent=2)
        orig = QW.QFileDialog.getOpenFileName
        QW.QFileDialog.getOpenFileName = staticmethod(
            lambda *a, **k: (tpl_path, ""))
        try:
            win2._on_fetch_import_template()
            app.processEvents()
        finally:
            QW.QFileDialog.getOpenFileName = orig
        shown = json.loads(win2.txt_fetch_body.toPlainText())
        check("请求体换成了新模板", shown.get("method") == "eoms.report.other",
              shown.get("method"))
        got2 = [v["key"] for v in win2._fetch_vars]
        check("新模板的字段重新提出来了",
              "startDate" in got2 and "orderState" in got2, got2)
        check("旧模板的字段没留下来", "beginTime" not in got2, got2)
        check("startDate 认成时间字段",
              next(v for v in win2._fetch_vars
                   if v["key"] == "startDate")["mode"] == "time",
              [v for v in win2._fetch_vars if v["key"] == "startDate"])
        sent2 = fj.body_obj(win2._fetch_items[0], NOW)
        check("新模板的 startDate 也被算成当月第一天",
              sent2["startDate"] == "2026-10-01 00:00:00",
              sent2["startDate"])

        print("   导入的模板要直接写进任务配置（不用再点保存）")
        disk2 = task_store.read_task(task_store.task_path("可变字段演示"))
        it0 = disk2["fetch"]["items"][0]
        dbody = json.loads(it0.get("body") or "{}")
        check("磁盘上的请求体已换成新模板",
              dbody.get("method") == "eoms.report.other", dbody.get("method"))
        check("磁盘上也有 reportid=7", dbody.get("reportid") == "7",
              dbody.get("reportid"))
        check("可变字段也一起写进去了",
              any(v["key"] == "startDate" for v in (it0.get("vars") or [])),
              it0.get("vars"))
        check("旧模板的字段没留在磁盘上",
              all(v["key"] != "beginTime" for v in (it0.get("vars") or [])),
              [v["key"] for v in (it0.get("vars") or [])])

        print("   再开一次界面 → 新模板原样回来")
        win3 = app_main.MainWindow()
        win3.resize(1200, 860)
        win3.show()
        app.processEvents()
        win3.nav.setCurrentRow(8)
        for _ in range(3):
            app.processEvents()
        back = json.loads(win3.txt_fetch_body.toPlainText() or "{}")
        check("重开后请求体就是新模板", back.get("method") == "eoms.report.other",
              back.get("method"))
        check("重开后可变字段是新模板那几个",
              [v["key"] for v in win3._fetch_vars] == got2,
              [v["key"] for v in win3._fetch_vars])

        print("   EOMS 的「开始~~结束@@ 粒度」时间：只换结尾，结构不动")
        eoms = "2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/"
        win3.txt_fetch_body.setPlainText(json.dumps({
            "app_key": "K", "method": "eoms.report.flow", "v": "2",
            "city_name,=": "青岛", "form_state,in": "运行中",
            "ywsl_time": eoms, "end_time": "@@ @//minute/",
        }, ensure_ascii=False, indent=2))
        # 老版本会把这一串整段换成 {{本月首日}} 00:00:00（~~ 和粒度都丢了）。
        # 用户升级后配置里躺着这种坏值，重新提取时必须自动修回来。
        win3._fetch_vars = [{"key": "ywsl_time", "mode": "time",
                             "value": "{{本月首日}} 00:00:00", "options": []}]
        win3._extract_fv(save=False)
        app.processEvents()

        def _row_of(key):
            return [i for i, v in enumerate(win3._fetch_vars)
                    if v["key"] == key][0]

        v = win3._fetch_vars[_row_of("ywsl_time")]
        check("老版本留下的坏值被自动修回来",
              v["value"] == "2025-09-01 00:00~~{{现在:%Y-%m-%d %H:%M}}"
              "@@ @//minute/", v["value"])
        cb = win3.tbl_fv.cellWidget(_row_of("ywsl_time"), 2)
        items = [(cb.itemText(i), cb.itemData(i)) for i in range(cb.count())]
        check("时间下拉里有两条 EOMS 区间项",
              any(d == "__eoms_now__" for _t, d in items)
              and any(d == "__eoms_month__" for _t, d in items), items[-4:])
        idx = [i for i, (_t, d) in enumerate(items) if d == "__eoms_month__"][0]
        cb.setCurrentIndex(idx)
        app.processEvents()
        got_v = win3._fetch_vars[_row_of("ywsl_time")]["value"]
        check("选了「起点=本月第一天」→ 起点换成占位符",
              got_v == "{{本月首日}} 00:00~~{{现在:%Y-%m-%d %H:%M}}"
              "@@ @//minute/", got_v)
        check("粒度后缀没被吃掉", got_v.endswith("@@ @//minute/"), got_v)
        sent_e = fj.body_obj(win3._fetch_items[0], NOW)
        check("真发出去的是「本月 1 号 ～ 现在」",
              sent_e["ywsl_time"]
              == "2026-10-01 00:00~~2026-10-31 10:52@@ @//minute/",
              sent_e.get("ywsl_time"))
        check("同表里的城市/状态没被动",
              sent_e.get("city_name,=") == "青岛"
              and sent_e.get("form_state,in") == "运行中", sent_e)

        win3.close()

        win2.close()
        win.close()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n结果：通过 {PASS} 项，失败 {FAIL} 项")
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
