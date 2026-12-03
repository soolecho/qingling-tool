# -*- coding: utf-8 -*-
"""② 原始表预筛：通用条件（列 + 条件 + 值，可多条件）

背景：这一栏原来是写死的三组控件（日期列+范围 / 区县列+名单 / 状态列+名单），
用户要能像「写入筛选」那样自己加列、加任意条件。

覆盖：
  1. from_legacy：老固定字段 → 等价通用条件（升级不丢配置）
  2. apply_filters 新结构：AND / OR / 数值 / 日期 / 包含 / 为空
  3. 老配置跑出来的结果与升级前完全一致
  4. 开关打开但没有有效条件 → 不筛（而不是报错/筛空）
  5. 列名不存在 → PipelineError（不静默全量）
  6. 空表不炸
  7. mask_records 与 filter_records 结果一致
  8. 界面：② 不再有写死的日期/区县/状态控件，只有「设置预筛条件…」
  9. 对话框 scope="source" 的标题/表头与 scope="push" 不同
 10. 保存任务：conditions 落盘、老字段写空；重开能量回来
 11. 老任务（只有老字段）载入界面 → 自动转成条件显示

跑法：python test_source_filter.py
"""
import os
import sys
import tempfile
from datetime import datetime

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pandas as pd

import app_settings
import notify
import row_filter as rf
import task_store
from pipeline import apply_filters, PipelineError

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


def eq(name, got, want):
    check(name, got == want, f"得到 {got!r}，期望 {want!r}")


tmp = tempfile.mkdtemp(prefix="qlsf_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")


def make_df():
    return pd.DataFrame({
        "工单编号": ["A-1", "A-2", "A-3", "A-4", "A-5"],
        "区县": ["长安区", "雁塔区", "长安区", "碑林区", "雁塔区"],
        "状态": ["处理中", "已完成", "已完成", "待处理", "处理中"],
        "归档时间": [datetime(2026, 10, 1), datetime(2026, 10, 3),
                     datetime(2026, 10, 5, 18, 30), datetime(2026, 9, 28),
                     datetime(2026, 10, 9)],
        "工单量": [3, 10, 0, 7, 2],
        "备注": ["急", "", "-", "无", ""],
    })


# ---------------------------------------------------------------- 1
print("1) from_legacy：老固定字段 → 等价通用条件")
legacy = {"date_column": "归档时间", "start_date": "2026-10-01",
          "end_date": "2026-10-05", "county_column": "区县",
          "counties": "长安区,雁塔区", "status_column": "状态",
          "statuses": "已完成"}
conds = rf.from_legacy(legacy)
eq("条数（2 日期 + 1 区县 + 1 状态）", len(conds), 4)
eq("日期下界用 gte", (conds[0]["column"], conds[0]["op"], conds[0]["value"]),
   ("归档时间", "gte", "2026-10-01"))
eq("日期上界用 lte", (conds[1]["op"], conds[1]["value"]), ("lte", "2026-10-05"))
eq("区县用 in", (conds[2]["column"], conds[2]["op"]), ("区县", "in"))
eq("状态用 in", (conds[3]["column"], conds[3]["op"]), ("状态", "in"))

eq("全空 → 没有条件", rf.from_legacy({}), [])
eq("只有列名没值 → 没有条件",
   rf.from_legacy({"county_column": "区县", "counties": ""}), [])
eq("只有开始日期", len(rf.from_legacy(
    {"date_column": "归档时间", "start_date": "2026-10-01"})), 1)
eq("只有结束日期", len(rf.from_legacy(
    {"date_column": "归档时间", "end_date": "2026-10-05"})), 1)

# ---------------------------------------------------------------- 2
print("2) apply_filters 新结构：多条件")
logs = []


def run(df, cfg):
    logs.clear()
    return apply_filters(df, cfg, log=logs.append), list(logs)


cfg_and = {"enabled": True, "logic": "and", "conditions": [
    {"column": "区县", "op": "eq", "value": "长安区"},
    {"column": "状态", "op": "not_contains", "value": "已完成"}]}
out, msgs = run(make_df(), cfg_and)
eq("AND 两条件", list(out["工单编号"]), ["A-1"])
check("日志说明筛掉几行", any("筛掉 4 行" in m for m in msgs), msgs)

cfg_or = {"enabled": True, "logic": "or", "conditions": [
    {"column": "区县", "op": "eq", "value": "长安区"},
    {"column": "状态", "op": "eq", "value": "待处理"}]}
out, _ = run(make_df(), cfg_or)
eq("OR 两条件", list(out["工单编号"]), ["A-1", "A-3", "A-4"])

cfg_num = {"enabled": True, "logic": "and", "conditions": [
    {"column": "工单量", "op": "gte", "value": "3"}]}
out, _ = run(make_df(), cfg_num)
eq("数值大于等于", list(out["工单编号"]), ["A-1", "A-2", "A-4"])

cfg_date = {"enabled": True, "logic": "and", "conditions": [
    {"column": "归档时间", "op": "gte", "value": "2026-10-01"},
    {"column": "归档时间", "op": "lte", "value": "2026-10-05"}]}
out, _ = run(make_df(), cfg_date)
eq("日期区间含当天（10-05 18:30 也算）",
   list(out["工单编号"]), ["A-1", "A-2", "A-3"])

cfg_empty = {"enabled": True, "logic": "and", "conditions": [
    {"column": "备注", "op": "empty", "value": ""}]}
out, _ = run(make_df(), cfg_empty)
eq("为空（含 '-' 占位）", list(out["工单编号"]), ["A-2", "A-3", "A-5"])

cfg_in = {"enabled": True, "logic": "and", "conditions": [
    {"column": "区县", "op": "in", "value": "长安区、碑林区"}]}
out, _ = run(make_df(), cfg_in)
eq("属于之一（中文顿号分隔）", list(out["工单编号"]), ["A-1", "A-3", "A-4"])

# ---------------------------------------------------------------- 3
print("3) 老配置：结果与升级前的老逻辑一致")
old_cfg = {"enabled": True, "date_column": "归档时间",
           "start_date": "2026-10-01", "end_date": "2026-10-05",
           "county_column": "区县", "counties": "长安区,雁塔区",
           "status_column": "状态", "statuses": "处理中,已完成"}
out, msgs = run(make_df(), old_cfg)
eq("老配置筛出的行", list(out["工单编号"]), ["A-1", "A-2", "A-3"])
check("日志提示已自动转换", any("转成" in m and "通用条件" in m for m in msgs), msgs)

only_date = {"enabled": True, "date_column": "归档时间",
             "start_date": "2026-10-03", "end_date": ""}
out, _ = run(make_df(), only_date)
eq("老配置只有开始日期", list(out["工单编号"]), ["A-2", "A-3", "A-5"])

# ---------------------------------------------------------------- 4
print("4) 开关打开但没有有效条件 → 不筛")
out, msgs = run(make_df(), {"enabled": True, "conditions": []})
eq("行数不变", len(out), 5)
check("日志说明不筛", any("没有有效条件" in m for m in msgs), msgs)

out, msgs = run(make_df(), {"enabled": True, "logic": "and", "conditions": [
    {"column": "", "op": "eq", "value": ""}]})
eq("空行条件也不算数", len(out), 5)

out, msgs = run(make_df(), {"enabled": False, "conditions": [
    {"column": "区县", "op": "eq", "value": "长安区"}]})
eq("开关关着 → 全量", len(out), 5)
check("日志说明未启用", any("未启用" in m for m in msgs), msgs)

# ---------------------------------------------------------------- 5
print("5) 条件写错 → 直接报错，不静默全量")
try:
    run(make_df(), {"enabled": True, "conditions": [
        {"column": "不存在的列", "op": "eq", "value": "x"}]})
except PipelineError as e:
    check("列不存在报 PipelineError", "不存在" in str(e), str(e))
else:
    check("列不存在报 PipelineError", False, "居然没报错")

try:
    run(make_df(), {"enabled": True, "conditions": [
        {"column": "区县", "op": "eq", "value": ""}]})
except PipelineError:
    check("值为空报 PipelineError", True)
else:
    check("值为空报 PipelineError", False, "居然没报错")

# ---------------------------------------------------------------- 6
print("6) 空表不炸")
out, _ = run(make_df().iloc[0:0], cfg_and)
eq("空表进空表出", len(out), 0)

# ---------------------------------------------------------------- 7
print("7) mask_records 与 filter_records 一致")
recs = make_df().to_dict("records")
mask, stat = rf.mask_records(recs, cfg_and)
kept, stat2 = rf.filter_records(recs, cfg_and, log=lambda *a: None)
eq("mask 长度", len(mask), 5)
eq("保留行一致", [r["工单编号"] for r, m in zip(recs, mask) if m],
   [r["工单编号"] for r in kept])
eq("统计一致", (stat["kept"], stat["dropped"]), (stat2["kept"], stat2["dropped"]))
check("mask 是布尔", all(isinstance(m, bool) for m in mask), mask)

# ---------------------------------------------------------------- 8
print("8) 界面：② 不再有写死的日期/区县/状态控件")
from PyQt6.QtWidgets import QApplication

import main as app_main

app = QApplication.instance() or QApplication([])

name = "预筛界面测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
task_store.write_task(path, cfg)

w = app_main.MainWindow(path)
w.show()
app.processEvents()

check("有「设置预筛条件…」按钮", hasattr(w, "btn_filter_edit"),
      dir(w)[:5])
check("没有日期列输入框（旧控件已移除）", not hasattr(w, "ed_date_col"))
check("没有区县输入框（旧控件已移除）", not hasattr(w, "ed_counties"))
check("没有状态输入框（旧控件已移除）", not hasattr(w, "ed_statuses"))
check("没有日期选择器（旧控件已移除）", not hasattr(w, "de_start"))
check("条件状态标签存在", hasattr(w, "lbl_filter_cond"))
check("默认关闭时标签灰", "#888" in w.lbl_filter_cond.styleSheet(),
      w.lbl_filter_cond.styleSheet())
check("默认未设条件文案", "全部行都会参与生成" in w.lbl_filter_cond.text(),
      w.lbl_filter_cond.text())

# 开关联动：关着时按钮不可点，打开后可用
check("关闭时按钮禁用", not w.btn_filter_edit.isEnabled())
w.ck_filter_on.setChecked(True)
app.processEvents()
check("打开后按钮可用", w.btn_filter_edit.isEnabled())

# ---------------------------------------------------------------- 9
print("9) 对话框 scope=source 与 push 的文案不同")
dlg_src = app_main.PushFilterDialog(
    {"enabled": True, "conditions": [{"column": "区县", "op": "eq",
                                      "value": "长安区"}]},
    ["区县", "状态"], w, scope="source")
check("标题是原始表预筛", "原始表预筛" in dlg_src.windowTitle(),
      dlg_src.windowTitle())
check("勾选文案讲原始表", "原始表全量下行" in dlg_src.ck_on.text(),
      dlg_src.ck_on.text())
check("表头列名是原始表列名",
      dlg_src.tbl.horizontalHeaderItem(0).text() == "原始表列名",
      dlg_src.tbl.horizontalHeaderItem(0).text())

dlg_push = app_main.PushFilterDialog({}, ["区县"], w, scope="push")
check("标题仍是写入筛选", "写入筛选" in dlg_push.windowTitle(),
      dlg_push.windowTitle())
check("表头列名仍是成品表列名",
      dlg_push.tbl.horizontalHeaderItem(0).text() == "成品表列名",
      dlg_push.tbl.horizontalHeaderItem(0).text())
check("默认 scope 也是 push",
      app_main.PushFilterDialog({}, [], w).tbl.horizontalHeaderItem(0).text()
      == "成品表列名")

# 对话框确认后要能把条件带回主窗口
dlg_src.ck_on.setChecked(True)
vals = dlg_src.values()
eq("values() 带回条件", vals["conditions"][0]["column"], "区县")
eq("values() 带回 logic", vals.get("logic"), "and")
check("values() 带回启用状态", vals.get("enabled") is True)

# ---------------------------------------------------------------- 10
print("10) 保存任务：conditions 落盘、老字段写空")
w._source_filter = {"enabled": True, "logic": "or", "conditions": [
    {"column": "区县", "op": "in", "value": "长安区,雁塔区"},
    {"column": "工单量", "op": "gt", "value": "5"}]}
w.ck_filter_on.setChecked(True)
w._on_task_save()
app.processEvents()

back = task_store.read_task(path)
f = back.get("filter") or {}
eq("落盘 conditions 条数", len(f.get("conditions") or []), 2)
eq("落盘 logic", f.get("logic"), "or")
check("落盘 enabled", f.get("enabled") is True)
eq("老 date_column 写空", f.get("date_column"), "")
eq("老 counties 写空", f.get("counties"), "")
eq("老 statuses 写空", f.get("statuses"), "")

# 重开界面能读回来
w2 = app_main.MainWindow(path)
w2.show()
app.processEvents()
eq("重开读回条件条数", len((w2._source_filter or {}).get("conditions") or []), 2)
check("重开读回开关", w2.ck_filter_on.isChecked())
check("重开标签显示已启用", "已启用" in w2.lbl_filter_cond.text(),
      w2.lbl_filter_cond.text())
check("标签绿色", "#0a7d32" in w2.lbl_filter_cond.styleSheet(),
      w2.lbl_filter_cond.styleSheet())

# ---------------------------------------------------------------- 11
print("11) 老任务（只有老字段）载入 → 自动转成条件")
name_old = "老预筛任务"
path_old = task_store.task_path(name_old)
cfg_old = task_store.new_task_data(name_old)
cfg_old["filter"] = {
    "enabled": True, "date_column": "归档时间",
    "start_date": "2026-10-01", "end_date": "2026-10-05",
    "county_column": "区县", "counties": "长安区",
    "status_column": "状态", "statuses": "已完成"}
task_store.write_task(path_old, cfg_old)

w3 = app_main.MainWindow(path_old)
w3.show()
app.processEvents()
conds3 = (w3._source_filter or {}).get("conditions") or []
eq("老配置转成 4 条条件", len(conds3), 4)
check("开关保持打开", w3.ck_filter_on.isChecked())
check("标签显示已启用", "已启用" in w3.lbl_filter_cond.text(),
      w3.lbl_filter_cond.text())
check("条件里含 gte 日期", any(c["op"] == "gte" for c in conds3), conds3)
check("条件里含 in 区县", any(c["column"] == "区县" and c["op"] == "in"
                              for c in conds3), conds3)

# 存一次之后老字段被清空，只剩 conditions（不重复应用）
w3._on_task_save()
app.processEvents()
f3 = task_store.read_task(path_old).get("filter") or {}
eq("保存后老字段清空", (f3.get("date_column"), f3.get("counties")),
   ("", ""))
eq("保存后条件仍在", len(f3.get("conditions") or []), 4)

# 同一份配置再跑一次流水线筛选，结果不变（不会因为转换而多筛）
# 这份老配置是：归档时间 10-01~10-05 + 区县=长安区 + 状态=已完成
#   A-1 长安区/处理中 → 状态不符；A-3 长安区/已完成/10-05 18:30 → 保留
out3, _ = run(make_df(), f3)
eq("转换后再跑，结果与老逻辑一致",
   list(out3["工单编号"]), ["A-3"])

# ---------------------------------------------------------------- 12
print("12) 压缩包模式下也能读到列名（不用先解压）")
import io
import zipfile

import openpyxl


def make_xlsx_bytes(cols):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(list(cols))
    ws.append(["x"] * len(cols))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


xlsx_bytes = make_xlsx_bytes(["工单编号", "区县", "归档时间", "处理状态"])

plain_zip = os.path.join(tmp, "普通包.zip")
with zipfile.ZipFile(plain_zip, "w") as z:
    z.writestr("导出/主表.xlsx", xlsx_bytes)
    z.writestr("导出/说明.txt", "无关文件")

cols = w._read_zip_header(plain_zip)
eq("普通 zip 读到 4 个列名", len(cols), 4)
check("列名内容正确", "归档时间" in cols, cols)

empty_zip = os.path.join(tmp, "没有表格.zip")
with zipfile.ZipFile(empty_zip, "w") as z:
    z.writestr("readme.txt", "只有文本")
eq("zip 里没有表格 → 空列表", w._read_zip_header(empty_zip), [])

try:
    import pyzipper
    enc_zip = os.path.join(tmp, "加密包.zip")
    with pyzipper.AESZipFile(enc_zip, "w",
                             compression=pyzipper.ZIP_DEFLATED,
                             encryption=pyzipper.WZ_AES) as z:
        z.setpassword(b"1234")
        z.writestr("主表.xlsx", xlsx_bytes)

    w.ed_pwd.setText("1234")
    eq("加密 zip + 正确密码能读", len(w._read_zip_header(enc_zip)), 4)
    w.ed_pwd.setText("错的密码")
    eq("密码错 → 空列表（不抛异常）", w._read_zip_header(enc_zip), [])
    w.ed_pwd.setText("")
    eq("没填密码 → 空列表", w._read_zip_header(enc_zip), [])
except ImportError:
    print("  (跳过加密包：没装 pyzipper)")

csv_zip = os.path.join(tmp, "csv包.zip")
with zipfile.ZipFile(csv_zip, "w") as z:
    z.writestr("家客工单.csv", "区县,状态,工单量\n长安区,已完成,3\n".encode("gbk"))
cols_csv = w._read_zip_header(csv_zip)
eq("zip 里的 gbk csv 也能读", len(cols_csv), 3)
check("gbk csv 列名没乱码", cols_csv[:2] == ["区县", "状态"], cols_csv)

# ---------------------------------------------------------------- 结果
for p in (path, path_old):
    try:
        os.remove(p)
    except OSError:
        pass
    try:
        os.remove(task_store.launcher_path(p))
    except OSError:
        pass
w.close()
w2.close()
w3.close()

print()
if _fail:
    print(f"✘ {_fail} 项失败，{_ok} 项通过")
    sys.exit(1)
print(f"✔ 全部 {_ok} 项通过")
