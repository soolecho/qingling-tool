# -*- coding: utf-8 -*-
"""「② 原始表预筛 → 删除列」测试（2026-11-05）。

需求：源表里有些列用不上（导出表自带的序号、内部备注…），想让它们
**不进成品表**，也别写进明道云。这个设置跟着每个数据段（源表）走。

设计要点（用户明确要求）：
  * 「删除列」和「原始表预筛」是**同级的两步** —— 都作用在源表上、
    都在写模板之前，但**各有一个独立开关**（预筛筛行、删列删列）；
  * 配置存在 ``段.filter.drop_enabled / drop_cols``；
  * 位置：源表预筛之后、列映射校验之前 —— 筛选条件可以用到被删的列，
    而「全列写入」的 sheet 拿到的 required 是删列后的表头；
  * 写法：列名（同名全删）/ ``列名#2``（只删第 2 个）/ 列字母（B = 第 2 列）；
  * 删不到的列只警告，不让整次生成失败。

跑法：python test_drop_cols.py   （offscreen，不联网）
"""
import os
import sys
import tempfile

print("Z-START", flush=True)

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pandas as pd
from PyQt6.QtWidgets import QApplication, QDialog, QMessageBox

import app_settings
import main as app_main
import notify
import pipeline
import stages
import task_store

_ok = _fail = 0
FAILED = []


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        FAILED.append(name)
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

tmp = tempfile.mkdtemp(prefix="qldrop_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

_LOGS = []


def alog(*a):
    _LOGS.append(" ".join(str(x) for x in a))


def _f(*cols):
    """只开「删除列」的 filter 配置（预筛行不开）。"""
    return {"enabled": False, "drop_enabled": True, "drop_cols": list(cols)}


def _df_dup():
    """5 列，其中「备注」重名两次（pandas 允许重复列名）。"""
    return pd.DataFrame([[1, "A1", "长安", "x", "p"],
                         [2, "A2", "雁塔", "y", "q"]],
                        columns=["序号", "工单号", "区县", "备注", "备注"])


# ================================================================
print("A) drop_columns 纯逻辑")

df = pd.DataFrame({"序号": [1], "工单号": ["A"], "备注": ["n"]})
out, dropped = pipeline.drop_columns(df, {"enabled": False}, log=alog)
check("什么开关都没开 → 原样返回（同一个对象）", out is df and dropped == [])

out, _ = pipeline.drop_columns(df, {"drop_enabled": False,
                                    "drop_cols": ["序号"]}, log=alog)
check("只配了列、开关没开 → 不删", list(out.columns) == ["序号", "工单号", "备注"],
      list(out.columns))

out, _ = pipeline.drop_columns(df, _f(), log=alog)
check("开关开了但没列 → 不删", out is df)

out, dropped = pipeline.drop_columns(df, _f("序号"), log=alog)
check("按列名删", list(out.columns) == ["工单号", "备注"], list(out.columns))
check("返回删掉的列名", dropped == ["序号"], dropped)

df2 = pd.DataFrame({"序号": [1], "工单号": ["A"], "备注": ["n"]})
out, _ = pipeline.drop_columns(df2, _f("B"), log=alog)
check("按列字母删（B=第2列）", list(out.columns) == ["序号", "备注"],
      list(out.columns))

# 删列跟行筛选互不干扰：预筛开着、删列开着，行数由预筛决定
df_s = pd.DataFrame({"区县": ["长安", "雁塔"], "备注": ["x", "y"]})
kept = pipeline.apply_filters(df_s, {
    "enabled": True, "logic": "and",
    "conditions": [{"column": "区县", "op": "eq", "value": "长安"}]}, log=alog)
out, _ = pipeline.drop_columns(kept, _f("备注"), log=alog)
check("先筛行后删列：行数不变、列少了",
      len(out) == 1 and list(out.columns) == ["区县"], (len(out), list(out.columns)))

# 重名列
df3 = _df_dup()
check("测试表确实是重名", list(df3.columns).count("备注") == 2, list(df3.columns))
out, dropped = pipeline.drop_columns(df3, _f("备注"), log=alog)
check("纯名：同名两列一起删", list(out.columns) == ["序号", "工单号", "区县"],
      list(out.columns))
check("纯名：dropped 记两条", dropped == ["备注", "备注"], dropped)

df4 = _df_dup()
out, dropped = pipeline.drop_columns(df4, _f("备注#2"), log=alog)
check("列名#2：只删第 2 个同名",
      list(out.columns) == ["序号", "工单号", "区县", "备注"], list(out.columns))
check("列名#2：dropped 一条", dropped == ["备注"], dropped)

df5 = _df_dup()
out, dropped = pipeline.drop_columns(df5, _f("备注#9"), log=alog)
check("超出同名个数 → 忽略不报错", len(out.columns) == 5 and dropped == [],
      list(out.columns))

out, dropped = pipeline.drop_columns(df5, _f("根本没有这列"), log=alog)
check("找不到列 → 原样返回", out is df5 and dropped == [])
check("找不到列有警告", any("找不到列" in x for x in _LOGS), _LOGS[-2:])

df6 = pd.DataFrame({"A": [1], "B": [2]})
out, dropped = pipeline.drop_columns(df6, _f("A", "B"), log=alog)
check("全删光：剩 0 列且给出提示",
      len(out.columns) == 0 and any("删光" in x for x in _LOGS))

df7 = pd.DataFrame({"A": [1, 2, 3], "B": [4, 5, 6]})
out, _ = pipeline.drop_columns(df7, _f("A"), log=alog)
check("只删列不改行数", len(out) == 3)

# ================================================================
print("B) 与列映射校验的配合（缺列提示点名「删除列」）")

df8 = pd.DataFrame({"序号": [1], "工单号": ["A"]})
out, dropped = pipeline.drop_columns(df8, _f("序号"), log=alog)
try:
    pipeline.map_and_validate(out, {}, ["序号", "工单号"], log=alog,
                              dropped=dropped)
    check("缺列应当报错", False)
except pipeline.PipelineError as e:
    msg = str(e)
    check("缺列报错照旧", "缺少 1 个必需列" in msg, msg)
    check("提示里点名是「删除列」删的",
          "删除列" in msg and "序号" in msg, msg)

# 老行为：不传 dropped 时错误信息跟以前一字不差
try:
    pipeline.map_and_validate(df8, {}, ["序号"], log=alog)
    check("不传 dropped 不报错", True)
except pipeline.PipelineError:
    check("不传 dropped 不报错", False)

# 列重命名后也能对上（column_map 的源列名 → 目标列名）
df9 = pd.DataFrame({"序号": [1], "单号": ["A"]})
out, dropped = pipeline.drop_columns(df9, _f("序号"), log=alog)
try:
    pipeline.map_and_validate(out, {"单号": "工单号"}, ["工单号"], log=alog,
                              dropped=dropped)
    check("删的列没被用到 → 正常通过", True)
except pipeline.PipelineError as e:
    check("删的列没被用到 → 正常通过", False, str(e))

# ================================================================
print("C) 界面：两个独立开关 / 落盘 / 回显")

name = "删除列测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["template"]["sheets"] = [{
    "sheet": "通报", "start_col": "A", "columns": [], "formula_cols": [],
    "formula_template_row": None, "text_cols": [],
    "full_replace": True, "overwrite_template": False}]
cfg["filter"]["drop_enabled"] = True
cfg["filter"]["drop_cols"] = ["序号", "备注#2"]
cfg["filter"]["enabled"] = False        # 预筛开关故意关着
task_store.write_task(path, cfg)

app = QApplication.instance() or QApplication([])
win = app_main.MainWindow(path)

check("有「启用删除列」勾选框", hasattr(win, "ck_drop_on"))
check("回显：开关是勾上的", win.ck_drop_on.isChecked())
check("有「设置要删除的列…」按钮", hasattr(win, "btn_drop_cols"))
check("按钮文字", "删除" in win.btn_drop_cols.text(), win.btn_drop_cols.text())
check("回显已配的列",
      "序号" in win.lbl_drop_cols.text()
      and "备注#2" in win.lbl_drop_cols.text(), win.lbl_drop_cols.text())
check("预筛开关是关着的（两个开关互不影响）", not win.ck_filter_on.isChecked())

c1 = win._collect_config()
f1 = c1.get("filter") or {}
check("落盘 drop_enabled=True", f1.get("drop_enabled") is True)
check("落盘 drop_cols", f1.get("drop_cols") == ["序号", "备注#2"],
      f1.get("drop_cols"))
check("落盘时预筛仍然关着", f1.get("enabled") is False)

# 取消勾选 → 配置还在，但开关关了
win.ck_drop_on.setChecked(False)
f2 = win._collect_config().get("filter") or {}
check("取消启用后 drop_enabled=False", f2.get("drop_enabled") is False)
check("取消启用后列配置还留着（下次勾上不用重选）",
      f2.get("drop_cols") == ["序号", "备注#2"], f2.get("drop_cols"))
check("未启用时小字提示未启用", "未启用" in win.lbl_drop_cols.text(),
      win.lbl_drop_cols.text())

# 勾上但一列都没选 → 明确提示
win.ck_drop_on.setChecked(True)
win._source_filter["drop_cols"] = []
win._refresh_drop_cols_label()
check("勾了但没选列 → 提示「还没选」",
      "还没选" in win.lbl_drop_cols.text(), win.lbl_drop_cols.text())

# 空配置时的小字
w2cfg = task_store.new_task_data("空删除列")
w2cfg["template"]["sheets"] = cfg["template"]["sheets"]
p2 = task_store.task_path("空删除列")
task_store.write_task(p2, w2cfg)
w2 = app_main.MainWindow(p2)
check("默认不启用", not w2.ck_drop_on.isChecked())
check("默认落的 drop_cols 是空列表",
      (w2._collect_config().get("filter") or {}).get("drop_cols") == [])

# ---- 勾选器流程（patch 掉弹窗，走真实转换逻辑）
win._source_headers = lambda: ["序号", "工单号", "区县", "备注", "备注"]


class FakePicker:
    def __init__(self, *a, **kw):
        pass

    def exec(self):
        return QDialog.DialogCode.Accepted

    def picked(self):
        return ["序号", "备注@E"]      # E=第5列 → 备注里第 2 个


_real_picker = app_main.ColumnPicker
app_main.ColumnPicker = FakePicker
try:
    win._on_edit_drop_cols()
finally:
    app_main.ColumnPicker = _real_picker

got = win._source_filter.get("drop_cols")
check("勾选结果：序号 + 备注#2", got == ["序号", "备注#2"], got)
check("重名按列字母钉成 #N",
      win._drop_key_by_letter(["序号", "备注", "备注"], "C", "备注") == "备注#2")
check("不重名时不加 #N",
      win._drop_key_by_letter(["序号", "备注"], "B", "备注") == "备注")

# 点「设置预筛条件」不能把删列配置清掉（同一份 dict 里）
class FakeFilterDlg:
    def __init__(self, *a, **kw):
        pass

    def exec(self):
        return QDialog.DialogCode.Accepted

    def values(self):
        return {"enabled": True, "logic": "and",
                "conditions": [{"column": "区县", "op": "eq", "value": "长安"}]}


_real_fdlg = app_main.PushFilterDialog
app_main.PushFilterDialog = FakeFilterDlg
try:
    win._on_edit_source_filter()
finally:
    app_main.PushFilterDialog = _real_fdlg

check("改预筛条件后删列还在",
      win._source_filter.get("drop_cols") == ["序号", "备注#2"],
      win._source_filter.get("drop_cols"))
win.ck_drop_on.setChecked(True)
f3 = win._collect_config().get("filter") or {}
check("预筛条件本身也生效了", f3.get("enabled") is True)
check("删列开关也是开的", f3.get("drop_enabled") is True)

# ================================================================
print("D) 每个数据段各一份（互不串）")

cfg2 = task_store.new_task_data("多段删除列")
cfg2["template"]["sheets"] = [{
    "sheet": "通报", "start_col": "A", "columns": [], "formula_cols": [],
    "formula_template_row": None, "text_cols": [],
    "full_replace": True, "overwrite_template": False}]
base = stages.stage_from_flat(cfg2)
s1 = dict(base, name="段1",
          filter=dict(cfg2["filter"], drop_enabled=True, drop_cols=["序号"]))
s2 = dict(base, name="段2",
          filter=dict(cfg2["filter"], drop_enabled=True, drop_cols=["备注"]))
cfg2["stages"] = [s1, s2]
cfg2["_stage_index"] = 0
# 真实流程里 _collect_config 会同步写顶层镜像，这里照做
stages.apply_stage_to_flat(cfg2, s1)
p3 = task_store.task_path("多段删除列")
task_store.write_task(p3, cfg2)

w3 = app_main.MainWindow(p3)
check("段1 显示自己的删除列", "序号" in w3.lbl_drop_cols.text(),
      w3.lbl_drop_cols.text())
# 段下拉连的是 activated（只有真人操作才发），代码里得直接走处理函数
w3._on_stage_selected(1)
app.processEvents()
check("切到段2 显示它自己的", "备注" in w3.lbl_drop_cols.text()
      and "序号" not in w3.lbl_drop_cols.text(), w3.lbl_drop_cols.text())
c3 = w3._collect_config()
check("段2 落盘是备注",
      (((c3.get("stages") or [])[1] or {}).get("filter") or {})
      .get("drop_cols") == ["备注"],
      ((c3.get("stages") or [])[1] or {}).get("filter"))

# ================================================================
print("E) 端到端：真跑流水线，成品表里确实没有那几列")

import copy
import io
import shutil
import zipfile

from openpyxl import Workbook, load_workbook

from defaults import DEFAULT_CONFIG

_etmp = tempfile.mkdtemp(prefix="qldrope2e_")
try:
    # 源表比模板多一列「序号」（导出表最常见），还有一列内部备注
    _csv = os.path.join(_etmp, "data.csv")
    with io.open(_csv, "w", encoding="gbk", newline="") as f:
        f.write("序号,区县,工单编号,内部备注\n"
                "1,市南,GD-001,不看\n"
                "2,市北,GD-002,不看\n")
    _zdir = os.path.join(_etmp, "zips")
    os.makedirs(_zdir, exist_ok=True)
    _zp = os.path.join(_zdir, "pack.zip")
    with zipfile.ZipFile(_zp, "w") as z:
        z.write(_csv, "data.csv")

    _wb = Workbook()
    _ws = _wb.active
    _ws.title = "测试表"
    for i, c in enumerate(["区县", "工单编号", "装维人员姓名"], 1):
        _ws.cell(row=1, column=i, value=c)
    _tpl = os.path.join(_etmp, "模板.xlsx")
    _wb.save(_tpl)

    def _run(filter_cfg, tag):
        cfg = copy.deepcopy(DEFAULT_CONFIG)
        cfg["zip"].update({"mode": "file", "path": _zp, "min_age_sec": 0})
        cfg["template"].update({
            "path": _tpl, "engine": "xml",
            "output_dir": os.path.join(_etmp, "out_" + tag),
            "sheets": [{"sheet": "测试表", "start_col": "A", "columns": [],
                        "formula_cols": [], "formula_template_row": None,
                        "text_cols": [], "full_replace": True,
                        "overwrite_template": False}],
        })
        cfg["images"] = []
        cfg["filter"] = filter_cfg
        cfg["mingdao"]["prefilter"] = {"pull": False}
        lines = []
        res = pipeline.run_pipeline(cfg, log=lines.append)
        wb = load_workbook(res["output_xlsx"])
        ws = wb["测试表"]
        hdr = [ws.cell(row=1, column=c).value for c in range(1, 6)]
        wb.close()
        return res, hdr, lines

    res0, hdr0, _ = _run({"enabled": False}, "off")
    check("对照：不开删除列 → 序号也写进成品表",
          hdr0[0] == "序号", hdr0)
    check("对照：行数 2", res0.get("row_count") == 2, res0.get("row_count"))

    res1, hdr1, lines1 = _run(
        {"enabled": False, "drop_enabled": True,
         "drop_cols": ["序号", "内部备注"]}, "on")
    check("开了删除列 → 序号被去掉，首列变成区县",
          hdr1[0] == "区县", hdr1)
    check("开了删除列 → 第三列是装维人员姓名",
          hdr1[2] == "装维人员姓名", hdr1)
    check("开了删除列 → 第四列没有内部备注",
          hdr1[3] in (None, ""), hdr1)
    check("删列不影响行数", res1.get("row_count") == 2, res1.get("row_count"))
    check("日志里有「删除列」那一行",
          any("删除列" in x for x in lines1),
          [x for x in lines1 if "删除列" in x][-2:])

    # 预筛 + 删列同时开：各管各的
    res2, hdr2, _ = _run(
        {"enabled": True, "logic": "and",
         "conditions": [{"column": "区县", "op": "eq", "value": "市南"}],
         "drop_enabled": True, "drop_cols": ["序号"]}, "both")
    check("两个开关同开：行按预筛只剩 1 行",
          res2.get("row_count") == 1, res2.get("row_count"))
    check("两个开关同开：列按删列去掉序号",
          hdr2[0] == "区县", hdr2)
finally:
    shutil.rmtree(_etmp, ignore_errors=True)

# ================================================================
print(f"\n通过 {_ok} 项，失败 {_fail} 项")
if FAILED:
    print("失败项：")
    for f in FAILED:
        print("  -", f)
print("Z-DONE")
sys.exit(1 if _fail else 0)
