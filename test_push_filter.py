# -*- coding: utf-8 -*-
"""写入筛选（config.mingdao.push_filter）全链路测试。

覆盖：
  1. 各操作符的判定（等于/包含/不包含/属于/为空/大于…）
  2. 数值与前导零、日期归一、'-' 当空值这些坑
  3. AND / OR 组合与统计
  4. 配置整理、校验、老任务回落
  5. read_detail_rows 额外读「非上传列」
  6. push_detail 只写通过筛选的行，且筛选列不会被当成上传字段
  7. 配置错误时的报错（列不存在 / 启用但没条件 / 全部被筛掉）
  8. 任务文件读写（新键落盘、老任务没有这个键也能跑）
  9. 界面对话框（离屏）：勾选、取条件、回显、校验
"""

import os
import sys
import tempfile
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl

import row_filter as rf
import task_store
import xlsx_recalc

FAILS = []


def chk(name, cond, extra=""):
    if cond:
        print(f"  ✔ {name}")
    else:
        print(f"  ✘ {name}  {extra}")
        FAILS.append(name)


def eq(name, got, want):
    chk(name, got == want, f"得到 {got!r}，期望 {want!r}")


print("1) 操作符语义")


eq("等于-文本", rf.match("长安区", "eq", "长安区"), True)
eq("等于-大小写不敏感", rf.match("ABC", "eq", "abc"), True)
eq("等于-数字与文本", rf.match(3, "eq", "3"), True)
eq("等于-3.0 与 3", rf.match(3.0, "eq", "3"), True)
eq("等于-前导零不能等同", rf.match("0138", "eq", "138"), False)
eq("等于-前导零原文相等", rf.match("0138", "eq", "0138"), True)
eq("不等于", rf.match("雁塔区", "ne", "长安区"), True)
eq("包含", rf.match("已完成处理", "contains", "已完成"), True)
eq("包含-不命中", rf.match("处理中", "contains", "已完成"), False)
eq("不包含-空值算不包含", rf.match("-", "not_contains", "已完成"), True)
eq("不包含-命中则False", rf.match("已完成", "not_contains", "已完成"), False)
eq("以…开头", rf.match("GD-0001", "starts_with", "GD"), True)
eq("以…结尾", rf.match("GD-0001", "ends_with", "01"), True)
eq("属于之一-顿号", rf.match("雁塔区", "in", "长安区、雁塔区"), True)
eq("属于之一-逗号", rf.match("碑林区", "in", "长安区,雁塔区"), False)
eq("不属于", rf.match("碑林区", "not_in", "长安区,雁塔区"), True)
eq("为空-None", rf.match(None, "empty", ""), True)
eq("为空-横杠", rf.match("-", "empty", ""), True)
eq("为空-空格", rf.match("   ", "empty", ""), True)
eq("为空-有值", rf.match("x", "empty", ""), False)
eq("不为空", rf.match("x", "not_empty", ""), True)
eq("大于-数字", rf.match(10, "gt", "2"), True)
eq("大于-文本不参与", rf.match("abc", "gt", "2"), False)
eq("大于-日期", rf.match("2026-01-06", "gt", "2026-01-05"), True)
eq("小于等于", rf.match("2026-01-05", "lte", "2026-01-05"), True)

print("2) 日期与数值归一")
eq("Excel 日期(0点) 等于 纯日期",
   rf.match(datetime(2026, 1, 5, 0, 0), "eq", "2026-01-05"), True)
eq("Excel 日期带时间 等于 时分",
   rf.match(datetime(2026, 1, 5, 9, 30), "eq", "2026-01-05 09:30:00"), True)
eq("斜杠日期", rf.match("2026/1/5", "eq", "2026-01-05"), True)
eq("千分位", rf.match("1,234", "eq", "1234"), True)
eq("float 3.0 文本化", rf.cell_text(3.0), "3")

print("3) AND / OR 组合")
recs = [
    {"区县": "长安区", "状态": "处理中", "编号": "A1"},
    {"区县": "长安区", "状态": "已完成", "编号": "A2"},
    {"区县": "雁塔区", "状态": "处理中", "编号": "A3"},
    {"区县": "", "状态": "-", "编号": "A4"},
]
cfg_and = {"enabled": True, "logic": "and", "conditions": [
    {"column": "区县", "op": "eq", "value": "长安区"},
    {"column": "状态", "op": "not_contains", "value": "已完成"},
]}
kept, stat = rf.filter_records(recs, cfg_and, log=lambda *a: None)
eq("AND 保留条数", len(kept), 1)
eq("AND 留下的是 A1", kept[0]["编号"], "A1")
eq("统计 total/kept/dropped",
   (stat["total"], stat["kept"], stat["dropped"]), (4, 1, 3))
eq("每条命中数", stat["per_condition"], [2, 3])

cfg_or = {"enabled": True, "logic": "or", "conditions": [
    {"column": "区县", "op": "eq", "value": "雁塔区"},
    {"column": "编号", "op": "eq", "value": "A2"},
]}
kept2, _ = rf.filter_records(recs, cfg_or, log=lambda *a: None)
eq("OR 保留条数", len(kept2), 2)
eq("OR 保留 A2/A3", sorted(r["编号"] for r in kept2), ["A2", "A3"])

print("4) 配置整理与校验")
cfg_multi = {"enabled": True, "conditions": [
    {"column": "区县", "op": "eq", "value": "长安区,雁塔区"}]}
eq("等于+多值 → 自动按属于处理", rf.clean_conditions(cfg_multi)[0]["op"], "in")
eq("未启用时 is_enabled False",
   rf.is_enabled({"enabled": False, "conditions": [
       {"column": "区县", "op": "eq", "value": "x"}]}), False)
eq("启用但没条件 → 不算启用",
   rf.is_enabled({"enabled": True, "conditions": []}), False)
eq("空列名的行被跳过",
   rf.clean_conditions({"conditions": [
       {"column": "", "op": "eq", "value": "x"},
       {"column": "区县", "op": "eq", "value": "y"}]})[0]["column"], "区县")
probs = rf.validate({"conditions": [
    {"column": "不存在", "op": "eq", "value": "x"},
    {"column": "区县", "op": "eq", "value": ""},
    {"column": "状态", "op": "unknown_op", "value": "x"}]},
    columns=["区县", "状态"])
eq("校验出 3 个问题", len(probs), 3)
chk("缺少列被报出来", any("不存在" in p for p in probs), probs)
chk("未知条件被报出来", any("unknown_op" in p for p in probs), probs)
chk("值为空被报出来", any("没填" in p for p in probs), probs)
eq("描述文案", rf.describe(cfg_and), "区县 等于 长安区 且 状态 不包含 已完成")

print("5) read_detail_rows 额外列")
SHEET = "明细"
TMP = tempfile.mkdtemp(prefix="qlpf_")
XLSX = os.path.join(TMP, "成品.xlsx")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = SHEET
for i, name in enumerate(["工单编号", "区县", "状态", "工单量"], 1):
    ws.cell(row=1, column=i, value=name)
rows_src = [
    ["GD-001", "长安区", "处理中", 3],
    ["GD-002", "长安区", "已完成", 5],
    ["GD-003", "雁塔区", "处理中", 8],
    ["GD-004", "", "-", 1],
]
for r, row in enumerate(rows_src, 2):
    for c, v in enumerate(row, 1):
        ws.cell(row=r, column=c, value=v)
wb.save(XLSX)

import mingdao_push  # noqa: E402

xlsx_recalc.ensure_cached_values = lambda path, log=print, timeout=600: (True, "")

recs_all = mingdao_push.read_detail_rows(
    XLSX, SHEET, 2, {"工单编号": "c1", "区县": "c2", "工单量": "c3"},
    log=lambda *a: None, extra_cols=["状态"])
eq("读到的行数", len(recs_all), 4)
eq("额外列也读进来了", recs_all[0].get("状态"), "处理中")

try:
    mingdao_push.read_detail_rows(
        XLSX, SHEET, 2, {"工单编号": "c1"}, log=lambda *a: None,
        extra_cols=["不存在的列"])
except Exception as e:
    chk("筛选列缺失时点名「写入筛选」", "写入筛选" in str(e), str(e)[:80])
else:
    chk("筛选列缺失时应报错", False, "没报错")

print("6) push_detail 只写通过筛选的行")


class FakeMd:
    def __init__(self):
        self.rows = []
        self.on_existing = None

    def upsert_rows(self, ws, key_cid, rows, **kw):
        self.rows = rows
        self.on_existing = kw.get("on_existing")
        return {"created": len(rows), "updated": 0, "skipped": 0, "exists": 0}

    def get_worksheet_fields(self, *a, **k):
        return []


fake = FakeMd()
_orig_make = mingdao_push.make_client
mingdao_push.make_client = lambda cfg: fake
try:
    cfg_push = {
        "worksheet_id": "ws1", "key_control_id": "c1",
        "mode": "detail",
        "detail": {"sheet": SHEET, "start_row": 2, "on_existing": "update",
                   "col_map": {"工单编号": "c1", "区县": "c2",
                               "工单量": "c3"}},
        "push_filter": {
            "enabled": True, "logic": "and",
            "conditions": [
                {"column": "区县", "op": "eq", "value": "长安区"},
                {"column": "状态", "op": "not_contains", "value": "已完成"},
            ]},
    }
    msg = mingdao_push.push_detail(cfg_push, XLSX, log=lambda *a: None)
    eq("只写了 1 行", len(fake.rows), 1)
    eq("写的是 GD-001", fake.rows[0]["key"], "GD-001")
    sent = {c["controlId"] for c in fake.rows[0]["controls"]
            if c.get("value") is not None}
    chk("筛选用的「状态」没有当成上传字段", "c_status" not in sent, sent)
    chk("提示里带行数", "1" in msg, msg)

    # 关掉筛选 → 全量写
    cfg_push["push_filter"]["enabled"] = False
    fake.rows = []
    mingdao_push.push_detail(cfg_push, XLSX, log=lambda *a: None)
    eq("关闭筛选后写全部 4 行", len(fake.rows), 4)
    cfg_push["push_filter"]["enabled"] = True

    # 条件全不命中 → 不写入
    cfg_push["push_filter"]["conditions"] = [
        {"column": "区县", "op": "eq", "value": "不存在的区"}]
    fake.rows = []
    msg2 = mingdao_push.push_detail(cfg_push, XLSX, log=lambda *a: None)
    eq("全被筛掉时不调用上传", len(fake.rows), 0)
    chk("全被筛掉时有明确提示", "没有一行符合" in msg2, msg2)

    # 启用但条件空 → 报错
    cfg_push["push_filter"] = {"enabled": True, "conditions": []}
    try:
        mingdao_push.push_detail(cfg_push, XLSX, log=lambda *a: None)
    except Exception as e:
        chk("启用但没条件 → 报错", "没有一条能用" in str(e), str(e)[:60])
    else:
        chk("启用但没条件应报错", False, "没报错")

    # 条件缺值 → 报错
    cfg_push["push_filter"] = {"enabled": True, "conditions": [
        {"column": "区县", "op": "eq", "value": ""}]}
    try:
        mingdao_push.push_detail(cfg_push, XLSX, log=lambda *a: None)
    except Exception as e:
        chk("条件缺值 → 报错", "没填" in str(e), str(e)[:60])
    else:
        chk("条件缺值应报错", False, "没报错")
finally:
    mingdao_push.make_client = _orig_make

print("7) 任务文件读写")
p = os.path.join(TMP, "筛选任务.task.json")
cfg_task = task_store.new_task_data("筛选任务")
cfg_task["mingdao"]["push_filter"] = {
    "enabled": True, "logic": "or",
    "conditions": [{"column": "区县", "op": "contains", "value": "长安"}],
}
task_store.write_task(p, cfg_task)
back = task_store.read_task(p)
eq("落盘并读回 enabled", back["mingdao"]["push_filter"]["enabled"], True)
eq("落盘并读回 logic", back["mingdao"]["push_filter"]["logic"], "or")
eq("落盘并读回条件", back["mingdao"]["push_filter"]["conditions"][0]["op"],
   "contains")
# 老任务没有这个键 → 自动补默认，且不启用
legacy = task_store.new_task_data("老任务")
legacy["mingdao"].pop("push_filter", None)
p2 = os.path.join(TMP, "老任务.task.json")
task_store.write_task(p2, legacy)
back2 = task_store.read_task(p2)
chk("老任务自动补默认", "push_filter" in back2["mingdao"], back2["mingdao"].keys())
eq("老任务默认不启用", rf.is_enabled(back2["mingdao"]["push_filter"]), False)

print("8) 界面对话框（离屏）")
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
from PyQt6.QtWidgets import QApplication  # noqa: E402

app = QApplication.instance() or QApplication([])
import main as app_main  # noqa: E402

dlg = app_main.PushFilterDialog(
    {"enabled": True, "logic": "and", "conditions": [
        {"column": "区县", "op": "eq", "value": "长安区"}]},
    ["工单编号", "区县", "状态"], None)
eq("对话框回显行数", dlg.tbl.rowCount(), 1)
eq("对话框回显列名", dlg.tbl.cellWidget(0, 0).currentText(), "区县")
vals = dlg.values()
eq("values 的 enabled", vals["enabled"], True)
eq("values 的条件数", len(vals["conditions"]), 1)

dlg._add_row("状态", "empty", "")
eq("新增一行", dlg.tbl.rowCount(), 2)
eq("为空条件不要求填值", dlg.values()["conditions"][1]["op"], "empty")
item = dlg.tbl.item(1, 2)
from PyQt6.QtCore import Qt as _Qt  # noqa: E402
chk("为空时值格不可编辑",
    not bool(item.flags() & _Qt.ItemFlag.ItemIsEditable), item.flags())
dlg._del_rows()
eq("删除后剩 1 行", dlg.tbl.rowCount(), 1)

dlg.ck_on.setChecked(False)
eq("取消勾选后 values.enabled", dlg.values()["enabled"], False)
dlg.close()

# 主界面：标签文案 + 配置收集
import task_store as _ts  # noqa: E402

p3 = _ts.task_path("筛选界面任务")
_ts.write_task(p3, _ts.new_task_data("筛选界面任务"))
win = app_main.MainWindow()
win._push_filter = {"enabled": True, "logic": "and", "conditions": [
    {"column": "区县", "op": "eq", "value": "长安区"}]}
win._refresh_push_filter_label()
chk("界面标签显示已启用", "已启用" in win.lbl_push_filter.text(),
    win.lbl_push_filter.text())
collected = win._collect_push_filter()
eq("收集到的条件数", len(collected["conditions"]), 1)
win._push_filter = {"enabled": False, "logic": "or", "conditions": []}
eq("空条件时清空", len(win._collect_push_filter()["conditions"]), 0)

try:
    os.remove(p3)
    os.remove(_ts.launcher_path(p3))
except OSError:
    pass

print("9) 比对时机：生成期剔除 vs 写之前跳过")


class FakeMdWithRows(FakeMd):
    """带「明道云已有数据」的假客户端，用来验比对。"""

    def __init__(self, index_rows):
        super().__init__()
        self._index_rows = index_rows     # {关键值: 手填字段值或 None}

    def fetch_rows_with_index(self, ws, key_cid, value_cid=None, log=print):
        from mingdao_client import _EXISTS
        index = {}
        for k, v in self._index_rows.items():
            index[k] = _EXISTS if value_cid is None else v
        return index, []


# 9.1 生成阶段：apply_at=push 时一行都不删
import pandas as pd  # noqa: E402
import pipeline  # noqa: E402

_df = pd.DataFrame({"工单编号": ["GD-001", "GD-002"],
                    "区县": ["长安区", "雁塔区"]})
_pre_push = {"pull": True, "enabled": True, "apply_at": "push",
             "worksheet_id": "ws1", "remote_control_id": "c1",
             "match_field": "工单编号", "manual_control_id": "c-status"}
_logs = []
_out = pipeline.prefilter_by_remote(_df.copy(), _pre_push, log=_logs.append)
eq("apply_at=push 本地不删行", len(_out), 2)
chk("日志说明只在写入时生效",
    any("只在写入明道云时生效" in m for m in _logs), _logs)

# 9.2 apply_at=generate（老行为）仍会剔除
_pre_gen = dict(_pre_push, apply_at="generate")
_orig_make2 = mingdao_push.make_client
mingdao_push.make_client = lambda cfg: FakeMdWithRows({"GD-001": "已填"})
try:
    _out2 = pipeline.prefilter_by_remote(
        _df.copy(), _pre_gen, log=lambda *a: None)
finally:
    mingdao_push.make_client = _orig_make2
eq("apply_at=generate 仍按老逻辑剔除", list(_out2["工单编号"]), ["GD-002"])

# 9.3 写之前比对：已上报且被人填过的行不写
md_rows = FakeMdWithRows({"GD-001": "已填", "GD-003": None})
mingdao_push.make_client = lambda cfg: md_rows
try:
    cfg_cmp = {
        "worksheet_id": "ws1", "key_control_id": "c1", "mode": "detail",
        "detail": {"sheet": SHEET, "start_row": 2,
                   "col_map": {"工单编号": "c1", "区县": "c2"}},
        "prefilter": {"pull": True, "enabled": True, "apply_at": "push",
                      "match_field": "工单编号",
                      "manual_control_id": "c-status"},
    }
    mingdao_push.push_detail(cfg_cmp, XLSX, log=lambda *a: None)
    keys = [r["key"] for r in md_rows.rows]
    eq("已填过的不写、已建未填的照写", keys, ["GD-002", "GD-003", "GD-004"])

    # 9.4 比对 + 筛选（顺序：先比对，后筛选）
    cfg_both = dict(cfg_cmp)
    cfg_both["push_filter"] = {
        "enabled": True,
        "conditions": [
            {"column": "区县", "op": "eq", "value": "长安区"},
            {"column": "工单编号", "op": "eq", "value": "GD-001"}]}
    md_rows.rows = []
    logs3 = []
    msg3 = mingdao_push.push_detail(cfg_both, XLSX, log=logs3.append)
    eq("筛完只剩已上报的那行 → 一行都不写", len(md_rows.rows), 0)
    chk("两个阶段都跑了（比对在前、筛选在后）",
        any("明道云比对（写之前）" in m for m in logs3)
        and any("写入筛选" in m for m in logs3), logs3)
    chk("提示说明本次没写", "没有写入明道云" in msg3 or "都已上报过" in msg3,
        msg3)
finally:
    mingdao_push.make_client = _orig_make

print()
if FAILS:
    print(f"❌ 失败 {len(FAILS)} 项：" + "、".join(FAILS))
    sys.exit(1)
print("✅ 写入筛选全部通过")
