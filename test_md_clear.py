# -*- coding: utf-8 -*-
"""「清空明道云表」按钮 + 「写入触发明道云工作流」开关 的测试。

功能（2026-11-04）：
1. 界面加「清空这张明道云表的所有行…」按钮 → 确认框（默认焦点在取消）→
   mingdao_push.clear_worksheet 把目标工作表的所有行删光。
2. 现场问题：程序每天更新明道云行，但明道云里「记录新增/更新时」的
   工作流一直不触发 —— 原因是接口 triggerWorkflow 一直传 False。
   加了任务级开关 mingdao.trigger_workflow（② 目标工作表里勾选），
   勾上后 add/edit 请求都带 triggerWorkflow=True。

跑法：python test_md_clear.py   （offscreen，不联网）
"""
import os
import sys
import tempfile

print("Z-START", flush=True)

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import main as app_main
import mingdao_client
import mingdao_push as mp
import notify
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


# 弹窗全部哑掉（.warning/.information 等静态方法）
for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

tmp = tempfile.mkdtemp(prefix="qlmdcl_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

# ================================================================
print("A) clear_worksheet 纯逻辑")


class FakeMd(mingdao_client.MingdaoClient):
    """只实现 clear_worksheet 用到的两个方法。"""

    def __init__(self, rows=None):
        self.rows = list(rows or [])
        self.deleted = []
        self.thorough = None

    def fetch_rows(self, worksheet_id, log=None):
        for r in self.rows:
            yield dict(r)

    def delete_row(self, worksheet_id, row_ids, thorough=False):
        if isinstance(row_ids, str):
            row_ids = [row_ids]
        self.deleted.append(list(row_ids))
        self.thorough = thorough
        kept = set(row_ids)
        self.rows = [r for r in self.rows
                     if (r.get("rowid") or r.get("rowId")) not in kept]
        return {}


MD_CFG = {"app_key": "k", "secret_key": "s", "base_url": "https://x"}
_real_make = mp.make_client


def _patch_client(fake):
    mp.make_client = lambda cfg, **kw: fake


fake = FakeMd([{"rowid": f"r{i:03d}"} for i in range(45)])
_patch_client(fake)
logs = []
rep = mp.clear_worksheet(MD_CFG, "ws1", log=logs.append)
check("45 行全删", len(fake.rows) == 0)
check("分批每批<=20", all(len(c) <= 20 for c in fake.deleted), fake.deleted)
check("删除覆盖所有行",
      sorted(rid for c in fake.deleted for rid in c)
      == [f"r{i:03d}" for i in range(45)])
check("默认进回收站", fake.thorough is False)
check("结果文案带行数", "45" in rep, rep)

fake2 = FakeMd([])
_patch_client(fake2)
rep2 = mp.clear_worksheet(MD_CFG, "ws1", log=lambda *a, **k: None)
check("空表不调删除", fake2.deleted == [])
check("空表文案说明", "没有行" in rep2, rep2)

fake3 = FakeMd([{"rowId": "a"}, {"rowid": "b"}])
_patch_client(fake3)
mp.clear_worksheet(MD_CFG, "ws1", log=lambda *a, **k: None)
got = sorted(rid for c in fake3.deleted for rid in c)
check("rowId/rowid 两种拼法都认", got == ["a", "b"], got)

try:
    mp.clear_worksheet(MD_CFG, "  ", log=lambda *a, **k: None)
    check("空 worksheet 报错", False, "没抛异常")
except mp.MingdaoError:
    check("空 worksheet 报错", True)

fake5 = FakeMd([{"rowid": "x"}])
_patch_client(fake5)
mp.clear_worksheet(MD_CFG, "ws1", log=lambda *a, **k: None, thorough=True)
check("thorough=True 透传", fake5.thorough is True)

mp.make_client = _real_make

# ================================================================
print("B) triggerWorkflow 开关（客户端层）")


def _payloads(client, method, *args, **kw):
    """抓 _request 收到的 payload，看写入请求的 triggerWorkflow 是什么。
    （_fill_controls 会先发一次字段查询，那种请求没有 triggerWorkflow，滤掉）
    """
    sent = []
    client._request = lambda ep, payload=None, **k2: (
        sent.append(payload) or {"data": {}})
    getattr(client, method)(*args, **kw)
    return [p.get("triggerWorkflow") for p in sent
            if isinstance(p, dict) and "triggerWorkflow" in p]


c1 = mingdao_client.MingdaoClient("https://x", "k", "s")
vals = _payloads(c1, "add_row", "ws", [{"controlId": "c", "value": 1}])
check("默认 add_row triggerWorkflow=False", vals == [False], vals)

c2 = mingdao_client.MingdaoClient("https://x", "k", "s", trigger_workflow=True)
vals = _payloads(c2, "edit_row", "ws", "rid", [{"controlId": "c", "value": 1}])
check("构造开 → edit_row True", vals == [True], vals)
vals = _payloads(c2, "add_rows", "ws", [[{"controlId": "c", "value": 1}]])
check("构造开 → add_rows True", vals == [True], vals)
vals = _payloads(c2, "add_row", "ws", [{"controlId": "c", "value": 1}],
                 trigger_workflow=False)
check("显式传 False 能压过默认", vals == [False], vals)

# from_dict 带开关
c3 = mingdao_client.MingdaoClient.from_dict(
    {"app_key": "k", "trigger_workflow": True})
check("from_dict 读 trigger_workflow", c3.trigger_workflow is True)
c4 = mingdao_client.MingdaoClient.from_dict({"app_key": "k"})
check("from_dict 不带默认 False", c4.trigger_workflow is False)

# 显式传 True 压过实例默认 False
c5 = mingdao_client.MingdaoClient("https://x", "k", "s")
vals = _payloads(c5, "add_row", "ws", [{"controlId": "c", "value": 1}],
                 trigger_workflow=True)
check("显式 True 压过默认 False", vals == [True], vals)

# ================================================================
print("C) make_client 任务级覆盖")
md = mp.make_client({"app_key": "k", "trigger_workflow": True})
check("make_client 开", md.trigger_workflow is True)
md = mp.make_client({"app_key": "k"})
check("make_client 不带默认 False", md.trigger_workflow is False)

# 多上传目标 / 定时任务走 target_only 合并：这个开关是**每个目标自己一份**，
# 目标配了就以目标为准（别被顶层/别的目标带跑）。
import stages
m = stages.merge_mingdao({"trigger_workflow": True, "app_key": "k"},
                         {"worksheet_id": "w", "trigger_workflow": False},
                         target_only=True)
check("目标自己的 trigger_workflow 优先",
      m.get("trigger_workflow") is False, m.get("trigger_workflow"))
check("目标没配时不从顶层硬塞（老任务由 normalize_uploads 回落）",
      "trigger_workflow" not in stages.merge_mingdao(
          {"trigger_workflow": True, "app_key": "k"},
          {"worksheet_id": "w"}, target_only=True))

# ================================================================
print("D) 界面：清空按钮 + 工作流开关（落盘/回显/确认框）")

name = "清空测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["template"]["sheets"] = [{"sheet": "通报", "start_col": "A",
                              "columns": [], "formula_cols": [],
                              "formula_template_row": None, "text_cols": [],
                              "full_replace": True, "overwrite_template": False}]
task_store.write_task(path, cfg)

app = QApplication.instance() or QApplication([])
win = app_main.MainWindow(path)

check("清空按钮存在", hasattr(win, "btn_md_clear"))
btn = getattr(win, "btn_md_clear", None)
if btn is not None:
    check("按钮可见", not btn.isHidden())
    check("按钮文字带清空", "清空" in btn.text(), btn.text())
check("工作流开关存在", hasattr(win, "ck_md_trigger"))
check("默认不勾（老行为）",
      not win.ck_md_trigger.isChecked())

# 开关落盘 + 回显
win.ck_md_trigger.setChecked(True)
task_store.write_task(path, win._collect_config())
cfg2 = task_store.read_task(path)
check("trigger_workflow=True 落盘",
      (cfg2.get("mingdao") or {}).get("trigger_workflow") is True,
      (cfg2.get("mingdao") or {}).get("trigger_workflow"))
win2 = app_main.MainWindow(path)
check("重开回显勾上", win2.ck_md_trigger.isChecked())
win2.ck_md_trigger.setChecked(False)
cfg3 = win2._collect_config()
check("取消勾落盘 False",
      (cfg3.get("mingdao") or {}).get("trigger_workflow") is False)
check("_md_client_cfg 也带开关",
      win2._md_client_cfg().get("trigger_workflow") is False)

# ---- 确认框交互：点取消不动手，点确认才起任务
win.ed_md_appkey.setText("0123456789abcdef")     # 过授权检查
win.cmb_ws.addItem("测试表（ws-9）", userData="ws-9")
win.cmb_ws.setCurrentIndex(0)

_state = {"confirm": False, "boxes": []}


def fake_exec(self):
    _state["boxes"].append(self)
    return 0


def fake_clicked(self):
    for b in self.buttons():
        if b.text() == "确认清空":
            if _state["confirm"]:
                return b
        elif b.text() == "取消" and not _state["confirm"]:
            return b
    return self.buttons()[-1]


QMessageBox.exec = fake_exec
QMessageBox.clickedButton = fake_clicked

cleared = {"n": 0, "ws": ""}
ran = {"job": None, "title": ""}


class NetFake(FakeMd):
    def fetch_rows(self, worksheet_id, log=None):
        cleared["n"] += 1
        cleared["ws"] = worksheet_id
        yield {"rowid": "z1"}


net = NetFake()
mp.make_client = lambda cfg, **kw: net
win._run_worker = lambda job, title, **kw: (
    ran.update(job=job, title=title), job(lambda *a, **k: None, None))[1]

# 4a. 点取消 → 不清空
_state["confirm"] = False
win._on_md_clear()
check("点取消不清空", cleared["n"] == 0)
check("点取消不起任务", ran["job"] is None)

# 4b. 确认框内容有表名 + 「所有行」警告
box = _state["boxes"][-1] if _state["boxes"] else None
check("确认框弹过", box is not None)
if box is not None:
    txt = box.text()
    check("确认框带表名", "测试表" in txt, txt)
    check("确认框有所有行警告", "所有行" in txt, txt)

# 4c. 点确认 → 起 Worker 且真删
_state["confirm"] = True
win._on_md_clear()
check("点确认起任务", ran["job"] is not None)
check("任务标题", "清空" in (ran["title"] or ""), ran["title"])
check("真删到了目标表", cleared["n"] == 1 and cleared["ws"] == "ws-9",
      (cleared["n"], cleared["ws"]))

# 4d. 没选工作表 → 提示后直接返回
_state["confirm"] = True
win.cmb_ws.setCurrentIndex(-1)
win.cmb_ws.setEditText("")
ran["job"] = None
nbox = len(_state["boxes"])
win._on_md_clear()
check("没选表不起任务", ran["job"] is None)
check("没选表弹的是提示不是确认框", len(_state["boxes"]) == nbox,
      (nbox, len(_state["boxes"])))

print()
if FAILED:
    print(f"失败 {len(FAILED)} 项：{'、'.join(FAILED)}")
    sys.exit(1)
print(f"全部通过（{_ok} 项）")
