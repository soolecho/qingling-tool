# -*- coding: utf-8 -*-
"""
「目标工作表」回显回归（offscreen，不联网）。

覆盖的问题：载入任务时工作表框只显示裸 ID、甚至看着是空的，
必须点「加载工作表」才认得出来。更重要的是：点加载失败时下拉会被清空，
随后点「保存任务」就把 worksheet_id 写成空，定时跑直接报「未选择目标工作表」。

验证点：
1. 存了表名 → 载入任务直接显示「表名（ID）」，_ws_id 仍是 ID；
2. 只存了 ID → 显示 ID，不显示空；
3. 什么都没存 → 框为空、_ws_id 为空串（不会把占位文字当 ID）；
4. 保存任务时 worksheet_name 落盘；
5. 加载工作表接口返回空 → 原选择保留，保存后 worksheet_id 还在（核心回归）；
6. 加载成功但原 ID 不在列表里 → 不瞎跳，保留手填值并提示；
7. 加载成功且原 ID 在列表里 → 选回原来那张，显示变成「表名（ID）」；
8. 手改编辑框 → _ws_id 取手填值，不被旧选中项的 data 覆盖。

跑法： python test_ws_reload_ui.py
"""
import json
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import main as app_main
import mingdao_push
import notify
import task_store

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


# ---------------------------------------------------------------- 环境隔离
tmp = tempfile.mkdtemp(prefix="wsui_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "settings.json")
os.makedirs(task_store.TASKS_DIR, exist_ok=True)

for fn in ("information", "warning", "critical", "question"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

app = QApplication([])

# ---------------------------------------------------------------- 假客户端
class FakeMd:
    """list_worksheets 返回什么由 cases 里塞。"""

    def __init__(self, sheets):
        self.sheets = sheets
        self.calls = []

    def list_worksheets(self):
        self.calls.append("list")
        return list(self.sheets)

    def get_worksheet_fields(self, wid, refresh=False):
        self.calls.append(("fields", wid))
        return []

    def get_views(self, wid):
        return []

    def get_view_id(self, wid):
        return ""


def install_fake(sheets):
    fake = FakeMd(sheets)
    mingdao_push.make_client = lambda cfg: fake
    return fake


def make_win(tag, md_patch):
    name = f"工作表回显-{tag}"
    path = task_store.task_path(name)
    cfg = task_store.new_task_data(name)
    cfg["mingdao"].update(md_patch)
    task_store.write_task(path, cfg)
    win = app_main.MainWindow(path)
    win._run_worker = _sync_worker_for(win)
    # 授权检查过掉（不然点加载会先弹「请填 AppKey」）
    win.ed_md_appkey.setText("0123456789abcdef")
    win.ed_md_base.setText("http://127.0.0.1:1/nocode/api")
    win._doc_real_cfg = win._md_client_cfg
    win._md_client_cfg = lambda: {}
    return win, path


def _sync_worker_for(win):
    """把后台线程改成同步执行，测试才好断言。"""
    def sync_worker(job, title, done=None):
        try:
            res = job(lambda *_: None, lambda *_: None)
        except Exception as e:          # 真发请求失败的兜底
            win._log(f"[{title}] 失败: {e}")
            return
        if done:
            done(res)
    return sync_worker


def saved(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


print("1) 存了表名：载入任务直接显示「表名（ID）」，不用点加载")
win, path = make_win("有名字", {"worksheet_id": "ws123",
                                "worksheet_name": "工单表"})
check("下拉显示「工单表（ws123）」",
      win.cmb_ws.currentText() == "工单表（ws123）", win.cmb_ws.currentText())
check("_ws_id 取到 ws123", win._ws_id() == "ws123", win._ws_id())
check("_ws_name 取到 工单表", win._ws_name() == "工单表", win._ws_name())

print("2) 只存了 ID：显示 ID，不是空框")
win2, path2 = make_win("只有ID", {"worksheet_id": "ws456"})
check("下拉显示 ws456", win2.cmb_ws.currentText() == "ws456",
      win2.cmb_ws.currentText())
check("_ws_id 取到 ws456", win2._ws_id() == "ws456", win2._ws_id())
check("_ws_name 为空（没名字可显示）", win2._ws_name() == "", win2._ws_name())

print("3) 都没存：框为空，_ws_id 为空串（占位文字不能当 ID）")
win3, path3 = make_win("空", {"worksheet_id": "", "worksheet_name": ""})
check("下拉文本为空", win3.cmb_ws.currentText() == "", repr(win3.cmb_ws.currentText()))
check("_ws_id 为空串", win3._ws_id() == "", repr(win3._ws_id()))
check("有占位提示文字",
      bool(win3.cmb_ws.lineEdit().placeholderText()),
      win3.cmb_ws.lineEdit().placeholderText())

print("4) 保存任务：worksheet_name 落盘")
win.cfg = win._collect_config()
win._save_config(silent=True)
d = saved(path)["mingdao"]
check("worksheet_id 落盘", d.get("worksheet_id") == "ws123", d.get("worksheet_id"))
check("worksheet_name 落盘", d.get("worksheet_name") == "工单表",
      d.get("worksheet_name"))

print("5) 【核心回归】加载工作表返回空 → 原选择不能被清空")
install_fake([])                        # 接口不通 / 没权限
before = win._ws_id()
win._on_load_worksheets()
check("下拉文本没被清空", win.cmb_ws.currentText() == "工单表（ws123）",
      repr(win.cmb_ws.currentText()))
check("_ws_id 没变", win._ws_id() == before, f"{before} → {win._ws_id()}")
win.cfg = win._collect_config()
win._save_config(silent=True)
check("保存后 worksheet_id 还在", saved(path)["mingdao"].get("worksheet_id") == "ws123",
      saved(path)["mingdao"].get("worksheet_id"))

print("6) 加载成功但原 ID 不在列表 → 保留手填值，不瞎跳第一项")
install_fake([{"name": "另一张表", "alias": "OT", "worksheet_id": "ws999"}])
win._on_load_worksheets()
check("_ws_id 仍是 ws123", win._ws_id() == "ws123", win._ws_id())
check("下拉里确实有返回的表",
      win.cmb_ws.findData("ws999") >= 0, win.cmb_ws.count())

print("7) 加载成功且原 ID 在列表 → 选回原来那张，显示带表名")
install_fake([
    {"name": "别的表", "alias": "OT", "worksheet_id": "ws999"},
    {"name": "工单表", "alias": "GD", "worksheet_id": "ws123"},
])
win._on_load_worksheets()
check("选回 ws123", win._ws_id() == "ws123", win._ws_id())
check("显示「工单表（GD）」", win.cmb_ws.currentText() == "工单表（GD）",
      win.cmb_ws.currentText())
check("_ws_name 更新成工单表", win._ws_name() == "工单表", win._ws_name())

print("8) 手改编辑框 → 以手填为准，不被旧选中项的 data 覆盖")
win.cmb_ws.setEditText("ws777")
check("_ws_id 取手填的 ws777", win._ws_id() == "ws777", win._ws_id())
win.cmb_ws.setEditText("手填表（ws888）")
check("手填「名称（ID）」也能解出 ID", win._ws_id() == "ws888", win._ws_id())
check("_ws_name 从手填里取到名称", win._ws_name() == "手填表", win._ws_name())

print("9) 只存 ID 的老任务，点过加载后保存会补上表名")
win2.cmb_ws.clear()
win2.cmb_ws.addItem("工单表（GD）", userData="ws456")
win2.cmb_ws.setCurrentIndex(0)
win2.cfg = win2._collect_config()
win2._save_config(silent=True)
d2 = saved(path2)["mingdao"]
check("老任务补上了 worksheet_name", d2.get("worksheet_name") == "工单表",
      d2.get("worksheet_name"))

print(f"\n{'=' * 46}\n通过 {_ok} 项，失败 {_fail} 项\n{'=' * 46}")
sys.exit(0 if _fail == 0 else 1)
