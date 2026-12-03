# -*- coding: utf-8 -*-
"""「写入时触发明道云工作流」= 每个上传目标各自一份（2026-11-04 修）。

现场问题：勾一个上传目标的开关，切到别的目标也是勾上的 —— 因为这个键当时
被当成「全局行为键」（GLOBAL_BEHAVIOR_KEYS），所有目标共用一份。

正确语义：
  * 它是目标配置（和「目标工作表 / 字段映射 / 比对」同级），每个目标存一份；
  * target_only 合并时以目标自己的值为准，绝不从顶层/别的目标继承；
  * 老任务（那时只有顶层 mingdao.trigger_workflow 一份）打开时，
    由 normalize_uploads 把顶层那份回落到各目标，别让用户之前勾的白勾；
  * 已经按目标存过（任一目标带这个键）就是新格式，缺的那个就是真没勾。

跑法：python test_md_trigger_per_target.py   （offscreen，不联网）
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
import notify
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

tmp = tempfile.mkdtemp(prefix="qlmdtw_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")


def _up(name, ws, tw=None):
    md = {"worksheet_id": ws, "worksheet_name": name + "表",
          "mode": "summary",
          "detail": {"sheet": "S" + ws, "col_map": {}, "auto_create": False,
                     "auto_cols": []}}
    if tw is not None:
        md["trigger_workflow"] = tw
    return {"name": name, "enabled": True, "stage": 0,
            "sheet": "S" + ws, "mingdao": md}


def _cfg(name, ups, top_tw=None):
    cfg = task_store.new_task_data(name)
    cfg["template"]["sheets"] = [{
        "sheet": "通报", "start_col": "A", "columns": [], "formula_cols": [],
        "formula_template_row": None, "text_cols": [],
        "full_replace": True, "overwrite_template": False}]
    cfg["mingdao"]["uploads"] = ups
    if top_tw is not None:
        cfg["mingdao"]["trigger_workflow"] = top_tw
    return cfg


# ================================================================
print("A) 纯逻辑：每个目标一份，互不串")

cfg = {"mingdao": {"uploads": [_up("A", "wsA", True), _up("B", "wsB", False)]}}
ups = stages.normalize_uploads(cfg)
check("A 目标保持 True", ups[0]["mingdao"].get("trigger_workflow") is True)
check("B 目标保持 False", ups[1]["mingdao"].get("trigger_workflow") is False)

# 运行时（定时任务 / 多目标）走 target_only 合并：以目标为准
m_a = stages.merge_mingdao({"app_key": "k", "trigger_workflow": False},
                           ups[0]["mingdao"], target_only=True)
m_b = stages.merge_mingdao({"app_key": "k", "trigger_workflow": True},
                           ups[1]["mingdao"], target_only=True)
check("合并后 A=True（不被顶层 False 带跑）",
      m_a.get("trigger_workflow") is True, m_a.get("trigger_workflow"))
check("合并后 B=False（不被顶层 True 带跑）",
      m_b.get("trigger_workflow") is False, m_b.get("trigger_workflow"))
check("round_digits 仍是全局键",
      "round_digits" in stages.GLOBAL_BEHAVIOR_KEYS)
check("trigger_workflow 不是全局键",
      "trigger_workflow" not in stages.GLOBAL_BEHAVIOR_KEYS)

# 老任务：只有顶层一份，目标里没这个键 → 回落到各目标
old = {"mingdao": {"trigger_workflow": True,
                   "uploads": [_up("A", "wsA"), _up("B", "wsB")]}}
ups_old = stages.normalize_uploads(old)
check("老任务 A 继承顶层 True",
      ups_old[0]["mingdao"].get("trigger_workflow") is True)
check("老任务 B 继承顶层 True",
      ups_old[1]["mingdao"].get("trigger_workflow") is True)

# 新格式：只要有一个目标带这个键，缺的那个就是真没勾（不能补 True）
mix = {"mingdao": {"trigger_workflow": True,
                   "uploads": [_up("A", "wsA", False), _up("B", "wsB")]}}
ups_mix = stages.normalize_uploads(mix)
check("新格式 A 保持 False",
      ups_mix[0]["mingdao"].get("trigger_workflow") is False)
check("新格式 B 不被顶层补成 True",
      "trigger_workflow" not in ups_mix[1]["mingdao"],
      ups_mix[1]["mingdao"].get("trigger_workflow"))

# ================================================================
print("B) 界面：切换目标各自回显、落盘各存一份")

name = "多目标开关"
path = task_store.task_path(name)
task_store.write_task(path, _cfg(name, [_up("目标A", "wsA", False),
                                        _up("目标B", "wsB", False)]))

app = QApplication.instance() or QApplication([])
win = app_main.MainWindow(path)
check("开窗默认不勾", not win.ck_md_trigger.isChecked())

# 目标A 勾上
win.ck_md_trigger.setChecked(True)
cfg2 = win._collect_config()
u2 = stages.normalize_uploads(cfg2)
check("A 存成 True", u2[0]["mingdao"].get("trigger_workflow") is True)
check("B 仍是 False", u2[1]["mingdao"].get("trigger_workflow") is False)

# 切到目标B：界面必须显示 False（不是跟着 A 一起勾着）
win.cmb_upload.setCurrentIndex(1)
app.processEvents()
check("切到 B 后不勾", not win.ck_md_trigger.isChecked(),
      f"当前勾选={win.ck_md_trigger.isChecked()}")
check("当前编辑的是目标B", int(win._upload_idx) == 1, win._upload_idx)

# 目标B 也勾上 → 两个都 True，但仍是各存一份
win.ck_md_trigger.setChecked(True)
cfg3 = win._collect_config()
u3 = stages.normalize_uploads(cfg3)
check("B 存成 True", u3[1]["mingdao"].get("trigger_workflow") is True)

# 切回 A 并取消勾 → A=False、B 不受影响
win.cmb_upload.setCurrentIndex(0)
app.processEvents()
check("切回 A 显示 True", win.ck_md_trigger.isChecked())
win.ck_md_trigger.setChecked(False)
cfg4 = win._collect_config()
u4 = stages.normalize_uploads(cfg4)
check("A 取消后 False", u4[0]["mingdao"].get("trigger_workflow") is False)
check("B 不受影响仍 True", u4[1]["mingdao"].get("trigger_workflow") is True)

# 落盘 + 重开，两个目标各回显各的
task_store.write_task(path, cfg4)
raw = task_store.read_task(path)
ru = (raw.get("mingdao") or {}).get("uploads") or []
check("文件里 A=False", ru[0]["mingdao"].get("trigger_workflow") is False,
      ru[0]["mingdao"].get("trigger_workflow"))
check("文件里 B=True", ru[1]["mingdao"].get("trigger_workflow") is True,
      ru[1]["mingdao"].get("trigger_workflow"))

win2 = app_main.MainWindow(path)
check("重开停在 A：不勾", not win2.ck_md_trigger.isChecked())
win2.cmb_upload.setCurrentIndex(1)
app.processEvents()
check("重开切到 B：勾着", win2.ck_md_trigger.isChecked())

# 手动「更新到明道云」按钮用的是当前目标的开关
check("_md_client_cfg 跟当前目标走（B=True）",
      win2._md_client_cfg().get("trigger_workflow") is True)
win2.cmb_upload.setCurrentIndex(0)
app.processEvents()
check("切到 A 后 _md_client_cfg=False",
      win2._md_client_cfg().get("trigger_workflow") is False)

# ================================================================
print(f"\n通过 {_ok} 项，失败 {_fail} 项")
if FAILED:
    print("失败项：")
    for f in FAILED:
        print("  -", f)
print("Z-DONE")
sys.exit(1 if _fail else 0)
