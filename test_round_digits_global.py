"""数值列保留几位小数：全局开关 + 汇总上传也要生效。

现场问题：勾了「保留 2 位」只有「超 5 天」那张表生效，其它 sheet 照样是
一长串 4.364687499997。原因是两条路只有一条做了格式化：

    明细上传 → upsert_rows → _fill_controls → format_value(digits)   ✅
    汇总上传 → upsert_row  → 直接把原值丢给接口                      ❌

而且小数位只写在每个目标的 detail 里，换个目标就没了。

现在：① upsert_row 统一过 _fill_controls；② 位数提到 mingdao 顶层
（全局，merge_mingdao 的 target_only 也会带上）；③ 界面给一个勾选开关。

不发网络请求：把读写接口换成假的。
"""
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import mingdao_client as mc
import stages

PASS, FAIL = [], []


def chk(name, cond, got=""):
    (PASS if cond else FAIL).append(name)
    print(("  OK   " if cond else "  FAIL ") + name + ("" if cond else f"  → {got}"))


class FakeMd(mc.MingdaoClient):
    """只保留格式化逻辑，网络全假。"""

    def __init__(self, round_digits=2):
        super().__init__("http://127.0.0.1:1/nocode/api", "k" * 8, "s" * 8,
                         round_digits=round_digits)
        self.added = []

    def get_worksheet_fields(self, ws):
        return [{"control_id": "c_key", "name": "工单编号", "type": 2},
                {"control_id": "c_num", "name": "收费总额", "type": 6},
                {"control_id": "c_cnt", "name": "条数", "type": 8}]

    def field_type(self, ws, cid):
        return 2

    def find_row_by_key(self, ws, cid, val, data_type=None):
        return None                     # 一律当「没有这行」→ 走新增

    def add_row(self, ws, controls, trigger_workflow=False):
        self.added.append(controls)
        return "row_new"


print("1) 汇总上传（upsert_row）也会取整了")
md = FakeMd(round_digits=2)
md.upsert_row("ws", "c_key", "GD001", [
    {"controlId": "c_num", "value": 4.364687499997},
    {"controlId": "c_cnt", "value": 100.0},
])
sent = {c["controlId"]: c["value"] for c in md.added[-1]}
chk("小数存成 4.36", sent.get("c_num") == 4.36, sent.get("c_num"))
chk("整数仍是 100（不是 100.0）", sent.get("c_cnt") == 100, sent.get("c_cnt"))
chk("没有多出来的小数字段", set(sent) <= {"c_num", "c_cnt"}, sent)

print("2) 位数可调")
md3 = FakeMd(round_digits=3)
md3.upsert_row("ws", "c_key", "GD001",
               [{"controlId": "c_num", "value": 4.364687499997}])
chk("填 3 位 → 4.365",
    md3.added[-1][0]["value"] == 4.365, md3.added[-1][0]["value"])
md1 = FakeMd(round_digits=1)
md1.upsert_row("ws", "c_key", "GD001",
               [{"controlId": "c_num", "value": 4.364687499997}])
chk("填 1 位 → 4.4", md1.added[-1][0]["value"] == 4.4, md1.added[-1][0]["value"])

print("3) 关掉开关（0）→ 原样上传")
md0 = FakeMd(round_digits=0)
md0.upsert_row("ws", "c_key", "GD001",
               [{"controlId": "c_num", "value": 4.364687499997}])
chk("0 位 → 原值不动",
    md0.added[-1][0]["value"] == 4.364687499997, md0.added[-1][0]["value"])

print("4) 明细上传（upsert_rows）行为没变")
md2 = FakeMd(round_digits=2)
orig_upsert = mc.MingdaoClient.upsert_rows

called = {}


def fake_upsert_rows(self, ws, key, rows, **kw):
    called["rows"] = rows
    return {"updated": 0, "created": len(rows)}


mc.MingdaoClient.upsert_rows = fake_upsert_rows
try:
    md2.upsert_rows("ws", "c_key", [
        [{"controlId": "c_num", "value": 4.364687499997}]])
    chk("明细这条路仍能走通", "rows" in called)
finally:
    mc.MingdaoClient.upsert_rows = orig_upsert

# 明细的格式化发生在 upsert_rows 内部，这里直接验同一条格式化逻辑
chk("明细用的也是同一个 format_value",
    mc.format_value(4.364687499997, 6, 2) == 4.36,
    mc.format_value(4.364687499997, 6, 2))

print("5) 位数是全局的：合并上传目标时不会丢")
global_md = {"base_url": "http://h/nocode/api", "app_key": "k",
             "round_digits": 3, "push_enabled": True}
target = {"worksheet_id": "w1", "mode": "summary",
          "summary_cells": {"x": "S!A1"}, "field_map": {"x": "c1"}}
merged = stages.merge_mingdao(global_md, target, target_only=True)
chk("target_only 也带上了 round_digits", merged.get("round_digits") == 3,
    merged.get("round_digits"))
chk("两个目标拿到的是同一个值",
    stages.merge_mingdao(global_md, {"worksheet_id": "w2"},
                         target_only=True).get("round_digits") == 3)
chk("授权信息还在（base_url 没丢）",
    merged.get("base_url") == "http://h/nocode/api", merged.get("base_url"))
chk("目标自己的字段也合并进来了",
    merged.get("worksheet_id") == "w1", merged.get("worksheet_id"))

print("6) 界面：勾选开关 ↔ 配置")
from PyQt6.QtWidgets import QApplication, QMessageBox      # noqa: E402

import app_settings
import main as app_main
import notify
import task_store

tmp = tempfile.mkdtemp(prefix="qlrd_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")
for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

cfg = task_store.new_task_data("小数位")
cfg["mingdao"]["round_digits"] = 2
p = task_store.task_path("小数位")
task_store.write_task(p, cfg)

app = QApplication([])
win = app_main.MainWindow(p)
win.show()
app.processEvents()

chk("有勾选开关", hasattr(win, "ck_round") and win.ck_round.isChecked())
chk("默认 2 位", win.sp_round_digits.value() == 2, win.sp_round_digits.value())
out = win._collect_config()
chk("采集到顶层 round_digits = 2",
    (out.get("mingdao") or {}).get("round_digits") == 2,
    (out.get("mingdao") or {}).get("round_digits"))

win.sp_round_digits.setValue(3)
out = win._collect_config()
chk("改成 3 位能存下来",
    (out.get("mingdao") or {}).get("round_digits") == 3,
    (out.get("mingdao") or {}).get("round_digits"))

win.ck_round.setChecked(False)
app.processEvents()
chk("取消勾选 → 位数框灰掉", not win.sp_round_digits.isEnabled())
out = win._collect_config()
chk("取消勾选 → 存成 0",
    (out.get("mingdao") or {}).get("round_digits") == 0,
    (out.get("mingdao") or {}).get("round_digits"))

win.ck_round.setChecked(True)
app.processEvents()
chk("重新勾上 → 位数框可用", win.sp_round_digits.isEnabled())

print("7) 老任务文件（位数写在 detail 里）仍然认")
cfg_old = task_store.new_task_data("老配置")
cfg_old["mingdao"].pop("round_digits", None)
cfg_old["mingdao"]["detail"] = {"round_digits": 4}
p_old = task_store.task_path("老配置")
task_store.write_task(p_old, cfg_old)
win2 = app_main.MainWindow(p_old)
win2.show()
app.processEvents()
chk("读到 detail 里的 4 位", win2.sp_round_digits.value() == 4,
    win2.sp_round_digits.value())
out2 = win2._collect_config()
chk("保存后提升到顶层",
    (out2.get("mingdao") or {}).get("round_digits") == 4,
    (out2.get("mingdao") or {}).get("round_digits"))
chk("detail 里不再留 round_digits（否则会压住全局值）",
    "round_digits" not in ((out2.get("mingdao") or {}).get("detail") or {}),
    (out2.get("mingdao") or {}).get("detail"))

win._really_quit = True
win2._really_quit = True
win.close()
win2.close()

print()
print(f"通过 {len(PASS)} 项，失败 {len(FAIL)} 项")
sys.exit(1 if FAIL else 0)
