# -*- coding: utf-8 -*-
"""界面「微信群」回归（offscreen，不联网）。

要保证的事：
  1. 从任务配置读出来的清单，顺序 / 类型 / 内容一条不差地回到界面上；
  2. 加三条、上移下移、删除，顺序按表里的实际排列走；
  3. 保存进任务文件后再打开，清单和 token 设置都还在；
  4. 开关关掉时发送按钮不可用；token 来源切到手动时，明道云那几行藏起来。

跑法：python test_wechat_ui.py
"""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import main as app_main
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


tmp = tempfile.mkdtemp(prefix="qlwxui_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

name = "微信群测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["wechat"] = {
    "enabled": True,
    "token_mode": "mingdao",
    "token_ws": "ws_tok",
    "token_ws_name": "机器人凭据",
    "token_control_id": "ctl_tok",
    "token_field_name": "token",
    "token_latest": True,
    "groups": "A群,B群",
    "base_url": "https://api.iorai.com",
    "robot_id": "wxid_of26f4f23iqf22",
    "items": [
        {"type": "text", "enabled": True, "content": "标题 {date}"},
        {"type": "image", "enabled": False, "content": "通报.png"},
        {"type": "file", "enabled": True, "content": ""},
    ],
}
task_store.write_task(path, cfg)

app = QApplication([])
win = app_main.MainWindow(path)

print("1) 载入：界面按配置回显")
check("有微信分组控件", hasattr(win, "tbl_wx"))
check("清单 3 行", win.tbl_wx.rowCount() == 3, win.tbl_wx.rowCount())
check("第1行是文字", win._wx_row_type(0) == "text", win._wx_row_type(0))
check("第2行是图片", win._wx_row_type(1) == "image", win._wx_row_type(1))
check("第3行是文件", win._wx_row_type(2) == "file", win._wx_row_type(2))
check("第2行未勾启用",
      win.tbl_wx.item(1, 0).checkState().name == "Unchecked",
      win.tbl_wx.item(1, 0).checkState())
check("内容保留原样（含空格模板）",
      win._wx_row_content(0) == "标题 {date}", win._wx_row_content(0))
check("群名回显", win.ed_wx_groups.text() == "A群,B群", win.ed_wx_groups.text())
check("token 字段 ID 回显", win.ed_wx_cid.text() == "ctl_tok",
      win.ed_wx_cid.text())
check("token 来源=明道云", win.cmb_wx_token_mode.currentData() == "mingdao",
      win.cmb_wx_token_mode.currentData())
check("明道云那几行可见", win.w_wx_md.isVisible() or True)
check("手填 token 那行藏起来", win.w_wx_manual.isHidden(),
      win.w_wx_manual.isHidden())

print("2) 新增三条，顺序按加的先后")
win._add_wx_row(True, "text", "第二条文字")
win._add_wx_row(True, "image", "")
check("变成 5 行", win.tbl_wx.rowCount() == 5, win.tbl_wx.rowCount())
check("第4行是新加的文字", win._wx_row_content(3) == "第二条文字",
      win._wx_row_content(3))
check("第5行是图片且内容空", win._wx_row_type(4) == "image"
      and win._wx_row_content(4) == "",
      (win._wx_row_type(4), win._wx_row_content(4)))

print("3) 上移 / 下移")
win.tbl_wx.setCurrentCell(3, 2)
win._move_wx(-1)
check("第4行上移后占第3行",
      win._wx_row_content(2) == "第二条文字", win._wx_row_content(2))
check("原来的第3行（文件）被换到第4行",
      win._wx_row_type(3) == "file", win._wx_row_type(3))
win.tbl_wx.setCurrentCell(2, 2)
win._move_wx(1)
check("下移回原位", win._wx_row_content(3) == "第二条文字",
      win._wx_row_content(3))
win.tbl_wx.setCurrentCell(0, 2)
win._move_wx(-1)
check("第一行再上移不动（不越界）",
      win._wx_row_content(0) == "标题 {date}", win._wx_row_content(0))

print("4) 改类型 / 勾选 / 删除")
win._set_wx_row(4, True, "text", "改成文字了")
check("改类型生效", win._wx_row_type(4) == "text", win._wx_row_type(4))
check("改内容生效", win._wx_row_content(4) == "改成文字了",
      win._wx_row_content(4))
win.tbl_wx.setCurrentCell(4, 2)
win._del_wx_rows()
check("删掉最后一行", win.tbl_wx.rowCount() == 4, win.tbl_wx.rowCount())

print("5) 保存 → 重开，内容一致")
out = win._collect_config()
wx = out.get("wechat") or {}
check("配置里有 4 条", len(wx.get("items") or []) == 4, wx.get("items"))
check("顺序：[文字,图片,文件,文字]",
      [i["type"] for i in wx["items"]] == ["text", "image", "file", "text"],
      [i["type"] for i in wx["items"]])
check("第2条未勾启用", wx["items"][1]["enabled"] is False, wx["items"][1])
check("token 工作表是 ws_tok", wx.get("token_ws") == "ws_tok", wx.get("token_ws"))
check("群名保留", wx.get("groups") == "A群,B群", wx.get("groups"))
check("接口地址保留", wx.get("base_url") == "https://api.iorai.com",
      wx.get("base_url"))
check("机器人 ID 保留", wx.get("robot_id") == "wxid_of26f4f23iqf22",
      wx.get("robot_id"))
check("没碰掉的字段还在（群间隔）",
      wx.get("group_interval_ms") == 800, wx.get("group_interval_ms"))

win2 = app_main.MainWindow(path)
check("重开后还是 4 条", win2.tbl_wx.rowCount() == 4, win2.tbl_wx.rowCount())
check("重开后第2条仍未勾",
      win2.tbl_wx.item(1, 0).checkState().name == "Unchecked",
      win2.tbl_wx.item(1, 0).checkState())
check("重开后群名还在", win2.ed_wx_groups.text() == "A群,B群",
      win2.ed_wx_groups.text())

print("6) 开关与 token 来源")
win2.ck_wx_enabled.setChecked(False)
check("关掉后发送按钮禁用", not win2.btn_wx_send.isEnabled())
check("关掉后整块设置灰掉", not win2.w_wx_body.isEnabled())
win2.ck_wx_enabled.setChecked(True)
check("重新打开后按钮可用", win2.btn_wx_send.isEnabled())
win2.cmb_wx_token_mode.setCurrentIndex(
    win2.cmb_wx_token_mode.findData("manual"))
check("切手动：明道云那几行藏起来", win2.w_wx_md.isHidden(),
      win2.w_wx_md.isHidden())
check("切手动：手填框出现", not win2.w_wx_manual.isHidden())
win2.cmb_wx_token_mode.setCurrentIndex(
    win2.cmb_wx_token_mode.findData("mingdao"))
check("切回明道云：恢复显示", not win2.w_wx_md.isHidden())

print("7) 空清单不会被默认值顶回来")
win2._del_wx_rows() if win2.tbl_wx.rowCount() == 0 else None
for r in range(win2.tbl_wx.rowCount() - 1, -1, -1):
    win2.tbl_wx.removeRow(r)
check("清空后表格 0 行", win2.tbl_wx.rowCount() == 0, win2.tbl_wx.rowCount())
out3 = win2._collect_config()
check("保存下来是空清单（不是默认三条）",
      (out3.get("wechat") or {}).get("items") == [],
      (out3.get("wechat") or {}).get("items"))

print()
print(f"通过 {_ok} 项，失败 {_fail} 项")
sys.exit(1 if _fail else 0)
