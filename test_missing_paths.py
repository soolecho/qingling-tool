# -*- coding: utf-8 -*-
"""换电脑场景：任务里存的是旧绝对路径 → 加载能开、日志列清单、跑前拦住。

覆盖：
  1. _missing_paths() 能准确列出模板/压缩包目录/解压目录/盘符不存在
  2. 路径都在时返回空（不误报）
  3. _report_missing_paths() 把清单写进日志，且同一份清单不重复弹窗
  4. _on_run_pipeline：模板文件不存在 → 弹窗拦下，不起 worker
  5. 压缩包文件夹不存在 → 弹窗拦下（提示是「文件夹不存在」而不是「没包」）
  6. ScheduleRunner._run_one：定时任务模板文件不存在 → failed 且说清原因
"""
import os
import sys
import tempfile
import json

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
os.chdir(HERE)

TMP = tempfile.mkdtemp(prefix="missing_paths_")
import app_settings
import task_store
import notify

task_store.TASKS_DIR = os.path.join(TMP, "tasks")
task_store.BASE_DIR = TMP
notify.LOGS_DIR = os.path.join(TMP, "logs")
app_settings.SETTINGS_PATH = os.path.join(TMP, "settings.json")

from PyQt6.QtWidgets import QApplication, QMessageBox
import main as m

ok_cnt = 0
fail = []


def check(name, cond, extra=""):
    global ok_cnt
    if cond:
        ok_cnt += 1
        print(f"  ✓ {name}")
    else:
        fail.append(name)
        print(f"  ✗ {name} {extra}")


# 造一套「本机存在」的真实路径
real_dir = os.path.join(TMP, "download")
os.makedirs(real_dir, exist_ok=True)
real_tpl = os.path.join(real_dir, "模板.xlsx")
with open(real_tpl, "wb") as f:
    f.write(b"fake")
real_out = os.path.join(TMP, "out")
os.makedirs(real_out, exist_ok=True)
# 目录里放一个「够旧」的包，否则会被「文件夹里没有可处理的压缩包」先拦下，
# 测不到后面模板那一步
import time
fake_zip = os.path.join(real_dir, "20261001.zip")
with open(fake_zip, "wb") as f:
    f.write(b"PK\x03\x04fake")
os.utime(fake_zip, (time.time() - 3600, time.time() - 3600))

# 造一套「换电脑后失效」的路径（用不存在的盘符 + 不存在的目录）
GHOST_DRIVE = "Q:\\" if not os.path.isdir("Q:\\") else "R:\\"
GHOST_TPL = os.path.join(GHOST_DRIVE, "Users\\OldUser\\Desktop\\模板.xlsx")
GHOST_ZIP = os.path.join(GHOST_DRIVE, "Users\\OldUser\\Downloads")
GHOST_OUT = os.path.join(TMP, "no-such-dir-xxxx")


def make_cfg(**over):
    cfg = task_store.new_task_data("换电脑")
    cfg["template"]["path"] = over.get("tpl", real_tpl)
    cfg["template"]["output_dir"] = over.get("out", real_out)
    cfg["template"]["sheets"] = [{"sheet": "全量工单", "start_col": "M",
                                  "formula_cols": [], "text_cols": []}]
    cfg["zip"]["mode"] = over.get("zip_mode", "folder")
    cfg["zip"]["dir"] = over.get("zip_dir", real_dir)
    cfg["zip"]["path"] = over.get("zip_path", "")
    cfg["zip"]["out_dir"] = over.get("out_dir", "")
    cfg["zip"]["min_age_sec"] = 0
    cfg["zip"]["pattern"] = "*.zip"
    cfg["schedule"].update({"enabled": True, "mode": "daily", "time": "08:30"})
    return cfg


def open_with(cfg):
    p = task_store.task_path("换电脑")
    task_store.write_task(p, cfg)
    return m.MainWindow(p)


app = QApplication.instance() or QApplication([])
popups = []
QMessageBox.information = staticmethod(
    lambda *a, **k: popups.append(("info", a[2] if len(a) > 2 else "")))
QMessageBox.warning = staticmethod(
    lambda *a, **k: popups.append(("warn", a[2] if len(a) > 2 else "")))

print("1) 路径全在 → 不误报")
w = open_with(make_cfg())
check("_missing_paths() 为空", w._missing_paths() == [], w._missing_paths())
check("不弹窗", len(popups) == 0, popups)

print("2) 换电脑：模板/压缩包目录都在旧盘")
cfg = make_cfg(tpl=GHOST_TPL, zip_dir=GHOST_ZIP)
w = open_with(cfg)
items = w._missing_paths()
names = [i[0] for i in items]
check("列出 2 项", len(items) == 2, items)
check("含通报表模板", "通报表模板" in names, names)
check("含压缩包文件夹", "压缩包文件夹" in names, names)
check("模板那项写「文件不存在」",
      any(i[0] == "通报表模板" and i[2] == "文件不存在" for i in items), items)
check("给出了去哪儿改",
      all(i[3] and ("①" in i[3] or "②" in i[3]) for i in items), items)
# 启动时是延迟 1.2s 才提示（避免卡启动），测试里显式触发一次
w._report_missing_paths()
boxes = [b for b in w._popups if hasattr(b, "detailedText")]
check("弹了非阻塞提示框", len(boxes) >= 1, len(w._popups))
check("提示框不是模态（不阻塞）",
      boxes and not boxes[-1].isModal(), boxes)
check("提示框明细里有模板路径",
      boxes and "模板.xlsx" in boxes[-1].detailedText(),
      boxes[-1].detailedText() if boxes else "")

print("3) 日志里逐条列出，且同一份清单不重复弹")
log_text = w.log_view.toPlainText() if hasattr(w, "log_view") else ""
check("日志有「路径在本机不存在」", "路径在本机不存在" in log_text,
      log_text[-300:])
check("日志里带具体路径", "模板.xlsx" in log_text, log_text[-300:])
check("日志里有「改这里」", "改这里" in log_text, log_text[-300:])
n_pop = len(w._popups)
w._report_missing_paths()
check("同一清单不再弹窗", len(w._popups) == n_pop, (n_pop, len(w._popups)))

print("4) 模板文件不存在 → 「开始处理」被拦下")
w = open_with(make_cfg(tpl=GHOST_TPL))
popups.clear()
w.workers = []
w._on_run_pipeline()
check("弹了窗", len(popups) == 1, popups)
check("说的是模板文件不存在",
      popups and popups[0][0] == "warn" and "模板文件不存在" in popups[0][1],
      popups)
check("没有起 worker", not w.workers, w.workers)

print("5) 压缩包文件夹不存在 → 提示「文件夹不存在」而非「没有包」")
w = open_with(make_cfg(zip_dir=GHOST_ZIP))
popups.clear()
w.workers = []
w._on_run_pipeline()
check("弹了窗", len(popups) == 1, popups)
msg = popups[0][1] if popups else ""
check("说的是文件夹不存在", "文件夹不存在" in msg, msg)
check("不是「没有可处理的压缩包」", "没有可处理的压缩包" not in msg, msg)
check("没有起 worker", not w.workers, w.workers)

print("6) 只差解压输出目录 / 输出目录盘符不对")
w = open_with(make_cfg(out_dir=GHOST_OUT,
                       out=os.path.join(GHOST_DRIVE, "成品")))
names = [i[0] for i in w._missing_paths()]
check("列出解压输出目录", "解压输出目录" in names, names)
check("列出成品输出目录（盘符不在）", "成品输出目录" in names, names)

print("7) 成品输出目录只是目录不存在（盘符在）→ 不报错，运行时会自动建")
w = open_with(make_cfg(out=GHOST_OUT))
names = [i[0] for i in w._missing_paths()]
check("不把普通「目录还没建」当问题", "成品输出目录" not in names, names)

print("8) 定时任务：模板文件不存在 → failed 且说清原因")
runner = m.ScheduleRunner()
p8 = task_store.task_path("换电脑")
task_store.write_task(p8, make_cfg(tpl=GHOST_TPL))
status, err = runner._run_one({"config_path": p8})
check("状态 failed", status == "failed", status)
check("错误里有模板文件不存在", "模板文件不存在" in (err or ""), err)
check("错误里提示重新选模板", "重新选模板" in (err or ""), err)

print("9) 定时任务：压缩包文件夹不存在 → failed")
p = task_store.task_path("换电脑")
task_store.write_task(p, make_cfg(zip_dir=GHOST_ZIP))
status, err = runner._run_one({"config_path": p})
check("状态 failed", status == "failed", status)
check("错误里有文件夹不存在", "文件夹不存在" in (err or ""), err)

print()
print(f"通过 {ok_cnt} 项" + (f"，失败 {len(fail)} 项：{fail}" if fail else ""))
sys.stdout.flush()
os._exit(0 if not fail else 1)
