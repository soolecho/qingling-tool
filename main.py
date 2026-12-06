# -*- coding: utf-8 -*-
"""
自动推送 — PyQt6 主界面
===============================
功能（按需求）：
1. 选择网页导出的原始表压缩包（支持加密，密码框填写）
2. 一键：自动解压 → 按界面条件筛选 → 列映射校验 → 写入通报表模板 → 按勾选生成截图
3. 手动勾选要生成的图片（可一张、两张、多张）
4. 推送：企业微信机器人（文字/图片/文件）
5. 明道云：工作表行更新/新增（upsert，按日期关键字段）
6. 明道云预过滤（可选）：只生成无代码平台里还没有的记录
7. 运行方式（定时）：每个任务自己的每日时间、自动推送、看门狗时长
8. 执行结果通知：系统托盘气泡 / 失败常驻窗口（点 ✕ 时输出日志）/ 独立企微机器人

配置模型：**一个任务 = 一个配置文件** tasks/<任务名>.task.json，
表格怎么跑、怎么筛、写哪张表、推哪些系统、怎么定时、怎么通知，全在里面。
双击 tasks/<任务名>.cmd 即用界面打开这个任务；改完点「保存任务」写回同一文件。

运行:
    python main.py                              # 弹任务选择框（等价于原来的 CMD 菜单）
    python main.py --pick                       # 强制先弹选择框
    python main.py --task tasks/xxx.task.json   # 直接打开指定任务
    python main.py --run-once <任务文件> [--push] [--scheduled]
                                                # 不弹界面，只跑一次（定时/打包后用）
    python main.py --check-env                  # 环境自检（打包后验证依赖）
"""

import copy
import json
import copy
import os
import queue
import re
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import zipfile
from datetime import datetime

from PyQt6.QtCore import Qt, QThread, QTime, QTimer, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QIcon, QPainter, QPen, QPixmap
from PyQt6.QtNetwork import QLocalServer, QLocalSocket
from PyQt6.QtWidgets import (
    QAbstractItemView, QAbstractSpinBox, QApplication, QButtonGroup,
    QCheckBox, QComboBox, QDateEdit, QDialog, QFileDialog,
    QFormLayout, QFrame, QGridLayout, QGroupBox, QHBoxLayout, QHeaderView,
    QInputDialog, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMainWindow,
    QMenu, QMessageBox,
    QPlainTextEdit,
    QProgressBar, QPushButton, QRadioButton, QScrollArea, QSizePolicy,
    QSpinBox, QSplitter, QStackedWidget,
    QSystemTrayIcon, QTableWidget, QTableWidgetItem, QTabWidget, QTextEdit,
    QTimeEdit, QToolButton, QVBoxLayout, QWidget,
)

import app_paths
import app_settings
import fetch_json
import fetch_vars
import json_report
import md_field_match
import migrate
import notify
import power
import site_login
import proc_spawn
import retry_policy
import stages as stages_mod
import send_book
import wxwork_push
from defaults import DEFAULT_NOTIFY_TEXT, DEFAULT_WECHAT, DEFAULT_SEND_BOOK
from pipeline import (run_pipeline, list_template_sheets, PipelineError,
                      find_latest_zip, find_latest_source,
                      norm_source_type, source_label, source_exts,
                      calamine_usable)
from wecom_push import WecomRobot, WecomError
from mingdao_client import MingdaoClient, MingdaoError
import task_store
import task_lock
import ui_watchdog
import path_probe

# 任务上锁（只读）时要逐个禁用的控件类型。
# 只列「能改出东西」的；QLabel 和折叠标题条（FoldBox.btn 会被单独跳过）不在此列，
# 这样锁着的任务照样能读、能滚、能展开分组，只是改不了。
_LOCK_OFF_TYPES = (
    QLineEdit, QComboBox, QAbstractSpinBox, QCheckBox, QRadioButton,
    QPushButton, QToolButton, QTextEdit, QPlainTextEdit, QAbstractItemView,
)
from scheduler import (load_schedule, normalize_time, due_tasks, mark_started,
                       mark_finished, persist_task, next_run_text,
                       last_run_text, mode_text, norm_mode, norm_interval,
                       normalize_times, TASKS_DIR)

BASE_DIR = app_paths.base_dir()
IS_FROZEN = app_paths.is_frozen()


def _child_exe():
    """定时子进程要启动的那个 exe。

    Nuitka standalone 下 sys.executable 就是 exe 自己；个别启动方式会给个怪值
    或者空串，那时退回「程序目录 + 自己的文件名」，别让定时任务因为一个路径
    就整晚跑不起来。
    """
    exe = (sys.executable or "").strip()
    if exe and os.path.isfile(exe):
        return exe
    argv0 = (sys.argv[0] or "").strip()
    cands = []
    if argv0:
        cands.append(argv0)
        cands.append(os.path.join(BASE_DIR, os.path.basename(argv0)))
    for c in cands:
        try:
            if c and os.path.isfile(c):
                return os.path.abspath(c)
        except OSError:
            continue
    return exe or argv0


# 表格来源的默认文件名过滤：网页导出可能是 xlsx / xls / csv，一次全兜住
TABLE_PATTERN = "*.xlsx|*.xls|*.csv"
# 旧版配置路径：只在首次迁移时用，迁移后一切以 tasks/*.task.json 为准
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")


# 界面紧凑化 + 现代化：只调尺寸、圆角、淡色块，不碰系统字体，
# 这样在别人的 Win10/Win11 上也不会跑版。
COMPACT_QSS = """
QWidget { font-size: 9pt; }

/* ---- 分组：淡灰细边 + 圆角，比系统默认的凹陷框干净 */
QGroupBox {
    margin-top: 13px; padding-top: 4px; font-weight: 600;
    border: 1px solid #e4e8ee; border-radius: 6px;
    background: #ffffff;
}
QGroupBox::title {
    subcontrol-origin: margin; subcontrol-position: top left;
    left: 9px; padding: 0 5px; color: #33404f;
}
/* 子菜单页里的分组不带标题，顶部就该少留白 */
QGroupBox#plain { margin-top: 4px; padding-top: 2px; }

/* ---- 输入类 */
QLineEdit, QComboBox, QSpinBox, QDateEdit, QDateTimeEdit, QTimeEdit {
    min-height: 20px; padding: 0 6px;
    border: 1px solid #d8dde5; border-radius: 5px; background: #ffffff;
}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus,
QDateEdit:focus, QDateTimeEdit:focus, QTimeEdit:focus {
    border: 1px solid #2f6fd0;
}
QLineEdit:read-only { background: #f7f8fa; color: #5a6470; }
QComboBox::drop-down {
    subcontrol-origin: padding; subcontrol-position: center right;
    width: 18px; border: none; background: transparent;
}
QComboBox::down-arrow {
    image: url("__ARROW_PNG__"); width: 11px; height: 11px;
}
QComboBox::down-arrow:disabled { image: none; }
QComboBox QAbstractItemView {
    border: 1px solid #d8dde5; border-radius: 5px;
    background: #ffffff; selection-background-color: #e2ecfb;
    selection-color: #1d5fb8;
}

/* ---- 按钮 */
QPushButton {
    min-height: 20px; padding: 2px 10px;
    border: 1px solid #d4dae3; border-radius: 5px;
    background: #ffffff; color: #2c333c;
}
QPushButton:hover { background: #f1f5fb; border-color: #b9c9e0; }
QPushButton:pressed { background: #e4edf9; }
QPushButton:disabled {
    color: #9aa3ad; background: #f6f7f9; border-color: #e5e8ec;
}
QPushButton#primary {
    background: #2f6fd0; border-color: #2f6fd0;
    color: #ffffff; font-weight: 600; padding: 3px 18px;
}
QPushButton#primary:hover { background: #2861b8; border-color: #2861b8; }
QPushButton#primary:pressed { background: #22539d; }
QPushButton#primary:disabled {
    background: #aac3e6; border-color: #aac3e6; color: #ffffff;
}

/* ---- 左侧导航 */
QListWidget#nav {
    border: none; background: #f6f8fb; border-radius: 8px;
    outline: none; padding: 6px 0;
}
QListWidget#nav::item {
    padding: 10px 11px; margin: 2px 7px; border-radius: 6px;
    color: #3d4650;
}
QListWidget#nav::item:hover { background: #eaefF7; }
QListWidget#nav::item:selected {
    background: #e2ecfb; color: #1d5fb8; font-weight: 600;
}

/* ---- 顶部子菜单（风琴式） */
QToolButton#subtabs {
    padding: 4px 15px; margin-right: 2px;
    border: 1px solid transparent; border-radius: 13px;
    background: transparent; color: #4a5563;
}
QToolButton#subtabs:hover { background: #eef2f8; }
QToolButton#subtabs:checked {
    background: #e2ecfb; border-color: #c3d9f5;
    color: #1d5fb8; font-weight: 600;
}

/* ---- 进度 / 日志 */
QProgressBar {
    max-height: 15px; border: 1px solid #e1e5eb; border-radius: 4px;
    background: #f1f3f6; text-align: center; color: #3d4650;
}
QProgressBar::chunk { background: #2f6fd0; border-radius: 3px; }
QTextEdit#log {
    border: 1px solid #e4e8ee; border-radius: 6px; background: #fbfcfd;
}

QCheckBox, QRadioButton { spacing: 5px; }
QTabBar::tab { padding: 4px 10px; }
QTabWidget::pane { border: 1px solid #e4e8ee; border-radius: 6px; top: -1px; }
QHeaderView::section { padding: 2px 5px; }
QTableWidget {
    gridline-color: #e2e6ec; border: 1px solid #e4e8ee; border-radius: 4px;
}
QSplitter::handle { width: 6px; height: 6px; }
"""


def _combo_arrow_png():
    """QComboBox 下拉小三角的图片路径（QSS 的 image:url() 用）。

    为什么要自己画：全局 QSS 一旦给 QComboBox::drop-down 设了样式，Qt 就切到
    「样式表绘制」模式，不再画系统箭头；这时不显式给 down-arrow 指一张图，
    右端就只剩一块空白（现象就是「小三角看不见，但点那个位置能弹出下拉」）。
    图片放临时目录，不往安装目录写（Program Files 下不可写）。
    """
    # 文件名带版本号：改了画法就必须换名字，否则临时目录里的旧图会被复用
    path = os.path.join(tempfile.gettempdir(), "autosend_combo_arrow_v2.png")
    try:
        if os.path.isfile(path) and os.path.getsize(path) > 0:
            return path
    except OSError:
        pass
    try:
        pm = QPixmap(11, 11)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        try:
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor("#4b5563"))
            # 5 行像素堆一个下三角：宽 9 → 1，正好居中于 11×11 画布
            for i in range(5):
                p.drawRect(1 + i, 3 + i, 9 - 2 * i, 1)
        finally:
            p.end()
        pm.save(path, "PNG")
        return path if os.path.isfile(path) else ""
    except Exception:
        return ""


def app_qss():
    """全局样式表：把下拉箭头图片的真实路径填进 QSS 占位符。"""
    arrow = _combo_arrow_png()
    if not arrow:
        # 画不出来（极端环境）就别留 down-arrow 规则，让 Qt 自己画默认箭头
        return COMPACT_QSS.replace(
            'QComboBox::down-arrow {\n'
            '    image: url("__ARROW_PNG__"); width: 11px; height: 11px;\n}\n', "")
    return COMPACT_QSS.replace("__ARROW_PNG__", arrow.replace("\\", "/"))


def app_icon():
    """程序图标（窗口/对话框用）。资源缺失时返回空 QIcon，Qt 用默认图标。"""
    path = app_paths.icon_png()
    if path:
        icon = QIcon(path)
        if not icon.isNull():
            return icon
    return QIcon()

def _push_wecom_file(robot, path, book_cfg, log, **kw):
    """企微推一次：文件按「发送用表格」设置决定发原表还是发精选表。

    精选表（只留几个 sheet + 值化）是这次现生成的，推完就删。
    """
    with send_book.sending(path, book_cfg, log=log) as fp:
        return robot.push(file_path=fp, **kw)


# ---------------------------------------------------------------- 后台线程

class RunCancelled(Exception):
    """用户点了「停止」。不是错误，日志里不该当成异常刷一屏 traceback。"""


class Worker(QThread):
    """通用后台执行器：跑一个函数，通过信号回报日志/进度/结果/异常。"""

    log = pyqtSignal(str)
    progress = pyqtSignal(int)
    finished_ok = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(self, fn, parent=None):
        super().__init__(parent)
        self.fn = fn

    def run(self):
        try:
            result = self.fn(self.log.emit, self.progress.emit)
            self.finished_ok.emit(result)
        except Exception:
            self.failed.emit(traceback.format_exc())


class ScheduleRunner(QThread):
    """定时任务执行器：队列逐个跑，子进程隔离 + 看门狗超时强杀。

    为什么用子进程：任务里截图等步骤可能被 Excel/WPS 弹窗挂住，
    进程内线程无法安全杀死；子进程可以真正 kill，队列才能继续往下走。
    """

    task_started = pyqtSignal(dict)
    task_log = pyqtSignal(str)
    task_finished = pyqtSignal(dict, str, str)   # task, status, error
    all_done = pyqtSignal()

    def __init__(self, max_runtime_sec=1800, parent=None):
        super().__init__(parent)
        self.max_runtime_sec = max(5, int(max_runtime_sec))
        self._q = queue.Queue()
        self._stopping = False
        self._current_proc = None

    def submit(self, task):
        self._q.put(task)

    def pending(self):
        """队列里还没跑的任务数（界面据此判断「队列是否空闲」）。"""
        return max(0, self._q.qsize())

    def stop(self):
        """要求停止：杀当前子进程 + 队列里不再取新任务。"""
        self._stopping = True
        proc = self._current_proc
        if proc is not None:
            try:
                proc.kill()
            except Exception:
                pass
        self._q.put(None)

    def run(self):
        while True:
            item = self._q.get()
            if item is None or self._stopping:
                break
            self.task_started.emit(item)
            status, err = self._run_one(item)
            self.task_finished.emit(item, status, err)
        self.all_done.emit()

    def _run_one(self, task):
        """跑一个任务；失败按任务自己的设置自动重试（整跑重来）。

        重试放在这一层（而不是子进程里）：子进程是一次性的，重试要重新拉
        一个干净的子进程，才能把上一次的残留状态（Excel 句柄、临时文件）
        一起丢掉。等待期间可以随时 stop（点停止/退出会立刻中断）。
        """
        cfg_path = task.get("config_path") or ""
        pol = dict(retry_policy.DEFAULT_RETRY)
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                pol = retry_policy.plan(json.load(f))
        except Exception:
            pass

        attempt = 0
        while True:
            status, err = self._run_once(task)
            if status in ("ok", "skipped"):
                if attempt:
                    self.task_log.emit(f"✔ 重试第 {attempt} 次成功")
                return status, err
            if attempt >= pol["times"]:
                if attempt:
                    err = f"{err}（已自动重试 {attempt} 次仍失败）"
                return status, err
            if not retry_policy.is_retryable(err):
                if pol["times"] > 0:
                    err = f"{err}（这类错误重试也没用，直接报错）"
                return status, err
            attempt += 1
            self.task_log.emit(f"✘ 失败：{retry_policy.err_text(err)}")
            self.task_log.emit(
                f"  {pol['gap_sec']} 秒后自动重试（第 {attempt}/{pol['times']} 次）")
            if not retry_policy.wait(pol["gap_sec"],
                                     lambda: self._stopping) or self._stopping:
                self.task_log.emit("  重试等待中被停止，本次不再重试")
                return "failed", "已停止（等待自动重试时被取消）"

    def _run_once(self, task):
        cfg_path = task.get("config_path") or ""
        if not os.path.exists(cfg_path):
            return "failed", f"任务配置文件不存在: {cfg_path}"
        # 卡死风险预检：配置读得出、关键路径非空，跑之前就拦掉
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
        except Exception as e:
            return "failed", f"配置文件读取失败: {e}"
        z = cfg.get("zip") or {}
        tpl = cfg.get("template") or {}
        missing = []
        z_label = source_label(norm_source_type(z.get("source_type")))
        if (z.get("mode") or "folder").lower() == "file":
            if not z.get("path"):
                missing.append(f"原始表{z_label}文件")
            elif not os.path.exists(z["path"]):
                return "failed", f"{z_label}不存在: {z['path']}"
        else:
            if not z.get("dir"):
                missing.append(f"{z_label}文件夹")
            elif not os.path.isdir(z["dir"]):
                return "failed", f"{z_label}文件夹不存在: {z['dir']}"
        if not tpl.get("path"):
            missing.append("通报表模板")
        elif not os.path.exists(str(tpl["path"])):
            # 换电脑/文件搬家后路径失效：定时会一直失败，这里直接说清是哪个文件
            return "failed", (f"模板文件不存在: {tpl['path']}"
                              "（任务里存的是旧路径，重新选模板后保存任务）")
        if not (tpl.get("sheets") or []):
            missing.append("写入设置(Sheet/起始列/公式列)")
        if missing:
            return "failed", (f"配置缺少 {missing}"
                              "（先在界面上配好，再添加为定时任务）")

        # 打包成 exe 后没有 run_once.py 可启动，改成让 exe 自己以 --run-once
        # 再跑一遍（同一份代码，子进程隔离 + 看门狗照旧生效）。
        # --no-result-notify：界面收到 task_finished 后统一发结果通知，避免重复发。
        if IS_FROZEN:
            cmd = [_child_exe(), "--run-once",
                   os.path.abspath(cfg_path), "--scheduled"]
        else:
            cmd = [sys.executable, os.path.join(BASE_DIR, "run_once.py"),
                   os.path.abspath(cfg_path), "--scheduled"]
        cmd.append("--no-result-notify")
        if task.get("push"):
            cmd.append("--push")
        # 走 proc_spawn：三样标准输入输出全部显式给，不靠继承。
        # 直接 Popen 时 stdin 是继承父进程的，程序被安装器 / 开机自启 /
        # 任务计划拉起来时那个句柄可能是坏的，子进程会以
        # [WinError 6] 句柄无效 一秒都起不来（2026-10-31 现场）。
        try:
            self._current_proc = proc_spawn.popen_capture(cmd, cwd=BASE_DIR)
        except Exception as e:
            self._current_proc = None
            return "failed", (
                f"子进程启动失败: {e}\n"
                f"程序: {cmd[0]}\n"
                f"{proc_spawn.spawn_diag()}")

        out_q = queue.Queue()

        def _drain(pipe):
            try:
                for line in iter(pipe.readline, ""):
                    out_q.put(line)
            except Exception:
                pass
            finally:
                try:
                    pipe.close()
                except Exception:
                    pass

        threading.Thread(target=_drain, args=(self._current_proc.stdout,),
                         daemon=True).start()
        # 看门狗时长按任务自己的配置（任务文件里可单独设），否则用默认值
        limit = max(5, int(task.get("max_runtime_sec") or self.max_runtime_sec))
        deadline = time.time() + limit
        proc = self._current_proc
        skipped_msg = ""   # 子进程报 SKIPPED: 说明包没更新，本次主动跳过
        while True:
            if time.time() > deadline:
                try:
                    proc.kill()
                    proc.wait(timeout=5)
                except Exception:
                    pass
                return "timeout", (
                    f"超过最大运行时长 {limit}s，已强制结束"
                    "（检查是否有弹窗挡住，或把看门狗时长调大）")
            try:
                line = out_q.get(timeout=0.5)
                text = line.rstrip()
                if text.startswith("SKIPPED:"):
                    skipped_msg = text[len("SKIPPED:"):].strip()
                self.task_log.emit(text)
            except queue.Empty:
                if proc.poll() is not None:
                    while True:   # 进程已退出，把残余输出读完
                        try:
                            text = out_q.get(timeout=0.3).rstrip()
                            if text.startswith("SKIPPED:"):
                                skipped_msg = text[len("SKIPPED:"):].strip()
                            self.task_log.emit(text)
                        except queue.Empty:
                            break
                    break
        self._current_proc = None
        rc = proc.poll()
        # run_once.py 的退出码：0=成功 2=跳过 1=失败
        if rc in (0, 2):
            if skipped_msg:
                return "skipped", skipped_msg
            if rc == 2:
                return "skipped", "子进程判断为跳过"
            return "ok", ""
        return "failed", f"子进程退出码 {rc}"


class LockDialog(QDialog):
    """启动时的程序锁。密码错 5 次直接退出，避免被无限试。"""

    MAX_TRIES = 5

    def __init__(self, hint="", parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"{app_paths.APP_NAME} — 程序锁")
        self.setWindowIcon(app_icon())
        self.setWindowFlags(self.windowFlags()
                            | Qt.WindowType.WindowStaysOnTopHint)
        self.resize(400, 170)
        self._tries = 0

        lay = QVBoxLayout(self)
        title = QLabel("<b>请输入程序密码</b>")
        title.setStyleSheet("font-size:14px")
        lay.addWidget(title)
        self.ed = QLineEdit()
        self.ed.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed.setPlaceholderText("程序密码")
        self.ed.returnPressed.connect(self._try_unlock)
        lay.addWidget(self.ed)
        if hint:
            h = QLabel(f"提示：{hint}")
            h.setStyleSheet("color:#666")
            lay.addWidget(h)
        self.lbl = QLabel("")
        self.lbl.setStyleSheet("color:#c62828")
        lay.addWidget(self.lbl)

        row = QHBoxLayout()
        self.btn_ok = QPushButton("解锁")
        self.btn_ok.setDefault(True)
        self.btn_ok.setMinimumHeight(30)
        self.btn_ok.clicked.connect(self._try_unlock)
        btn_quit = QPushButton("退出")
        btn_quit.clicked.connect(self.reject)
        row.addWidget(self.btn_ok, 2)
        row.addWidget(btn_quit, 1)
        lay.addLayout(row)

    def showEvent(self, event):
        super().showEvent(event)
        self.ed.setFocus()

    def _try_unlock(self):
        if app_settings.verify(self.ed.text()):
            self.accept()
            return
        self._tries += 1
        left = self.MAX_TRIES - self._tries
        if left <= 0:
            QMessageBox.critical(self, "程序锁",
                                 "密码错误次数过多，程序将退出。")
            self.reject()
            return
        self.lbl.setText(f"密码不对，还可尝试 {left} 次")
        self.ed.clear()
        self.ed.setFocus()


class TaskLockDialog(QDialog):
    """任务配置锁的输入框（设密码 / 输密码解锁 / 改密码）。

    和启动时的程序锁（LockDialog）分开写，因为语义完全不同：
    程序锁错 5 次要退出程序；这里的错 5 次只是关掉窗口，任务继续只读。
    """

    MAX_TRIES = 5
    MIN_LEN = 4

    def __init__(self, mode="set", cfg=None, name="", parent=None):
        super().__init__(parent)
        self.mode = mode
        self.cfg = cfg if isinstance(cfg, dict) else {}
        self.password = ""
        self.hint = task_lock.hint_of(self.cfg)
        self._tries = 0
        self.setWindowIcon(app_icon())
        self.resize(430, 220 if mode == "unlock" else 260)

        lay = QVBoxLayout(self)
        title = QLabel("")
        title.setStyleSheet("font-size:14px")
        lay.addWidget(title)

        self.ed1 = QLineEdit()
        self.ed1.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed2 = QLineEdit()
        self.ed2.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_hint = QLineEdit()
        self.ed_hint.setMaxLength(40)
        self.ed_hint.setPlaceholderText("提示（可选，忘了密码时看得见，别写密码本身）")

        if mode == "unlock":
            self.setWindowTitle("解锁任务配置")
            title.setText(f"<b>任务 [{name}] 已上锁</b>")
            self.ed1.setPlaceholderText("任务密码")
            lay.addWidget(self.ed1)
            if self.hint:
                h = QLabel(f"密码提示：{self.hint}")
                h.setStyleSheet("color:#666")
                lay.addWidget(h)
        else:
            self.setWindowTitle("给任务上锁" if mode == "set"
                                else "修改任务密码")
            title.setText("<b>给这个任务文件加密码锁</b>" if mode == "set"
                          else "<b>修改任务密码</b>")
            lay.addWidget(QLabel(f"任务：{name}"))
            self.ed1.setPlaceholderText(
                f"新密码（至少 {self.MIN_LEN} 位）")
            self.ed2.setPlaceholderText("再输一次")
            lay.addWidget(self.ed1)
            lay.addWidget(self.ed2)
            lay.addWidget(self.ed_hint)

        self.lbl = QLabel("")
        self.lbl.setStyleSheet("color:#c62828")
        lay.addWidget(self.lbl)

        if mode != "unlock":
            note = QLabel(
                "<span style='color:#888'>锁上以后：这个任务在界面里只能看"
                "不能改，保存/改名/删除都会被拦；<b>定时和后台运行照常</b>。"
                "密码跟着配置文件走，换电脑也还在。<br>"
                "（这是防误点，不是加密：任务文件是明文 JSON，"
                "用记事本删掉 _meta 里的 lock 段就能解开。）</span>")
            note.setWordWrap(True)
            lay.addWidget(note)

        row = QHBoxLayout()
        self.btn_ok = QPushButton(
            {"unlock": "解锁", "change": "改密码"}.get(mode, "上锁"))
        self.btn_ok.setDefault(True)
        self.btn_ok.setMinimumHeight(30)
        self.btn_ok.clicked.connect(self._on_ok)
        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        row.addWidget(self.btn_ok, 2)
        row.addWidget(btn_cancel, 1)
        lay.addLayout(row)

        self.ed1.returnPressed.connect(self._on_ok)
        self.ed2.returnPressed.connect(self._on_ok)

    def showEvent(self, event):
        super().showEvent(event)
        self.ed1.setFocus()

    def _on_ok(self):
        if self.mode == "unlock":
            self._try_unlock()
            return
        p1, p2 = self.ed1.text(), self.ed2.text()
        if len(p1) < self.MIN_LEN:
            self.lbl.setText(f"密码太短了，至少 {self.MIN_LEN} 位")
            self.ed1.setFocus()
            return
        if p1 != p2:
            self.lbl.setText("两次输入的密码不一样")
            self.ed2.clear()
            self.ed2.setFocus()
            return
        self.password = p1
        self.hint = self.ed_hint.text().strip()
        self.accept()

    def _try_unlock(self):
        if task_lock.verify(self.cfg, self.ed1.text()):
            self.password = self.ed1.text()
            self.accept()
            return
        self._tries += 1
        left = self.MAX_TRIES - self._tries
        if left <= 0:
            self.reject()
            return
        self.lbl.setText(f"密码不对，还可尝试 {left} 次")
        self.ed1.clear()
        self.ed1.setFocus()


class TaskPicker(QDialog):
    """任务选择框 —— 替代原来 start.bat 里的 CMD 选择菜单。

    每个任务一行：名称 / 定时 / 下次运行 / 上次结果 / 配置文件，
    双击或点「打开这个任务」进入；也可以在框里直接新建任务。
    """

    def __init__(self, current=None, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"选择任务 — {app_paths.APP_NAME}")
        self.setWindowIcon(app_icon())
        self.resize(780, 420)
        self._path = ""

        lay = QVBoxLayout(self)
        tip = QLabel("<b>选择要打开的任务</b>　每个任务 = 一个配置文件，"
                     "表格方式、明道云、定时、通知设置都在这个文件里")
        tip.setWordWrap(True)
        lay.addWidget(tip)

        self.tbl = QTableWidget(0, 5)
        self.tbl.setHorizontalHeaderLabels(
            ["任务", "定时", "下次运行", "上次结果", "配置文件"])
        self.tbl.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.tbl.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.tbl.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.tbl.verticalHeader().setVisible(False)
        hh = self.tbl.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        hh.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.tbl.doubleClicked.connect(lambda *_: self._accept())
        lay.addWidget(self.tbl, 1)

        row = QHBoxLayout()
        self.btn_ok = QPushButton("打开这个任务")
        self.btn_ok.setDefault(True)
        self.btn_ok.setMinimumHeight(30)
        self.btn_ok.setStyleSheet("font-weight:bold")
        self.btn_ok.clicked.connect(self._accept)
        btn_new = QPushButton("新建任务…")
        btn_new.clicked.connect(self._on_new)
        btn_dir = QPushButton("打开任务文件夹")
        btn_dir.clicked.connect(lambda: self._open_dir())
        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        row.addWidget(self.btn_ok)
        row.addWidget(btn_new)
        row.addWidget(btn_dir)
        row.addStretch(1)
        row.addWidget(btn_cancel)
        lay.addLayout(row)

        self._fill(current)

    def _open_dir(self):
        try:
            task_store.ensure_dir()
            os.startfile(task_store.TASKS_DIR)
        except Exception:
            pass

    def _fill(self, current=None):
        self.tbl.setRowCount(0)
        cur = os.path.abspath(current or "")
        pick = -1
        for t in load_schedule().get("tasks", []):
            r = self.tbl.rowCount()
            self.tbl.insertRow(r)
            p = t.get("config_path") or ""
            locked = task_lock.is_locked_file(p)
            nm = t.get("name") or ""
            item0 = QTableWidgetItem(("🔒 " + nm) if locked else nm)
            if locked:
                item0.setToolTip("这个任务已上锁：打开后是只读的，"
                                 "要改配置得先输密码解锁")
            self.tbl.setItem(r, 0, item0)
            self.tbl.setItem(r, 1, QTableWidgetItem(
                f"每日 {t.get('time')}" if t.get("enabled") else "未启用"))
            self.tbl.setItem(r, 2, QTableWidgetItem(next_run_text(t)))
            self.tbl.setItem(r, 3, QTableWidgetItem(last_run_text(t)))
            self.tbl.setItem(r, 4, QTableWidgetItem(os.path.basename(p)))
            it = self.tbl.item(r, 0)
            if it is not None:
                it.setData(Qt.ItemDataRole.UserRole, p)
            if cur and os.path.abspath(p) == cur:
                pick = r
        if self.tbl.rowCount():
            self.tbl.selectRow(pick if pick >= 0 else 0)

    def _cur_path(self):
        r = self.tbl.currentRow()
        if r < 0:
            return ""
        it = self.tbl.item(r, 0)
        return (it.data(Qt.ItemDataRole.UserRole) if it is not None else "") or ""

    def _accept(self):
        p = self._cur_path()
        if not p:
            QMessageBox.information(self, "提示", "请先选中一个任务")
            return
        self._path = p
        self.accept()

    def _on_new(self):
        name, ok = QInputDialog.getText(self, "新建任务",
                                        "任务名称（如：昌乐装机清零）：")
        if not ok or not name.strip():
            return
        path, _ = task_store.create_task(name.strip())
        self._fill(path)

    def selected_task(self):
        return self._path


class PushFilterDialog(QDialog):
    """条件编辑框（写入筛选 / 原始表预筛 共用）。

    同一个引擎，两处用途，只有生效位置不同：

    - scope="push"  ：成品表里**哪些行**要写进明道云（成品表本身全量）
    - scope="source"：原始表里**哪些行**参与生成（成品表也会少行）

    列名可下拉选（表头读到的话），也可手打；条件支持等于/包含/不包含/
    属于/为空/大于…，见 row_filter.OPS。
    """

    def __init__(self, cfg=None, headers=None, parent=None, scope="push"):
        super().__init__(parent)
        import row_filter as rf

        self.scope = "source" if str(scope).lower() == "source" else "push"
        src_mode = self.scope == "source"
        self.setWindowTitle(
            "原始表预筛 — 只保留符合条件的原始行" if src_mode
            else "写入筛选 — 只把符合条件的行写进明道云")
        self.setWindowIcon(app_icon())
        self.resize(780, 470)
        cfg = cfg or {}
        self._headers = [str(h) for h in (headers or []) if str(h).strip()]
        col_hint = "原始表表头原文" if src_mode else "成品表的表头原文"

        lay = QVBoxLayout(self)
        if src_mode:
            tip_text = (
                "<b>这里是「生成前」的预筛</b>：没通过条件的行<b>不会进成品表</b>，"
                "也不会写进明道云，企微发的表同样少行。<br>"
                "列名要写原始表的表头原文（Excel 第一行的字）。例："
                "区县 <i>等于</i> 长安区、归档时间 <i>大于等于</i> 2026-10-01。")
        else:
            tip_text = (
                "<b>这里是「上传前」的筛选</b>：成品表照旧全量生成，"
                "只是<b>没通过条件的行不写进明道云</b>。<br>"
                "列名要写成品表的表头原文（Excel 第一行的字），"
                "不是明道云里的字段名。例：区县 <i>等于</i> 长安区、"
                "处理状态 <i>不包含</i> 已完成。")
        tip = QLabel(tip_text)
        tip.setWordWrap(True)
        lay.addWidget(tip)

        hint = QLabel(
            "值里可以写多个关键词，用逗号/顿号/竖线分隔：「包含」是命中任一就算、"
            "「不包含」是全都命中不了才算（例如 <b>不包含 驳回,归档</b> = "
            "这两类都排除）。要搜带逗号的整串就加引号：<b>\"驳回,归档\"</b>。")
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#888")
        lay.addWidget(hint)

        self.ck_on = QCheckBox(
            "启用原始表预筛（不勾 = 原始表全量下行）" if src_mode
            else "启用写入筛选（不勾 = 成品表所有行都写入）")
        self.ck_on.setChecked(bool(cfg.get("enabled")))
        self.ck_on.toggled.connect(self._refresh_enabled)
        lay.addWidget(self.ck_on)

        row = QHBoxLayout()
        row.addWidget(QLabel("多个条件之间："))
        self.cmb_logic = QComboBox()
        self.cmb_logic.addItem("全部满足（并且）", userData="and")
        self.cmb_logic.addItem("任一满足（或者）", userData="or")
        if str(cfg.get("logic") or "and").strip().lower() == "or":
            self.cmb_logic.setCurrentIndex(1)
        self.cmb_logic.setToolTip(
            "全部满足：每一条都要成立才写（常用的「同时满足几个条件」）\n"
            "任一满足：任意一条成立就写（相当于几个条件取并集）")
        row.addWidget(self.cmb_logic)
        row.addStretch(1)
        self.lbl_cols = QLabel(
            f"可选列 {len(self._headers)} 个" if self._headers else
            "还没读到表头（可手打列名）")
        self.lbl_cols.setStyleSheet("color:#888")
        row.addWidget(self.lbl_cols)
        lay.addLayout(row)

        self.tbl = QTableWidget(0, 3)
        self.tbl.setHorizontalHeaderLabels(
            ["原始表列名" if src_mode else "成品表列名", "条件", "值"])
        self.tbl.horizontalHeader().setSectionResizeMode(
            2, QHeaderView.ResizeMode.Stretch)
        self.tbl.setColumnWidth(0, 190)
        self.tbl.setColumnWidth(1, 140)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows)
        lay.addWidget(self.tbl, 1)

        for c in (cfg.get("conditions") or []):
            if isinstance(c, dict):
                self._add_row(c.get("column"), c.get("op"), c.get("value"))
        if not self.tbl.rowCount():
            self._add_row("", "eq", "")

        btns = QHBoxLayout()
        b_add = QPushButton("添加条件")
        b_add.clicked.connect(lambda: self._add_row("", "eq", ""))
        b_del = QPushButton("删除选中")
        b_del.clicked.connect(self._del_rows)
        b_cols = QPushButton("载入表头列名")
        b_cols.setToolTip("从成品表（没跑过就用模板）第 1 行读列名，"
                          "填进左边下拉，省得手打")
        b_cols.clicked.connect(self._load_headers)
        for b in (b_add, b_del, b_cols):
            btns.addWidget(b)
        btns.addStretch(1)
        lay.addLayout(btns)

        foot = QHBoxLayout()
        self.lbl_preview = QLabel("")
        self.lbl_preview.setWordWrap(True)
        self.lbl_preview.setStyleSheet("color:#0a7d32")
        foot.addWidget(self.lbl_preview, 1)
        b_ok = QPushButton("确定")
        b_ok.setDefault(True)
        b_ok.clicked.connect(self._on_ok)
        b_cancel = QPushButton("取消")
        b_cancel.clicked.connect(self.reject)
        foot.addWidget(b_ok)
        foot.addWidget(b_cancel)
        lay.addLayout(foot)

        self._refresh_enabled()
        self._refresh_preview()

    # ---------------- 表格行

    def _add_row(self, col, op, val):
        import row_filter as rf
        r = self.tbl.rowCount()
        self.tbl.insertRow(r)

        cmb = QComboBox()
        cmb.setEditable(True)
        if self._headers:
            cmb.addItems(self._headers)
        cmb.setCurrentText("" if col is None else str(col))
        self.tbl.setCellWidget(r, 0, cmb)

        cmb_op = QComboBox()
        for key in rf.OP_ORDER:
            cmb_op.addItem(rf.op_label(key), userData=key)
        want = str(op or "eq").strip().lower()
        idx = cmb_op.findData(want)
        cmb_op.setCurrentIndex(idx if idx >= 0 else 0)
        self.tbl.setCellWidget(r, 1, cmb_op)

        item = QTableWidgetItem("" if val is None else str(val))
        self.tbl.setItem(r, 2, item)

        # 「为空 / 不为空」不需要填值，灰掉更不容易填错
        cmb_op.currentIndexChanged.connect(
            lambda _i, row=r: self._sync_value_enabled(row))
        self._sync_value_enabled(r)

    def _sync_value_enabled(self, r):
        import row_filter as rf
        cmb_op = self.tbl.cellWidget(r, 1)
        op = (cmb_op.currentData() if cmb_op else "eq") or "eq"
        need = rf.op_needs_value(op)
        item = self.tbl.item(r, 2)
        if item is None:
            item = QTableWidgetItem("")
            self.tbl.setItem(r, 2, item)
        flags = item.flags()
        if need:
            item.setFlags(flags | Qt.ItemFlag.ItemIsEnabled
                          | Qt.ItemFlag.ItemIsEditable)
        else:
            item.setText("")
            item.setFlags(flags & ~Qt.ItemFlag.ItemIsEditable)

    def _del_rows(self):
        rows = sorted({i.row() for i in self.tbl.selectedIndexes()},
                      reverse=True)
        if not rows and self.tbl.rowCount():
            rows = [self.tbl.rowCount() - 1]      # 没选就删最后一行
        for r in rows:
            self.tbl.removeRow(r)

    def _load_headers(self):
        if not self._headers:
            self.lbl_preview.setText(
                "没读到表头：先在「明细上传」里选好源 Sheet，"
                "或者跑一次生成成品表；也可以直接手打列名")
            return
        for r in range(self.tbl.rowCount()):
            cmb = self.tbl.cellWidget(r, 0)
            if cmb is not None:
                cmb.clear()
                cmb.addItems(self._headers)
        self.lbl_preview.setText(f"已载入 {len(self._headers)} 个列名")

    # ---------------- 状态

    def _refresh_enabled(self, *_):
        # 条件表始终可编辑：先勾「启用」再填条件那种顺序最容易忘，
        # 开关只决定保存后生不生效，预览里会说清楚。
        self._refresh_preview()

    def _refresh_preview(self):
        try:
            import row_filter as rf
            self.lbl_preview.setText(rf.summary_text(self.values()))
        except Exception as e:                     # 预览出错不影响编辑
            self.lbl_preview.setText(f"（预览失败：{e}）")

    # ---------------- 取值

    def _row_values(self):
        conds = []
        for r in range(self.tbl.rowCount()):
            cmb = self.tbl.cellWidget(r, 0)
            col = ((cmb.currentText() if cmb else "") or "").strip()
            cmb_op = self.tbl.cellWidget(r, 1)
            op = (cmb_op.currentData() if cmb_op else "eq") or "eq"
            item = self.tbl.item(r, 2)
            val = (item.text() if item is not None else "").strip()
            if not col and not val:
                continue                          # 整行空着就跳过
            conds.append({"column": col, "op": op, "value": val})
        return conds

    def values(self):
        return {
            "enabled": bool(self.ck_on.isChecked()),
            "logic": self.cmb_logic.currentData() or "and",
            "conditions": self._row_values(),
        }

    def _on_ok(self):
        import row_filter as rf
        cfg = self.values()
        problems = rf.validate(cfg)
        if problems and cfg["enabled"]:
            QMessageBox.warning(
                self, "条件有问题",
                "这些条件还不能用，改好再确定：\n\n" + "\n".join(problems))
            return
        self.accept()


class SiteLoginDialog(QDialog):
    """⑩ 站点登录的「随手登录」弹窗。

    为什么要有它：跑任务时才发现会话过期，用户还得滚到左边 ⑩ 那一栏重新
    登录、再回来点一次「开始处理」。这里把同一套操作搬进弹窗，账号密码
    自动带出来（存的是同一份 site_sessions.json，弹窗里改过主界面也会跟着
    回显），登录成功后调用方自动接着跑，不用重开任务。
    """

    def __init__(self, parent, base="", user="", pwd="", reason=""):
        super().__init__(parent)
        self.setWindowTitle("站点登录（会话已过期）")
        self.setWindowIcon(app_icon())
        self.setModal(True)
        self.resize(560, 300)
        self._entry = None
        self._worker = None

        lay = QVBoxLayout(self)

        head = QLabel("登录内网报表平台")
        head.setStyleSheet("font-size:15px;font-weight:bold;color:#c62828")
        lay.addWidget(head)

        tip = QLabel(reason or "抓取时发现站点会话已失效，需要重新登录一次。")
        tip.setWordWrap(True)
        tip.setStyleSheet("color:#555")
        lay.addWidget(tip)

        form = QFormLayout()
        self.ed_base = QLineEdit(base or "")
        self.ed_base.setPlaceholderText("http://report.example.com:8999")
        form.addRow("站点地址：", self.ed_base)
        self.ed_user = QLineEdit(user or "")
        self.ed_user.setPlaceholderText("登录账号")
        form.addRow("账号：", self.ed_user)
        self.ed_pwd = QLineEdit(pwd or "")
        self.ed_pwd.setEchoMode(QLineEdit.EchoMode.Password)
        form.addRow("密码：", self.ed_pwd)
        lay.addLayout(form)

        row = QHBoxLayout()
        self.btn_sms = QPushButton("获取验证码")
        self.btn_sms.clicked.connect(self._on_sms)
        row.addWidget(self.btn_sms)
        row.addWidget(QLabel("短信码："))
        self.ed_vcode = QLineEdit()
        self.ed_vcode.setPlaceholderText("收到短信后填这里")
        self.ed_vcode.setFixedWidth(130)
        self.ed_vcode.returnPressed.connect(self._on_login)
        row.addWidget(self.ed_vcode)
        self.btn_login = QPushButton("登 录")
        self.btn_login.setDefault(True)
        self.btn_login.clicked.connect(self._on_login)
        row.addWidget(self.btn_login)
        row.addStretch(1)
        b_cancel = QPushButton("取消")
        b_cancel.clicked.connect(self.reject)
        row.addWidget(b_cancel)
        lay.addLayout(row)

        self.lbl = QLabel("先点「获取验证码」，收到短信后填进上面的框，再点「登录」。")
        self.lbl.setWordWrap(True)
        self.lbl.setStyleSheet("color:#666")
        lay.addWidget(self.lbl)

    def entry(self):
        return self._entry or {}

    def _params(self):
        return (self.ed_base.text().strip(), self.ed_user.text().strip(),
                self.ed_pwd.text())

    def _say(self, text, ok=None):
        self.lbl.setText(text)
        if ok is True:
            self.lbl.setStyleSheet("color:#0a7a3d")
        elif ok is False:
            self.lbl.setStyleSheet("color:#c62828")
        else:
            self.lbl.setStyleSheet("color:#666")

    def _on_sms(self):
        base, user, pwd = self._params()
        if not (base and user and pwd):
            QMessageBox.warning(self, "站点登录", "先填站点地址、账号和密码")
            return
        self.btn_sms.setEnabled(False)
        self._say("正在发送验证码…")

        def job(log, progress):
            # 账号密码在发码这一刻就落盘（和 ⑩ 那一栏共用一份）
            site_login.save_credentials(base, user, pwd)
            return site_login.send_sms(base, user, pwd)

        w = Worker(job, self)
        w.finished_ok.connect(self._sms_done)
        w.failed.connect(self._op_fail)
        w.finished.connect(lambda: self.btn_sms.setEnabled(True))
        self._worker = w
        w.start()

    def _sms_done(self, res):
        ok, msg = res
        self._say(("✔ " if ok else "✘ ") + str(msg), ok)
        if ok:
            self.ed_vcode.setFocus()

    def _on_login(self):
        base, user, pwd = self._params()
        vcode = self.ed_vcode.text().strip()
        if not (base and user and pwd and vcode):
            QMessageBox.warning(self, "站点登录",
                                "站点地址、账号、密码、短信码都要填")
            return
        self.btn_login.setEnabled(False)
        self._say("正在提交登录…")

        def job(log, progress):
            return site_login.login(base, user, pwd, vcode)

        w = Worker(job, self)
        w.finished_ok.connect(self._login_ok)
        w.failed.connect(self._op_fail)
        w.finished.connect(lambda: self.btn_login.setEnabled(True))
        self._worker = w
        w.start()

    def _login_ok(self, entry):
        self._entry = entry or {}
        self.accept()

    def _op_fail(self, tb):
        lines = [ln for ln in str(tb or "").strip().splitlines() if ln.strip()]
        self._say("✘ " + (lines[-1] if lines else "未知错误"), False)


class ErrorDialog(QDialog):
    """完整报错弹窗：多行、可滚动、可复制。

    以前用 QMessageBox.critical(..., tb_text.splitlines()[-1]) 只显示最后一
    行，明道云签名探测那种「15 种算法各自返回什么」的清单全被截掉，
    现场只剩一句没用的尾巴。这里把整段原样摊开。
    """

    def __init__(self, parent, title, text):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setWindowIcon(app_icon())
        self.resize(760, 460)
        self._text = text or ""

        lay = QVBoxLayout(self)
        head = QLabel("出错")
        head.setStyleSheet("font-size:15px;font-weight:bold;color:#c62828")
        lay.addWidget(head)

        hint = QLabel("下面是完整报错（可选中复制）。日志文件在 logs 目录里也有一份。")
        hint.setStyleSheet("color:#666")
        lay.addWidget(hint)

        self.view = QTextEdit()
        self.view.setReadOnly(True)
        self.view.setFont(QFont("Consolas", 9))
        self.view.setPlainText(self._text)
        lay.addWidget(self.view, 1)

        row = QHBoxLayout()
        b_copy = QPushButton("复制全部")
        b_copy.clicked.connect(self._copy)
        b_ok = QPushButton("知道了")
        b_ok.setMinimumHeight(28)
        b_ok.clicked.connect(self.accept)
        row.addWidget(b_copy)
        row.addStretch(1)
        row.addWidget(b_ok)
        lay.addLayout(row)

    def _copy(self):
        QApplication.clipboard().setText(self._text)


class SheetPickDialog(QDialog):
    """勾选「发送精选表」要保留哪几张 sheet。

    成品表常常五六张（全量工单、超时台账、通报…），发到群里别人只关心
    其中一两张。这里把成品表的 sheet 全列出来勾，勾中的才会进发送版。
    """

    def __init__(self, parent, names, checked=None, hint=""):
        super().__init__(parent)
        self.setWindowTitle("选择要发出去的 sheet")
        self.setWindowIcon(app_icon())
        self.resize(420, 460)
        want = set(str(x) for x in (checked or []))
        lay = QVBoxLayout(self)
        if hint:
            lbl = QLabel(hint)
            lbl.setStyleSheet("color:#666")
            lbl.setWordWrap(True)
            lay.addWidget(lbl)
        lay.addWidget(QLabel(
            "勾哪些，发送版里就只留哪些（其余整张去掉，公式会值化成结果）："))
        tip_static = ("\n表名带「_静态」的是 LET/FILTER 那张表算好后的纯值副本，"
                      "内容一样但读得出每一行 ——\n直接勾它就行，"
                      "带公式的原表不用再勾（外面那个开关会自动替换）。")
        if any(str(n).endswith(send_book.STATIC_SUFFIX) for n in names):
            lay.addWidget(QLabel("提示：" + tip_static.strip()))
        self.lst = QListWidget()
        for n in names:
            it = QListWidgetItem(str(n))
            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            if str(n).endswith(send_book.STATIC_SUFFIX):
                it.setToolTip("静态表：只有算好的值，没有公式 —— 发群/上传都读得全")
            it.setCheckState(Qt.CheckState.Checked if str(n) in want
                             else Qt.CheckState.Unchecked)
            self.lst.addItem(it)
        lay.addWidget(self.lst, 1)

        row = QHBoxLayout()
        b_all = QPushButton("全选")
        b_all.clicked.connect(lambda: self._set_all(True))
        b_none = QPushButton("全不选")
        b_none.clicked.connect(lambda: self._set_all(False))
        row.addWidget(b_all)
        row.addWidget(b_none)
        row.addStretch(1)
        b_ok = QPushButton("确定")
        b_ok.setDefault(True)
        b_ok.clicked.connect(self.accept)
        row.addWidget(b_ok)
        lay.addLayout(row)

    def _set_all(self, on):
        st = Qt.CheckState.Checked if on else Qt.CheckState.Unchecked
        for i in range(self.lst.count()):
            self.lst.item(i).setCheckState(st)

    def values(self):
        return [self.lst.item(i).text()
                for i in range(self.lst.count())
                if self.lst.item(i).checkState() == Qt.CheckState.Checked]


class ColumnPicker(QDialog):
    """从 Excel 里勾选要上传的列。

    现场最烦的是「一列一列去下拉里挑」，所以这里直接把源表表头列出来，
    勾哪几列就只上传哪几列。

    **每项都带列字母**（``装维人员姓名  ← L 列``）。成品表里同一个表头名
    可能出现两次（L 列是公式算出来的结论，BQ 列是源表原样带过来的），
    只显示名字的话用户根本看不出自己勾的是哪一列 —— 以前就是这样：勾了
    L 列，程序按名字找却读到了 BQ 列。所以：
      · 列表里一律显示「表头名 + 列字母」；
      · 重名时，勾中的那一列会被钉住（``装维人员姓名@L``），不再含糊。
    """

    def __init__(self, parent, headers, checked=None, source="", cells=None,
                 title="选择要上传的列", tip=""):
        super().__init__(parent)
        self.setWindowTitle(title or "选择要上传的列")
        self.setWindowIcon(app_icon())
        self.resize(520, 560)
        checked = set(checked or [])
        # cells: [(列字母, 表头名)]，有它才能显示列字母并在重名时钉列。
        # 没传就退回老行为（只列名字）。
        self.cells = list(cells or [])
        if not self.cells:
            self.cells = [(None, str(h)) for h in headers]
        cnt = {}
        for _l, name in self.cells:
            cnt[name] = cnt.get(name, 0) + 1
        self.dup_names = {n for n, c in cnt.items() if c > 1}

        lay = QVBoxLayout(self)
        if source:
            lbl = QLabel(f"来源：{source}")
            lbl.setStyleSheet("color:#666")
            lay.addWidget(lbl)
        tip = (str(tip or "").strip()
               or "勾选要上传到明道云的列（按列名对字段）：")
        if self.dup_names:
            tip += ("\n注意：表里有同名两列（"
                    + "、".join(sorted(self.dup_names))
                    + "），按后面的列字母分辨是哪一列。")
        lab = QLabel(tip)
        lab.setWordWrap(True)
        lay.addWidget(lab)

        self.list = QListWidget()
        for letter, name in self.cells:
            text = f"{name}   ← {letter} 列" if letter else str(name)
            it = QListWidgetItem(text)
            it.setData(Qt.ItemDataRole.UserRole,
                       (str(name), str(letter or "")))
            hint = f"表头：{name}"
            if letter:
                hint += f"\n列：{letter} 列"
            if name in self.dup_names:
                hint += ("\n\n这一列名在表里出现了多次。\n"
                         "勾它就只上传这一列（不是同名的另一列）。")
            it.setToolTip(hint)
            if name in self.dup_names:
                it.setForeground(QColor("#b26a00"))
                f = it.font()
                f.setBold(True)
                it.setFont(f)
            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            # 回显上次的勾选：优先按「名字@字母」精确对，其次按名字
            picked_before = bool(checked) and (
                (letter and f"{name}@{letter}" in checked) or (name in checked))
            it.setCheckState(Qt.CheckState.Checked if picked_before
                             else Qt.CheckState.Unchecked)
            self.list.addItem(it)
        lay.addWidget(self.list, 1)

        row0 = QHBoxLayout()
        b_all = QPushButton("全选")
        b_all.clicked.connect(lambda: self._set_all(True))
        b_none = QPushButton("全不选")
        b_none.clicked.connect(lambda: self._set_all(False))
        row0.addWidget(b_all)
        row0.addWidget(b_none)
        row0.addStretch(1)
        lay.addLayout(row0)

        row = QHBoxLayout()
        row.addStretch(1)
        b_cancel = QPushButton("取消")
        b_cancel.clicked.connect(self.reject)
        b_ok = QPushButton("确定")
        b_ok.setDefault(True)
        b_ok.clicked.connect(self.accept)
        row.addWidget(b_cancel)
        row.addWidget(b_ok)
        lay.addLayout(row)

    def _set_all(self, on):
        st = Qt.CheckState.Checked if on else Qt.CheckState.Unchecked
        for i in range(self.list.count()):
            self.list.item(i).setCheckState(st)

    def selected(self):
        """勾中的列名（不带列字母）。重名列会丢位置，别用它做映射。"""
        return [self.list.item(i).data(Qt.ItemDataRole.UserRole)[0]
                for i in range(self.list.count())
                if self.list.item(i).checkState() == Qt.CheckState.Checked]

    def picked(self):
        """勾中的列 → 能钉住具体位置的键列表。

        重名列写成 ``表头名@列字母``（例如 ``装维人员姓名@L``），这样上传
        读表时读的就是用户勾的那一列，不会被同名的另一列顶掉；
        不同名的列还是纯列名（兼容已有配置、也不怕表结构挪列）。
        """
        out, seen = [], set()
        for i in range(self.list.count()):
            it = self.list.item(i)
            if it.checkState() != Qt.CheckState.Checked:
                continue
            name, letter = it.data(Qt.ItemDataRole.UserRole)
            if name in seen:            # 同名勾了两列：只认最靠左那个
                continue
            seen.add(name)
            if letter and name in getattr(self, "dup_names", ()):
                out.append(f"{name}@{letter}")
            else:
                out.append(name)
        return out


class TemplateColPicker(QDialog):
    """从模板某个 Sheet 的表头里，勾选「写入列」。

    为什么改成按模板勾：以前「写入列」要手打 ``B,C,M,O,Q,AK,AM`` 这种列字母，
    是**源表**里的位置 —— 源表一多列（导出表首列那个「序号」）就整体错位一格，
    而且对着配置根本想不起来 M 到底是哪个字段。改成列名之后，模板那一行长什么
    样、写进去就是什么样：源表挪列、接口加字段都不怕。

    重名列（表头里出现两次「工单状态」）这里显示成 ``工单状态 (2)``，勾中的
    那一列落盘写成 ``工单状态#2`` —— 意思是「源表第 2 个同名列」。只有重名才带
    位次，其它列还是纯列名。
    """

    def __init__(self, parent, cells, start="A", checked=None,
                 sheet="", source="", legacy=None):
        super().__init__(parent)
        self.setWindowTitle("选择写入列（从模板导入）")
        self.setWindowIcon(app_icon())
        self.resize(560, 600)

        checked = [str(c).strip() for c in (checked or []) if str(c).strip()]
        start_idx = self._start_index(start, cells)

        shown = []
        for letter, name in (cells or []):
            name = str(name or "").strip()
            if not name:
                continue
            idx = self._col_index(letter)
            if idx and start_idx and idx < start_idx:
                continue          # 起始列之前（公式区）不列出来
            shown.append((str(letter or ""), name))
        self.cells = shown

        nth, self.tokens = {}, []
        for _letter, name in shown:
            nth[name] = nth.get(name, 0) + 1
            self.tokens.append(name if nth[name] == 1
                               else f"{name}#{nth[name]}")
        cnt = {}
        for _letter, name in shown:
            cnt[name] = cnt.get(name, 0) + 1
        self.dup = {n for n, c in cnt.items() if c > 1}

        lay = QVBoxLayout(self)
        head = f"模板：{source}" if source else "模板"
        if sheet:
            head += f"　Sheet：{sheet}"
        head += f"　从 {start or 'A'} 列往后"
        lab0 = QLabel(head)
        lab0.setStyleSheet("color:#666")
        lab0.setWordWrap(True)
        lay.addWidget(lab0)

        tip = ("勾选要写入的列。写入顺序跟着**模板列顺序**（不按点击顺序），"
               "从「起始列」开始依次铺。一列不勾 = 全部列。")
        if self.dup:
            tip += ("\n表头里有重名列："
                    + "、".join(sorted(self.dup))
                    + "。带 (2) 的是同名的第 2 列，想写哪一列就勾哪个。")
        lab = QLabel(tip.replace("**", ""))
        lab.setWordWrap(True)
        lay.addWidget(lab)

        if legacy:
            warn = QLabel(
                "原来这段写的是列字母 %s —— 列字母按<b>源表位置</b>算，"
                "没法自动对应到这里的列名。点「确定」会把它整段换成你勾的列名"
                "（点「取消」则原样保留）。" % ",".join(legacy))
            warn.setWordWrap(True)
            warn.setStyleSheet("color:#b26a00")
            lay.addWidget(warn)

        self.list = QListWidget()
        for i, (letter, name) in enumerate(shown):
            token = self.tokens[i]
            nth_no = token.rpartition("#")[2] if "#" in token else "1"
            dup_no = f" ({nth_no})" if name in self.dup else ""
            text = f"{name}{dup_no}"
            if letter:
                text += f"   ← {letter} 列"
            it = QListWidgetItem(text)
            it.setData(Qt.ItemDataRole.UserRole, token)
            hint = f"表头：{name}"
            if letter:
                hint += f"\n模板列：{letter} 列"
            if name in self.dup:
                hint += (f"\n\n同名第 {nth_no} 列。"
                         "写入时按「第几个同名列」找源表对应列，"
                         "不会因为源表多一列就取错。\n"
                         "同名列只能选一个（勾这个会取消另一个）。")
            it.setToolTip(hint)
            if name in self.dup:
                it.setForeground(QColor("#b26a00"))
                f = it.font()
                f.setBold(True)
                it.setFont(f)
            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            it.setCheckState(Qt.CheckState.Checked if token in checked
                             else Qt.CheckState.Unchecked)
            self.list.addItem(it)
        self._syncing = False
        self.list.itemChanged.connect(self._on_item_changed)
        lay.addWidget(self.list, 1)

        row0 = QHBoxLayout()
        b_all = QPushButton("全选")
        b_all.clicked.connect(lambda: self._set_all(True))
        b_none = QPushButton("全不选（=全部列）")
        b_none.clicked.connect(lambda: self._set_all(False))
        row0.addWidget(b_all)
        row0.addWidget(b_none)
        row0.addStretch(1)
        lay.addLayout(row0)

        row = QHBoxLayout()
        row.addStretch(1)
        b_cancel = QPushButton("取消")
        b_cancel.clicked.connect(self.reject)
        b_ok = QPushButton("确定")
        b_ok.setDefault(True)
        b_ok.clicked.connect(self.accept)
        row.addWidget(b_cancel)
        row.addWidget(b_ok)
        lay.addLayout(row)

    @staticmethod
    def _col_index(letter):
        try:
            from openpyxl.utils import column_index_from_string
            return column_index_from_string(str(letter).strip().upper())
        except Exception:
            return 0

    @classmethod
    def _start_index(cls, start, cells):
        """起始列 → 列号。支持列字母（E）、列号（5）、表头名（工单编号）。"""
        s = str(start or "").strip()
        if not s:
            return 1
        if s.isdigit():
            return max(1, int(s))
        idx = cls._col_index(s)
        if idx:
            return idx
        for i, (_letter, name) in enumerate(cells or []):
            if str(name or "").strip() == s:
                return i + 1
        return 1

    def _set_all(self, on):
        st = Qt.CheckState.Checked if on else Qt.CheckState.Unchecked
        self._syncing = True
        try:
            for i in range(self.list.count()):
                self.list.item(i).setCheckState(st)
        finally:
            self._syncing = False

    def _on_item_changed(self, it):
        """重名列互斥：勾了「装维人员姓名 (2)」就把 (1) 取消。

        写入是按列名取数据的，同名两列一起写会在下游变成「一格两列」，
        所以同名列只能选一个 —— 选哪个才决定取源表里的哪一列。
        """
        if self._syncing or it.checkState() != Qt.CheckState.Checked:
            return
        token = str(it.data(Qt.ItemDataRole.UserRole) or "")
        name = token.rpartition("#")[0] if "#" in token else token
        if name not in self.dup:
            return
        self._syncing = True
        try:
            for i in range(self.list.count()):
                other = self.list.item(i)
                if other is it:
                    continue
                ot = str(other.data(Qt.ItemDataRole.UserRole) or "")
                on = ot.rpartition("#")[0] if "#" in ot else ot
                if on == name:
                    other.setCheckState(Qt.CheckState.Unchecked)
        finally:
            self._syncing = False

    def picked(self):
        """勾中的列，按模板顺序 → ``["工单编号", "工单状态#2", ...]``。"""
        return [self.list.item(i).data(Qt.ItemDataRole.UserRole)
                for i in range(self.list.count())
                if self.list.item(i).checkState() == Qt.CheckState.Checked]


class FailurePopup(QWidget):
    """失败常驻通知：置顶、不自动消失，点 ✕ 关闭时把本次完整日志写成文件。

    为什么不用 QMessageBox：模态框会挡住主界面，而且点掉就没了，
    现场排查时日志也跟着丢；常驻窗口可以一直提醒「这次还没处理完」。
    """

    def __init__(self, info, log_lines, write_log=True, on_closed=None):
        super().__init__(None, Qt.WindowType.Window
                         | Qt.WindowType.WindowStaysOnTopHint)
        self.info = dict(info or {})
        self.log_lines = list(log_lines or [])
        self.write_log_enabled = bool(write_log)
        self.on_closed = on_closed
        self.log_file = ""
        self._done = False

        name = str(self.info.get("task") or "任务")
        status = self.info.get("status") or "failed"
        self.setWindowTitle(f"执行失败 — {name}")
        self.setWindowIcon(app_icon())
        self.resize(780, 470)

        lay = QVBoxLayout(self)
        head = QLabel(f"{notify.STATUS_MARK.get(status, '❌')} 任务「{name}」"
                      f"{notify.STATUS_CN.get(status, status)}")
        head.setStyleSheet("font-size:16px;font-weight:bold;color:#c62828")
        lay.addWidget(head)

        meta = QLabel(f"时间：{self.info.get('time') or '—'}　"
                      f"耗时：{notify.fmt_duration(self.info.get('duration'))}")
        meta.setStyleSheet("color:#555")
        lay.addWidget(meta)

        err = notify.first_line(self.info.get("error"))
        if err:
            lbl = QLabel("原因：" + err)
            lbl.setWordWrap(True)
            lbl.setStyleSheet("color:#b71c1c")
            lbl.setTextInteractionFlags(
                Qt.TextInteractionFlag.TextSelectableByMouse)
            lay.addWidget(lbl)

        self.view = QTextEdit()
        self.view.setReadOnly(True)
        self.view.setFont(QFont("Consolas", 9))
        self.view.setPlainText("\n".join(self.log_lines[-300:]) or "（无日志）")
        lay.addWidget(self.view, 1)

        hint = QLabel("这条通知不会自动消失；点「✕」关闭时会把本次完整日志输出到 "
                      "logs 目录（托盘右键「打开日志文件夹」也能找到）")
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#666")
        lay.addWidget(hint)

        row = QHBoxLayout()
        b_dir = QPushButton("打开日志文件夹")
        b_dir.clicked.connect(self._open_dir)
        b_copy = QPushButton("复制错误信息")
        b_copy.clicked.connect(self._copy)
        b_close = QPushButton("关闭 ✕")
        b_close.setMinimumHeight(30)
        b_close.setStyleSheet("font-weight:bold")
        b_close.clicked.connect(self.close)
        row.addWidget(b_dir)
        row.addWidget(b_copy)
        row.addStretch(1)
        row.addWidget(b_close)
        lay.addLayout(row)

    def _open_dir(self):
        try:
            os.makedirs(notify.LOGS_DIR, exist_ok=True)
            os.startfile(notify.LOGS_DIR)
        except Exception:
            pass

    def _copy(self):
        try:
            QApplication.clipboard().setText(
                f"任务：{self.info.get('task')}\n"
                f"结果：{notify.STATUS_CN.get(self.info.get('status'), '')}\n"
                f"{self.info.get('error') or ''}")
        except Exception:
            pass

    def closeEvent(self, event):
        self._finish()
        super().closeEvent(event)

    def _finish(self):
        """关闭即输出日志（只做一次）。"""
        if self._done:
            return
        self._done = True
        if self.write_log_enabled:
            self.log_file = notify.write_log(
                self.info.get("task") or "任务",
                self.info.get("status") or "failed",
                self.info.get("error") or "",
                self.log_lines,
                extra={"耗时": notify.fmt_duration(self.info.get("duration")),
                       "成品": self.info.get("output") or "—"},
            )
        if callable(self.on_closed):
            try:
                self.on_closed(self)
            except Exception:
                pass


class FoldBox(QWidget):
    """可折叠分组：点标题条展开/收起，状态记进程序设置（下次打开还是这样）。

    为什么要有这个：三栏里塞了十来个分组（来源 / 预筛 / 模板 / 图片 /
    推送 / 定时 / 通知 / 程序设置），全展开时每栏都要拖滚动条，找一个开关
    得滚半天，而且窗口一小就互相挤。收起的分组只占一行标题，空间立刻让出来。

    用法：FoldBox(建好的QGroupBox) —— 分组自己的标题会被收起来，改由
    折叠标题条显示，免得同一条标题出现两遍。
    """

    def __init__(self, body, title=None, expanded=None, key=None, parent=None,
                 tip=None):
        super().__init__(parent)
        self.body = body
        if title is None:
            title = body.title() if hasattr(body, "title") else ""
        self.title = str(title or "").strip() or "（分组）"
        self.key = str(key or self.title)

        if isinstance(body, QGroupBox):
            # 用 setFlat 去掉边框，**不要** setStyleSheet：
            # 给分组设样式表会让整棵子控件树重新 polish 一遍，
            # 「切换任务」重建界面会明显变卡（实测多出 100ms+）。
            body.setTitle("")
            body.setFlat(True)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 2)
        lay.setSpacing(2)

        self.btn = QToolButton()
        self.btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
        self.btn.setCheckable(True)
        self.btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn.setSizePolicy(QSizePolicy.Policy.Ignored,
                               QSizePolicy.Policy.Fixed)
        self.btn.setMinimumWidth(60)
        # 标题条是窄栏里最容易被撑宽的东西：完整标题放 tooltip，
        # 显示用短标题（去掉括号里的说明），否则栏会被标题顶出横向滚动条
        self.btn.setToolTip(str(tip or self.title))
        self.btn.setStyleSheet(
            "QToolButton{text-align:left;padding:5px 8px;"
            "border:1px solid #d0d4da;border-radius:3px;"
            "background:#f2f4f7;font-weight:bold;}"
            "QToolButton:hover{background:#e7ecf3;}"
            "QToolButton:checked{background:#edf3fa;}")
        lay.addWidget(self.btn)
        lay.addWidget(body)

        if expanded is None:
            expanded = not app_settings.folded_map().get(self.key, False)
        self.btn.setChecked(bool(expanded))
        self._apply(bool(expanded))
        # 先 setChecked 再 connect：构造时不要往设置文件里写一遍
        self.btn.toggled.connect(self._on_toggled)

    def _apply(self, on):
        self.body.setVisible(on)
        self.btn.setText(("▼  " if on else "▶  ") + self.title)

    def _on_toggled(self, on):
        self._apply(on)
        app_settings.set_folded(self.key, not on)

    def expanded(self):
        return self.btn.isChecked()

    def set_expanded(self, on):
        self.btn.setChecked(bool(on))


# ---------------------------------------------------------------- 备份/移植

class MigrateDialog(QDialog):
    """备份/移植：把任务配置 + 模板等文件打包成 .apbk；到另一台电脑
    双击该文件（或在这里选文件导入），路径自动重映射到新电脑的目录。
    """

    def __init__(self, parent=None, import_path=None):
        super().__init__(parent)
        self.setWindowTitle("备份 / 移植（换电脑用）")
        self.resize(680, 560)
        lay = QVBoxLayout(self)

        # ---- 备份 ----
        gb1 = QGroupBox("① 在这台电脑上：打包备份")
        f1 = QVBoxLayout(gb1)
        self.lst_tasks = QListWidget()
        self.lst_tasks.setMaximumHeight(120)
        for n in sorted(os.listdir(TASKS_DIR)):
            if n.endswith(".task.json"):
                it = QListWidgetItem(n)
                it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                it.setCheckState(Qt.CheckState.Checked)
                self.lst_tasks.addItem(it)
        f1.addWidget(QLabel("要备份的任务（勾选）："))
        f1.addWidget(self.lst_tasks)
        self.ck_files = QCheckBox(
            "包含模板/配置等文件（推荐；抓取下来的数据不打包，导入后重新抓）")
        self.ck_files.setChecked(True)
        f1.addWidget(self.ck_files)
        row = QHBoxLayout()
        row.addWidget(QLabel("备份文件："))
        self.ed_out = QLineEdit(self._default_out())
        row.addWidget(self.ed_out, 1)
        b_br = QPushButton("浏览…")
        b_br.clicked.connect(self._pick_out)
        row.addWidget(b_br)
        f1.addLayout(row)
        b_go = QPushButton("开始备份")
        b_go.setStyleSheet("font-weight:bold")
        b_go.clicked.connect(self._do_export)
        f1.addWidget(b_go)
        lay.addWidget(gb1)

        # ---- 导入 ----
        gb2 = QGroupBox("② 到另一台电脑：导入备份")
        f2 = QVBoxLayout(gb2)
        row2 = QHBoxLayout()
        row2.addWidget(QLabel("备份文件："))
        self.ed_in = QLineEdit(import_path or "")
        self.ed_in.setPlaceholderText("选 .apbk 备份文件，或直接双击它")
        self.ed_in.textChanged.connect(self._on_in_changed)
        row2.addWidget(self.ed_in, 1)
        b_in = QPushButton("选择…")
        b_in.clicked.connect(self._pick_in)
        row2.addWidget(b_in)
        f2.addLayout(row2)
        self.lbl_info = QLabel("")
        self.lbl_info.setWordWrap(True)
        self.lbl_info.setStyleSheet("color:#555")
        f2.addWidget(self.lbl_info)
        f2.addWidget(QLabel("路径重映射（旧电脑目录 → 这台电脑目录，可手改）："))
        self.tbl_map = QTableWidget(0, 2)
        self.tbl_map.setHorizontalHeaderLabels(["旧电脑路径", "新电脑路径"])
        self.tbl_map.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.ResizeMode.Stretch)
        self.tbl_map.horizontalHeader().setSectionResizeMode(
            1, QHeaderView.ResizeMode.Stretch)
        self.tbl_map.setMaximumHeight(130)
        f2.addWidget(self.tbl_map)
        row3 = QHBoxLayout()
        b_reg = QPushButton("注册双击导入（.apbk）")
        b_reg.setToolTip("写注册表把 .apbk 关联到本程序（HKCU，无需管理员），"
                         "以后双击备份文件直接弹出导入")
        b_reg.clicked.connect(self._register)
        row3.addWidget(b_reg)
        b_imp = QPushButton("开始导入")
        b_imp.setStyleSheet("font-weight:bold")
        b_imp.clicked.connect(self._do_import)
        row3.addWidget(b_imp)
        row3.addStretch(1)
        f2.addLayout(row3)
        lay.addWidget(gb2)

        self.txt = QPlainTextEdit()
        self.txt.setReadOnly(True)
        self.txt.setMaximumHeight(120)
        lay.addWidget(self.txt)
        if import_path and os.path.exists(import_path):
            self._load_archive(import_path)

    # ---- 备份 ----
    def _default_out(self):
        desk = os.path.join(os.path.expanduser("~"), "Desktop")
        return os.path.join(
            desk if os.path.isdir(desk) else os.path.expanduser("~"),
            "自动推送备份-%s%s" % (time.strftime("%Y%m%d-%H%M%S"),
                                  migrate.BACKUP_EXT))

    def _pick_out(self):
        p, _ = QFileDialog.getSaveFileName(
            self, "备份到", self.ed_out.text() or self._default_out(),
            f"备份文件 (*{migrate.BACKUP_EXT})")
        if p:
            self.ed_out.setText(p)

    def _do_export(self):
        tasks = []
        for i in range(self.lst_tasks.count()):
            it = self.lst_tasks.item(i)
            if it.checkState() == Qt.CheckState.Checked:
                tasks.append(os.path.join(TASKS_DIR, it.text()))
        if not tasks:
            QMessageBox.information(self, "提示", "至少勾选一个任务")
            return
        out = self.ed_out.text().strip()
        try:
            migrate.collect_backup(out, task_paths=tasks,
                                   include_files=self.ck_files.isChecked(),
                                   log=self._log)
        except Exception as e:
            self._log(f"✘ 备份失败：{e}")
            QMessageBox.warning(self, "备份失败", str(e))
            return
        QMessageBox.information(
            self, "备份完成",
            f"已生成：\n{out}\n\n把它拷到另一台电脑后双击即可导入。")

    # ---- 导入 ----
    def _pick_in(self):
        p, _ = QFileDialog.getOpenFileName(
            self, "选择备份文件", "", f"备份文件 (*{migrate.BACKUP_EXT})")
        if p:
            self.ed_in.setText(p)

    def _on_in_changed(self, text):
        if text and os.path.exists(text):
            self._load_archive(text)

    def _load_archive(self, path):
        try:
            with zipfile.ZipFile(path) as z:
                mani = json.loads(
                    z.read(migrate.MANIFEST_NAME).decode("utf-8"))
            if mani.get("app") != migrate.APP_TAG:
                raise RuntimeError("不是本程序的备份文件")
        except Exception as e:
            self.lbl_info.setText(f"⚠ 读不了备份文件：{e}")
            return
        nfiles = len(mani.get("files") or {})
        self.lbl_info.setText(
            f"备份时间 {mani.get('created', '?')}　任务 {len(mani.get('tasks', []))} 个："
            f"{'、'.join(mani.get('tasks', []))}　文件 {nfiles} 个")
        self.tbl_map.setRowCount(0)
        for old, new in migrate.auto_mapping(
                mani.get("roots") or [], log=self._log).items():
            r = self.tbl_map.rowCount()
            self.tbl_map.insertRow(r)
            self.tbl_map.setItem(r, 0, QTableWidgetItem(old))
            self.tbl_map.setItem(r, 1, QTableWidgetItem(new))

    def _current_mapping(self):
        mp = {}
        for r in range(self.tbl_map.rowCount()):
            o = self.tbl_map.item(r, 0)
            n = self.tbl_map.item(r, 1)
            if o and n and o.text().strip() and n.text().strip():
                mp[o.text().strip()] = n.text().strip()
        return mp or None

    def _do_import(self):
        path = self.ed_in.text().strip()
        if not path or not os.path.exists(path):
            QMessageBox.information(self, "提示", "先选择备份文件")
            return
        try:
            rep = migrate.restore_backup(path, mapping=self._current_mapping(),
                                         log=self._log)
        except Exception as e:
            self._log(f"✘ 导入失败：{e}")
            QMessageBox.warning(self, "导入失败", str(e))
            return
        QMessageBox.information(
            self, "导入完成",
            f"任务 {len(rep['tasks'])} 个、文件 {len(rep['files'])} 个、"
            f"目录 {len(rep['dirs'])} 个已就位。\n"
            "同名旧配置已自动备份成 .bak。\n重启程序后任务列表里就能看到。")

    def _register(self):
        try:
            ok = migrate.register_association(log=self._log)
        except Exception as e:
            ok = False
            self._log(f"✘ 注册失败：{e}")
        if ok:
            QMessageBox.information(
                self, "完成", f"已关联 {migrate.BACKUP_EXT}："
                "以后双击备份文件会直接弹出本窗口。")

    def _log(self, msg):
        self.txt.appendPlainText(str(msg))


# ---------------------------------------------------------------- 主窗口

class MainWindow(QMainWindow):
    def __init__(self, task_path=None):
        super().__init__()
        self.setWindowTitle(app_paths.APP_NAME)
        self.setWindowIcon(app_icon())
        # 初始尺寸跟着屏幕走：小屏别超出桌面，大屏尽量把地方让给编辑区
        # （界面从三栏改成「导航 + 一整块编辑区」之后，宽一点体验差别很明显）
        try:
            scr = self.screen() or QApplication.primaryScreen()
            av = scr.availableGeometry() if scr is not None else None
            if av is not None and av.width() > 400 and av.height() > 400:
                self.resize(max(1120, min(1780, av.width() - 100)),
                            max(700, min(1020, av.height() - 110)))
            else:
                self.resize(1460, 900)
        except Exception:
            self.resize(1460, 900)
        self.last_result = None
        self.workers = []
        self._template_sheets = []
        self._ws_fields = []      # 当前明道云工作表的字段（下拉用）
        self._filling_tasks = False
        self._rebuilding = False
        # 本次运行状态（通知用）：开始时间 + 完整日志 + 任务类型
        self._run_lines = []
        self._run_t0 = 0.0
        self._run_kind = ""
        self._popups = []          # 失败常驻通知窗口（留引用，防被回收）
        self._bg_workers = []      # 后台小任务（发通知等），和主任务分开
        self._really_quit = False
        self._awake_depth = 0     # 阻止休眠的嵌套计数
        self._lock_guard = False  # 程序锁勾选回调防递归
        # 会话过期弹窗登录：连弹计数 + 登录成功后要自动重跑的那一步
        self._site_login_tries = 0
        self._retry_after_login = None
        self._busy = False        # 是否有任务在跑（按钮灰化用）
        # 「停止」用：任一阶段的 log/progress 回调都会看这个标记，
        # 置位后抛 RunCancelled，由 _on_worker_failed 认出「是我点的停止」
        self._cancel = threading.Event()
        # 左侧导航记住停在哪一项、每页顶部子菜单停在哪一格（界面重建后恢复）
        self._nav_idx = 0
        self._sub_idx = {}
        self._path_warned = set()  # 已提示过的「路径不存在」清单（防重复弹窗）
        self.tray = None

        # ---- 任务文件：一个任务一个 tasks/*.task.json，全部配置都在里面
        task_store.ensure_dir()
        need_migrate = not task_store.list_task_files()
        default_path, migrated = task_store.ensure_default_task()
        if migrated:
            pass   # 迁移完成，日志先记着，等界面建好再输出
        task_store.ensure_launchers()
        # 不带参数启动：打开上次打开过的任务，其次第一个任务
        self.task_path = task_store.get_last_task() or default_path
        if task_path:
            p = task_path if os.path.isabs(task_path) else \
                os.path.join(BASE_DIR, task_path)
            if os.path.exists(p):
                self.task_path = p
            else:
                QMessageBox.warning(self, "提示",
                                    f"任务文件不存在：{task_path}\n将打开默认任务。")
        self.cfg = task_store.read_task(self.task_path)
        task_store.set_last_task(self.task_path)

        # 定时
        self.schedule = load_schedule()
        self.runner = None
        self._sched_busy = False
        self._sched_refreshing = False
        self._rebuilding = True
        try:
            self._build_ui()
        finally:
            self._rebuilding = False
        # 建界面时回填配置会触发「切文件夹 / 换来源类型」的信号，那些信号顺手
        # 扫了一遍目录。目录在网络盘（Z: 之类）上时这一下要等 SMB 超时，
        # 界面就像卡死。现在建界面期间一律不扫，等界面出来了再扫一次。
        QTimer.singleShot(0, self._on_detect_zip)
        self._refresh_sched_table()
        self._init_tray()
        # 每 30 秒检查一次有没有到点的任务
        self.sched_timer = QTimer(self)
        self.sched_timer.setInterval(30000)
        self.sched_timer.timeout.connect(self._sched_tick)
        self.sched_timer.start()
        # 卡死探针：界面真卡住（不是慢）时，把主线程调用栈写到 logs 下，
        # 下次「打开任务没反应」不用靠猜。
        self._start_watchdog()
        n_on = sum(1 for t in self.schedule["tasks"] if t.get("enabled"))
        if migrated:
            self._log(f"首次启动：已把旧配置迁移成任务文件（共 "
                      f"{len(task_store.list_task_files())} 个），"
                      f"以后所有设置都写在各任务文件里")
        if self.schedule["tasks"]:
            self._log(f"已加载任务 {len(self.schedule['tasks'])} 个，"
                      f"启用定时 {n_on} 个（tasks 目录即任务清单）")
        self._log(f"当前任务：{task_store.task_name(self.task_path)}")
        self._log(f"任务配置文件：{self.task_path}")
        if task_lock.is_locked(self.cfg):
            self._log("🔒 这个任务已上锁（只读）：界面只能看不能改，"
                      "定时/后台运行照常。要改配置点顶部「🔓 解锁…」输密码。")
        # 等窗口显示出来再体检提示，别让启动先卡一下
        QTimer.singleShot(1200, self._report_missing_paths)

    # ---------------- 路径体检（换电脑 / 文件搬家用得着）

    def _missing_paths(self):
        """返回 [(叫法, 路径, 问题, 去哪儿改)] —— 本机找不到的路径。

        任务文件里存的是**绝对路径**。换电脑、改用户名、盘符变了以后，
        这些路径在本机不存在，但加载任务不拦（否则连界面都打不开），
        所以这里统一体检一次，在日志里一次说清哪几个没了、去哪儿改。
        """
        cfg = self.cfg or {}
        out = []
        tpl = (cfg.get("template") or {})
        tpl_path = str(tpl.get("path") or "").strip()
        if tpl_path:
            hit = path_probe.exists(tpl_path)
            if hit is None:
                out.append(("通报表模板", tpl_path,
                            path_probe.slow_root_note(tpl_path),
                            "「② 通报表」→ 模板文件 → 重新选一次"))
            elif not hit:
                out.append(("通报表模板", tpl_path, "文件不存在",
                            "「② 通报表」→ 模板文件 → 选择模板"))
        z = cfg.get("zip") or {}
        z_src = norm_source_type(z.get("source_type"))
        z_label = source_label(z_src)
        if (z.get("mode") or "folder").lower() == "file":
            p = str(z.get("path") or "").strip()
            if p:
                hit = path_probe.exists(p)
                if hit is None:
                    out.append((f"原始表{z_label}", p,
                                path_probe.slow_root_note(p),
                                f"「① 原始表」→ {z_label}路径 → 重新选一次"))
                elif not hit:
                    out.append((f"原始表{z_label}", p, "文件不存在",
                                f"「① 原始表」→ {z_label}路径 → 选择文件"))
        else:
            d = str(z.get("dir") or "").strip()
            if d:
                hit = path_probe.isdir(d)
                if hit is None:
                    out.append((f"{z_label}文件夹", d,
                                path_probe.slow_root_note(d),
                                f"「① 原始表」→ {z_label}文件夹 → 重新选一次"))
                elif not hit:
                    out.append((f"{z_label}文件夹", d, "文件夹不存在",
                                f"「① 原始表」→ {z_label}文件夹 → 选择文件夹"))
        # 表格文件不解压，临时目录那栏不影响结果，不用体检
        od = str(z.get("out_dir") or "").strip()
        if z_src == "zip" and od and os.path.isabs(od):
            if path_probe.isdir(od) is False:
                out.append(("解压输出目录", od, "文件夹不存在",
                            "「① 原始表」→ 解压临时目录 → 选择文件夹"))
        # 成品输出目录：不存在没关系（运行时会自动建），但盘符都没有就得提醒
        out_dir = str(tpl.get("output_dir") or "").strip()
        if out_dir and os.path.isabs(out_dir):
            hit = path_probe.isdir(out_dir)
            if hit is False:
                drive = os.path.splitdrive(out_dir)[0]
                if drive and not os.path.isdir(drive + os.sep):
                    out.append(("成品输出目录", out_dir,
                                "盘符在本机不存在（会创建失败）",
                                "「② 通报表」→ 成品输出目录 → 选择文件夹"))
        return out

    def _report_missing_paths(self, popup=True):
        """把体检结果写进日志；首次发现时弹一次**非阻塞**提示，不打断操作。

        为什么不用 QMessageBox.information：那个是模态的，会把启动流程和
        自动化场景（无人值守、测试）一起卡住。这里用 show() 的非模态框，
        提示照样能看到，但不挡任何东西。
        """
        items = self._missing_paths()
        if not items:
            return []
        self._log("⚠ 有 %d 个路径在本机不存在（换电脑/改用户名/文件搬家会造成）"
                  % len(items))
        for name, path, why, where in items:
            self._log(f"   · {name}：{path}（{why}）→ 改这里：{where}")
        self._log("   改好对应输入框后点「保存任务」即可；"
                  "只是路径变了、文件都在，不影响其它设置。")
        if not popup:
            return items
        sig = (self.task_path or "", tuple(sorted(i[1] for i in items)))
        if sig in self._path_warned:
            return items
        self._path_warned.add(sig)
        lines = "\n".join(f"· {n}：{p}\n   （{w}）→ {wh}"
                          for n, p, w, wh in items)
        box = QMessageBox(self)
        box.setWindowTitle("有路径在本机不存在")
        box.setIcon(QMessageBox.Icon.Information)
        box.setText("这个任务里有 %d 个路径在本机找不到。" % len(items))
        box.setInformativeText(
            "换电脑、改 Windows 用户名、文件挪过位置都会这样，"
            "任务配置本身没坏。\n\n"
            "在对应输入框里重新选一下，再点「保存任务」就能正常用；"
            "其它设置（字段映射、定时、推送）都不用重配。\n\n"
            "点「开始处理」时如果还没改，会直接告诉你是哪个文件。")
        box.setDetailedText(lines)
        box.setStandardButtons(QMessageBox.StandardButton.Ok)
        box.setWindowModality(Qt.WindowModality.NonModal)
        box.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        box.show()                     # 非模态：不挡操作，也不卡启动
        self._popups.append(box)       # 留引用，防被回收
        return items

    # ---------------- 配置读写（全部围绕当前任务文件）

    def _save_config(self, silent=False):
        """把内存配置整份写回当前任务文件（表格配置 + 明道云 + 定时）。"""
        if not self.task_path:
            return
        if not os.path.exists(self.task_path):
            # 文件被删/被移走了：不要凭空重建（删除任务后切走就是这个场景）
            return
        if not self._edit_allowed():
            # 任务上了配置锁：一个字节都不许写。
            # 所有「自动保存」的路子都汇到这儿（切任务前的顺手保存、抓取导入后
            # 的落盘、采集配置），在这一层拦住才是真正的保护 —— 界面上的控件
            # 只是第一道，别指望每个按钮都记得检查。
            if not silent:
                self._log("任务已上锁（只读），这次没有保存。"
                          "要改先点顶部「🔓 解锁…」输密码。")
            return
        try:
            task_store.write_task(self.task_path, self.cfg)
        except task_lock.TaskLocked as e:
            if not silent:
                self._log("⚠ " + str(e).replace("\n", " "))
        except Exception as e:
            if not silent:
                QMessageBox.critical(self, "保存失败",
                                     f"写任务文件失败：\n{self.task_path}\n{e}")
            else:
                self._log(f"警告: 保存任务文件失败（{e}）")

    # ---------------- 任务配置锁（一个任务一个密码，防误点改坏配置）

    def _task_locked(self):
        """当前任务文件本身上锁了吗（看 self.cfg，不是看界面）。"""
        return task_lock.is_locked(self.cfg)

    def _edit_allowed(self):
        """现在能不能改这个任务：没上锁，或者本次运行里输密码解过锁。"""
        if not self._task_locked():
            return True
        return task_lock.is_unlocked(self.task_path)

    def _edit_roots(self):
        """每一页的「内容容器」（滚动区里真正装着控件的那一层）。"""
        out = []
        stack = getattr(self, "stack", None)
        if stack is None:
            return out
        for i in range(stack.count()):
            w = stack.widget(i)
            if isinstance(w, QScrollArea):
                if w.widget() is not None:
                    out.append(w.widget())
            elif isinstance(w, QStackedWidget):
                # ⑤ 推送那种「一页多个子页」：子页里各自还是滚动区
                for j in range(w.count()):
                    c = w.widget(j)
                    if isinstance(c, QScrollArea):
                        if c.widget() is not None:
                            out.append(c.widget())
                    else:
                        out.append(c)
            else:
                out.append(w)
        return out

    def _edit_targets(self):
        """编辑区里「上锁要禁用」的控件（逐个禁，不禁容器）。

        为什么不禁整块容器：折叠分组的标题条（FoldBox.btn）也是内容里的控件，
        容器一禁用，锁着的任务就没法把收起的分组展开来看 —— 那就变成「看不见」，
        而不是「只读」。所以这里只禁真正的输入控件，**QLabel 和折叠标题条保持
        正常**：配置照样能读，能翻，只是改不了。
        """
        out = []
        for root in self._edit_roots():
            skip = set()
            try:
                for fb in root.findChildren(FoldBox):
                    skip.add(fb.btn)      # 折叠标题条：留着能点开看
            except Exception:
                pass
            try:
                kids = root.findChildren(QWidget)
            except Exception:
                continue
            for w in kids:
                if w in skip:
                    continue
                if isinstance(w, _LOCK_OFF_TYPES):
                    out.append(w)
        return out

    def _lock_texts(self):
        """锁按钮 → (文字, tooltip, 样式, 是否可编辑)。"""
        hint = task_lock.hint_of(self.cfg)
        if not self._task_locked():
            return ("🔒 上锁…",
                    "给当前任务加一个密码锁：\n"
                    "· 锁上以后，这个任务在界面里只能看不能改"
                    "（保存/改名/删除全部拦下）；\n"
                    "· 定时任务、双击 .cmd、后台运行照常，不受影响；\n"
                    "· 密码存在配置文件里，跟着文件走（换电脑也还在）。",
                    "", True)
        if task_lock.is_unlocked(self.task_path):
            return ("🔒 回到只读",
                    "本次运行里已经解锁过（可以改）。改完点这里把界面改回只读，"
                    "防止后面手滑；文件里的锁和密码不变。",
                    "font-weight:bold", True)
        tip = "这个任务已上锁，现在是只读。点这里输密码解锁（本次运行内有效）"
        if hint:
            tip += f"\n密码提示：{hint}"
        return ("🔓 解锁…", tip, "color:#c62828;font-weight:bold", False)

    def _apply_lock_ui(self):
        """按「有没有锁 / 解没解锁」刷新界面状态（可反复调用）。"""
        locked, allow = self._task_locked(), self._edit_allowed()
        if hasattr(self, "btn_lock"):
            text, tip, css, _ = self._lock_texts()
            self.btn_lock.setText(text)
            self.btn_lock.setToolTip(tip)
            self.btn_lock.setStyleSheet(css)
            self.btn_lock.setEnabled(bool(self.task_path))
        if allow:
            # 只把「上锁时被我们禁掉的」恢复回来，而且要恢复成**原来的样子**。
            # 不能无脑 setEnabled(True)：有些控件本来就该是灰的
            # （比如没勾防休眠时的「连显示器也不关」），那样会把它弄亮。
            for w, was_on in getattr(self, "_locked_widgets", []):
                if not was_on:
                    continue
                try:
                    w.setEnabled(True)
                except RuntimeError:
                    pass          # 界面重建过，旧控件已经销毁
            self._locked_widgets = []
        else:
            # 记下每个控件「本来能不能用」，解锁时按这个还回去。
            # 只在第一次锁的时候记：锁着的时候再调一次（比如点「回来只读」）
            # 不能重记，否则记到的全是「已经被我禁掉」的状态，解锁就再也
            # 亮不回来了。
            if not getattr(self, "_locked_widgets", None):
                self._locked_widgets = [(w, w.isEnabled())
                                        for w in self._edit_targets()]
            for w, _was in self._locked_widgets:
                try:
                    w.setEnabled(False)
                except RuntimeError:
                    pass
        for name, label in (("保存任务", "保存"), ("重命名", "改名"),
                            ("删除", "删除"), ("打开配置文件", "打开配置文件")):
            b = (getattr(self, "_task_btns", {}) or {}).get(name)
            if b is None:
                continue
            b.setEnabled(allow)
            if not allow:
                b.setToolTip(f"任务已上锁（只读），先解锁再{label}")
        for w in getattr(self, "_stage_edit_widgets", []):
            try:
                w.setEnabled(allow)
            except RuntimeError:
                pass
        self._refresh_task_lock_label()
        self._update_task_label()

    def _refresh_task_lock_label(self):
        """⑧ 里那行「本任务配置锁」状态文字 + 两个按钮的可用性。"""
        if not hasattr(self, "lbl_task_lock"):
            return
        locked, allow = self._task_locked(), self._edit_allowed()
        if not locked:
            s = ("未上锁：界面可以随便改。调好之后点顶部「🔒 上锁…」"
                 "加个密码，就不怕以后误点了。")
        elif allow:
            s = ("已解锁（只在本次运行有效，关掉程序重新打开会变回只读）。"
                 "改完点顶部「🔒 回到只读」。")
            if task_lock.set_at_of(self.cfg):
                s = f"{task_lock.describe(self.cfg)}。" + s
        else:
            s = task_lock.describe(self.cfg) + "，界面只读。"
        self.lbl_task_lock.setText(s)
        self.lbl_task_lock.setStyleSheet("color:" + ("#666" if allow else "#c62828"))
        for b in (getattr(self, "btn_task_pwd", None),
                  getattr(self, "btn_task_unlock_off", None)):
            if b is not None:
                b.setEnabled(locked and allow)

    # ---- 锁按钮的三种动作

    def _on_lock_clicked(self):
        if not self.task_path or not os.path.exists(self.task_path):
            QMessageBox.information(self, "提示",
                                    "当前没有任务文件，先新建或打开一个任务。")
            return
        if not self._task_locked():
            self._ask_set_lock()
            return
        if task_lock.is_unlocked(self.task_path):
            self._relock_now()
            return
        self._ask_unlock()

    def _ask_set_lock(self):
        name = task_store.task_name(self.task_path)
        dlg = TaskLockDialog("set", cfg=self.cfg, name=name, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        # 先把界面上还没落盘的改动存好，再上锁 —— 顺序反了会把最后几下改动
        # 关在内存里，下次打开才发现没了
        self._save_config(silent=True)
        task_lock.set_lock(self.cfg, dlg.password, dlg.hint)
        try:
            task_store.write_task(self.task_path, self.cfg, force=True)
        except Exception as e:
            task_lock.clear_lock(self.cfg)
            QMessageBox.critical(self, "上锁失败",
                                 f"密码没写进任务文件：\n{e}")
            return
        task_lock.lock_session(self.task_path)
        self._apply_lock_ui()
        self._log(f"任务 [{name}] 已上锁：界面只读，定时/后台运行照常。"
                  "要改配置点「🔓 解锁…」")

    def _ask_unlock(self):
        name = task_store.task_name(self.task_path)
        dlg = TaskLockDialog("unlock", cfg=self.cfg, name=name, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            self._log("解锁已取消（任务保持只读）")
            return
        task_lock.unlock_session(self.task_path)
        self._apply_lock_ui()
        self._log(f"任务 [{name}] 已解锁：本次运行内可以改，"
                  "改完记得点「🔒 回到只读」")

    def _relock_now(self):
        """把界面改回只读（文件里的锁一直在，不用重新设密码）。"""
        name = task_store.task_name(self.task_path)
        self._collect_config()       # 先把这次解锁期间的改动存下来（此刻还能写）
        task_lock.lock_session(self.task_path)
        self._apply_lock_ui()
        self._log(f"任务 [{name}] 已恢复只读（密码不变，定时照常跑）")

    def _on_task_change_pwd(self):
        name = task_store.task_name(self.task_path)
        dlg = TaskLockDialog("change", cfg=self.cfg, name=name, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        task_lock.set_lock(self.cfg, dlg.password, dlg.hint)
        try:
            task_store.write_task(self.task_path, self.cfg, force=True)
        except Exception as e:
            QMessageBox.critical(self, "改密码失败", f"{e}")
            return
        self._log(f"任务 [{name}] 的密码已修改（旧密码立即失效）")
        self._apply_lock_ui()

    def _on_task_clear_lock(self):
        name = task_store.task_name(self.task_path)
        if QMessageBox.question(
                self, "取消配置锁",
                f"确定取消任务 [{name}] 的密码锁吗？\n\n"
                "取消之后，这个任务又能被界面随手改（包括切任务时的自动保存）。"
        ) != QMessageBox.StandardButton.Yes:
            return
        task_lock.clear_lock(self.cfg)
        try:
            task_store.write_task(self.task_path, self.cfg, force=True)
        except Exception as e:
            QMessageBox.critical(self, "取消失败", f"{e}")
            return
        task_lock.unlock_session(self.task_path)
        self._apply_lock_ui()
        self._log(f"任务 [{name}] 的配置锁已取消，界面恢复可编辑")

    # ---------------- 定时时间点（一个任务可以有多个）

    def _fill_times_table(self, times):
        """把时间点列表填进小表（填的过程不触发落盘）。"""
        self._filling_times = True
        try:
            self.tbl_times.setRowCount(0)
            for t in (times or []):
                r = self.tbl_times.rowCount()
                self.tbl_times.insertRow(r)
                it = QTableWidgetItem(t)
                it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.tbl_times.setItem(r, 0, it)
            self._sched_times = list(times or [])
        finally:
            self._filling_times = False
        self._fit_times_table()

    def _fit_times_table(self):
        """表格高度跟着行数走：一行时不空一大片，多了也不超过 5 行。

        固定一个高度会让「只有 1 个时间点」看起来空荡荡，
        而完全交给布局又会被压到只能看见 1~2 行（第 3 个时间点就看不见了）。
        """
        rows = max(1, self.tbl_times.rowCount())
        self.tbl_times.setFixedHeight(28 + 22 * min(rows, 5))

    def _times_from_table(self):
        """小表 → 归一后的时间点列表（非法内容直接丢掉）。"""
        out = []
        for r in range(self.tbl_times.rowCount()):
            it = self.tbl_times.item(r, 0)
            t = normalize_time(it.text() if it else "")
            if t and t not in out:
                out.append(t)
        return sorted(out)

    def _on_sched_time_edited(self, item):
        """双击改时间点：格式不对就退回原值，别让坏值落盘。"""
        if getattr(self, "_filling_times", False) or item.column() != 0:
            return
        t = normalize_time(item.text())
        if not t:
            QMessageBox.warning(
                self, "时间格式不对",
                "时间要写成 08:30 这样（24 小时制），已恢复成原来的值。")
            self._fill_times_table(list(self._sched_times))
            return
        self._filling_times = True
        try:
            item.setText(t)          # 顺手规范成 HH:MM
        finally:
            self._filling_times = False
        self._sched_times = self._times_from_table()
        self._save_task_schedule()
        self._log(f"定时时间点已改为 {t}")

    def _on_add_sched_time(self):
        """把左边输入框里的时间加进列表（不另建任务）。"""
        t = self.te_sched_time.time().toString("HH:mm")
        cur = self._times_from_table()
        if t in cur:
            QMessageBox.information(self, "提示",
                                    f"{t} 已经在列表里了，换个时间再添加。")
            return
        cur.append(t)
        cur = sorted(cur)
        self._fill_times_table(cur)
        self._save_task_schedule()
        self._log(f"已添加定时时间点 {t}（本任务每天 {len(cur)} 个时间点："
                  f"{'、'.join(cur)}）")

    def _on_del_sched_time(self):
        r = self.tbl_times.currentRow()
        times = self._times_from_table()
        if r < 0 or r >= len(times):
            QMessageBox.warning(self, "提示", "先在列表里选中要删的时间点")
            return
        if len(times) <= 1:
            QMessageBox.warning(
                self, "提示",
                "至少要留一个时间点。\n不想让这个任务定时跑，"
                "把上面「启用定时」的勾去掉就行。")
            return
        drop = times[r]
        times = [t for t in times if t != drop]
        self._fill_times_table(times)
        self._save_task_schedule()
        self._log(f"已删除定时时间点 {drop}（还剩 {'、'.join(times)}）")

    def _on_sched_new_task(self):
        """定时页里新建一条独立任务（配置照抄当前任务，定时默认先关着）。

        和顶栏「另存为」的区别只有一点：新任务的「启用定时」默认关闭 ——
        刚复制出来时间点跟原来一模一样，直接启用就会在同一分钟跑两遍，
        让用户改好时间再勾上更稳。
        """
        self._collect_config()
        cur = task_store.task_name(self.task_path) if self.task_path else "任务"
        name, ok = QInputDialog.getText(
            self, "新建定时任务",
            "新任务名称（建好后改好时间点，再勾「启用定时」）：",
            text=f"{cur}-副本")
        if not ok or not name.strip():
            return
        cfg = copy.deepcopy(self.cfg)
        sched = dict(cfg.get("schedule") or {})
        sched["enabled"] = False
        sched["last_run"] = ""
        sched["last_status"] = ""
        sched["last_error"] = ""
        cfg["schedule"] = sched
        path, _ = task_store.create_task(name.strip(), base_cfg=cfg)
        self._open_task(path)
        self._log(f"已新建定时任务 [{task_store.task_name(path)}]：{path}"
                  "（定时默认未启用，改好时间点后勾上「启用定时」）")

    def _apply_sched_mode_ui(self):
        """按当前方式显示/隐藏对应的输入行。"""
        if not hasattr(self, "w_daily"):
            return
        interval = self.cmb_sched_mode.currentIndex() == 1
        self.w_daily.setVisible(not interval)
        self.w_interval.setVisible(interval)

    def _on_sched_mode_changed(self, *_):
        self._apply_sched_mode_ui()
        self._save_task_schedule()

    def _save_task_schedule(self, *_):
        """只写 schedule 段（运行方式控件改动时即时落盘）。"""
        if not self.task_path or self._rebuilding:
            return
        if not self._edit_allowed():
            # 锁定任务：连 schedule 段也不许从界面改（控件已禁用，这里是兜底）
            return
        sched = dict(self.cfg.get("schedule") or {})
        # 时间点以界面上的小表为准；表里一个都没有时退回原来的值，
        # 绝不能让一次误点把定时时间清空
        times = (self._times_from_table() if hasattr(self, "tbl_times")
                 else normalize_times(sched.get("times"), sched.get("time")))
        if not times:
            times = normalize_times(sched.get("times"), sched.get("time")) \
                or ["08:30"]
        sched.update({
            "enabled": self.ck_sched_on.isChecked(),
            "mode": "interval" if self.cmb_sched_mode.currentIndex() == 1
                    else "daily",
            "times": times,
            # time 只做兼容（= 第一个时间点），调度和界面都读 times
            "time": times[0],
            "interval": {
                "start": self.te_iv_start.time().toString("HH:mm"),
                "end": self.te_iv_end.time().toString("HH:mm"),
                "every_min": self.sp_iv_every.value(),
            },
            "push": self.ck_sched_push.isChecked(),
            "max_runtime_sec": self.sp_runtime.value() * 60,
            "retry": retry_policy.norm_retry({
                "times": (self.sp_retry_times.value()
                          if hasattr(self, "sp_retry_times")
                          else (sched.get("retry") or {}).get("times")),
                "gap_sec": (self.sp_retry_gap.value() * 60
                            if hasattr(self, "sp_retry_gap")
                            else (sched.get("retry") or {}).get("gap_sec")),
            }),
        })
        self.cfg["schedule"] = sched
        task_store.update_schedule(self.task_path, sched)
        # 同步界面表格里的「下次运行」
        self._refresh_sched_table()

    # ---------------- 任务切换

    def _fill_task_combo(self):
        self._filling_tasks = True
        try:
            self.cmb_task.clear()
            for p in task_store.list_task_files():
                nm = task_store.task_name(p)
                # 名字前面挂把锁：一眼能看出哪个任务是只读的。
                # （下拉里显式标出来，比切过去发现点不动要好得多）
                if task_lock.is_locked_file(p):
                    nm = "🔒 " + nm
                self.cmb_task.addItem(nm, p)
            idx = self.cmb_task.findData(self.task_path)
            if idx >= 0:
                self.cmb_task.setCurrentIndex(idx)
        finally:
            self._filling_tasks = False

    def _on_task_selected(self, *_):
        if self._filling_tasks:
            return
        p = self.cmb_task.currentData()
        if p and os.path.abspath(p) != os.path.abspath(self.task_path or ""):
            self._open_task(p)

    def _start_watchdog(self):
        """界面卡死探针：主线程用 QTimer 打心跳，卡超过 20 秒就把栈写进 logs。

        「打开任务没反应」这种问题，进程还在、日志停在同一行，从外面看不出
        卡在哪；有了这份 _界面卡死_*.txt，下一次直接看主线程停在哪一行。
        """
        if getattr(self, "_watchdog", None) is not None:
            self._watchdog.beat()
            return
        try:
            self._watchdog = ui_watchdog.UiWatchdog(notify.LOGS_DIR)
            self._watchdog.start()
        except Exception:
            self._watchdog = None
            return
        self._beat_timer = QTimer(self)
        self._beat_timer.setInterval(1000)
        self._beat_timer.timeout.connect(self._watchdog.beat)
        self._beat_timer.start()

    def _open_task(self, path):
        """切换到另一个任务文件：先存当前，再重建界面填新配置。"""
        if not path or not os.path.exists(path):
            return
        # 先落一行日志：万一重建界面时卡住，日志最后一行就是「卡在这」的证据
        self._log(f"正在打开任务文件：{path}")
        # 正在跑的时候别切任务：重建界面会把运行中的日志框/进度条一起销毁，
        # 后台线程还在往它们身上写，轻则报错重则整个界面僵住。
        if getattr(self, "_busy", False):
            self._log("✘ 现在正在处理任务，先点「停止」再切换任务文件"
                      "（界面重建会把运行中的控件销毁）")
            return
        if getattr(self, "_watchdog", None) is not None:
            self._watchdog.beat()
        self._save_config(silent=True)
        self.task_path = path
        task_store.set_last_task(path)
        try:
            self.cfg = task_store.read_task(path)
        except Exception:
            self._log("✘ 这个任务文件读不了，界面保持原样：\n"
                      + traceback.format_exc())
            return
        self.schedule = load_schedule()
        self._rebuild_ui()
        self._log(f"已打开任务：{task_store.task_name(path)}（{path}）")

    def _rebuild_ui(self):
        """按 self.cfg 重建整个界面（任务切换时用）。"""
        t0 = time.time()
        self._rebuilding = True
        try:
            self._build_ui()          # setCentralWidget 会销毁旧控件
        except Exception:
            # 建界面中途抛异常 = 中央控件已经被换掉、只搭了一半，
            # 用户看到的是一块点不动的空白窗口。这里必须把原因写进日志，
            # 否则现场只剩「卡死」两个字，没法查。
            err = traceback.format_exc()
            self._rebuilding = False
            try:
                self._log("✘ 重建界面失败，界面可能空白/点不动：\n" + err)
            except Exception:
                print(err, flush=True)
            return
        finally:
            self._rebuilding = False
        for step, fn in (("任务下拉", self._fill_task_combo),
                         ("定时表", self._refresh_sched_table),
                         ("标题", self._update_task_label),
                         ("托盘提示", self._update_tray_tip),
                         ("路径体检", self._report_missing_paths)):
            t = time.time()
            try:
                fn()
            except Exception:
                self._log(f"✘ 重建界面的「{step}」这一步失败：\n"
                          + traceback.format_exc())
            dt = time.time() - t
            if dt >= 1.0:
                self._log(f"   {step} 用了 {dt:.1f} 秒")
        dt = time.time() - t0
        if dt >= 2.0:
            self._log(f"界面重建共 {dt:.1f} 秒")
        # 界面出来了再扫目录（网络盘断线时也不会卡住重建，见 _on_detect_zip）
        QTimer.singleShot(0, self._on_detect_zip)

    def _update_task_label(self):
        locked = hasattr(self, "cfg") and task_lock.is_locked(self.cfg)
        allow = (not locked) or task_lock.is_unlocked(self.task_path)
        flag = "　🔒 只读（已上锁）" if locked and not allow else ""
        if hasattr(self, "lbl_task_path"):
            name = task_store.task_name(self.task_path) if self.task_path else "—"
            self.lbl_task_path.setText(
                f"<span style='color:#666'>任务文件：{self.task_path or '—'}"
                f"　（双击 tasks/{name}.cmd 可直接打开本任务）"
                f"{flag}</span>")
        name = task_store.task_name(self.task_path) if self.task_path else ""
        self.setWindowTitle(
            f"{app_paths.APP_NAME} — {name}{flag}" if name
            else app_paths.APP_NAME)

    # ---------------- 任务管理按钮

    def _on_task_new(self):
        name, ok = QInputDialog.getText(self, "新建任务", "任务名称（如：昌乐装机清零）：")
        if not ok or not name.strip():
            return
        path, cfg = task_store.create_task(name.strip())
        self._open_task(path)
        self._log(f"已新建任务 [{task_store.task_name(path)}]：{path}")

    def _on_task_dup(self):
        """另存为：以当前界面上的全部配置为蓝本复制一个新任务。"""
        self._collect_config()      # 先把界面值收进 self.cfg
        cur = task_store.task_name(self.task_path)
        name, ok = QInputDialog.getText(
            self, "另存为新任务", "新任务名称：", text=f"{cur}-副本")
        if not ok or not name.strip():
            return
        path, _ = task_store.create_task(name.strip(), base_cfg=self.cfg)
        self._open_task(path)
        self._log(f"已另存为新任务：{path}")

    def _on_migrate(self):
        """备份/移植：打包任务配置+模板 → 换电脑双击导入。"""
        MigrateDialog(self).exec()

    def _on_task_rename(self):
        if not self._edit_allowed():
            QMessageBox.information(
                self, "任务已上锁",
                "这个任务已上锁（只读），改名也要先解锁。\n\n"
                "点顶部「🔓 解锁…」输密码后再改。")
            return
        cur = task_store.task_name(self.task_path)
        name, ok = QInputDialog.getText(self, "重命名任务", "新名称：", text=cur)
        if not ok or not name.strip() or name.strip() == cur:
            return
        self._save_config(silent=True)
        try:
            new_path = task_store.rename_task(self.task_path, name.strip())
        except Exception as e:
            QMessageBox.warning(self, "重命名失败", str(e))
            return
        self.task_path = new_path
        self.cfg = task_store.read_task(new_path)
        self._rebuild_ui()
        self._log(f"任务已重命名为 [{task_store.task_name(new_path)}]：{new_path}")

    def _on_task_delete(self):
        name = task_store.task_name(self.task_path)
        if not self._edit_allowed():
            # 删除最不可逆：锁定任务一律先解锁（这也正是上锁的意义之一）
            QMessageBox.information(
                self, "任务已上锁",
                f"任务 [{name}] 已上锁（只读），删除要先解锁。\n\n"
                "点顶部「🔓 解锁…」输密码后再删。")
            return
        if len(task_store.list_task_files()) <= 1:
            QMessageBox.warning(self, "提示", "至少要保留一个任务，不能删除最后一个。")
            return
        if QMessageBox.question(
                self, "删除任务",
                f"确定删除任务 [{name}] 吗？\n\n"
                f"会删除配置文件：\n{self.task_path}\n"
                "（不可恢复，建议先「另存为」备份）"
        ) != QMessageBox.StandardButton.Yes:
            return
        try:
            task_store.delete_task(self.task_path)
        except Exception as e:
            QMessageBox.warning(self, "删除失败", str(e))
            return
        remaining = task_store.list_task_files()
        self.task_path = None      # 防止切换时把已删的任务文件又写回来
        self._log(f"已删除任务 [{name}]")
        if remaining:
            self._open_task(remaining[0])
        else:
            path, _ = task_store.create_task("默认任务")
            self._open_task(path)

    def _on_task_save(self):
        if not self._edit_allowed():
            # 按钮已经禁用了，这里是兜底（菜单/快捷键也可能调到）
            self._log("⚠ 任务已上锁（只读）：这次没有保存。"
                      "要改先点顶部「🔓 解锁…」输密码。")
            return
        # 注意顺序：_collect_config() 内部就会写盘，所以必须**先**把磁盘上的
        # 旧配置读出来比，否则比到的永远是刚写进去的新内容（差异恒为空）。
        changes = []
        try:
            if self.task_path and os.path.exists(self.task_path):
                old = task_store.read_task(self.task_path)
                self._collect_config()
                changes = task_store.diff_cfg(old, self.cfg)
            else:
                self._collect_config()
        except Exception:
            self._collect_config()
        self._log(f"已保存任务 [{task_store.task_name(self.task_path)}]"
                  f"：{self.task_path}")
        if changes:
            self._log(f"本次改动了 {len(changes)} 处配置（旧值 → 新值）：")
            for line in task_store.format_diff(changes):
                self._log(line)
        md = self.cfg.get("mingdao") or {}
        # 明道云整块没启用时别再唠叨「还没选目标工作表」——每次保存都刷一条
        # 红字，用户会以为哪里配错了（这个任务压根不传明道云）。
        if bool(md.get("push_enabled")) and \
                not str(md.get("worksheet_id") or "").strip():
            self._log("提醒：这个任务还没选「目标工作表」。点「加载工作表」"
                      "选一张再保存，否则上传明道云 / 回拉比对运行时会报"
                      "「未选择目标工作表」。")
        # 写入筛选：保存时就告诉用户配得对不对，别等传完才发现没筛
        pf = md.get("push_filter") or {}
        if pf.get("enabled"):
            import row_filter as rf
            probs = rf.validate(pf)
            for p in probs:
                self._log("写入筛选有问题：" + p)
            if not probs and rf.is_enabled(pf):
                self._log("写入筛选已启用（只影响写进明道云的行）："
                          + rf.describe(pf))
            if md.get("mode") != "detail":
                self._log("提醒：写入筛选只在「明细上传（按行增量）」里生效，"
                          "当前是「汇总上传（一行）」，整表只写一条，筛不了行。")

    def _on_reload_task(self):
        if not self.task_path or not os.path.exists(self.task_path):
            self._log("任务文件不存在，无法重新加载")
            return
        self.cfg = task_store.read_task(self.task_path)
        self.schedule = load_schedule()
        self._rebuild_ui()
        self._log(f"已从磁盘重新加载任务文件：{self.task_path}")

    def _on_open_task_file(self):
        if self.task_path and os.path.exists(self.task_path):
            os.startfile(self.task_path)
        else:
            self._log("任务文件尚不存在")

    def _on_open_tasks_dir(self):
        task_store.ensure_dir()
        os.startfile(TASKS_DIR)

    # ---------------- 界面搭建

    # 左侧导航：序号、短标题、完整说明（进 tooltip）
    NAV_DEFS = (
        ("①", "来源", "原始表来源（压缩包 / 直接表格文件）"),
        ("②", "预筛", "原始表预筛（可选：会让成品表也少行，一般不勾）"),
        ("③", "模板", "通报表模板与写入设置"),
        ("④", "图片", "生成图片（勾选需要生成的，可一张/两张/多张）"),
        ("⑤", "推送", "推送（明道云 / 微信群 / 企业微信）"),
        ("⑥", "定时", "运行方式 / 定时（本任务自己的设置）"),
        ("⑦", "通知", "执行结果通知"),
        ("⑧", "设置", "程序设置（防休眠 / 程序锁 / 单实例）"),
        # ⑨ 放最后但语义在最前：它决定 ① 里那些源表是怎么来的。
        # 没启用就完全不影响现有流程（等于没有这一步）。
        ("⑨", "抓取", "接口抓取：按请求下载源表 JSON → 转成表格（一个任务可配多个表）"),
        ("⑩", "站点登录", "内网报表平台的登录会话：登录一次，所有抓取项共用"),
    )

    def _build_ui(self):
        # 折叠状态只读一次文件：每次建界面都可能重建几十个分组，
        # 逐个去读 json 会让「切换任务」明显变慢
        self._fold_saved = app_settings.folded_map()
        # 界面重建 = 旧控件全销毁，上次记下的「被禁用的控件」作废
        self._locked_widgets = []
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(8, 7, 8, 7)
        root.setSpacing(6)

        root.addWidget(self._build_task_bar())
        root.addWidget(self._build_stage_bar())

        # ---- 先把所有分组建出来。控件全都照旧挂在 self 上，
        #      采集 / 回填 / 各处 _apply_xxx_ui 的逻辑一行都没动，
        #      这里只是决定「它们各自摆在哪一页」。
        self._ui_pages = [
            ("single", self._build_zip_group()),
            ("single", self._build_filter_group()),
            ("single", self._build_template_group()),
            ("single", self._build_images_group()),
            # 推送是唯一「一页放不下」的项：内部本来就是企业微信 / 微信群 /
            # 明道云三个独立分组，这里原样取出，顶部做成子菜单
            ("multi", self._build_push_group()),
            ("single", self._build_schedule_group()),
            ("single", self._build_notify_group()),
            ("single", self._build_app_group()),
            ("single", self._build_fetch_group()),
            ("single", self._build_site_login_group()),
        ]

        body = QSplitter(Qt.Orientation.Horizontal)
        body.setChildrenCollapsible(False)
        body.addWidget(self._build_nav())
        body.addWidget(self._build_edit_area())
        body.setStretchFactor(0, 0)
        body.setStretchFactor(1, 1)
        body.setSizes([148, 1300])
        root.addWidget(body, 1)

        self._compact_layouts()
        self._restore_nav()
        # 界面重建后必须重新套一次只读状态：上锁的任务切回来、重建、重载
        # 都是新建的一批控件，默认都是「可以改」的
        self._apply_lock_ui()

    # ---- 左侧导航

    def _build_nav(self):
        """一项 = 一块设置。点哪一项，右边整块编辑区就换成它。"""
        self.nav = QListWidget()
        self.nav.setObjectName("nav")
        self.nav.setFrameShape(QFrame.Shape.NoFrame)
        self.nav.setMinimumWidth(128)
        self.nav.setMaximumWidth(180)
        self.nav.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.nav.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.nav.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        for num, short, tip in self.NAV_DEFS:
            it = QListWidgetItem(f"{num}  {short}")
            it.setToolTip(tip)
            self.nav.addItem(it)
        self.nav.currentRowChanged.connect(self._on_nav_changed)
        return self.nav

    def _build_edit_area(self):
        """右半边：顶部（子菜单 + 跑/重载）→ 编辑区 → 进度 → 日志。"""
        wrap = QWidget()
        lay = QVBoxLayout(wrap)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(5)

        # ---- 顶条：左边是当前页的子菜单（风琴式），右边是动作按钮
        bar = QHBoxLayout()
        bar.setSpacing(4)
        self._subbar = QHBoxLayout()
        self._subbar.setSpacing(2)
        bar.addLayout(self._subbar)
        bar.addStretch(1)

        self.btn_run = QPushButton("▶  开始处理")
        self.btn_run.setObjectName("primary")
        self.btn_run.setToolTip(
            "自动取最新原始表 → 筛选 → 写表 → 截图\n跑完按设置自动推送")
        self.btn_run.setMinimumHeight(28)
        self.btn_run.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_run.clicked.connect(self._on_run_clicked)
        bar.addWidget(self.btn_run)

        self.btn_stop = QPushButton("■  停止")
        self.btn_stop.setToolTip(
            "中断本次运行。\n"
            "· 抓取/重试等待中：立刻停；\n"
            "· 正在写表或等 Excel 算公式：等这一步做完（强杀会把成品表写坏）；\n"
            "· 定时任务正在跑：同样会结束它并清空排队。")
        self.btn_stop.setMinimumHeight(28)
        self.btn_stop.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_stop.setEnabled(False)
        self.btn_stop.clicked.connect(self._on_stop_run)
        bar.addWidget(self.btn_stop)

        self.btn_reload = QPushButton("重载")
        self.btn_reload.setToolTip(
            "手改过任务文件后点这里，从磁盘重读（放弃未保存改动）")
        self.btn_reload.setMinimumHeight(28)
        self.btn_reload.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_reload.clicked.connect(self._on_reload_task)
        bar.addWidget(self.btn_reload)
        lay.addLayout(bar)

        # ---- 编辑区：一次只显示一个导航项，空间全给它
        self.stack = QStackedWidget()
        self._substacks = {}          # 页序号 -> (子页 stack, [子菜单标题])
        for i, (kind, obj) in enumerate(self._ui_pages):
            if kind == "single":
                self.stack.addWidget(self._scroll(obj))
            else:
                sub, titles = self._build_sub_page(obj)
                self._substacks[i] = (sub, titles)
                self.stack.addWidget(sub)
        lay.addWidget(self.stack, 1)

        # ---- 进度条（贴着按钮下面，细一条）
        self.progress = QProgressBar()
        self.progress.setTextVisible(True)
        self.progress.setMaximumHeight(15)
        self.progress.setFormat("%p%")
        lay.addWidget(self.progress)

        # ---- 运行日志：矮，把高度留给编辑区
        self.log_view = QTextEdit()
        self.log_view.setObjectName("log")
        self.log_view.setReadOnly(True)
        self.log_view.setMinimumHeight(58)
        self.log_view.setMaximumHeight(118)
        lay.addWidget(self.log_view)
        return wrap

    def _build_sub_page(self, push_box):
        """把「推送」这种大项拆成：顶部子菜单 + 一块内容区。

        push_box 里本来就是三个各自独立的分组（企业微信 / 微信群 / 明道云），
        这里只把它们从原容器搬出来，谁也不用重建、逻辑一行没改。
        """
        # 顺序 = 顶部子菜单顺序，也是默认打开的那一页（第一个）。
        # 明道云放第一个：日常最常改的就是它。
        blocks = [("明道云", self.fold_md),
                  ("微信群", self.fold_wechat),
                  ("企业微信", self.fold_wecom)]
        pl = push_box.layout()
        sub = QStackedWidget()
        titles = []
        for name, fold in blocks:
            body = fold.body
            # 子菜单已经写明是什么，不再重复一遍标题，也就不用留标题的空白
            body.setTitle("")
            body.setObjectName("plain")
            try:
                if fold.layout() is not None:
                    fold.layout().removeWidget(body)
                if pl is not None:
                    pl.removeWidget(fold)
            except Exception:
                pass
            body.setParent(None)
            sub.addWidget(self._scroll(body))
            # FoldBox 收起时会把 body 藏起来（状态记在 app_settings.json 里）。
            # 搬进子页后**必须显式显示**：子页本身已经决定了「现在看哪一块」，
            # 再叠一层折叠状态只会让那一页全白 ——
            # 以前就是这样：企业微信 / 微信群被收起了，点进去一片空白，
            # 只有一直展开着的明道云能看见内容。
            body.setVisible(True)
            titles.append(name)
        return sub, titles

    def _on_nav_changed(self, row):
        if row < 0 or not hasattr(self, "stack"):
            return
        self._nav_idx = row
        self.stack.setCurrentIndex(row)
        self._fill_subbar(row)

    def _fill_subbar(self, row):
        """顶部子菜单：只有多子块的页才有；其它页留空。"""
        while self._subbar.count():
            it = self._subbar.takeAt(0)
            w = it.widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()
        hit = self._substacks.get(row)
        if not hit:
            return
        sub, titles = hit
        grp = QButtonGroup(self)
        grp.setExclusive(True)
        self._subgroup = grp       # 留引用，别被回收
        for i, t in enumerate(titles):
            b = QToolButton()
            b.setObjectName("subtabs")
            b.setText(t)
            b.setCheckable(True)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setToolTip(t)
            grp.addButton(b, i)
            self._subbar.addWidget(b)
            b.clicked.connect(lambda _=False, k=i, r=row: self._switch_sub(r, k))
        cur = max(0, min(int(self._sub_idx.get(row, 0) or 0), len(titles) - 1))
        btn = grp.button(cur)
        if btn is not None:
            btn.setChecked(True)
        sub.setCurrentIndex(cur)

    def _switch_sub(self, row, k):
        hit = self._substacks.get(row)
        if not hit:
            return
        sub, titles = hit
        if 0 <= k < len(titles):
            sub.setCurrentIndex(k)
            self._sub_idx[row] = k

    def _restore_nav(self):
        """界面重建后回到原来那一项（切换任务不该把用户踢回第一页）。"""
        nav = getattr(self, "nav", None)
        if nav is None or not nav.count():
            return
        idx = max(0, min(int(getattr(self, "_nav_idx", 0) or 0),
                         nav.count() - 1))
        nav.setCurrentRow(idx)
        self._on_nav_changed(idx)

    def _compact_layouts(self):
        """统一收紧布局间距与表格行高（QSS 管不到 layout 间距，只能代码调）。"""
        from PyQt6.QtWidgets import QBoxLayout, QFormLayout, QLayout
        for lay in self.findChildren(QLayout):
            try:
                if isinstance(lay, QFormLayout):
                    lay.setVerticalSpacing(3)
                    lay.setHorizontalSpacing(6)
                    lay.setContentsMargins(7, 3, 7, 5)
                elif isinstance(lay, QBoxLayout):
                    lay.setSpacing(4)
            except Exception:
                continue
        # 长说明文字一律允许换行：不换行会把整栏撑到 2000+ 像素，
        # 逼着用户左右拖滚动条
        wrap_w = max(320, min(560, int(self.width()) - 340))
        for lbl in self.findChildren(QLabel):
            try:
                if len(lbl.text() or "") <= 28:
                    continue
                lbl.setWordWrap(True)
                # 中文没空格：QLabel 会把整句当成一个"词"，不给固定宽度时要么
                # 撑到 2000+（横向滚动条），要么被挤成 24px 宽、变成 1300px 高。
                # 编辑区现在是一整块（不再是 400px 的窄栏），宽度按窗口算，
                # 小窗口也不会冒横向滚动条。
                lbl.setFixedWidth(wrap_w)
            except Exception:
                continue
        for tbl in (getattr(self, "tbl_write", None),
                    getattr(self, "tbl_images", None),
                    getattr(self, "tbl_fields", None),
                    getattr(self, "tbl_detail", None),
                    getattr(self, "tbl_sched", None)):
            if tbl is None:
                continue
            try:
                tbl.verticalHeader().setDefaultSectionSize(22)
                tbl.horizontalHeader().setFixedHeight(24)
            except Exception:
                pass

    def _build_task_bar(self):
        """顶部任务条：一个任务 = 一个配置文件，这里负责新建/切换/保存。"""
        bar = QFrame()
        bar.setFrameShape(QFrame.Shape.StyledPanel)
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(8, 4, 8, 4)
        lay.setSpacing(6)

        lay.addWidget(QLabel("<b>当前任务：</b>"))
        self.cmb_task = QComboBox()
        self.cmb_task.setMinimumWidth(180)
        self._fill_task_combo()
        self.cmb_task.activated.connect(self._on_task_selected)
        lay.addWidget(self.cmb_task)

        # 任务配置锁：一个任务一个密码，锁上 = 界面只读（防误点改坏正在跑的那份）
        self.btn_lock = QPushButton("🔒 上锁…")
        self.btn_lock.setMinimumHeight(26)
        self.btn_lock.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_lock.clicked.connect(self._on_lock_clicked)
        lay.addWidget(self.btn_lock)

        self._task_btns = {}
        for text, slot, tip in (
            ("新建", self._on_task_new, "新建一个任务（一个任务一个配置文件）"),
            ("另存为", self._on_task_dup, "把当前全部配置复制成一个新任务"),
            ("备份/移植…", self._on_migrate,
             "打包任务配置+模板成一个备份文件；到另一台电脑双击它即可导入"
             "（路径自动换成新电脑的目录）"),
            ("重命名", self._on_task_rename, "改任务名（文件跟着改名）"),
            ("删除", self._on_task_delete, "删除本任务配置文件"),
            ("保存任务", self._on_task_save, "把界面上的全部设置写进本任务文件"),
            ("选择任务…", self._on_pick_task,
             "弹框选择另一个任务（替代原来的 CMD 菜单）"),
            ("退出程序", self._quit_app,
             "真正退出（点 ✕ 只是收进托盘，定时任务会继续跑）"),
            ("打开配置文件", self._on_open_task_file, "用记事本查看/手改（高级）"),
            ("任务文件夹", self._on_open_tasks_dir, "打开 tasks 目录"),
        ):
            b = QPushButton(text)
            b.setToolTip(tip)
            b.clicked.connect(slot)
            if text == "保存任务":
                b.setStyleSheet("font-weight:bold")
            lay.addWidget(b)
            self._task_btns[text] = b

        self.lbl_task_path = QLabel("")
        self.lbl_task_path.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse)
        lay.addWidget(self.lbl_task_path, 1)
        self._update_task_label()
        return bar

    def _build_stage_bar(self):
        """数据段条：一份源文件 = 一段，一个任务里可以有多段。

        分段的意义：一次通报要拼好几份导出文件，各写进模板的不同 sheet、
        再分别传到明道云的不同工作表。段是「编辑的边界」—— 切到哪一段，
        下面的来源/筛选/写入/明道云设置就都是那一段的。
        """
        bar = QFrame()
        bar.setFrameShape(QFrame.Shape.StyledPanel)
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(8, 4, 8, 4)
        lay.setSpacing(6)

        lay.addWidget(QLabel("<b>数据段：</b>"))
        self.cmb_stage = QComboBox()
        self.cmb_stage.setMinimumWidth(260)
        self.cmb_stage.setToolTip(
            "一个任务里可以有多份源文件，各自写进模板的不同 sheet。\n"
            "切换段后，下面的「原始表/筛选/写入设置/明道云」都是这一段的设置。")
        self._fill_stage_combo()
        lay.addWidget(self.cmb_stage)
        # 先填好再连信号：不然构造期间 setCurrentIndex 会触发一次切换
        self.cmb_stage.activated.connect(self._on_stage_selected)

        stage_btns = []
        for text, slot, tip in (
            ("新增段", self._on_stage_add,
             "复制当前段再改：最常见的用法是「同一套流程，换一份源文件」"),
            ("改名", self._on_stage_rename, "给这一段起个认得出的名字"),
            ("上移", lambda: self._move_stage(-1), "调整执行顺序（影响日志顺序）"),
            ("下移", lambda: self._move_stage(1), "调整执行顺序"),
            ("删除本段", self._on_stage_del, "删掉这一段（至少保留一段）"),
        ):
            b = QPushButton(text)
            b.setToolTip(tip)
            b.clicked.connect(slot)
            lay.addWidget(b)
            stage_btns.append(b)

        self.ck_stage_on = QCheckBox("本段启用")
        self.ck_stage_on.setToolTip(
            "临时不跑的段可以取消勾选：不读文件、不写 sheet、不上传。")
        self.ck_stage_on.setChecked(bool(self._cur_stage().get("enabled", True)))
        self.ck_stage_on.toggled.connect(self._on_stage_meta_changed)
        lay.addWidget(self.ck_stage_on)

        lay.addWidget(QLabel("找不到源文件时:"))
        self.cmb_stage_miss = QComboBox()
        self.cmb_stage_miss.addItem("跳过本段，其余照常", userData="skip")
        self.cmb_stage_miss.addItem("整个任务失败", userData="fail")
        self.cmb_stage_miss.setToolTip(
            "几份文件到达时间不一致时用「跳过」：那一段的 sheet 保持模板原样，\n"
            "其他段照常生成和上传，日志里会写明跳过了哪一段。\n"
            "数据必须齐全才能发的场景用「失败」。")
        want = "fail" if str(self._cur_stage().get("on_missing") or "").lower() \
            == "fail" else "skip"
        self.cmb_stage_miss.setCurrentIndex(1 if want == "fail" else 0)
        self.cmb_stage_miss.activated.connect(self._on_stage_meta_changed)
        lay.addWidget(self.cmb_stage_miss)

        # 任务上锁（只读）时要禁用的「改段结构」控件。
        # cmb_stage 故意**不**在里面：切段只是「看哪一段」，不改任何东西，
        # 锁着也能翻着核对自己配得对不对。
        self._stage_edit_widgets = stage_btns + [self.ck_stage_on,
                                                 self.cmb_stage_miss]

        self.lbl_stage_hint = QLabel("")
        self.lbl_stage_hint.setStyleSheet("color:#666")
        # 窗口窄时别把这一行撑成竖排文字：按可用宽度省略
        self.lbl_stage_hint.setSizePolicy(QSizePolicy.Policy.Ignored,
                                          QSizePolicy.Policy.Preferred)
        lay.addWidget(self.lbl_stage_hint, 1)
        self._refresh_stage_hint()
        return bar

    def _refresh_stage_hint(self):
        try:
            sts = self._stage_list()
            on = sum(1 for s in sts if s.get("enabled", True))
            self.lbl_stage_hint.setText(
                f"共 {len(sts)} 段，启用 {on} 段　"
                f"（每段 = 一份源文件 + 一套筛选 + 写入的 sheet + 明道云目标）")
        except Exception:
            pass

    def _stage_list(self):
        """当前任务的段列表。配置里没有 stages 时按老单段配置合成一段。"""
        sts = self.cfg.get("stages")
        if not isinstance(sts, list) or not sts:
            sts = stages_mod.normalize_stages(self.cfg)
            self.cfg["stages"] = sts
        return sts

    def _stage_idx(self):
        sts = self._stage_list()
        try:
            i = int(self.cfg.get("_stage_index") or 0)
        except Exception:
            i = 0
        return max(0, min(i, len(sts) - 1))

    def _cur_stage(self):
        return self._stage_list()[self._stage_idx()]

    def _fill_stage_combo(self):
        sts = self._stage_list()
        cur = self._stage_idx()
        self.cmb_stage.blockSignals(True)
        try:
            self.cmb_stage.clear()
            for i, st in enumerate(sts):
                sheets = "、".join(
                    str(s.get("sheet") or "").strip()
                    for s in (st.get("sheets") or [])
                    if str(s.get("sheet") or "").strip())
                label = f"{i + 1}. {st.get('name') or '数据段'}"
                if sheets:
                    label += f"（{sheets}）"
                if not st.get("enabled", True):
                    label += "　未启用"
                self.cmb_stage.addItem(label)
            self.cmb_stage.setCurrentIndex(cur)
        finally:
            self.cmb_stage.blockSignals(False)

    def _sync_stages(self, cfg):
        """把「界面上这一段」的改动写回 stages[当前]。

        cfg 里同时保留一份顶层镜像（当前段），这样：老版本程序/老脚本读到的
        仍是一份完整的单段配置；pipeline 即使不看 stages 也能跑。
        """
        sts = cfg.get("stages")
        if not isinstance(sts, list) or not sts:
            return
        i = max(0, min(int(cfg.get("_stage_index") or 0), len(sts) - 1))
        sts[i] = stages_mod.update_stage_from_flat(sts[i], cfg)
        cfg["stages"] = sts
        cfg["_stage_index"] = i

    def _switch_stage(self, idx):
        sts = self._stage_list()
        if idx < 0 or idx >= len(sts) or idx == self._stage_idx():
            return
        keep_log = ""
        if hasattr(self, "log_view"):
            keep_log = self.log_view.toPlainText()
        try:
            self._collect_config()        # 当前段的改动先落到 stages[当前]
        except Exception as e:
            print(f"切换数据段前保存失败：{e}", flush=True)
        cur = self._stage_idx()
        self.cfg["_stage_index"] = idx
        stages_mod.apply_stage_to_flat(self.cfg, sts[idx])
        # 上传目标不跟着段走：目标管的是「成品哪张 sheet 传哪张明道云表」，
        # 和段没有对应关系（两个段可以只用一个目标，一个段也能挂两个目标）。
        # 这里只保证下拉下标不越界，绝不按 stage 自动切换。
        ups = stages_mod.normalize_uploads(self.cfg)
        if ups:
            self._upload_idx = min(int(getattr(self, "_upload_idx", 0) or 0),
                                   len(ups) - 1)
        self._rebuild_ui()
        if keep_log and hasattr(self, "log_view"):
            self.log_view.setPlainText(keep_log)
        self._log(f"已切换到数据段 {idx + 1}：{sts[idx].get('name')}"
                  f"（这段写：{'、'.join(str(s.get('sheet') or '') for s in (sts[idx].get('sheets') or [])) or '未设置'}）")

    def _on_stage_selected(self, idx):
        self._switch_stage(int(idx))

    def _on_stage_meta_changed(self, *_):
        """启用开关 / 缺文件行为：这两个属于「段」，不属于界面上的业务字段。"""
        st = self._cur_stage()
        st["enabled"] = bool(self.ck_stage_on.isChecked())
        st["on_missing"] = (self.cmb_stage_miss.currentData() or "skip")
        self._fill_stage_combo()
        self._refresh_stage_hint()

    def _on_stage_add(self):
        try:
            self._collect_config()
        except Exception:
            pass
        sts = self._stage_list()
        i = self._stage_idx()
        new = stages_mod.update_stage_from_flat({}, self.cfg)
        new["name"] = f"数据段{len(sts) + 1}"
        new["enabled"] = True
        new["on_missing"] = "skip"
        sts.insert(i + 1, new)
        self.cfg["_stage_index"] = i + 1
        self.cfg["stages"] = sts
        stages_mod.apply_stage_to_flat(self.cfg, new)
        keep = self.log_view.toPlainText() if hasattr(self, "log_view") else ""
        self._rebuild_ui()
        if keep and hasattr(self, "log_view"):
            self.log_view.setPlainText(keep)
        self._log(f"已新增数据段「{new['name']}」：它复制了上一段的设置，"
                  f"请改「原始表」里的文件名关键词和「写入设置」里的 sheet")

    def _on_stage_del(self):
        sts = self._stage_list()
        if len(sts) <= 1:
            QMessageBox.information(
                self, "提示", "至少要保留一个数据段。\n"
                "不想跑这一段的话，取消「本段启用」就好。")
            return
        i = self._stage_idx()
        name = sts[i].get("name")
        if QMessageBox.question(
                self, "删除数据段",
                f"确定删除「{name}」？\n\n"
                f"只是删掉这一段配置，已经生成的成品文件不受影响。"
        ) != QMessageBox.StandardButton.Yes:
            return
        sts.pop(i)
        j = max(0, i - 1)
        self.cfg["_stage_index"] = j
        self.cfg["stages"] = sts
        stages_mod.apply_stage_to_flat(self.cfg, sts[j])
        keep = self.log_view.toPlainText() if hasattr(self, "log_view") else ""
        self._rebuild_ui()
        if keep and hasattr(self, "log_view"):
            self.log_view.setPlainText(keep)
        self._log(f"已删除数据段「{name}」")

    def _on_stage_rename(self):
        st = self._cur_stage()
        name, ok = QInputDialog.getText(
            self, "数据段名称", "给这一段起个名字（如：当日应装工单）：",
            text=str(st.get("name") or ""))
        if not ok or not name.strip():
            return
        st["name"] = name.strip()
        self._fill_stage_combo()
        self._refresh_stage_hint()
        self._log(f"数据段已改名为「{st['name']}」")

    def _move_stage(self, delta):
        sts = self._stage_list()
        i = self._stage_idx()
        j = i + int(delta)
        if j < 0 or j >= len(sts):
            return
        try:
            self._collect_config()
        except Exception:
            pass
        sts[i], sts[j] = sts[j], sts[i]
        self.cfg["_stage_index"] = j
        self.cfg["stages"] = sts
        stages_mod.apply_stage_to_flat(self.cfg, sts[j])
        keep = self.log_view.toPlainText() if hasattr(self, "log_view") else ""
        self._rebuild_ui()
        if keep and hasattr(self, "log_view"):
            self.log_view.setPlainText(keep)
        self._log(f"数据段顺序已调整：「{sts[j].get('name')}」现在排第 {j + 1}")

    @staticmethod
    def _fold_title(title):
        """折叠条上的短标题：保留 ①②③ 序号，去掉括号里的说明。

        完整标题太长的直接放标题条上，会把窄栏顶出横向滚动条。
        完整内容放在 tooltip 里，鼠标停一下就能看到。
        """
        t = str(title or "").strip()
        m = re.match(r"^([①-⑳])\s*(.*)$", t)
        num, rest = (m.group(1), m.group(2)) if m else ("", t)
        for cut in ("（", "("):
            if cut in rest:
                rest = rest.split(cut)[0]
        rest = rest.strip()
        return f"{num} {rest}" if num else (rest or t)

    def _wrap_fold(self, box):
        """把一个分组包成折叠面板：短标题显示、完整标题进 tooltip。"""
        full = box.title() if hasattr(box, "title") else ""
        saved = getattr(self, "_fold_saved", None) or {}
        return FoldBox(box, title=self._fold_title(full), tip=full, key=full,
                       expanded=not saved.get(str(full).strip(), False))

    def _panel(self, *groups):
        """一栏的内容区：每个分组做成可折叠面板，整栏共用一个滚动条。

        以前多分组时用标签页（省高度但要多点一次、还看不清有哪些模块）。
        改成折叠后：标题一览无余，常用的展开、不常用的收起，收起状态会记到
        程序设置里，下次打开保持原样。
        """
        saved = getattr(self, "_fold_saved", None)
        if saved is None:
            saved = app_settings.folded_map()
        inner = QWidget()
        lay = QVBoxLayout(inner)
        lay.setContentsMargins(1, 1, 1, 1)
        lay.setSpacing(3)
        for i, g in enumerate(groups):
            full = g.title() if hasattr(g, "title") else ""
            k = str(full).strip()
            # 没记录过时只展开每栏第一个：一进来就紧凑，也不要把整栏控件
            # 全铺开（隐藏的控件不参与布局，切任务也快）
            exp = (not saved[k]) if k in saved else (i == 0)
            lay.addWidget(FoldBox(g, title=self._fold_title(full), tip=full,
                                  key=full, expanded=exp))
        lay.addStretch(1)
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.setWidget(inner)
        return sc

    @staticmethod
    def _tab_label(title):
        """「③ 通报表模板与写入设置」→「模板与写入」：标签短一点才放得下。"""
        t = re.sub(r"^[①-⑳]\s*", "", str(title or "")).strip()
        for cut in ("（", "("):
            if cut in t:
                t = t.split(cut)[0]
        return t[:14] or "设置"

    @staticmethod
    def _scroll(widget):
        inner = QWidget()
        lay = QVBoxLayout(inner)
        lay.setContentsMargins(1, 1, 1, 1)
        lay.setSpacing(4)
        lay.addWidget(widget)
        lay.addStretch(1)
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.setWidget(inner)
        return sc

    def _build_zip_group(self):
        box = QGroupBox("① 原始表来源（压缩包 / 直接表格文件）")
        form = QFormLayout(box)
        z = self.cfg["zip"]
        mode = (z.get("mode") or "folder").lower()
        src_type = norm_source_type(z.get("source_type"))

        # ---- 来源类型：压缩包（要解压） / 直接表格（不解压）
        self.cmb_src_type = QComboBox()
        self.cmb_src_type.addItem("压缩包（网页导出，带密码）", "zip")
        self.cmb_src_type.addItem("表格文件（xlsx / xls / csv 等）", "table")
        if src_type == "table":
            self.cmb_src_type.setCurrentIndex(1)
        self.cmb_src_type.setToolTip(
            "压缩包：解压后取里面的表格文件\n"
            "表格文件：文件夹里直接就是 .xlsx/.xls/.csv/.tsv，不用解压")
        self.cmb_src_type.currentIndexChanged.connect(
            self._on_source_type_changed)
        form.addRow("来源类型:", self.cmb_src_type)

        # ---- 来源方式：定时运行必须用「文件夹自动取最新」
        row = QHBoxLayout()
        self.rb_folder = QRadioButton("自动取文件夹里最新的")
        self.rb_file = QRadioButton("指定单个文件")
        (self.rb_file if mode == "file" else self.rb_folder).setChecked(True)
        self.rb_folder.toggled.connect(self._on_zip_mode_changed)
        row.addWidget(self.rb_folder)
        row.addWidget(self.rb_file)
        row.addStretch(1)
        form.addRow("来源方式:", row)

        # ---- 文件夹模式
        self.row_zip_dir = QHBoxLayout()
        self.ed_zip_dir = QLineEdit(z.get("dir", ""))
        self.ed_zip_dir.setPlaceholderText(
            "网页下载的文件都放这个文件夹，每次自动取最新的一个")
        btn = QPushButton("浏览…")
        btn.clicked.connect(self._pick_zip_dir)
        self.row_zip_dir.addWidget(self.ed_zip_dir)
        self.row_zip_dir.addWidget(btn)
        self.lbl_zip_dir = QLabel("来源文件夹:")
        form.addRow(self.lbl_zip_dir, self.row_zip_dir)

        self.lbl_zip_filter = QLabel("文件名过滤:")
        row = QHBoxLayout()
        self.ed_zip_pat = QLineEdit(z.get("pattern") or "")
        self.ed_zip_pat.setMinimumWidth(150)
        self.ed_zip_pat.setPlaceholderText("*.zip")
        self.ed_zip_pat.setToolTip(
            "支持通配符：*.zip / 家客*.xlsx\n"
            "只写关键字（如 家客工单）会自动当 *家客工单* 模糊匹配\n"
            "多个用 | 分隔：家客*.zip|*通报*.xlsx\n"
            "留空 = 当前来源类型的所有格式")
        row.addWidget(self.ed_zip_pat, 1)
        form.addRow(self.lbl_zip_filter, row)

        row = QHBoxLayout()
        self.ed_zip_contains = QLineEdit(z.get("name_contains", ""))
        self.ed_zip_contains.setPlaceholderText("模糊匹配，如 家客|装机")
        self.ed_zip_contains.setToolTip(
            "文件名里包含这个关键字才算命中（不区分大小写）。\n"
            "支持 * ? 通配符：*导出*\n"
            "多个关键词用 | 或 , 分隔，命中任意一个即可（OR）：家客|装机|清零")
        row.addWidget(self.ed_zip_contains, 1)
        self.lbl_zip_contains = QLabel("文件名含:")
        form.addRow(self.lbl_zip_contains, row)

        self.ck_zip_sub = QCheckBox("含子文件夹（连下级目录一起找）")
        self.ck_zip_sub.setChecked(bool(z.get("recursive")))
        self.ck_zip_sub.setToolTip(
            "连下级目录一起监控（下载工具常按日期/区县建子目录）。\n"
            "找的时候仍然只取修改时间最新的那一个文件。")
        self.lbl_zip_sub = QLabel("监控范围:")
        form.addRow(self.lbl_zip_sub, self.ck_zip_sub)

        self.row_zip_check = QHBoxLayout()
        self.btn_detect_zip = QPushButton("检测最新文件")
        self.btn_detect_zip.clicked.connect(self._on_detect_zip)
        self.sp_zip_age = QSpinBox()
        self.sp_zip_age.setRange(0, 600)
        self.sp_zip_age.setValue(int(z.get("min_age_sec", 10)))
        self.sp_zip_age.setSuffix(" 秒")
        self.sp_zip_age.setMaximumWidth(90)
        self.sp_zip_age.setToolTip(
            "刚下载一半的文件 mtime 很新，等这么久再处理，避免解压到坏包")
        self.row_zip_check.addWidget(self.btn_detect_zip)
        self.row_zip_check.addWidget(QLabel("落盘等待"))
        self.row_zip_check.addWidget(self.sp_zip_age)
        self.row_zip_check.addStretch(1)
        form.addRow("", self.row_zip_check)

        self.lbl_zip_found = QLabel("未检测")
        self.lbl_zip_found.setWordWrap(True)
        self.lbl_zip_found.setStyleSheet("color:#0a7d32;")
        # 文件名可能很长：让标签按可用宽度换行，别把整个左栏撑出横向滚动条
        self.lbl_zip_found.setSizePolicy(QSizePolicy.Policy.Ignored,
                                         QSizePolicy.Policy.Preferred)
        self.lbl_zip_found.setMinimumHeight(32)
        self.lbl_zip_found.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse)
        self.lbl_found_caption = QLabel("最新包:")
        form.addRow(self.lbl_found_caption, self.lbl_zip_found)

        # ---- 指定文件模式
        self.row_zip_file = QHBoxLayout()
        self.ed_zip = QLineEdit(z.get("path", ""))
        self.ed_zip.setPlaceholderText("选择下载的 .zip 压缩包")
        self.btn_zip_file = QPushButton("浏览…")
        self.btn_zip_file.clicked.connect(self._pick_zip)
        self.row_zip_file.addWidget(self.ed_zip)
        self.row_zip_file.addWidget(self.btn_zip_file)
        self.lbl_zip_file = QLabel("压缩包路径:")
        form.addRow(self.lbl_zip_file, self.row_zip_file)

        # ---- 定时跳过
        self.ck_zip_skip = QCheckBox(
            "定时运行时，若原始表没更新就跳过（不重复出一模一样的通报）")
        self.ck_zip_skip.setChecked(bool(z.get("skip_same", True)))
        form.addRow("重复保护:", self.ck_zip_skip)

        # ---- 源文件里的哪个工作表
        self.ed_source_sheet = QLineEdit(str(self.cfg.get("source_sheet") or ""))
        self.ed_source_sheet.setPlaceholderText("留空 = 第一个工作表")
        self.ed_source_sheet.setToolTip(
            "源文件是 .xlsx/.xls 且里面有多页时，指定从哪一页读数据。\n"
            "留空就取第一个工作表（和以前一样）。\n"
            "注意：这不是「写进成品的哪个 sheet」——那是中间栏「写入设置」的事。\n"
            "写错名字会直接报错并列出可用的页名，不会悄悄读第一页。")
        form.addRow("源表工作表:", self.ed_source_sheet)

        # ---- 密码
        row = QHBoxLayout()
        self.ed_pwd = QLineEdit(z.get("password", ""))
        self.ed_pwd.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_pwd.setPlaceholderText("解压密码（网页导出时设置的密码）")
        self.ck_show_pwd = QCheckBox("显示")
        self.ck_show_pwd.toggled.connect(self._toggle_password)
        row.addWidget(self.ed_pwd)
        row.addWidget(self.ck_show_pwd)
        self.lbl_pwd = QLabel("解压密码:")
        form.addRow(self.lbl_pwd, row)

        row = QHBoxLayout()
        self.ed_outdir = QLineEdit(z.get("out_dir", ""))
        self.ed_outdir.setPlaceholderText("留空 = 压缩包旁自动建 xxx_extracted，用完自动删")
        btn = QPushButton("浏览…")
        btn.clicked.connect(self._pick_dir)
        row.addWidget(self.ed_outdir)
        row.addWidget(btn)
        self.lbl_outdir = QLabel("解压临时目录:")
        self.btn_outdir = btn
        self.row_outdir = row
        form.addRow(self.lbl_outdir, row)

        self._apply_source_type()
        self._on_zip_mode_changed()
        return box

    def _source_type(self):
        """当前选的来源类型：zip / table。"""
        try:
            return norm_source_type(self.cmb_src_type.currentData())
        except Exception:
            return "zip"

    def _apply_source_type(self):
        """按来源类型切换文案 / 可用控件（压缩包才需要密码和解压目录）。"""
        is_zip = self._source_type() != "table"
        label = "压缩包" if is_zip else "表格文件"
        self.lbl_zip_dir.setText(f"{label}文件夹:")
        self.lbl_zip_file.setText(f"{label}路径:")
        self.lbl_found_caption.setText("最新包:" if is_zip else "最新文件:")
        self.btn_detect_zip.setText("检测最新压缩包" if is_zip
                                    else "检测最新表格")
        self.ed_zip_dir.setPlaceholderText(
            "网页下载的压缩包都放这个文件夹，每次自动取最新的一个" if is_zip
            else "导出的表格都放这个文件夹，每次自动取最新的一个")
        self.ed_zip.setPlaceholderText(
            "选择下载的 .zip 压缩包" if is_zip
            else "选择表格文件（.xlsx / .xls / .csv）")
        # 表格文件不需要解压：密码 / 解压目录整体灰掉
        for w in (self.ed_pwd, self.ck_show_pwd, self.ed_outdir,
                  self.btn_outdir, self.lbl_pwd, self.lbl_outdir):
            w.setEnabled(is_zip)
        # 文件名过滤框的默认值跟着类型走（用户手填过的不动）
        pat = self.ed_zip_pat.text().strip()
        if pat in ("", "*.zip", "*.xlsx", "*.xls", "*.csv", "*.tsv",
                   TABLE_PATTERN):
            self.ed_zip_pat.setText("*.zip" if is_zip else TABLE_PATTERN)
            self.ed_zip_pat.setPlaceholderText(
                "*.zip" if is_zip else "*.xlsx|*.xls|*.csv")
        self.lbl_zip_found.setText("未检测")

    def _on_source_type_changed(self, *_):
        self._apply_source_type()
        if self.rb_folder.isChecked() and self.ed_zip_dir.text().strip():
            self._on_detect_zip()

    def _on_zip_mode_changed(self, *_):
        """切模式时灰掉不用的控件，避免误填。"""
        folder = self.rb_folder.isChecked()
        for w in (self.ed_zip_dir, self.ed_zip_pat, self.ed_zip_contains,
                  self.btn_detect_zip, self.sp_zip_age, self.ck_zip_sub,
                  self.lbl_zip_dir, self.lbl_zip_filter,
                  self.lbl_zip_contains, self.lbl_zip_sub,
                  self.lbl_found_caption):
            w.setEnabled(folder)
        self.ed_zip.setEnabled(not folder)
        self.btn_zip_file.setEnabled(not folder)
        self.lbl_zip_file.setEnabled(not folder)
        if folder and self.ed_zip_dir.text().strip():
            self._on_detect_zip()

    def _on_detect_zip(self):
        """扫描文件夹，把找到的最新文件显示出来（不起线程，纯目录扫描）。

        两个必须挡住的情况，否则界面会「假死」：
        1. 正在回填配置（打开任务 / 切段）：setChecked 会连带触发这个函数，
           这时扫一遍纯属白干，还拖慢打开速度；
        2. 文件夹在 Z: 这类网络盘上而盘不通：os.listdir 会阻塞到 SMB 超时
           （30~60 秒），一个任务里几个路径就是好几分钟，看着就是卡死。
        """
        folder = self.ed_zip_dir.text().strip()
        if getattr(self, "_filling", False) or getattr(self, "_rebuilding", False):
            return
        if folder:
            ready = path_probe.isdir(folder)
            if ready is None:
                self.lbl_zip_found.setText(
                    "⏱ " + path_probe.slow_root_note(folder))
                self.lbl_zip_found.setToolTip(
                    f"{folder}\n这个目录现在连不上（网络盘/共享盘），"
                    "先不扫描，免得界面卡住。盘连上后点「检测最新文件」重试。")
                self.lbl_zip_found.setStyleSheet("color:#8a6d00;")
                return
            if not ready:
                self.lbl_zip_found.setText("✘ 文件夹不存在：" + folder)
                self.lbl_zip_found.setToolTip(folder)
                self.lbl_zip_found.setStyleSheet("color:#b00020;")
                return
        src_type = self._source_type()
        path, desc = find_latest_source(
            folder,
            source_type=src_type,
            pattern=self.ed_zip_pat.text().strip(),
            name_contains=self.ed_zip_contains.text().strip(),
            min_age_sec=self.sp_zip_age.value(),
            log=lambda *a: None,
            recursive=self.ck_zip_sub.isChecked())
        if path:
            self.lbl_zip_found.setText("✔ " + desc)
            self.lbl_zip_found.setToolTip(desc)
            self.lbl_zip_found.setStyleSheet("color:#0a7d32;")
            self.ed_zip.setText(path)   # 同步给「指定文件」用
            self._log(f"检测到最新{source_label(src_type)}: {desc}")
        else:
            self.lbl_zip_found.setText("✘ " + desc)
            self.lbl_zip_found.setToolTip(desc)
            self.lbl_zip_found.setStyleSheet("color:#b00020;")

    def _toggle_password(self, checked):
        self.ed_pwd.setEchoMode(
            QLineEdit.EchoMode.Normal if checked
            else QLineEdit.EchoMode.Password)

    def _build_filter_group(self):
        box = QGroupBox("② 原始表预筛（可选：会让成品表也少行，一般不勾）")
        form = QFormLayout(box)
        import row_filter as rf

        # 条件用的就是「写入筛选」那套结构，老任务的固定字段先转成条件，
        # 这样打开界面看到的是等价条件，不用重配
        self._source_filter = dict(self.cfg.get("filter") or {})
        if not rf.clean_conditions(self._source_filter):
            legacy = rf.from_legacy(self._source_filter)
            if legacy:
                self._source_filter["conditions"] = legacy
                self._source_filter.setdefault("logic", "and")

        self.ck_filter_on = QCheckBox("启用原始表预筛（在生成前筛源数据，成品表也会少行）")
        self.ck_filter_on.setToolTip(
            "这里筛的是**源数据**：筛掉的行不会出现在成品表里，也不会写进明道云。\n"
            "只想让「写进明道云的行」少一些、成品表保持全量 → 别勾这里，\n"
            "去 ④ 明道云 → ③ 上传内容 → 明细上传 → 「写入筛选…」设置。")
        self.ck_filter_on.setChecked(bool(self._source_filter.get("enabled")))
        self.ck_filter_on.toggled.connect(self._on_filter_toggle)
        form.addRow("开关:", self.ck_filter_on)

        row = QHBoxLayout()
        self.btn_filter_edit = QPushButton("设置预筛条件…")
        self.btn_filter_edit.setToolTip(
            "跟「写入筛选」同一个编辑器：任意列 + 条件 + 值，可加多条。\n"
            "条件支持 等于/不等于/包含/不包含/属于/为空/大于/小于 …")
        self.btn_filter_edit.clicked.connect(self._on_edit_source_filter)
        row.addWidget(self.btn_filter_edit)
        row.addStretch(1)
        form.addRow("筛选条件:", row)

        self.lbl_filter_cond = QLabel("")
        self.lbl_filter_cond.setWordWrap(True)
        self.lbl_filter_cond.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse)
        form.addRow("", self.lbl_filter_cond)

        # ---- 删除列：源表里用不上的列，直接不进成品表（本段所有 sheet 都少）
        # 跟「启用原始表预筛」是**同级的两步**（都作用在源表、都在写模板之前），
        # 但各管各的开关：只想删列不想筛行，就只勾下面这个。
        row2 = QHBoxLayout()
        self.ck_drop_on = QCheckBox("启用删除列")
        self.ck_drop_on.setToolTip(
            "勾上后，下面列出的源表列在写进模板之前就被去掉：\n"
            "成品表、截图、明细上传、明道云里都不会有它们。\n\n"
            "和上面的「启用原始表预筛」互不影响 —— 那个筛的是「行」，\n"
            "这个删的是「列」，两个开关各勾各的。")
        self.ck_drop_on.setChecked(
            bool(self._source_filter.get("drop_enabled")))
        self.ck_drop_on.toggled.connect(self._on_drop_toggle)
        row2.addWidget(self.ck_drop_on)
        self.btn_drop_cols = QPushButton("设置要删除的列…")
        self.btn_drop_cols.setToolTip(
            "勾选源表里用不上的列：这些列不会写进成品表，\n"
            "截图、明细上传、明道云里也不会有它们。\n\n"
            "配一次管本段所有写入的 sheet，不用每张表各配一遍。\n"
            "任务文件字段：filter.drop_enabled / filter.drop_cols")
        self.btn_drop_cols.clicked.connect(self._on_edit_drop_cols)
        row2.addWidget(self.btn_drop_cols)
        row2.addStretch(1)
        form.addRow("删除列:", row2)

        self.lbl_drop_cols = QLabel("")
        self.lbl_drop_cols.setWordWrap(True)
        self.lbl_drop_cols.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse)
        form.addRow("", self.lbl_drop_cols)

        form.addRow("", QLabel(
            "这一组筛的是原始表，筛掉的行成品表、企微文件里也都没有。\n"
            "只想控制「哪些行写进明道云」、成品表照旧全量 → 到 ④ 明道云 →\n"
            "③ 上传内容 → 明细上传 → 「写入筛选…」里设条件（两边条件互不影响）。"))
        self._refresh_filter_cond_label()
        self._refresh_drop_cols_label()
        self._on_filter_toggle()
        return box

    def _on_filter_toggle(self, *_):
        on = self.ck_filter_on.isChecked()
        for w in (getattr(self, "btn_filter_edit", None),
                  getattr(self, "lbl_filter_cond", None)):
            if w is not None:
                w.setEnabled(on)

    def _refresh_filter_cond_label(self):
        try:
            import row_filter as rf
            txt = rf.summary_text(
                self._source_filter,
                empty_text="未设置条件（原始表全部行都会参与生成）",
                idle_text="原始表全部行都会参与生成")
            on = rf.is_enabled(self._source_filter)
        except Exception as e:
            txt, on = f"（读取失败：{e}）", False
        self.lbl_filter_cond.setText(txt)
        self.lbl_filter_cond.setStyleSheet(
            "color:#0a7d32;" if on else "color:#888;")

    def _on_edit_source_filter(self):
        import row_filter as rf
        dlg = PushFilterDialog(self._source_filter, self._source_headers(),
                               self, scope="source")
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        _drop_before = [str(c).strip() for c in
                        (self._source_filter.get("drop_cols") or [])
                        if str(c).strip()]
        self._source_filter = dlg.values()
        # 「删除列」跟筛选条件存在同一份配置里，但那个对话框不管它 ——
        # 不显式搬过来，点一次「设置预筛条件」就会把删列配置清掉。
        self._source_filter["drop_cols"] = _drop_before
        # 对话框里的「启用预筛」勾选同步回 ② 的开关，两处不会打架
        self.ck_filter_on.setChecked(bool(self._source_filter.get("enabled")))
        self._refresh_filter_cond_label()
        self._on_filter_toggle()
        self._log("原始表预筛已更新：" + rf.summary_text(
            self._source_filter, empty_text="未设置条件（不筛）"))

    def _refresh_drop_cols_label(self):
        """「删除列」那行的小字：开关状态 + 配了哪些、共几列。"""
        cur = [str(c).strip() for c in
               ((getattr(self, "_source_filter", None) or {})
                .get("drop_cols") or []) if str(c).strip()]
        lbl = getattr(self, "lbl_drop_cols", None)
        if lbl is None:
            return
        on = bool(getattr(self, "ck_drop_on", None)
                  and self.ck_drop_on.isChecked())
        if not on:
            lbl.setText("未启用（勾上左边的「启用删除列」才会删）"
                        + (f"；已选好 {len(cur)} 列：{'、'.join(cur)}"
                           if cur else ""))
            lbl.setStyleSheet("color:#888;")
        elif not cur:
            lbl.setText("已启用，但还没选要删哪几列 → 这次不会删任何列"
                        "（点「设置要删除的列…」选一下）")
            lbl.setStyleSheet("color:#b26a00;")
        else:
            lbl.setText(f"已启用：删除 {len(cur)} 列 —— {'、'.join(cur)}"
                        f"（成品表、截图、明道云里都不会有这几列）")
            lbl.setStyleSheet("color:#0a7d32;")

    def _on_drop_toggle(self, *_):
        """勾/取消「启用删除列」：按钮始终能点（要先配列才谈得上启用），
        勾上却没配列时明确提示一句，别让人以为已经生效了。"""
        cur = [str(c).strip() for c in
               ((getattr(self, "_source_filter", None) or {})
                .get("drop_cols") or []) if str(c).strip()]
        if getattr(self, "ck_drop_on", None) is not None \
                and self.ck_drop_on.isChecked() and not cur:
            self._log("② 删除列：勾了启用但一列都没选 → 这次不会删任何列"
                      "（点右边的「设置要删除的列…」选一下）")
        self._refresh_drop_cols_label()

    @staticmethod
    def _drop_key_by_letter(cols, letter, name):
        """「表头名 + 列字母」→ ``名#N``：同名里第几个。

        勾选器在重名时给的是 ``名@字母``（钉住具体那一列），而 pipeline
        认的是 ``名#N`` —— 这里换算一下，保证「勾哪列删哪列」，不会把
        同名的另一列也删掉。
        """
        try:
            from openpyxl.utils import column_index_from_string
            i = column_index_from_string(str(letter).strip().upper()) - 1
        except Exception:
            return name
        same = [j for j, c in enumerate(cols) if str(c) == name]
        if not same or i not in same or len(same) == 1:
            return name
        return f"{name}#{same.index(i) + 1}"

    def _on_edit_drop_cols(self):
        """勾选要从源表里删掉的列（本段所有写入 sheet 一起少这几列）。"""
        cur = [str(c).strip() for c in
               ((getattr(self, "_source_filter", None) or {})
                .get("drop_cols") or []) if str(c).strip()]
        cols = [str(c).strip() for c in (self._source_headers() or [])
                if str(c).strip()]
        if cols:
            dlg = ColumnPicker(
                self, cols, checked=cur,
                source="源表列名（勾中的列不会写进成品表）",
                title="选择要删除的列",
                tip="勾选源表里**用不上**的列：这些列不会写进成品表，\n"
                    "截图、明细上传、明道云里也不会有它们。\n"
                    "配一次管本段所有写入的 sheet。")
            if dlg.exec() != QDialog.DialogCode.Accepted:
                return
            # 重名列在勾选器里是「名@字母」（钉住具体那一列），
            # 换成 pipeline 认的「名#N」，只删勾中的那一列
            chosen = []
            for k in dlg.picked():
                if "@" in k:
                    name, letter = k.split("@", 1)
                    chosen.append(self._drop_key_by_letter(cols, letter, name))
                else:
                    chosen.append(k)
        else:
            txt, ok = QInputDialog.getMultiLineText(
                self, "要删除的列",
                "没读到源表列名（文件还没下载/还在压缩包里），手动填，"
                "一行一个：\n"
                "同名两列只删一个写「列名#2」，也可以写列字母（B = 第 2 列）",
                "\n".join(cur))
            if not ok:
                return
            chosen = [x.strip() for x in (txt or "").splitlines() if x.strip()]

        # 去重但保序：勾同一个名字两次没有意义
        seen, picked = set(), []
        for c in chosen:
            if c and c not in seen:
                seen.add(c)
                picked.append(c)
        self._source_filter["drop_cols"] = picked
        self._refresh_drop_cols_label()
        self._log("② 删除列已更新：" + ("、".join(picked) if picked
                                        else "不删列（源表所有列都保留）"))

    def _read_any_header(self, path):
        """读任意表格文件第一行做列名（csv/xlsx/xls/zip 都试一遍）。"""
        import pandas as pd
        low = (path or "").lower()
        if low.endswith(".zip"):
            return self._read_zip_header(path)
        try:
            if low.endswith((".csv", ".tsv")):
                kw = {"sep": "\t"} if low.endswith(".tsv") else {}
                for enc in ("utf-8-sig", "gbk", "utf-8"):
                    try:
                        df = pd.read_csv(path, nrows=0, encoding=enc, **kw)
                        return [str(c).strip() for c in df.columns]
                    except UnicodeDecodeError:
                        continue
                    except Exception:
                        break
                return []
            # 引擎必须显式给：pandas 3.1 起 .xlsx 默认读引擎变成了 calamine，
            # 打包后那条路是坏的（python_calamine 原生模块不完整）。
            eng = "xlrd" if low.endswith(".xls") else "openpyxl"
            try:
                df = pd.read_excel(path, nrows=0, engine=eng)
            except Exception:
                df = pd.read_excel(
                    path, nrows=0,
                    engine=("calamine" if eng == "openpyxl" else "openpyxl"))
            return [str(c).strip() for c in df.columns]
        except Exception:
            return []

    def _read_zip_header(self, zip_path, max_mb=80):
        """不解压整个包，直接从压缩包里读表格表头。

        配 ② 预筛条件时压缩包还没解压，没有列名可选就只能手打，
        容易打错。这里用 pyzipper 按密码读一个成员到内存（只读表头），
        包太大（> max_mb）就跳过，避免点一下卡半天。
        """
        import io
        import zipfile
        try:
            size_mb = os.path.getsize(zip_path) / 1024 / 1024
            if size_mb > max_mb:
                self._log(f"压缩包 {size_mb:.0f}MB 偏大，跳过预读表头"
                          f"（可在对话框里手打列名）")
                return []
        except OSError:
            return []
        pwd = (self.ed_pwd.text() or "").encode("utf-8")
        try:
            import pyzipper
            opener = pyzipper.AESZipFile
        except ImportError:
            opener = zipfile.ZipFile
        try:
            with opener(zip_path) as z:
                names = [n for n in z.namelist()
                         if n.lower().endswith((".xlsx", ".xls", ".csv", ".tsv"))
                         and not n.startswith("__MACOSX")
                         and not os.path.basename(n).startswith(("~$", "."))]
                if not names:
                    return []
                # 主表通常是「目录层级最浅 + 体积最大」的那个
                names.sort(key=lambda n: (n.count("/"),
                                          -z.getinfo(n).file_size))
                data = z.read(names[0], pwd=pwd) if pwd else z.read(names[0])
        except RuntimeError as e:
            # 密码错 / AES 加密但没装 pyzipper：都不该拦住用户配条件
            self._log(f"读压缩包内表头失败（密码或加密方式）: {e}")
            return []
        except Exception as e:
            self._log(f"读压缩包内表头失败: {e}")
            return []

        low = names[0].lower()
        try:
            if low.endswith((".csv", ".tsv")):
                import pandas as pd
                kw = {"sep": "\t"} if low.endswith(".tsv") else {}
                for enc in ("utf-8-sig", "gbk", "utf-8"):
                    try:
                        df = pd.read_csv(io.BytesIO(data), nrows=0,
                                         encoding=enc, **kw)
                        return [str(c).strip() for c in df.columns]
                    except UnicodeDecodeError:
                        continue
            elif low.endswith(".xlsx"):
                import openpyxl
                wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True,
                                            data_only=True)
                try:
                    ws = wb[wb.sheetnames[0]]
                    for row in ws.iter_rows(min_row=1, max_row=1):
                        return [str(c.value).strip() for c in row
                                if c.value not in (None, "")]
                finally:
                    wb.close()
            else:
                import pandas as pd
                df = pd.read_excel(io.BytesIO(data), nrows=0, engine="xlrd")
                return [str(c).strip() for c in df.columns]
        except Exception as e:
            self._log(f"解析压缩包内 {os.path.basename(names[0])} 表头失败: {e}")
        return []

    def _source_headers(self):
        """② 预筛的候选列名：优先读**原始表**表头（写法最准）。

        顺序：指定的表格文件 → 文件夹里最新表格 → 压缩包内第一个表格
        → 上次的成品表/模板表头。都读不到时对话框里可以手打。
        """
        try:
            path = self.ed_zip.text().strip()
            if not (path and os.path.exists(path)):
                path = ""
            if path and path.lower().endswith(".zip"):
                cols = self._read_zip_header(path)
                if cols:
                    self._log(f"预筛可选列：从压缩包内读到 {len(cols)} 个列名")
                    return cols
                path = ""
            if not path:
                found, _ = find_latest_source(
                    self.ed_zip_dir.text().strip(),
                    source_type=self._source_type(),
                    pattern=self.ed_zip_pat.text().strip(),
                    name_contains=self.ed_zip_contains.text().strip(),
                    min_age_sec=0, log=lambda *a: None)
                if found:
                    cols = self._read_any_header(found)
                    if cols:
                        self._log(f"预筛可选列：从 {os.path.basename(found)} "
                                  f"读到 {len(cols)} 个列名")
                        return cols
        except Exception as e:
            self._log(f"读原始表表头失败（可在对话框里手打列名）: {e}")
        return self._filter_headers()


    def _build_template_group(self):
        box = QGroupBox("③ 通报表模板与写入设置")
        form = QFormLayout(box)

        row = QHBoxLayout()
        self.ed_template = QLineEdit(self.cfg["template"]["path"])
        self.ed_template.setPlaceholderText("选择通报模板 .xlsx（含公式的那个）")
        btn = QPushButton("浏览…")
        btn.clicked.connect(self._pick_template)
        row.addWidget(self.ed_template)
        row.addWidget(btn)
        form.addRow("模板路径:", row)

        row = QHBoxLayout()
        self.ed_tpl_out = QLineEdit(self.cfg["template"]["output_dir"])
        btn = QPushButton("浏览…")
        btn.clicked.connect(self._pick_out_dir)
        row.addWidget(self.ed_tpl_out)
        row.addWidget(btn)
        form.addRow("成品输出目录:", row)

        # ---- 产物保留：只留最近 N 份，旧的自动删（磁盘不涨爆）
        row = QHBoxLayout()
        self.sp_keep = QSpinBox()
        self.sp_keep.setRange(0, 999)
        self.sp_keep.setSuffix(" 份")
        self.sp_keep.setMinimumWidth(88)
        self.sp_keep.setValue(int(self.cfg["template"].get("keep_outputs") or 0))
        self.sp_keep.setToolTip(
            "生成后只保留最近 N 份成品（按修改时间），更旧的自动删除。\n"
            "0 = 全部保留，不清理。\n"
            "只删「输出目录里同名前缀 + 时间戳的 .xlsx」，不碰其它文件。")
        row.addWidget(self.sp_keep)
        lbl_keep = QLabel("生成后只留最近 N 份，更旧的自动删（0=全留）")
        lbl_keep.setToolTip(self.sp_keep.toolTip())
        row.addWidget(lbl_keep)
        row.addStretch(1)
        form.addRow("产物保留:", row)

        # ---- 整本固化成值：成品表里不留公式，只有算好的结果
        self.ck_freeze = QCheckBox("成品表固化成纯数值（去掉公式，只留结果）")
        self.ck_freeze.setChecked(
            bool(self.cfg["template"].get("freeze_values", True)))
        self.ck_freeze.setToolTip(
            "生成完先用 Excel/WPS 重算一次，然后把整本所有表的公式换成算好的值。\n"
            "好处：谁打开都能直接看到数（不用重算）、明道云读到的就是文件里的值、\n"
            "文件更小（群里发得快）。\n"
            "动态数组表（LET/FILTER 一格公式溢出一整片）也一起固化：先算出溢出区，\n"
            "再把这张表自己的数据区换成值 —— 表名不变、不多出一张表，发送/上传/\n"
            "比对读的都是同一张。只有算不出来时才另存「表名_静态」兜底。\n"
            "重算失败时不会硬固化（否则整本变空白），会保留公式并记日志。\n"
            "任务文件字段：template.freeze_values")
        form.addRow("固化公式:", self.ck_freeze)

        # ---- 写入设置表：sheet 选择 / 起始列 / 公式列自动填充
        self.tbl_write = QTableWidget(0, 8)
        self.tbl_write.setHorizontalHeaderLabels([
            "Sheet", "起始列", "写入列(空=全部，可点选…)",
            "公式列(自动填充)", "公式起始行", "文本格式列(@)", "空值写法",
            "写入方式"])
        self.tbl_write.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Interactive)
        self.tbl_write.horizontalHeader().setStretchLastSection(False)
        for i, w in enumerate((108, 56, 168, 122, 68, 96, 92, 132)):
            self.tbl_write.setColumnWidth(i, w)
        self.tbl_write.setMinimumHeight(86)
        # 顶层 template.sheets 只是「当前段」的镜像：有些任务文件（脚本生成、
        # 或只填了 stages 的）镜像留空，网格就会 0 行，点生成直接报
        # 「请至少配置一条写入设置」—— 明明段里是配好的。这里按当前段补一次。
        if not (self.cfg.get("template") or {}).get("sheets"):
            try:
                _sts = self._stage_list()
                if _sts:
                    stages_mod.apply_stage_to_flat(
                        self.cfg, _sts[self._stage_idx()])
            except Exception as e:
                print(f"补平铺配置失败（不影响其它）: {e}", flush=True)
        for item in self.cfg["template"].get("sheets", []):
            self._add_write_row(item)
        form.addRow("", self.tbl_write)

        row = QHBoxLayout()
        btn_load_sheets = QPushButton("从模板加载 Sheet 列表")
        btn_load_sheets.clicked.connect(self._on_load_template_sheets)
        btn_add = QPushButton("添加一行")
        btn_add.clicked.connect(lambda: self._add_write_row({}))
        btn_del = QPushButton("删除选中行")
        btn_del.clicked.connect(self._del_write_rows)
        btn_default = QPushButton("恢复默认")
        btn_default.clicked.connect(self._reset_write_rows)
        for b in (btn_load_sheets, btn_add, btn_del, btn_default):
            row.addWidget(b)
        row.addStretch()
        form.addRow("", row)

        lbl_hint = QLabel(
            "起始列：列字母(如 D)、列号(如 4)或表头名(如 工单编号)；"
            "公式列/文本格式列：可写范围 <b>A:L</b>（一次搞定 12 列），也能混写 "
            "<b>A:L,N,Q:R</b>，或逐个写 A,B,C；"
            "<b>写入列</b>：推荐点「选…」直接从模板表头勾，存的是<b>列名</b>"
            "（源表多一列「序号」也不会错位，重名列自动标 <b>(2)</b>）；"
            "空=全部列、按顺序写；"
            "手写也认 <b>列名</b> / 列字母 B,AK / 重名列第几个 <b>工单状态#2</b> / "
            "排除 <b>-序号</b>；"
            "每次写入前全量替换这些列的旧内容，"
            "数据区里块外的旧数据也会一起清掉；"
            "<b>空值写法</b>：默认写 <b>-</b>（和网页导出对齐，老模板公式靠它判空），"
            "模板公式用 <b>=\"\"</b>/ISBLANK 判空时改成<b>留空</b>；"
            "<b>写入方式</b>：默认<b>全量替换</b>；同一个 Sheet 要放两张表时，"
            "把下面那条改成<b>追加到上一条之后</b> —— 数据直接接在上一条最后一行"
            "下面，表头只写一次，公式列自动延长到最后一行（在「数据段」里加一段、"
            "写入同一个 Sheet 也可以接）")
        lbl_hint.setWordWrap(True)
        form.addRow("", lbl_hint)
        # 表头也标一下范围写法，免得只有底部小字看得到
        self.tbl_write.setHorizontalHeaderItem(
            3, QTableWidgetItem("公式列(如 A:L)"))
        self.tbl_write.setHorizontalHeaderItem(
            5, QTableWidgetItem("文本格式列(A:L)"))
        return box

    def _add_write_row(self, item):
        """加一行写入配置；Sheet 单元格是下拉框（可编辑，加载列表后自动填充）。"""
        r = self.tbl_write.rowCount()
        self.tbl_write.insertRow(r)

        cmb = QComboBox()
        cmb.setEditable(True)
        cmb.addItems(self._template_sheets or [])
        if item.get("sheet"):
            cmb.setCurrentText(str(item["sheet"]))
        self.tbl_write.setCellWidget(r, 0, cmb)

        def _text(v):
            if isinstance(v, (list, tuple)):
                return ",".join(str(x) for x in v)
            return "" if v is None else str(v)

        self.tbl_write.setItem(
            r, 1, QTableWidgetItem(_text(item.get("start_col") or "A")))
        # 写入列：能手打，也能点「选…」按模板表头勾（重名列带 (2) 打标）。
        # 用列名而不是列字母，源表多一列（序号）也不会整体错位。
        ed_cols = QLineEdit(_text(item.get("columns")))
        ed_cols.setPlaceholderText("空=全部列")
        ed_cols.setMaximumHeight(20)
        ed_cols.setToolTip(
            "写入哪些列、按什么顺序写。\n"
            "留空 = 源表全部列照抄；\n"
            "推荐点右边的「选…」从模板表头勾 —— 存的是**列名**，\n"
            "源表列顺序变了、多一列「序号」都不会错位。\n"
            "手写也支持：列名 / 列字母(B,AK) / 重名列第几个(工单状态#2) /\n"
            "排除写法(-序号 = 除了它全写)。")
        btn_cols = QPushButton("选…")
        btn_cols.setFixedWidth(34)
        btn_cols.setMaximumHeight(20)
        btn_cols.setToolTip("从模板这个 Sheet 的表头里勾选要写入的列")
        box_cols = QWidget()
        hb = QHBoxLayout(box_cols)
        hb.setContentsMargins(0, 0, 0, 0)
        hb.setSpacing(2)
        hb.addWidget(ed_cols, 1)
        hb.addWidget(btn_cols)
        btn_cols.clicked.connect(
            lambda _=False, w=box_cols: self._on_pick_write_cols(w))
        self.tbl_write.setCellWidget(r, 2, box_cols)
        self.tbl_write.setItem(
            r, 3, QTableWidgetItem(_text(item.get("formula_cols"))))
        self.tbl_write.setItem(
            r, 4, QTableWidgetItem(_text(item.get("formula_template_row"))))
        self.tbl_write.setItem(
            r, 5, QTableWidgetItem(_text(item.get("text_cols"))))

        # 空值写法：dash=写 "-"（和网页导出一致，老模板公式靠它判空）；
        # blank=留空（模板公式用 ""/ISBLANK 判空时选这个）
        cmb_blank = QComboBox()
        cmb_blank.addItem("-（和导出一致）", "dash")
        cmb_blank.addItem("留空", "blank")
        mode = str(item.get("blank_mode") or "dash").strip().lower()
        idx = 1 if mode in ("blank", "empty", "none", "留空", "空") else 0
        cmb_blank.setCurrentIndex(idx)
        cmb_blank.setToolTip(
            "源表里空着的格子，写进模板时怎么写：\n"
            "· -（默认）：写一个短横线，和网页导出一致 —— 老模板公式靠 "
            "AJ2=\"-\" 判「无首约/没有值」，选留空会让这些判断失效；\n"
            "· 留空：写真空单元格 —— 模板公式用 =\"\" 或 ISBLANK() 判空时选。\n"
            "每张写入 Sheet 可以单独设。")
        self.tbl_write.setCellWidget(r, 6, cmb_blank)

        # 写入方式：全量替换 / 追加到上一条之后（同一个 sheet 放两张表，
        # 后一张的数据直接接在前一张最后一行下面，表头只写一次）
        cmb_append = QComboBox()
        cmb_append.addItem("全量替换", "replace")
        cmb_append.addItem("追加到上一条之后", "append")
        cmb_append.setCurrentIndex(
            1 if stages_mod._truthy(item.get("append"), False) else 0)
        cmb_append.setToolTip(
            "同一个 Sheet 要放两张表时用：\n"
            "· 全量替换（默认）：写之前把这块旧内容清空，整块重写；\n"
            "· 追加到上一条之后：这一条的数据直接接在「上一条同 Sheet 的写入配置」\n"
            "  写完的最后一行后面，表头不重复写（两条表头只算第一张表的）。\n"
            "追加要求：同一个 Sheet、同一起始列、同样的表头行，列名能对上；\n"
            "公式列会自动延长到接完的最后一行。\n"
            "任务文件字段：template.sheets[].append")
        self.tbl_write.setCellWidget(r, 7, cmb_append)

    def _del_write_rows(self):
        rows = {i.row() for i in self.tbl_write.selectedItems()}
        if not rows and self.tbl_write.currentRow() >= 0:
            # 「写入列」那格是输入框，点它不会选中整行 —— 按当前行删，别让人
            # 点了删除却没反应
            rows = {self.tbl_write.currentRow()}
        for r in sorted(rows, reverse=True):
            self.tbl_write.removeRow(r)

    def _reset_write_rows(self):
        self.tbl_write.setRowCount(0)
        for item in DEFAULT_CONFIG["template"]["sheets"]:
            self._add_write_row(item)

    def _write_cell_text(self, r, c):
        w = self.tbl_write.cellWidget(r, c)
        if isinstance(w, QLineEdit):
            return w.text().strip()
        if w is not None:
            # 写入列那格是「输入框 + 选…」的小容器
            ed = w.findChild(QLineEdit)
            if ed is not None:
                return ed.text().strip()
            if hasattr(w, "currentData"):
                # 下拉框存的是机器值（dash/blank），显示的是中文文案；
                # 手打的 Sheet 名没有 data，会回落到 currentText
                d = w.currentData()
                if d not in (None, ""):
                    return str(d).strip()
            if hasattr(w, "currentText"):
                return w.currentText().strip()
        it = self.tbl_write.item(r, c)
        return it.text().strip() if it else ""

    def _on_pick_write_cols(self, box):
        """「选…」：按模板表头勾写入列（顺序=模板顺序，重名列带 ``#2`` 打标）。"""
        row = None
        for r in range(self.tbl_write.rowCount()):
            if self.tbl_write.cellWidget(r, 2) is box:
                row = r
                break
        if row is None:
            return
        path = self.ed_template.text().strip()
        if not path or not os.path.exists(path):
            QMessageBox.warning(self, "提示", "请先选择模板文件")
            return
        sheet = self._write_cell_text(row, 0)
        if not sheet:
            QMessageBox.warning(
                self, "提示",
                "这一行的 Sheet 还没选：\n先选好 Sheet（或点「从模板加载 "
                "Sheet 列表」），再回来选写入列")
            return
        start = self._write_cell_text(row, 1) or "A"
        cur = [c.strip() for c in self._write_cell_text(row, 2)
               .replace("，", ",").split(",") if c.strip()]
        try:
            cells = self._header_cells_cached(path, sheet)
        except Exception as e:
            QMessageBox.warning(self, "提示", f"读模板表头失败：{e}")
            return
        if not cells:
            QMessageBox.warning(
                self, "提示",
                f"模板 Sheet[{sheet}] 的表头是空的，取不到列名。\n"
                "可以继续手打（列名或列字母都行）")
            return
        # 老配置的「写入列」是列字母（B,C,M…），而列字母指的是**源表**位置，
        # 跟模板这一行的第几列不是一回事 —— 想自动翻成列名会翻错（模板只有
        # 8 列，M 根本不在里面）。所以不猜，只提醒「确定后会替换掉」。
        legacy = [t for t in cur if re.fullmatch(r"[A-Za-z]{1,3}", t)]
        cur = [t for t in cur if t not in legacy]
        dlg = TemplateColPicker(self, cells, start=start, checked=cur,
                                sheet=sheet, source=os.path.basename(path),
                                legacy=legacy)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        picked = dlg.picked()
        ed = box.findChild(QLineEdit)
        if ed is not None:
            ed.setText(",".join(picked))
            if not picked:
                ed.setPlaceholderText("空=全部列")

    def _header_cells_cached(self, path, sheet):
        """读模板表头 [(列字母, 列名)]，按 (路径, 修改时间, sheet) 缓存。

        4 MB 的模板读一次要一两秒，连点几次「选…」不该每次重读；
        模板文件被改过（mtime 变了）就自动重读。
        """
        try:
            mtime = os.path.getmtime(path)
        except OSError:
            mtime = 0
        key = (os.path.abspath(path), mtime, str(sheet))
        cache = getattr(self, "_hdr_cells_cache", None)
        if cache is None:
            cache = {}
            self._hdr_cells_cache = cache
        if key in cache:
            return cache[key]
        cells = self._read_header_cells(path, sheet)
        # 只留最新的几份，别一直攒着
        if len(cache) > 12:
            cache.clear()
        cache[key] = cells
        return cells

    def _collect_write_items(self):
        items = []
        for r in range(self.tbl_write.rowCount()):
            tpl_row = self._write_cell_text(r, 4)
            items.append({
                "sheet": self._write_cell_text(r, 0),
                "start_col": self._write_cell_text(r, 1) or "A",
                "columns": [c.strip() for c in
                            self._write_cell_text(r, 2).replace("，", ",")
                            .split(",") if c.strip()],
                "formula_cols": [c.strip() for c in
                                 self._write_cell_text(r, 3).replace("，", ",")
                                 .split(",") if c.strip()],
                "formula_template_row": int(tpl_row) if tpl_row.isdigit()
                else None,
                "text_cols": [c.strip() for c in
                              self._write_cell_text(r, 5).replace("，", ",")
                              .split(",") if c.strip()],
                "blank_mode": self._write_cell_text(r, 6) or "dash",
                "append": self._write_cell_text(r, 7) == "append",
                "full_replace": True,
                "overwrite_template": False,
            })
        return items

    def _on_load_template_sheets(self):
        path = self.ed_template.text().strip()
        if not path:
            QMessageBox.warning(self, "提示", "请先选择模板文件")
            return

        def job(log, progress):
            return list_template_sheets(path)

        def done(names):
            self._template_sheets = names
            # 刷新写入表里已有的 Sheet 下拉框
            for r in range(self.tbl_write.rowCount()):
                cmb = self.tbl_write.cellWidget(r, 0)
                if isinstance(cmb, QComboBox):
                    cur = cmb.currentText()
                    cmb.clear()
                    cmb.addItems(names)
                    if cur:
                        cmb.setCurrentText(cur)
            # 刷新图片表里已有的 Sheet 下拉框
            for r in range(self.tbl_images.rowCount()):
                cmb = self.tbl_images.cellWidget(r, 2)
                if isinstance(cmb, QComboBox):
                    cur = cmb.currentText()
                    cmb.clear()
                    cmb.addItems(names)
                    if cur:
                        cmb.setCurrentText(cur)
            self._log(f"模板 Sheet 列表: {names}")
            QMessageBox.information(
                self, "Sheet 列表",
                "已加载模板 Sheet：\n" + "\n".join(names))

        self._run_worker(job, "加载Sheet列表", done=done)

    def _build_images_group(self):
        box = QGroupBox("④ 生成图片（勾选需要生成的，可一张/两张/多张；"
                        "Sheet 下拉选择，区域填单元格范围如 A1:AJ17）")
        layout = QVBoxLayout(box)

        self.tbl_images = QTableWidget(0, 4)
        self.tbl_images.setHorizontalHeaderLabels(["生成", "图片名称", "Sheet", "区域"])
        self.tbl_images.horizontalHeader().setMinimumSectionSize(46)
        self.tbl_images.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Stretch)
        for img in self.cfg["images"]:
            self._add_image_row(img.get("checked", False), img["name"],
                                img["sheet"], img["range"])
        layout.addWidget(self.tbl_images)

        row = QHBoxLayout()
        btn_all = QPushButton("全选")
        btn_all.clicked.connect(lambda: self._set_all_checks(True))
        btn_none = QPushButton("全不选")
        btn_none.clicked.connect(lambda: self._set_all_checks(False))
        btn_add = QPushButton("添加一行")
        btn_add.clicked.connect(
            lambda: self._add_image_row(True, "新图片.png", "通报", "A1:AJ17"))
        btn_del = QPushButton("删除选中行")
        btn_del.clicked.connect(self._del_image_rows)
        for b in (btn_all, btn_none, btn_add, btn_del):
            row.addWidget(b)
        row.addStretch()
        layout.addLayout(row)

        tip = QLabel(
            "区域写法：<b>A1:AJ17</b> 固定这一片；<b>A:J</b> 或留空 = 自动到最后"
            "一行/列（行数不固定就用这个）。<br>"
            "行高会按文字自动撑开，说明文字多的格子不会被截断、也不会压到下一行。")
        tip.setWordWrap(True)
        tip.setStyleSheet("color:#666;")
        layout.addWidget(tip)
        return box

    def _add_image_row(self, checked, name, sheet, area):
        r = self.tbl_images.rowCount()
        self.tbl_images.insertRow(r)
        item = QTableWidgetItem()
        item.setFlags(Qt.ItemFlag.ItemIsUserCheckable
                      | Qt.ItemFlag.ItemIsEnabled)
        item.setCheckState(Qt.CheckState.Checked if checked
                           else Qt.CheckState.Unchecked)
        self.tbl_images.setItem(r, 0, item)
        self.tbl_images.setItem(r, 1, QTableWidgetItem(name))
        # Sheet 列：下拉框（模板加载后自动填充），也可手输
        cmb = QComboBox()
        cmb.setEditable(True)
        cmb.addItems(self._template_sheets or [])
        if sheet:
            cmb.setCurrentText(str(sheet))
        self.tbl_images.setCellWidget(r, 2, cmb)
        self.tbl_images.setItem(r, 3, QTableWidgetItem(area))

    def _set_all_checks(self, state):
        for r in range(self.tbl_images.rowCount()):
            self.tbl_images.item(r, 0).setCheckState(
                Qt.CheckState.Checked if state else Qt.CheckState.Unchecked)

    def _del_image_rows(self):
        for r in sorted({i.row() for i in self.tbl_images.selectedItems()},
                        reverse=True):
            self.tbl_images.removeRow(r)

    # ------------------------------------------------------------ 微信群发送

    def _build_wechat_group(self):
        """群发到微信群：token 从明道云字段现读，发送清单按顺序逐条发。"""
        w = self.cfg.get("wechat") or {}
        box = QGroupBox("微信群（内部微信接口）")
        lay = QVBoxLayout(box)

        self.ck_wx_enabled = QCheckBox("启用微信群发送")
        self.ck_wx_enabled.setToolTip(
            "不勾＝完全不发微信群：整块设置灰掉、按钮禁用，跑完也不会自动发。\n"
            "任务文件字段：wechat.enabled")
        self.ck_wx_enabled.setChecked(bool(w.get("enabled", False)))
        self.ck_wx_enabled.toggled.connect(self._apply_wx_ui)
        lay.addWidget(self.ck_wx_enabled)

        self.w_wx_body = QWidget()
        bl = QVBoxLayout(self.w_wx_body)
        bl.setContentsMargins(0, 0, 0, 0)

        # ---- token 来源
        form = QFormLayout()
        form.setContentsMargins(0, 0, 0, 0)
        self.cmb_wx_token_mode = QComboBox()
        self.cmb_wx_token_mode.addItem("从明道云字段读取（每半小时更新）", "mingdao")
        self.cmb_wx_token_mode.addItem("直接在下面填写", "manual")
        i = self.cmb_wx_token_mode.findData(
            str(w.get("token_mode") or "mingdao").lower())
        self.cmb_wx_token_mode.setCurrentIndex(max(0, i))
        self.cmb_wx_token_mode.currentIndexChanged.connect(self._apply_wx_ui)
        form.addRow("token 来源:", self.cmb_wx_token_mode)
        bl.addLayout(form)

        # ---- 明道云：工作表 + 字段
        self.w_wx_md = QWidget()
        mf = QFormLayout(self.w_wx_md)
        mf.setContentsMargins(0, 0, 0, 0)
        row = QHBoxLayout()
        self.cmb_wx_ws = QComboBox()
        self.cmb_wx_ws.setEditable(True)
        self.cmb_wx_ws.setMinimumWidth(190)
        self.cmb_wx_ws.lineEdit().setPlaceholderText(
            "（未选择：点右侧「加载工作表」）")
        wid = str(w.get("token_ws") or "").strip()
        if wid:
            wname = str(w.get("token_ws_name") or "").strip()
            self.cmb_wx_ws.addItem(
                f"{wname}（{wid}）" if wname and wname != wid else wid,
                userData=wid)
        btn_ws = QPushButton("加载工作表")
        btn_ws.clicked.connect(self._on_load_wx_sheets)
        row.addWidget(self.cmb_wx_ws)
        row.addWidget(btn_ws)
        mf.addRow("token 工作表:", row)

        row = QHBoxLayout()
        self.cmb_wx_field = QComboBox()
        self.cmb_wx_field.setEditable(True)
        self.cmb_wx_field.setMinimumWidth(190)
        self.cmb_wx_field.lineEdit().setPlaceholderText(
            "（未选择：点右侧「加载字段」）")
        cid0 = str(w.get("token_control_id") or "").strip()
        if cid0:
            fname = str(w.get("token_field_name") or "").strip()
            self.cmb_wx_field.addItem(
                f"{fname}（{cid0}）" if fname and fname != cid0 else cid0,
                userData=cid0)
        btn_f = QPushButton("加载字段")
        btn_f.clicked.connect(self._on_load_wx_fields)
        row.addWidget(self.cmb_wx_field)
        row.addWidget(btn_f)
        mf.addRow("token 字段:", row)

        self.ed_wx_cid = QLineEdit(cid0)
        self.ed_wx_cid.setPlaceholderText("controlId（可手填，或上面下拉选）")
        self.cmb_wx_field.currentIndexChanged.connect(
            lambda i: self.ed_wx_cid.setText(
                self.cmb_wx_field.itemData(i)
                or self.cmb_wx_field.currentText().split("（")[-1].rstrip("）")))
        mf.addRow("字段 ID:", self.ed_wx_cid)

        row = QHBoxLayout()
        self.ck_wx_latest = QCheckBox("表里有多条时取最新一条")
        self.ck_wx_latest.setToolTip(
            "token 每半小时换一次，现场常见做法是往表里追加一行；"
            "勾上就按创建时间取最新那条")
        self.ck_wx_latest.setChecked(bool(w.get("token_latest", True)))
        self.btn_wx_test = QPushButton("测试读取")
        self.btn_wx_test.clicked.connect(self._on_test_wx_token)
        row.addWidget(self.ck_wx_latest)
        row.addStretch()
        row.addWidget(self.btn_wx_test)
        mf.addRow("取哪一条:", row)
        bl.addWidget(self.w_wx_md)

        # ---- 手填 token
        self.w_wx_manual = QWidget()
        tf = QFormLayout(self.w_wx_manual)
        tf.setContentsMargins(0, 0, 0, 0)
        self.ed_wx_token = QLineEdit(str(w.get("token_text") or ""))
        self.ed_wx_token.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_wx_token.setPlaceholderText(
            "粘贴 token（会明文存在任务文件里，能自动读就别用这个）")
        tf.addRow("token:", self.ed_wx_token)
        bl.addWidget(self.w_wx_manual)

        # ---- 发到哪个群
        form2 = QFormLayout()
        form2.setContentsMargins(0, 0, 0, 0)
        self.ed_wx_groups = QLineEdit(str(w.get("groups") or ""))
        self.ed_wx_groups.setPlaceholderText(
            "群名，多个用逗号分隔，如：装机清零通报群,装维群")
        self.ed_wx_groups.setToolTip(
            "填客户端里的群名（接口的 wxId 参数）。多个群用逗号、顿号或换行分开，"
            "会逐个发一遍")
        form2.addRow("发到群:", self.ed_wx_groups)
        # 三个测试按钮：不勾「启用」也能用 —— 测的是「接口通不通、群号对不对」
        row_t = QHBoxLayout()
        self.btn_wx_test_text = QPushButton("测试发文字")
        self.btn_wx_test_text.setToolTip(
            "往「发到群」的第一个群发一条测试文字。\n"
            "收到 = 文字接口和群号都对；超时 = 接口网关慢（会自动重试）")
        self.btn_wx_test_text.clicked.connect(
            lambda: self._wx_test_send("text"))
        self.btn_wx_test_img = QPushButton("测试发图片")
        self.btn_wx_test_img.setToolTip(
            "现场生成一张带时间的小图，先上传再发到第一个群 ——\n"
            "比文字多走「上传」一步，图片发不出来多半卡在这")
        self.btn_wx_test_img.clicked.connect(
            lambda: self._wx_test_send("image"))
        self.btn_wx_test_file = QPushButton("测试发文件")
        self.btn_wx_test_file.setToolTip(
            "现场生成一个小的 xlsx，走「上传 → 发文件」全链路 ——\n"
            "文件发送服务端要先下载再转群，给的超时也最长")
        self.btn_wx_test_file.clicked.connect(
            lambda: self._wx_test_send("file"))
        for b in (self.btn_wx_test_text, self.btn_wx_test_img,
                  self.btn_wx_test_file):
            row_t.addWidget(b)
        row_t.addStretch()
        form2.addRow("测试:", row_t)
        bl.addLayout(form2)

        # ---- 失败提醒：跟上面那套清单完全独立，发给盯程序的人
        fa = w.get("fail_alert") or {}
        self.w_wx_fail = QWidget()
        fl = QVBoxLayout(self.w_wx_fail)
        fl.setContentsMargins(0, 0, 0, 0)
        fl.setSpacing(4)
        self.ck_wx_fail = QCheckBox("任务失败时，把错误日志发到提醒群")
        self.ck_wx_fail.setToolTip(
            "和上面的发送清单没关系：清单发的是给业务看的成品报表，\n"
            "这个是任务跑挂了才发的一条文字（错在哪 + 最近几行日志），\n"
            "发到下面填的群 —— 通常是一个只有自己/值班人员的群。\n"
            "生成失败、上传明道云失败、发群失败 都算失败。")
        self.ck_wx_fail.setChecked(bool(fa.get("enabled", False)))
        self.ck_wx_fail.toggled.connect(self._apply_wx_fail_ui)
        fl.addWidget(self.ck_wx_fail)

        self.w_wx_fail_body = QWidget()
        fbody = QFormLayout(self.w_wx_fail_body)
        fbody.setContentsMargins(18, 0, 0, 0)
        self.ed_wx_fail_groups = QLineEdit(str(fa.get("groups") or ""))
        self.ed_wx_fail_groups.setPlaceholderText(
            "提醒群名，多个用逗号分隔，如：自动化报警群")
        self.ed_wx_fail_groups.setToolTip(
            "填客户端里的群名。可以填成和上面一样的群，也可以单独建一个报警群。\n"
            "留空 = 不发（勾了也没用）。")
        fbody.addRow("提醒群:", self.ed_wx_fail_groups)

        row_fa = QHBoxLayout()
        self.sp_wx_fail_tail = QSpinBox()
        self.sp_wx_fail_tail.setRange(0, 300)
        self.sp_wx_fail_tail.setValue(int(fa.get("tail_lines") or 40))
        self.sp_wx_fail_tail.setSuffix(" 行")
        self.sp_wx_fail_tail.setToolTip(
            "附上最近多少行运行日志。填 0 = 只发「原因」那一行。\n"
            "一条群消息有长度上限，太长会自动从更早的日志开始丢，"
            "保证最新的几行一定在。")
        self.ck_wx_fail_timeout = QCheckBox("超时强制结束也算失败")
        self.ck_wx_fail_timeout.setChecked(bool(fa.get("on_timeout", True)))
        row_fa.addWidget(QLabel("附日志"))
        row_fa.addWidget(self.sp_wx_fail_tail)
        row_fa.addWidget(self.ck_wx_fail_timeout)
        row_fa.addStretch()
        fbody.addRow("", row_fa)
        fl.addWidget(self.w_wx_fail_body)
        # 注意：失败提醒**不能**放进 w_wx_body —— 它跟「启用微信群发送」
        # 是两回事（发送清单关了，失败提醒照常发；send_fail_alert 只看
        # fail_alert.enabled）。放进去的话，发送一关整个子容器被禁用，
        # 提醒群就变成灰的填不了（现场 2026-11-03 反馈的 bug）。
        # 挂载点在下面 _build_wechat_group 的末尾（lay.addWidget），
        # 由 _apply_wx_fail_ui 单独管它的灰/亮。
        self._apply_wx_fail_ui()

        # ---- 接口地址 / 机器人
        form3 = QFormLayout()
        form3.setContentsMargins(0, 0, 0, 0)
        self.ed_wx_base = QLineEdit(
            str(w.get("base_url") or DEFAULT_WECHAT["base_url"]))
        self.ed_wx_robot = QLineEdit(
            str(w.get("robot_id") or DEFAULT_WECHAT["robot_id"]))
        self.ed_wx_robot.setToolTip("发消息用的机器人 wxid，换机器人时才要改")
        form3.addRow("接口地址:", self.ed_wx_base)
        form3.addRow("机器人 ID:", self.ed_wx_robot)
        # 单次超时 / 自动重试：2026-11-04 早高峰接口 20 秒没回话直接判失败，
        # 这种「第三方网关临时慢」不该一次就死 —— 超时可调、超时自动重试
        row_net = QHBoxLayout()
        lab_to = QLabel("单次超时")
        self.sp_wx_timeout = QSpinBox()
        self.sp_wx_timeout.setRange(5, 300)
        self.sp_wx_timeout.setSuffix(" 秒")
        try:
            self.sp_wx_timeout.setValue(int(w.get("timeout") or 20))
        except (TypeError, ValueError):
            self.sp_wx_timeout.setValue(20)
        self.sp_wx_timeout.setToolTip(
            "单次请求等多久算超时。接口网关慢（早高峰、对方抖动）就调大")
        self.sp_wx_retry = QSpinBox()
        self.sp_wx_retry.setRange(0, 5)
        self.sp_wx_retry.setPrefix("重试 ")
        self.sp_wx_retry.setSuffix(" 次")
        try:
            self.sp_wx_retry.setValue(int(w.get("send_retries")
                                          if w.get("send_retries") is not None
                                          else 2))
        except (TypeError, ValueError):
            self.sp_wx_retry.setValue(2)
        self.sp_wx_retry.setToolTip(
            "超时/连不上时自动重试几次，0=不重试。\n"
            "只对「没得到响应」重试；接口明确拒绝（群不存在等）不会重试")
        row_net.addWidget(lab_to)
        row_net.addWidget(self.sp_wx_timeout)
        row_net.addWidget(self.sp_wx_retry)
        row_net.addStretch()
        form3.addRow("", row_net)
        bl.addLayout(form3)

        # ---- 发送用表格：发原表，还是只发挑出来的几张 sheet（值化）
        sb = self.cfg.get("send_book") or {}
        form_sb = QFormLayout()
        form_sb.setContentsMargins(0, 0, 0, 0)
        row_sb = QHBoxLayout()
        self.cmb_sb_mode = QComboBox()
        self.cmb_sb_mode.addItem("发成品表（原样）", "original")
        self.cmb_sb_mode.addItem("发精选表（只留勾选的 sheet）", "picked")
        self.cmb_sb_mode.setToolTip(
            "成品表常有五六张 sheet，发到群里别人只关心其中一两张，整本又大又乱。\n"
            "选「发精选表」后会另存一张 <原名>_发送版.xlsx：只留你勾的 sheet，\n"
            "并把公式换成算好的结果（值化）—— 不这样做，别人打开只有公式没有数。\n"
            "原成品表一个字都不动，发送版发完自动删。\n"
            "微信和企业微信用的是同一份设置。")
        i_mode = self.cmb_sb_mode.findData(
            str(sb.get("mode") or "original").lower())
        self.cmb_sb_mode.setCurrentIndex(max(0, i_mode))
        self.cmb_sb_mode.currentIndexChanged.connect(self._apply_sb_ui)
        row_sb.addWidget(self.cmb_sb_mode, 1)
        self.btn_sb_pick = QPushButton("选择表单…")
        self.btn_sb_pick.setToolTip(
            "勾选发送版里要保留哪几张 sheet（列表来自成品表；\n"
            "成品表还没生成时用模板里配的 sheet 名）")
        self.btn_sb_pick.clicked.connect(self._on_pick_send_sheets)
        row_sb.addWidget(self.btn_sb_pick)
        form_sb.addRow("发送的表格:", row_sb)

        # 静态表开关：LET/FILTER 那几张表生成时会多出一张「X_静态」，
        # 内容和 X 重复、但只有静态表读得出每一行 → 发群默认只发静态表
        row_st = QHBoxLayout()
        self.ck_sb_static = QCheckBox("有静态表时只发静态表")
        self.ck_sb_static.setToolTip(
            "模板里 LET/FILTER 算出来的表（一格公式溢出一大片），生成时会"
            "顺手存一张「表名_静态」的纯值副本：内容一样，但别人打开／上传都\n"
            "读得出每一行。勾上这个开关，发出去的表格里就只留静态表，"
            "去掉带公式的那张（避免两张重复的表挤在一起）。\n"
            "成品表本身不受影响：里面的原表还在，只是发出去的那份换成了静态表。\n"
            "任务文件字段：send_book.static_only")
        self.ck_sb_static.setChecked(
            bool((self.cfg.get("send_book") or {}).get("static_only", True)))
        self.ck_sb_static.stateChanged.connect(lambda *_: self._apply_sb_ui())
        row_st.addWidget(self.ck_sb_static)
        lbl_st = QLabel("（表名 <code>_静态</code> 的那张）")
        lbl_st.setStyleSheet("color:#888")
        row_st.addWidget(lbl_st)
        row_st.addStretch(1)
        form_sb.addRow("", row_st)

        self.lbl_sb_pick = QLabel("")
        self.lbl_sb_pick.setStyleSheet("color:#888")
        self.lbl_sb_pick.setWordWrap(True)
        form_sb.addRow("", self.lbl_sb_pick)
        bl.addLayout(form_sb)

        # ---- 发送清单
        lbl = QLabel("发送清单（从上往下依次发，用 ↑ ↓ 调顺序）：")
        bl.addWidget(lbl)
        self.tbl_wx = QTableWidget(0, 3)
        self.tbl_wx.setHorizontalHeaderLabels(["启用", "类型", "内容"])
        self.tbl_wx.verticalHeader().setVisible(False)
        self.tbl_wx.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows)
        self.tbl_wx.setMinimumHeight(110)
        self.tbl_wx.setMaximumHeight(170)
        hh = self.tbl_wx.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.tbl_wx.itemDoubleClicked.connect(lambda *_: self._on_wx_edit())
        for it in (w.get("items") or []):
            if isinstance(it, dict):
                self._add_wx_row(it.get("enabled", True), it.get("type"),
                                 it.get("content"))
        bl.addWidget(self.tbl_wx)

        row = QHBoxLayout()
        for text, fn in (
                ("＋文字", lambda: self._add_wx_row(True, "text", "")),
                ("＋图片", lambda: self._add_wx_row(True, "image", "")),
                ("＋文件", lambda: self._add_wx_row(True, "file", "")),
                ("编辑", self._on_wx_edit),
                ("↑", lambda: self._move_wx(-1)),
                ("↓", lambda: self._move_wx(1)),
                ("删除", self._del_wx_rows)):
            b = QPushButton(text)
            b.clicked.connect(fn)
            row.addWidget(b)
        row.addStretch()
        bl.addLayout(row)

        self.btn_wx_send = QPushButton("发送到微信群")
        self.btn_wx_send.clicked.connect(self._on_push_wechat)
        bl.addWidget(self.btn_wx_send)

        lay.addWidget(self.w_wx_body)
        lay.addWidget(self.w_wx_fail)   # 失败提醒在 lay 上，发送开关管不到它
        self._apply_wx_ui()
        self._apply_wx_fail_ui()
        self._apply_sb_ui()
        return box

    # ---- 清单表格

    def _add_wx_row(self, enabled, type_, content, at=None):
        r = self.tbl_wx.rowCount() if at is None else int(at)
        self.tbl_wx.insertRow(r)
        it = QTableWidgetItem()
        it.setFlags(Qt.ItemFlag.ItemIsUserCheckable
                    | Qt.ItemFlag.ItemIsEnabled)
        it.setCheckState(Qt.CheckState.Checked if enabled
                         else Qt.CheckState.Unchecked)
        self.tbl_wx.setItem(r, 0, it)

        cmb = QComboBox()
        for t in ("text", "image", "file"):
            cmb.addItem(wxwork_push.TYPE_CN[t], t)
        j = cmb.findData(str(type_ or "text").lower())
        cmb.setCurrentIndex(max(0, j))
        cmb.currentIndexChanged.connect(self._on_wx_type_changed)
        self.tbl_wx.setCellWidget(r, 1, cmb)

        cell = QTableWidgetItem()
        cell.setData(Qt.ItemDataRole.UserRole, str(content or ""))
        self.tbl_wx.setItem(r, 2, cell)
        self._refresh_wx_row(r)
        return r

    def _on_wx_type_changed(self, *_):
        """类型改了：内容列提示要跟着变（留空＝全部截图 / 成品表）。"""
        w = self.sender()
        for r in range(self.tbl_wx.rowCount()):
            if self.tbl_wx.cellWidget(r, 1) is w:
                self._refresh_wx_row(r)
                break

    def _wx_row_type(self, r):
        cmb = self.tbl_wx.cellWidget(r, 1)
        if isinstance(cmb, QComboBox):
            return str(cmb.currentData() or cmb.currentText() or "text").lower()
        return "text"

    def _wx_row_content(self, r):
        cell = self.tbl_wx.item(r, 2)
        return str(cell.data(Qt.ItemDataRole.UserRole) or "") if cell else ""

    def _set_wx_row_content(self, r, text):
        cell = self.tbl_wx.item(r, 2)
        if cell is None:
            cell = QTableWidgetItem()
            self.tbl_wx.setItem(r, 2, cell)
        cell.setData(Qt.ItemDataRole.UserRole, str(text or ""))
        self._refresh_wx_row(r)

    def _set_wx_row(self, r, enabled, type_, content):
        it = self.tbl_wx.item(r, 0)
        if it is not None:
            it.setCheckState(Qt.CheckState.Checked if enabled
                             else Qt.CheckState.Unchecked)
        cmb = self.tbl_wx.cellWidget(r, 1)
        if isinstance(cmb, QComboBox):
            j = cmb.findData(str(type_ or "text").lower())
            cmb.blockSignals(True)
            cmb.setCurrentIndex(max(0, j))
            cmb.blockSignals(False)
        self._set_wx_row_content(r, content)

    def _refresh_wx_row(self, r):
        cell = self.tbl_wx.item(r, 2)
        if cell is None:
            return
        raw = str(cell.data(Qt.ItemDataRole.UserRole) or "")
        t = self._wx_row_type(r)
        if t == "text":
            shown = raw.replace("\n", " ⏎ ")
            if not shown:
                shown = "（点「编辑」写文字）"
        elif t == "image":
            shown = raw or "（留空＝本次全部截图）"
        else:
            shown = raw or "（留空＝成品表）"
        cell.setText(shown)
        cell.setToolTip(raw or "")

    def _on_wx_edit(self):
        r = self.tbl_wx.currentRow()
        if r < 0:
            QMessageBox.information(self, "提示", "先选中要编辑的那一行")
            return
        t = self._wx_row_type(r)
        raw = self._wx_row_content(r)

        dlg = QDialog(self)
        dlg.setWindowTitle(f"编辑发送内容 - {wxwork_push.TYPE_CN.get(t, t)}")
        dlg.setWindowIcon(app_icon())
        dlg.resize(540, 260 if t == "text" else 130)
        lay = QVBoxLayout(dlg)

        if t == "text":
            lay.addWidget(QLabel(
                "可写多行。时间占位符：{date} {time} {datetime} {week}\n"
                "自定义格式：{now:%Y年%m月%d日 %H:%M}（冒号后按 strftime 写）\n"
                "运行信息：{task} {rows} {images} {file}"))
            ed = QTextEdit(raw)
            lay.addWidget(ed, 1)
        else:
            hint = ("留空＝本次全部截图；也可以填「通报.png」只发那张，或选一个图片文件"
                    if t == "image"
                    else "留空＝发成品表；填个名字＝发成品表但改叫这个名字"
                         "（可写 {now:%m月%d日}）；也可以选任意一个本地文件")
            lay.addWidget(QLabel(hint))
            row = QHBoxLayout()
            ed = QLineEdit(raw)
            ed.setPlaceholderText("（留空）")
            btn = QPushButton("浏览…")
            btn.clicked.connect(lambda: self._browse_wx_into(ed, t))
            row.addWidget(ed, 1)
            row.addWidget(btn)
            lay.addLayout(row)

        row = QHBoxLayout()
        btn_ok = QPushButton("确定")
        btn_ok.setDefault(True)
        btn_ok.clicked.connect(dlg.accept)
        btn_no = QPushButton("取消")
        btn_no.clicked.connect(dlg.reject)
        row.addStretch()
        row.addWidget(btn_ok)
        row.addWidget(btn_no)
        lay.addLayout(row)

        if not dlg.exec():
            return
        if t == "text":
            self._set_wx_row_content(r, ed.toPlainText().strip("\n"))
        else:
            self._set_wx_row_content(r, ed.text().strip())

    def _browse_wx_into(self, ed, t):
        if t == "image":
            f, _ = QFileDialog.getOpenFileName(
                self, "选择图片", "", "图片 (*.png *.jpg *.jpeg *.bmp)")
        else:
            f, _ = QFileDialog.getOpenFileName(self, "选择文件", "",
                                               "所有文件 (*.*)")
        if f:
            ed.setText(f)

    def _move_wx(self, delta):
        r = self.tbl_wx.currentRow()
        to = r + int(delta)
        if r < 0 or to < 0 or to >= self.tbl_wx.rowCount():
            return
        a = (self.tbl_wx.item(r, 0).checkState() == Qt.CheckState.Checked,
             self._wx_row_type(r), self._wx_row_content(r))
        b = (self.tbl_wx.item(to, 0).checkState() == Qt.CheckState.Checked,
             self._wx_row_type(to), self._wx_row_content(to))
        self._set_wx_row(r, *b)
        self._set_wx_row(to, *a)
        self.tbl_wx.setCurrentCell(to, 2)

    def _del_wx_rows(self):
        rows = sorted({i.row() for i in self.tbl_wx.selectedIndexes()},
                      reverse=True)
        if not rows and self.tbl_wx.currentRow() >= 0:
            rows = [self.tbl_wx.currentRow()]
        for r in rows:
            self.tbl_wx.removeRow(r)

    def _collect_wx_items(self):
        out = []
        for r in range(self.tbl_wx.rowCount()):
            it = self.tbl_wx.item(r, 0)
            out.append({
                "enabled": (it.checkState() == Qt.CheckState.Checked
                            if it is not None else True),
                "type": self._wx_row_type(r),
                "content": self._wx_row_content(r),
            })
        return out

    # ---- 工作表 / 字段 / token

    @staticmethod
    def _combo_ws_id(cmb):
        """从「表名（ID）」下拉里取工作表 ID（手填的文本优先）。"""
        txt = cmb.currentText().strip()
        idx = cmb.currentIndex()
        if txt and (idx < 0 or cmb.itemText(idx) != txt):
            if txt.endswith("）") and "（" in txt:
                inner = txt[txt.rfind("（") + 1:-1].strip()
                if inner:
                    return inner
            return txt
        data = cmb.currentData()
        if data:
            return str(data).strip()
        if txt.endswith("）") and "（" in txt:
            inner = txt[txt.rfind("（") + 1:-1].strip()
            if inner:
                return inner
        return txt

    @staticmethod
    def _combo_ws_name(cmb):
        txt = cmb.currentText().strip()
        if txt.endswith("）") and "（" in txt:
            name = txt[:txt.rfind("（")].strip()
            inner = txt[txt.rfind("（") + 1:-1].strip()
            if name and name != inner:
                return name
        return ""

    def _send_book_cfg(self):
        """界面上「发送的表格」这一块的当前值（微信、企微共用）。"""
        old = dict(self.cfg.get("send_book") or {})
        return {
            "mode": str(self.cmb_sb_mode.currentData() or "original"),
            # sheets 由「选择表单…」直接写进 cfg，这里原样带过去
            "sheets": [str(s) for s in (old.get("sheets") or [])
                       if str(s).strip()],
            "suffix": str(old.get("suffix") or DEFAULT_SEND_BOOK["suffix"]),
            "static_only": self.ck_sb_static.isChecked(),
        }

    def _wx_cfg(self):
        """界面上「微信群」这一块的当前值（保存、测试、发送都用它）。"""
        old = dict(self.cfg.get("wechat") or {})
        fa = dict(old.get("fail_alert") or {})
        fa.update({
            "enabled": self.ck_wx_fail.isChecked(),
            "groups": self.ed_wx_fail_groups.text().strip(),
            "tail_lines": int(self.sp_wx_fail_tail.value()),
            "on_timeout": self.ck_wx_fail_timeout.isChecked(),
        })
        old.update({
            "enabled": self.ck_wx_enabled.isChecked(),
            "token_mode": (self.cmb_wx_token_mode.currentData()
                           or "mingdao"),
            "token_text": self.ed_wx_token.text().strip(),
            "token_ws": self._combo_ws_id(self.cmb_wx_ws),
            "token_ws_name": self._combo_ws_name(self.cmb_wx_ws),
            "token_control_id": self.ed_wx_cid.text().strip(),
            "token_field_name": self._combo_ws_name(self.cmb_wx_field),
            "token_latest": self.ck_wx_latest.isChecked(),
            "groups": self.ed_wx_groups.text().strip(),
            "base_url": self.ed_wx_base.text().strip(),
            "robot_id": self.ed_wx_robot.text().strip(),
            "timeout": self.sp_wx_timeout.value(),
            "send_retries": self.sp_wx_retry.value(),
            "items": self._collect_wx_items(),
            "fail_alert": fa,
        })
        return old

    def _on_load_wx_sheets(self):
        """给 token 选工作表（和企业微信/明道云目标表用同一套授权）。"""
        if not self._check_md_auth():
            return
        cfg = self._md_client_cfg()
        keep = self._combo_ws_id(self.cmb_wx_ws)

        def job(log, progress):
            from mingdao_push import make_client
            md = make_client(cfg)
            sheets = md.list_worksheets()
            log(f"加载到 {len(sheets)} 个工作表")
            return sheets

        def done(sheets):
            if not sheets:
                self._log("没读到任何工作表：先确认明道云接口授权是否正常")
                QMessageBox.information(
                    self, "没有读到工作表",
                    "接口没有返回工作表列表。\n\n"
                    "可以先在明道云「① 接口授权」里点「测试连接」；\n"
                    "也可以直接在「token 工作表」框里手填 worksheetID。\n\n"
                    "（原来选中的工作表保持不变）")
                return
            self.cmb_wx_ws.blockSignals(True)
            self.cmb_wx_ws.clear()
            for s in sheets:
                self.cmb_wx_ws.addItem(
                    f"{s['name']}（{s['alias'] or s['worksheet_id']}）",
                    userData=s["worksheet_id"])
            self.cmb_wx_ws.blockSignals(False)
            j = self.cmb_wx_ws.findData(keep) if keep else -1
            if j >= 0:
                self.cmb_wx_ws.setCurrentIndex(j)

        self._run_worker(job, "加载 token 工作表", done=done)

    def _on_load_wx_fields(self):
        """加载 token 所在工作表的字段，供下拉选。"""
        if not self._check_md_auth():
            return
        ws = self._combo_ws_id(self.cmb_wx_ws)
        if not ws:
            QMessageBox.warning(self, "提示",
                                "先在「token 工作表」里选一张表（或手填 ID）")
            return
        cfg = self._md_client_cfg()
        keep = self.ed_wx_cid.text().strip()

        def job(log, progress):
            from mingdao_push import make_client
            md = make_client(cfg)
            fields = md.get_worksheet_fields(ws, refresh=True)
            log(f"工作表 {ws}：{len(fields)} 个字段")
            return fields

        def done(fields):
            if not fields:
                QMessageBox.information(self, "没有读到字段",
                                        "接口没返回字段列表，检查工作表 ID")
                return
            self.cmb_wx_field.blockSignals(True)
            self.cmb_wx_field.clear()
            for f in fields:
                self.cmb_wx_field.addItem(
                    f"{f['name']}（{f.get('control_id') or f.get('controlId') or ''}）",
                    userData=f.get("control_id") or f.get("controlId") or "")
            self.cmb_wx_field.blockSignals(False)
            j = self.cmb_wx_field.findData(keep) if keep else -1
            if j >= 0:
                self.cmb_wx_field.setCurrentIndex(j)

        self._run_worker(job, "加载 token 字段", done=done)

    def _on_test_wx_token(self):
        """读一次 token，把脱敏结果弹出来（不发送）。"""
        if not self._check_md_auth():
            return
        wx = self._wx_cfg()
        md_cfg = self._md_client_cfg()
        self._log("正在读取 token…")

        def job(log, progress):
            return wxwork_push.test_token(md_cfg, wx, log=log)

        def done(shown):
            QMessageBox.information(
                self, "token 读取成功",
                f"读到的 token：{shown}\n\n"
                "地址和字段都是对的，发送时会现读一次。")

        self._run_worker(job, "读取 token", done=done)

    def _send_sheet_choices(self):
        """发送版可以挑哪些 sheet：优先用已生成成品表的真实 sheet 列表。"""
        out = self.last_result.get("output_xlsx") if self.last_result else ""
        if out and os.path.isfile(str(out)):
            got = send_book.list_sheets(str(out))
            if got:
                return got
        # 还没生成：退回模板里配的 sheet 名（生成后就对着真实表挑了）
        names = []
        for s in ((self.cfg.get("template") or {}).get("sheets") or []):
            n = str((s or {}).get("sheet") or "").strip()
            if n and n not in names:
                names.append(n)
        return names

    def _apply_sb_ui(self, *_):
        """只在「发精选表」时才让「选择表单」可点，并显示当前选了啥。"""
        mode = str(self.cmb_sb_mode.currentData() or "original")
        picked = str(mode).lower() == "picked"
        self.btn_sb_pick.setEnabled(picked)
        static_only = self.ck_sb_static.isChecked()
        # 成品表里有哪些「X + X_静态」的配对（没生成过时拿不到，只提示开关状态）
        pairs = {}
        if static_only:
            try:
                out = (getattr(self, "last_result", None) or {}).get(
                    "output_xlsx") or ""
                if out and os.path.isfile(str(out)):
                    pairs = send_book.static_pairs(send_book.list_sheets(str(out)))
            except Exception:
                pairs = {}
        sb = self.cfg.setdefault("send_book", {})
        sheets = [str(s) for s in (sb.get("sheets") or []) if str(s).strip()]
        tip_st = ""
        if static_only:
            tip_st = ("；有静态表的只发静态表（"
                      + ("、".join(f"{k}→{v}" for k, v in pairs.items())
                         if pairs else "成品表里有「_静态」表时才生效") + "）")
        if not picked:
            self.lbl_sb_pick.setText(
                "（发原表：成品表里有几张 sheet 就发几张"
                + ("，公式留在表里" if not static_only else
                   "，但重复的公式表换成静态表") + tip_st + "）")
        elif sheets:
            self.lbl_sb_pick.setText(
                f"发送版只留：{'、'.join(sheets)}；其余 sheet 去掉，公式值化"
                + tip_st)
        else:
            self.lbl_sb_pick.setText(
                "还没选 sheet —— 点「选择表单…」勾几张，否则这次还是发原表")

    def _on_pick_send_sheets(self):
        names = self._send_sheet_choices()
        if not names:
            QMessageBox.information(
                self, "提示",
                "还不知道有哪些 sheet。\n\n"
                "先「开始处理」生成一次成品表，或者先在「模板」里配好 sheet，\n"
                "再回来选。")
            return
        sb = self.cfg.setdefault("send_book", {})
        dlg = SheetPickDialog(self, names, sb.get("sheets"),
                              hint="来源：" + ("本次生成的成品表"
                                              if (self.last_result or {}).get(
                                                  "output_xlsx")
                                              else "模板里配的 sheet"))
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        sb["sheets"] = dlg.values()
        self._apply_sb_ui()
        self._log("发送用表格：只发 " + ("、".join(sb["sheets"])
                                        if sb["sheets"] else "（未选，等同发原表）"))

    def _apply_wx_ui(self, *_):
        """启用开关 / token 来源切换时，把不相关的那块灰掉或藏起来。"""
        on = self.ck_wx_enabled.isChecked()
        self.w_wx_body.setEnabled(on)
        mode = str(self.cmb_wx_token_mode.currentData() or "mingdao")
        self.w_wx_md.setVisible(mode == "mingdao")
        self.w_wx_manual.setVisible(mode != "mingdao")
        self._apply_wx_fail_ui()
        self._refresh_push_buttons()

    def _apply_wx_fail_ui(self, *_):
        """失败提醒没勾时，群名/日志行数灰掉 —— 勾了才需要填。"""
        w = getattr(self, "w_wx_fail_body", None)
        if w is not None:
            w.setEnabled(bool(self.ck_wx_fail.isChecked()))
            w.setVisible(bool(self.ck_wx_fail.isChecked()))

    def _round_digits_cfg(self):
        """数值列保留几位小数（0 = 不处理，原样传）。

        顶层 ``mingdao.round_digits`` 是新位置（全局，所有上传目标共用）；
        老任务文件写在 ``mingdao.detail.round_digits`` 里，读的时候仍然认，
        但保存时不再写回 detail —— 否则界面上改了全局值永远被它压住。
        """
        md = self.cfg.get("mingdao") or {}
        # 老的先看：以前只有 detail 里有这项，顶层是后来才加的。
        # 顺序反过来的话，task_store 补默认值时给顶层塞的 2 会把老配置的 4 盖掉。
        cands = [(md.get("detail") or {}).get("round_digits"),
                 md.get("round_digits")]
        for v in cands:
            if v in (None, ""):
                continue
            try:
                return max(0, min(6, int(float(v))))
            except (TypeError, ValueError):
                continue
        return 2

    def _build_push_group(self):
        box = QGroupBox("⑤ 推送（明道云 + 微信群 + 企业微信）")
        layout = QVBoxLayout(box)

        # --- 企业微信
        wecom_box = QGroupBox("企业微信机器人")
        wv = QVBoxLayout(wecom_box)
        # 启用开关：关掉就完全不发（手动按钮灰掉，定时任务也不会推）
        self.ck_wc_enabled = QCheckBox("启用企业微信发送")
        self.ck_wc_enabled.setToolTip(
            "不勾＝完全不发企业微信：这一块的设置会灰掉、按钮禁用，"
            "定时任务跑完也不会推。配置内容保留，重新勾上就能用。\n"
            "任务文件字段：wecom.enabled")
        self.ck_wc_enabled.setChecked(bool(self.cfg["wecom"].get("enabled", True)))
        self.ck_wc_enabled.toggled.connect(self._apply_wc_ui)
        wv.addWidget(self.ck_wc_enabled)
        self.w_wc_body = QWidget()
        wform = QFormLayout(self.w_wc_body)
        wform.setContentsMargins(0, 0, 0, 0)
        self.ed_wecom_key = QLineEdit(self.cfg["wecom"]["key"])
        self.ed_wecom_key.setPlaceholderText("机器人 webhook key")
        wform.addRow("Key:", self.ed_wecom_key)
        self.ck_wc_text = QCheckBox("发送文字")
        self.ck_wc_img = QCheckBox("发送图片")
        self.ck_wc_file = QCheckBox("发送文件")
        self.ck_wc_text.setChecked(self.cfg["wecom"]["send_text"])
        self.ck_wc_img.setChecked(self.cfg["wecom"]["send_images"])
        self.ck_wc_file.setChecked(self.cfg["wecom"]["send_file"])
        row = QHBoxLayout()
        for c in (self.ck_wc_text, self.ck_wc_img, self.ck_wc_file):
            row.addWidget(c)
        row.addStretch()
        wform.addRow("推送内容:", row)
        self.ed_push_text = QLineEdit(self.cfg["wecom"]["push_text"])
        self.ed_push_text.setPlaceholderText("支持占位符 {date} {time}")
        wform.addRow("文字内容:", self.ed_push_text)
        wv.addWidget(self.w_wc_body)
        self.btn_wecom = QPushButton("发送到企业微信")
        self.btn_wecom.clicked.connect(self._on_push_wecom)
        wv.addWidget(self.btn_wecom)
        self.fold_wecom = self._wrap_fold(wecom_box)
        layout.addWidget(self.fold_wecom)

        # --- 微信群（内部 fryWechat 接口）
        self.fold_wechat = self._wrap_fold(self._build_wechat_group())
        layout.addWidget(self.fold_wechat)

        # --- 明道云（按《青岛综调支撑平台 API 说明》：v1 应用 / v2 工作表）
        md = self.cfg["mingdao"]
        # 这一块的控件只显示「当前上传目标」的配置，和数据段完全解耦：
        # 段决定本地怎么写，目标决定这张表往哪传。
        # target_only=True → 目标相关的键只从目标自己取，绝不继承别的目标
        # （以前会继承 cfg 顶层那份（=上一个正在编辑的目标），于是删一个
        #  目标的列，另一个目标的也跟着没了）。
        _ups_all = stages_mod.normalize_uploads(self.cfg)
        _ui = max(0, min(int(getattr(self, "_upload_idx", 0) or 0),
                         max(0, len(_ups_all) - 1)))
        if _ups_all:
            md = stages_mod.merge_mingdao(
                md, _ups_all[_ui].get("mingdao") or {}, target_only=True)
            self._upload_idx = _ui
        md_box = QGroupBox("明道云（无代码平台）")
        mlay = QVBoxLayout(md_box)

        # 上传开关：只管"往明道云写"，接口授权 / 回拉比对照常可用
        self.ck_md_enabled = QCheckBox("启用上传到明道云")
        self.ck_md_enabled.setToolTip(
            "不勾＝不再往明道云写数据（上传按钮禁用）。\n"
            "只影响「写出去」：接口授权、回拉比对（预过滤）照常可用。\n"
            "任务文件字段：mingdao.push_enabled")
        self.ck_md_enabled.setChecked(bool(md.get("push_enabled", True)))
        self.ck_md_enabled.toggled.connect(self._apply_md_push_ui)
        mlay.addWidget(self.ck_md_enabled)

        # ---- 数值列保留几位小数：**全局一份**，汇总上传和明细上传都吃它。
        # 放在这一层而不是明细页里，是因为以前它藏在「明细上传」标签页，
        # 汇总上传那条路根本读不到 → 只有明细那张表会取整，其它表照样一长串。
        rdrow = QHBoxLayout()
        rdrow.setSpacing(6)
        rdrow.addSpacing(20)
        _rd = self._round_digits_cfg()
        self.ck_round = QCheckBox("数值列保留")
        self.ck_round.setToolTip(
            "勾上：传上明道云的小数按下面位数取整（Excel 算出来的\n"
            "4.364687499997 会存成 4.36）。本来整数的仍然是整数，\n"
            "100 不会变成 100.00。\n"
            "不勾：原样上传，多长就传多长。\n"
            "汇总上传和明细上传都按这个来。")
        self.ck_round.setChecked(_rd > 0)
        rdrow.addWidget(self.ck_round)
        self.sp_round_digits = QSpinBox()
        self.sp_round_digits.setRange(1, 6)
        self.sp_round_digits.setSuffix(" 位小数")
        self.sp_round_digits.setValue(max(1, min(6, _rd or 2)))
        self.sp_round_digits.setEnabled(self.ck_round.isChecked())
        self.sp_round_digits.setToolTip(self.ck_round.toolTip())
        self.ck_round.toggled.connect(self.sp_round_digits.setEnabled)
        rdrow.addWidget(self.sp_round_digits)
        self.lbl_round_hint = QLabel("所有上传目标共用")
        self.lbl_round_hint.setStyleSheet("color:#8a929c")
        rdrow.addWidget(self.lbl_round_hint)
        rdrow.addStretch(1)
        mlay.addLayout(rdrow)

        # ---- 上传目标：成品里哪张 sheet → 哪张明道云表
        # 和数据段是两回事：段管「本地怎么长出来」，目标管「这张表往哪传」。
        # 所以同一张 sheet 可以挂两个目标（两张明道云表、两套比对），
        # 不需要为此把整个数据段复制一遍。
        ups = _ups_all or [{"name": "上传目标1", "enabled": True,
                            "stage": None, "sheet": "", "mingdao": {}}]
        self._uploads = ups
        idx = int(getattr(self, "_upload_idx", 0) or 0)
        idx = max(0, min(idx, len(ups) - 1))
        self._upload_idx = idx
        urow = QHBoxLayout()
        urow.addWidget(QLabel("上传目标:"))
        self.cmb_upload = QComboBox()
        self.cmb_upload.setMinimumWidth(200)
        self.cmb_upload.setToolTip(
            "一个目标 = 成品里的一张 sheet 传到一个明道云工作表。\n"
            "目标数量和数据段数量**没有关系**：两个段可以只用一个目标，\n"
            "一个段也能挂两个目标（两张明道云表、两套比对）。\n"
            "新建任务默认只有 1 个目标，需要几个自己加。")
        for i, u in enumerate(ups):
            label = stages_mod.upload_titles([u])[0]
            if not u.get("enabled", True):
                label += "（已关闭）"
            self.cmb_upload.addItem(f"{i + 1}. {label}")
        self.cmb_upload.setCurrentIndex(idx)
        self.cmb_upload.currentIndexChanged.connect(self._on_upload_changed)
        urow.addWidget(self.cmb_upload, 1)
        for text, slot, tip in (
                ("新增", self._on_upload_add, "复制当前目标，再改它要写哪张表"),
                ("改名", self._on_upload_rename, "给这个目标起个能认出来的名字"),
                ("删除", self._on_upload_del, "删掉这个目标（不影响本地生成）"),):
            b = QPushButton(text)
            b.setToolTip(tip)
            b.clicked.connect(slot)
            urow.addWidget(b)
        self.ck_upload_on = QCheckBox("启用")
        self.ck_upload_on.setToolTip(
            "关掉 = 这个目标本次不上传，本地表格照常生成")
        self.ck_upload_on.setChecked(bool(ups[idx].get("enabled", True)))
        self.ck_upload_on.toggled.connect(self._on_upload_enabled)
        urow.addWidget(self.ck_upload_on)
        uw = QWidget()
        uw.setLayout(urow)
        mlay.addWidget(uw)
        self.lbl_upload_hint = QLabel("")
        self.lbl_upload_hint.setStyleSheet("color:#666")
        self.lbl_upload_hint.setWordWrap(True)
        mlay.addWidget(self.lbl_upload_hint)
        self._refresh_upload_hint()

        # 四个子块按「配一遍的顺序」分成标签页，一块一块填，不用上下翻
        self.md_tabs = QTabWidget()
        self.md_tabs.setDocumentMode(True)
        mlay.addWidget(self.md_tabs)

        # ① 接口授权：地址 / AppKey / 密钥，界面直接填，写进配置
        conn_box = QGroupBox("接口授权")
        cform = QFormLayout(conn_box)
        self.ed_md_base = QLineEdit(
            md.get("base_url") or "http://mingdao.example.com:8880/nocode/api")
        self.ed_md_base.setPlaceholderText(
            "http://mingdao.example.com:8880/nocode/api"
            "（填到 /api 就行，v1/v2 自动拼）")
        self.ed_md_base.setToolTip(
            "两种填法都行：\n"
            "① 只填到 /nocode/api；\n"
            "② 直接把明道云接口文档页里点「复制」得到的整条地址粘进来，\n"
            "   形如 …/nocode/api/v1/open/app/get?appKey=xxx&sign=yyy\n"
            "   程序会自动剪掉路径、取出 appKey 和 sign 并直接复用，\n"
            "   不用自己算签名（签名老是报 10102 时用这招）")
        cform.addRow("服务地址:", self.ed_md_base)

        self.ed_md_appkey = QLineEdit(md.get("app_key", ""))
        self.ed_md_appkey.setPlaceholderText("AppKey，如 0123456789abcdef")
        cform.addRow("AppKey:", self.ed_md_appkey)

        row = QHBoxLayout()
        self.ed_md_secret = QLineEdit(md.get("secret_key", ""))
        self.ed_md_secret.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_md_secret.setPlaceholderText("签名密钥（sign 用）")
        self.ck_md_show = QCheckBox("显示")
        self.ck_md_show.toggled.connect(
            lambda c: self.ed_md_secret.setEchoMode(
                QLineEdit.EchoMode.Normal if c else QLineEdit.EchoMode.Password))
        row.addWidget(self.ed_md_secret)
        row.addWidget(self.ck_md_show)
        cform.addRow("签名密钥:", row)

        # 平台只给 sign、不给 SecretKey 的部署（青岛综调就是这种）：
        # 直接粘 sign，程序原样发出去，不再自己算。
        row = QHBoxLayout()
        self.ed_md_sign = QLineEdit(md.get("sign_override", ""))
        self.ed_md_sign.setPlaceholderText(
            "平台生成的那串 sign（88 位，通常以 == 结尾）")
        self.ed_md_sign.setToolTip(
            "平台只提供「生成/授权 sign」、不给 SecretKey 时，就把那串 sign\n"
            "原样粘到这里。程序每次请求都直接用它，不再自己算签名。\n\n"
            "也可以粘整条地址（…?appKey=…&sign=…），会自动抠出 sign 和 appKey。")
        b_sign_paste = QPushButton("粘贴")
        b_sign_paste.clicked.connect(self._on_paste_sign)
        b_sign_clear = QPushButton("清空")
        b_sign_clear.clicked.connect(lambda: self.ed_md_sign.clear())
        row.addWidget(self.ed_md_sign)
        row.addWidget(b_sign_paste)
        row.addWidget(b_sign_clear)
        cform.addRow("签名 sign:", row)

        row = QHBoxLayout()
        self.btn_md_test = QPushButton("测试连接")
        self.btn_md_test.clicked.connect(self._on_md_test)
        self.btn_md_save_cfg = QPushButton("保存到接口配置")
        self.btn_md_save_cfg.clicked.connect(self._on_md_save_cfg)
        row.addWidget(self.btn_md_test)
        row.addWidget(self.btn_md_save_cfg)
        row.addStretch(1)
        cform.addRow("", row)

        tip = QLabel(
            "签名方式二选一：① 平台若给了 SecretKey，填「签名密钥」，程序自己算 sign；"
            "② 平台只给 sign（「生成/授权 sign」），就把那串粘到「签名 sign」框，"
            "程序原样发出，不自己算。也可以把文档页点「复制」的整条地址"
            "（…?appKey=…&sign=…）粘进「服务地址」，程序会自动拆开。")
        tip.setWordWrap(True)
        tip.setStyleSheet("color:#666")
        cform.addRow("", tip)

        row = QHBoxLayout()
        self.ed_md_cfg = QLineEdit(md.get("config_path")
                                   or "mingdao_config.json")
        btn_md_cfg = QPushButton("浏览…")
        btn_md_cfg.clicked.connect(self._pick_mingdao_cfg)
        row.addWidget(self.ed_md_cfg)
        row.addWidget(btn_md_cfg)
        cform.addRow("接口配置文件:", row)
        self.md_tabs.addTab(conn_box, "① 接口授权")

        # ② 目标工作表 + 视图 + 关键字段
        ws_box = QGroupBox("目标工作表")
        wform = QFormLayout(ws_box)
        row = QHBoxLayout()
        self.cmb_ws = QComboBox()
        # 可编辑：加载不出来（或没连内网）时直接手填 worksheetID 也能干活
        self.cmb_ws.setEditable(True)
        self.cmb_ws.setMinimumWidth(240)
        self.cmb_ws.setToolTip(
            "点「加载工作表」可下拉选；也可以直接在这里手填 worksheetID，"
            "手填的 ID 一样能「加载字段」、一样会写进任务配置")
        # 没配工作表时给个占位提示，避免空框看着像「下拉坏了」
        self.cmb_ws.lineEdit().setPlaceholderText(
            "（未选择：点右侧「加载工作表」）")
        wid = str(md.get("worksheet_id") or "").strip()
        if wid:
            # 有存过表名就显示「表名（ID）」，不用点「加载工作表」也能认出来
            wname = str(md.get("worksheet_name") or "").strip()
            label = f"{wname}（{wid}）" if wname and wname != wid else wid
            self.cmb_ws.addItem(label, userData=wid)
            self.cmb_ws.setCurrentIndex(0)
        btn_load_ws = QPushButton("加载工作表")
        btn_load_ws.clicked.connect(self._on_load_worksheets)
        row.addWidget(self.cmb_ws)
        row.addWidget(btn_load_ws)
        wform.addRow("工作表:", row)

        self.cmb_md_view = QComboBox()
        self.cmb_md_view.setEditable(True)
        self.cmb_md_view.setMinimumWidth(240)
        self.cmb_md_view.setToolTip(
            "查询数据用哪个视图。「全部」能看到所有记录；"
            "加载字段后这里会列出工作表的所有视图")
        self.cmb_md_view.addItem("（自动：优先「全部」视图）", userData="")
        if md.get("view_id"):
            self.cmb_md_view.addItem(str(md["view_id"]), userData=md["view_id"])
            self.cmb_md_view.setCurrentIndex(1)
        wform.addRow("视图:", self.cmb_md_view)

        row = QHBoxLayout()
        self.cmb_key_field = QComboBox()
        self.cmb_key_field.setEditable(True)
        self.cmb_key_field.setMinimumWidth(240)
        self.cmb_key_field.setToolTip("判重用：按这个字段找到同一行就改、找不到就新建")
        btn_key = QPushButton("加载字段")
        btn_key.clicked.connect(self._on_load_ws_fields)
        row.addWidget(self.cmb_key_field)
        row.addWidget(btn_key)
        wform.addRow("关键字段:", row)
        self.ed_md_key_field = QLineEdit(md.get("key_control_id", ""))
        self.ed_md_key_field.setPlaceholderText("controlId（可手填，或上面下拉选）")
        self.cmb_key_field.currentIndexChanged.connect(
            lambda i: self.ed_md_key_field.setText(
                self.cmb_key_field.itemData(i)
                or self.cmb_key_field.currentText().split("（")[-1].rstrip("）")))
        wform.addRow("关键字段ID:", self.ed_md_key_field)

        self.ck_opt_new = QCheckBox(
            "选项不存在时自动新增选项（valueType=2）")
        self.ck_opt_new.setToolTip(
            "不勾：valueType=1，值匹配不到已有选项就写空，不会改动工作表的选项；\n"
            "勾上：valueType=2，匹配不到会自动往单选/多选里加新选项")
        self.ck_opt_new.setChecked(int(md.get("option_value_type", 1)) == 2)
        wform.addRow("选项写入:", self.ck_opt_new)

        # 写入是否触发明道云工作流：接口的 triggerWorkflow 参数。
        # 不勾（老行为）：程序写入的行**不会**触发明道云里的工作流
        # （「新增/更新记录时」那种触发器收不到），明道云侧自动填的字段不会动。
        self.ck_md_trigger = QCheckBox(
            "写入时触发明道云工作流（triggerWorkflow）")
        self.ck_md_trigger.setToolTip(
            "勾上：本程序新增/更新明道云行时会通知明道云跑工作流 ——\n"
            "你在明道云里建的「记录新增/更新时」触发的工作流"
            "（比如按编号查值自动填字段）才会被执行。\n"
            "不勾：写入更快，但明道云工作流不会触发（接口默认行为）。\n"
            "如果明道云里没有依赖写入触发的工作流，不勾就行。")
        self.ck_md_trigger.setChecked(bool(md.get("trigger_workflow")))
        wform.addRow("工作流触发:", self.ck_md_trigger)
        self.md_tabs.addTab(ws_box, "② 目标工作表")

        # ③ 上传内容：汇总模式 / 明细模式
        map_box = QGroupBox("上传内容（只传选中的字段，不是全表）")
        map_lay = QVBoxLayout(map_box)
        self.tabs_upload = QTabWidget()
        # 明细页里多了「已存在的行」「写入筛选」两行，245 会把映射表挤成一条缝
        self.tabs_upload.setMaximumHeight(280)

        # 3.1 汇总上传：几个汇总值 → 一行
        tab_sum = QWidget()
        tslay = QVBoxLayout(tab_sum)
        self.tbl_fields = QTableWidget(0, 3)
        self.tbl_fields.setHorizontalHeaderLabels(
            ["字段名", "Excel单元格", "明道云字段"])
        self.tbl_fields.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Interactive)
        for i, w in enumerate((96, 132, 168)):
            self.tbl_fields.setColumnWidth(i, w)
        for name, cid in (md.get("field_map") or {}).items():
            self._add_field_row(name, (md.get("summary_cells") or {})
                                .get(name, ""), cid)
        tslay.addWidget(self.tbl_fields)
        r1 = QHBoxLayout()
        b_add = QPushButton("添加字段")
        b_add.clicked.connect(lambda: self._add_field_row("", "", ""))
        b_del = QPushButton("删除选中")
        b_del.clicked.connect(self._del_field_rows)
        b_fill = QPushButton("读成品表头")
        b_fill.clicked.connect(self._on_fill_fields_from_output)
        for b in (b_add, b_del, b_fill):
            r1.addWidget(b)
        r1.addStretch(1)
        tslay.addLayout(r1)
        self.tabs_upload.addTab(tab_sum, "汇总上传（一行）")

        # 3.2 明细上传：整表按行按字段上传（增量）
        tab_row = QWidget()
        trlay = QVBoxLayout(tab_row)
        r2 = QHBoxLayout()
        r2.addWidget(QLabel("源Sheet:"))
        self.cmb_src_sheet = QComboBox()
        self.cmb_src_sheet.setEditable(True)
        self.cmb_src_sheet.setMinimumWidth(140)
        self.cmb_src_sheet.addItems(self._template_sheets or [])
        det = md.get("detail") or {}
        if det.get("sheet"):
            self.cmb_src_sheet.setCurrentText(str(det["sheet"]))
        r2.addWidget(self.cmb_src_sheet)
        r2.addWidget(QLabel("起始行:"))
        self.sp_src_row = QSpinBox()
        self.sp_src_row.setRange(1, 100000)
        self.sp_src_row.setValue(int(det.get("start_row") or 2))
        r2.addWidget(self.sp_src_row)
        r2.addSpacing(10)
        r2.addWidget(QLabel("表头行:"))
        self.sp_head_row = QSpinBox()
        self.sp_head_row.setRange(1, 1000)
        self.sp_head_row.setValue(int(det.get("header_row") or 1))
        self.sp_head_row.setToolTip(
            "列名（表头）在第几行，默认第 1 行。\n"
            "有些导出表第 1 行是列序号（24 / 3 / 6 …）或者标题，真正的列名\n"
            "在第 2 行 —— 这种情况把这里改成 2，不然「按表头自动匹配」会把\n"
            "「24、3、6」当成列名。\n"
            "数据仍然从上面的「起始行」开始读。")
        r2.addWidget(self.sp_head_row)
        r2.addStretch(1)
        trlay.addLayout(r2)

        # ---- 动态表静态化：LET / FILTER 这种「一格公式、结果溢出成一片」的表，
        # 文件里只有左上角一格有值，直接上传读到的就是 0 行（甚至把明道云
        # 整表清空）。默认已经在生成后「就地固化」（表名不变、不新增表），
        # 这里的开关只在「想额外留一张副本」或「就地固化算不出来时兜底」用。
        _st = dict((ups[idx].get("static") if idx < len(ups) else None) or {})
        _st_mode = str(_st.get("mode") or "auto").strip().lower()
        r2b = QHBoxLayout()
        self.ck_static = QCheckBox("上传前另存静态表（兜底用）")
        self.ck_static.setToolTip(
            "平时不用勾：生成后「固化公式」（写入设置里那个开关）已经把 LET/FILTER\n"
            "这种动态数组表就地换成值了 —— 表名不变、不多出一张表，\n"
            "上传/比对/发群读的都是同一张。\n\n"
            "勾上 = 除了就地固化，再额外复制一张「只有值」的普通表\n"
            "（名字默认 原名+_静态）。用在两种场合：\n"
            "  · 就地固化没成功（算不出来），拿静态表兜底；\n"
            "  · 想把成品里的公式留着、另外存一份纯值表出去。\n\n"
            "不勾 = 直接用原表（它这时已经是纯值了）。")
        self.ck_static.setChecked(_st_mode != "off")
        self.ck_static.toggled.connect(self._apply_static_ui)
        r2b.addWidget(self.ck_static)

        self.cmb_static_mode = QComboBox()
        self.cmb_static_mode.addItem("自动（固化失败才另存）",
                                     userData="auto")
        self.cmb_static_mode.addItem("指定表 → 静态", userData="manual")
        self.cmb_static_mode.setCurrentIndex(0 if _st_mode != "manual" else 1)
        self.cmb_static_mode.currentIndexChanged.connect(self._apply_static_ui)
        self.cmb_static_mode.setToolTip(
            "自动：目标 sheet 确实含 LET / FILTER / SORT 这类动态数组公式时才\n"
            "另存一张静态表（含兜底用途）；普通表原样上传（推荐）。\n\n"
            "指定表 → 静态：不管有没有公式，都把下面选的这张表复制成静态表。\n"
            "适合「上传的是 A 表，但要传的其实是 B 表的计算结果」这种情况。")
        r2b.addWidget(self.cmb_static_mode)

        self.cmb_static_src = QComboBox()
        self.cmb_static_src.setEditable(True)
        self.cmb_static_src.setMinimumWidth(150)
        self.cmb_static_src.addItems(self._template_sheets or [])
        self.cmb_static_src.setCurrentText(str(_st.get("source") or ""))
        self.cmb_static_src.setToolTip(
            "指定模式下静态化哪张表；留空 = 就用上面的「源Sheet」。")
        r2b.addWidget(self.cmb_static_src)

        r2b.addWidget(QLabel("表名:"))
        self.ed_static_name = QLineEdit(str(_st.get("name") or ""))
        self.ed_static_name.setPlaceholderText("留空 = 原名+_静态")
        self.ed_static_name.setMaximumWidth(150)
        r2b.addWidget(self.ed_static_name)

        self.ck_static_keep = QCheckBox("保留原表")
        self.ck_static_keep.setToolTip(
            "勾上 = 成品文件里原动态表留着，旁边多一张静态表；\n"
            "不勾 = 转完把原表删掉，文件里只留静态表。")
        self.ck_static_keep.setChecked(
            bool(_st.get("keep", True)))
        r2b.addWidget(self.ck_static_keep)
        r2b.addStretch(1)
        trlay.addLayout(r2b)
        self._apply_static_ui()

        self.tbl_detail = QTableWidget(0, 2)
        self.tbl_detail.setHorizontalHeaderLabels(
            ["Excel列名（源表头）", "明道云字段"])
        self.tbl_detail.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Interactive)
        self.tbl_detail.setColumnWidth(0, 140)
        self.tbl_detail.setColumnWidth(1, 170)
        # 至少露出 3 行映射，不然加完列就得一直滚
        self.tbl_detail.setMinimumHeight(104)
        for col, cid in (det.get("col_map") or {}).items():
            self._add_detail_row(col, cid)
        # 上次勾了「自动新建」的列（下拉留空、靠列名建字段的那些）也要还原出来，
        # 否则重开程序只剩手工选过的列，看着像「新选的列没保存」。
        _mapped = set(det.get("col_map") or {})
        for col in (det.get("auto_cols") or []):
            if col and col not in _mapped:
                self._add_detail_row(col, "")
        trlay.addWidget(self.tbl_detail)
        r3 = QHBoxLayout()
        b_dadd = QPushButton("添加列")
        b_dadd.clicked.connect(lambda: self._add_detail_row("", ""))
        b_ddel = QPushButton("删除选中")
        b_ddel.clicked.connect(self._del_detail_rows)
        b_auto = QPushButton("按表头自动匹配")
        b_auto.setToolTip(
            "读成品表这一页的第 1 行表头，按字段名去对明道云字段：\n"
            "同名 / 全角括号空格差异 / 字段别名 / 唯一包含关系 都算匹配；\n"
            "对不上的列留着，手工在下拉里选一下就行。")
        b_auto.clicked.connect(self._on_auto_match_cols)
        b_pick = QPushButton("从 Excel 选列…")
        b_pick.setToolTip(
            "直接打开一个 Excel 文件，勾选要上传的列：\n"
            "勾完自动按列名去对明道云字段，不用自己打字。")
        b_pick.clicked.connect(self._on_pick_excel_cols)
        for b in (b_dadd, b_ddel, b_auto, b_pick):
            r3.addWidget(b)
        r3.addStretch(1)
        trlay.addLayout(r3)

        r4 = QHBoxLayout()
        self.ck_auto_create = QCheckBox("缺少的字段自动新建")
        self.ck_auto_create.setChecked(bool(det.get("auto_create")))
        self.ck_auto_create.setToolTip(
            "勾上后：Excel 里有这一列、明道云上却没有同名字段时，\n"
            "程序会按这一列的真实数据推断类型（文本/数值/日期/日期时间）\n"
            "并调用接口新建，然后照常写入。\n"
            "前提：该部署开放了「更新工作表结构」接口，且 AppKey 有改表结构权限；\n"
            "没有权限时日志会明确写出来，不会静默失败。")
        r4.addWidget(self.ck_auto_create)
        lbl_tip = QLabel("（下拉留空 = 按列名新建）")
        lbl_tip.setStyleSheet("color:#888")
        r4.addWidget(lbl_tip)
        r4.addSpacing(10)
        r4.addWidget(QLabel("已存在的行:"))
        self.cmb_on_existing = QComboBox()
        self.cmb_on_existing.addItem("更新原行（有则改）", userData="update")
        self.cmb_on_existing.addItem("跳过不动（只新增）", userData="skip")
        self.cmb_on_existing.setToolTip(
            "按关键字段（判重列）去对上明道云已有的行时怎么处理：\n"
            "· 更新原行：用这次读到的值覆盖那一行（默认，适合数据源头唯一）；\n"
            "· 跳过不动：那一行一个字都不改，只把新出现的行加进去。\n"
            "  明道云上的行被同事手填了处理结果/备注时用这个，重跑不会覆盖人家填的。\n"
            "两种都是「明道云上没有这一行就新增」，区别只在「已经有了」的时候。")
        want = str(det.get("on_existing") or "update").strip().lower()
        self.cmb_on_existing.setCurrentIndex(1 if want == "skip" else 0)
        r4.addWidget(self.cmb_on_existing)
        r4.addStretch(1)
        trlay.addLayout(r4)

        # ---- 一致模式：让明道云跟生成表完全对齐（多出来的行删掉）
        r4b = QHBoxLayout()
        self.ck_sync_delete = QCheckBox("让明道云跟生成表保持一致")
        self.ck_sync_delete.setChecked(stages_mod._truthy(det.get("sync_delete"), False))
        self.ck_sync_delete.setToolTip(
            "勾上后：写完这一批，再把明道云上「生成表里已经没有的行」删掉，\n"
            "让两边行数、行内容完全对上。\n"
            "· 生成表里有的行：按上面「已存在的行」那个设置处理（更新/跳过），\n"
            "  同一行里别人手填的处理结果、备注等字段一个字都不动；\n"
            "· 生成表里没有的行：删掉（默认进回收站，能恢复）。\n"
            "· 没有判重字段值的历史行（以前传空的）也算「生成表里没有」，\n"
            "  一起删掉 —— 不然明道云永远比生成表多出那一批。\n"
            "  但整张表都读不到判重字段时不删（那是字段类型/映射配错了）。\n"
            "顺序是先写后删 —— 写入失败时一行都不会删。\n"
            "注意：判断依据是成品表这一页的**全部数据行**，不受「写入筛选」影响。")
        self.ck_sync_delete.toggled.connect(self._sync_del_toggled)
        r4b.addWidget(self.ck_sync_delete)

        r4b.addSpacing(10)
        r4b.addWidget(QLabel("最多删:"))
        self.sp_sync_ratio = QSpinBox()
        self.sp_sync_ratio.setRange(0, 100)
        self.sp_sync_ratio.setSuffix(" %")
        self.sp_sync_ratio.setToolTip(
            "防误删的安全阀：一次要删掉的行数超过明道云现有行数的这个比例，\n"
            "就整个中止、一行都不删，日志里说清楚原因。\n"
            "多半是「源 sheet / 起始行 / 关键字段」配错了才会这样。\n"
            "0 = 不限制（确定要清空/大改再填 0）。\n"
            "明道云现有行数不超过 20 行时不套这个限制。")
        try:
            _ratio = float(det.get("sync_delete_max_ratio", 0.5))
        except (TypeError, ValueError):
            _ratio = 0.5
        self.sp_sync_ratio.setValue(max(0, min(100, int(round(_ratio * 100)))))
        r4b.addWidget(self.sp_sync_ratio)

        r4b.addSpacing(10)
        self.ck_sync_thorough = QCheckBox("彻底删除")
        self.ck_sync_thorough.setChecked(
            stages_mod._truthy(det.get("sync_delete_thorough"), False))
        self.ck_sync_thorough.setToolTip(
            "不勾：删掉的行进明道云回收站，发现删错了还能找回来（默认）。\n"
            "勾上：彻底删除，删了找不回来。")
        r4b.addWidget(self.ck_sync_thorough)
        r4b.addStretch(1)
        trlay.addLayout(r4b)
        self._sync_del_toggled(self.ck_sync_delete.isChecked())

        # ---- 写入筛选：成品表全量生成，只把符合条件的行写进明道云
        pf = md.get("push_filter") or {}
        self._push_filter = {
            "enabled": bool(pf.get("enabled")),
            "logic": str(pf.get("logic") or "and").lower(),
            "conditions": [dict(c) for c in (pf.get("conditions") or [])
                           if isinstance(c, dict)],
        }
        r5 = QHBoxLayout()
        self.btn_push_filter = QPushButton("写入筛选…")
        self.btn_push_filter.setToolTip(
            "按成品表的列筛选「哪些行写进明道云」：等于 / 不等于 / 包含 /\n"
            "不包含 / 属于之一 / 为空 / 大于…，可多条件「全部满足」或「任一满足」。\n\n"
            "注意：成品表仍然全量生成，这里只影响写进明道云的行数。\n"
            "（想让成品表也少行，那是左边「② 原始表预筛」的事）")
        self.btn_push_filter.clicked.connect(self._on_edit_push_filter)
        self.lbl_push_filter = QLabel("")
        self.lbl_push_filter.setWordWrap(True)
        self.lbl_push_filter.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse)
        r5.addWidget(self.btn_push_filter)
        r5.addWidget(self.lbl_push_filter, 1)
        trlay.addLayout(r5)
        self._refresh_push_filter_label()
        self.tabs_upload.addTab(tab_row, "明细上传（按行增量）")
        # 任务存的是哪种模式，打开就停在哪个页签。
        # 以前不回显：存了「明细上传」，重开却停在「汇总上传（一行）」，
        # 顺手点一下保存模式就被悄悄改回 summary，定时跑出来就不对了。
        if str(md.get("mode") or "summary").strip().lower() == "detail":
            self.tabs_upload.setCurrentIndex(1)
        map_lay.addWidget(self.tabs_upload)

        row = QHBoxLayout()
        self.btn_reload_fields = QPushButton("重新加载字段")
        self.btn_reload_fields.clicked.connect(self._on_load_ws_fields)
        row.addWidget(self.btn_reload_fields)
        self.btn_cmp = QPushButton("导出字段对照表")
        self.btn_cmp.setToolTip(
            "把「Excel 每一列 ↔ 明道云哪个字段」导成 xlsx：\n"
            "第一页是逐列结论（已有 / 需新建 / 手工指定），第二页是明道云现有字段清单。\n"
            "要手工建字段时照着这张表的名字和类型建，建完点「重新加载字段」。\n"
            "只读操作，不会改动明道云。")
        self.btn_cmp.clicked.connect(self._on_export_compare)
        row.addWidget(self.btn_cmp)
        self.btn_dump = QPushButton("下载明道云数据")
        self.btn_dump.setToolTip(
            "把目标工作表的数据全部下载成 xlsx（接口分页拉，每页 500 行，\n"
            "最多 50 万行），不受网页导出「只能导当前视图」的限制。\n"
            "只读操作，不会改动明道云。")
        self.btn_dump.clicked.connect(self._on_export_md_rows)
        row.addWidget(self.btn_dump)
        row.addWidget(QLabel("字段下拉来自所选工作表"))
        row.addStretch(1)
        map_lay.addLayout(row)
        self.map_box = map_box
        self.md_tabs.addTab(map_box, "③ 上传内容")

        # ④ 明道云比对（可选）：默认只在写之前生效，本地成品表保持全量
        pre_box = QGroupBox("明道云比对（可选：决定哪些行要写进明道云）")
        mform = QFormLayout(pre_box)
        # --- 预过滤：只生成明道云还没有的记录
        pre = self.cfg["mingdao"].get("prefilter", {})
        self.ck_pre_pull = QCheckBox(
            "回拉明道云数据进行比对（总开关，关掉就完全不拉明道云）")
        self.ck_pre_pull.setToolTip(
            "勾上：比对一遍明道云的数据，用来跳过已经上报过的记录、"
            "或把明道云里多出的字段并入生成表。\n"
            "不勾：完全不访问明道云，只用本地原始表生成\n"
            "（不是所有任务都需要比对，不需要就别勾）")
        self.ck_pre_pull.setChecked(bool(pre.get("pull", True)))
        self.ck_pre_pull.toggled.connect(self._on_pull_toggle)
        mform.addRow("回拉比对:", self.ck_pre_pull)

        self.ck_pre = QCheckBox("跳过明道云里已经上报过的（不重复写）")
        self.ck_pre.setToolTip(
            "勾上：比对后，明道云里已经有的记录就不写了（不产生重复行）；\n"
            "不勾：全部记录都照写（只是回拉一下，用于并入多出字段）")
        self.ck_pre.setChecked(bool(pre.get("enabled")))
        mform.addRow("对比方式:", self.ck_pre)

        self.ck_pre_at_push = QCheckBox(
            "只在写入明道云时生效（本地成品表保持全量）")
        self.ck_pre_at_push.setToolTip(
            "勾上（推荐）：成品表照旧全量生成、企微照旧发全量；\n"
            "只在往明道云写的时候跳过已上报的行 —— 顺序是\n"
            "  写本地 → 比对明道云 → （写入筛选）→ 写明道云\n"
            "不勾（老行为）：生成前就剔除，成品表和企微文件也会少行")
        self.ck_pre_at_push.setChecked(
            str(pre.get("apply_at") or "push").strip().lower() != "generate")
        mform.addRow("生效时机:", self.ck_pre_at_push)
        self.ed_pre_match = QLineEdit(pre.get("match_field", ""))
        self.ed_pre_match.setPlaceholderText("源数据里用于匹配的列名，如 工单编号")
        mform.addRow("匹配字段(源表列名):", self.ed_pre_match)
        row = QHBoxLayout()
        self.cmb_pre_field = QComboBox()
        self.cmb_pre_field.setEditable(True)
        self.cmb_pre_field.setMinimumWidth(320)
        if pre.get("remote_control_id"):
            self.cmb_pre_field.setCurrentText(pre["remote_control_id"])
        btn_load_fields = QPushButton("加载字段列表")
        btn_load_fields.clicked.connect(self._on_load_ws_fields)
        row.addWidget(self.cmb_pre_field)
        row.addWidget(btn_load_fields)
        mform.addRow("明道云关键字段(controlId):", row)
        self.ed_pre_manual = QLineEdit(pre.get("manual_control_id", ""))
        self.ed_pre_manual.setPlaceholderText(
            "别人直接写进明道云、需要他们填写的字段controlId；留空=只要有记录就剔除")
        mform.addRow("手填字段(可选):", self.ed_pre_manual)
        self.ck_pre_extra = QCheckBox("并入明道云多出的字段")
        self.ck_pre_extra.setToolTip(
            "把明道云里「源数据没有的字段」（别人手填的处理结果/处理人等）并入生成表，"
            "随企业微信发的文件一起出去，值不会丢。")
        self.ck_pre_extra.setChecked(bool(pre.get("extra_fields")))
        self.ck_pre.stateChanged.connect(self._on_pre_filter_toggle)
        mform.addRow("多出字段:", self.ck_pre_extra)
        self.cmb_pre_onerr = QComboBox()
        self.cmb_pre_onerr.addItems(["keep_all-拉取失败不过滤",
                                     "fail-拉取失败直接报错"])
        if pre.get("on_error") == "fail":
            self.cmb_pre_onerr.setCurrentIndex(1)
        mform.addRow("拉取失败策略:", self.cmb_pre_onerr)
        mform.addRow("", QLabel(
            "逻辑：勾「回拉比对」后才会访问明道云；不勾则全程不拉数据"
            "（不是每个任务都要比对）。\n"
            "回拉后按关键字段匹配 → 明道云没有这条=要写；填了手填字段=别人已填、不写；"
            "只填关键字段时，有记录就不写。\n"
            "「只在写入明道云时生效」勾着 = 本地成品表和企微文件全量，"
            "只有明道云那边跳过；不勾 = 老行为，成品表也少行。\n"
            "明道云里多出源数据的字段会并入生成表，随企微文件发送"))
        self._apply_pull_ui()
        self.btn_md = QPushButton("更新到明道云（按上面选的字段/模式）")
        self.btn_md.setMinimumHeight(30)
        self.btn_md.clicked.connect(self._on_push_mingdao)
        self.md_tabs.addTab(pre_box, "④ 明道云比对")
        mlay.addWidget(self.btn_md)
        # 清空按钮：手动清掉目标工作表里的所有行（换数据/重灌前用）。
        # 之所以单独一行且标红，是让它看起来就不像日常操作，点之前多想一秒。
        self.btn_md_clear = QPushButton("清空这张明道云表的所有行…")
        self.btn_md_clear.setMinimumHeight(26)
        self.btn_md_clear.setStyleSheet(
            "QPushButton { color: #c62828; }")
        self.btn_md_clear.setToolTip(
            "把「② 目标工作表」里选中的那张明道云表的所有行全部删除。\n"
            "用于新建了表/换了口径，想清掉旧数据再重灌的场景。\n"
            "删除前会弹确认框；删除后进明道云回收站（可恢复）。\n"
            "注意：不看关键字段、不走一致模式的比对和保护，"
            "表里有 3000 行就删 3000 行。")
        self.btn_md_clear.clicked.connect(self._on_md_clear)
        mlay.addWidget(self.btn_md_clear)
        self.fold_md = self._wrap_fold(md_box)
        layout.addWidget(self.fold_md)
        self._apply_wc_ui()
        self._apply_md_push_ui()
        return box

    # ---------------- 字段对照表

    def _select_cid(self, cmb, cid):
        """让下拉选中指定 controlId；没有就清空，绝不默认停在第一项。

        为什么强调这个：QComboBox 默认 currentIndex=0，一行「还没选字段」
        的空映射如果不显式清掉，读配置时会被当成第一个字段——
        「备注」明明是空的，却按「日期」传上去，脏数据就是这么来的。
        editable 下拉用 setCurrentIndex(-1) 清空，currentData() 变 None、
        currentText() 变空串，_cell_text 就会读回 ""。
        """
        if not cid:
            cmb.setCurrentIndex(-1)
            return
        i = cmb.findData(str(cid))
        if i >= 0:
            cmb.setCurrentIndex(i)
        else:
            cmb.setCurrentText(str(cid))

    def _add_field_row(self, name, cell, cid):
        r = self.tbl_fields.rowCount()
        self.tbl_fields.insertRow(r)
        self.tbl_fields.setItem(r, 0, QTableWidgetItem(name))
        self.tbl_fields.setItem(r, 1, QTableWidgetItem(cell))
        cmb = QComboBox()
        cmb.setEditable(True)
        for f in self._ws_fields:
            cmb.addItem(f"{f['name']}（{f['control_id']}）", userData=f["control_id"])
        self._select_cid(cmb, cid)
        self.tbl_fields.setCellWidget(r, 2, cmb)

    def _del_field_rows(self):
        for r in sorted({i.row() for i in self.tbl_fields.selectedItems()},
                        reverse=True):
            self.tbl_fields.removeRow(r)

    def _add_detail_row(self, col, cid):
        r = self.tbl_detail.rowCount()
        self.tbl_detail.insertRow(r)
        item = QTableWidgetItem(col)
        if "@" in str(col):
            item.setToolTip(
                f"「{col}」= 只取表头名为「{self._col_base(col)}」的 "
                f"{str(col).rpartition('@')[2]} 那一列。\n"
                "成品表里有同名两列时用这个钉住具体位置，避免读错列。")
        self.tbl_detail.setItem(r, 0, item)
        cmb = QComboBox()
        cmb.setEditable(True)
        for f in self._ws_fields:
            cmb.addItem(f"{f['name']}（{f['control_id']}）", userData=f["control_id"])
        self._select_cid(cmb, cid)
        self.tbl_detail.setCellWidget(r, 1, cmb)

    def _del_detail_rows(self):
        for r in sorted({i.row() for i in self.tbl_detail.selectedItems()},
                        reverse=True):
            self.tbl_detail.removeRow(r)

    # ---------------- 按表头自动匹配明道云字段

    def _cur_header_row(self, header_row=None):
        """当前配的「表头在第几行」。没传就取界面上那个（默认 1）。"""
        if header_row is not None:
            try:
                return max(1, int(header_row))
            except (TypeError, ValueError):
                return 1
        w = getattr(self, "sp_head_row", None)
        try:
            return max(1, int(w.value())) if w is not None else 1
        except Exception:
            return 1

    def _header_read_path(self, path, sheet, header_row=None):
        """读表头之前：确保第 1 行的公式有算好的值，返回「该读哪个文件」。

        表头经常不是手打的，而是公式算出来的 —— LET、动态数组、或者用
        VLOOKUP/拼接拼出「工单号 / 姓名 / …」这一行。这种文件如果还没被
        Excel 算过（程序自己用 XML 引擎写出来的成品就属于这种），直接读
        只会拿到 ``=LET(...)`` 这种公式原文，界面上就表现为「列名出不来」。

        所以先瞄一眼第 1 行有没有值；没有就让 Excel 重算一遍再读。
        """
        import openpyxl
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                if sheet not in wb.sheetnames:
                    return path
                hr = self._cur_header_row(header_row)
                row = next(wb[sheet].iter_rows(min_row=hr, max_row=hr), ())
                if any(c.value not in (None, "") for c in row):
                    return path          # 第 1 行已经有值，不用算
            finally:
                wb.close()
        except Exception:
            return path                  # 打不开就按原样读，报错由调用方处理

        self._log(f"[{os.path.basename(path)} / {sheet}] "
                  f"第 {self._cur_header_row(header_row)} 行读不到值"
                  f"（表头可能是公式，且还没算过），先让 Excel 重算一遍…")
        try:
            import xlsx_recalc
            # 这张表的数据如果整片是 LET/FILTER 算出来的，重算也救不回来 ——
            # Excel 只把溢出区域左上角一格写进文件。先把原因说清楚。
            dyn = xlsx_recalc.dynamic_sheets(path)
            if sheet in dyn:
                self._log(f"注意：[{sheet}] 里有动态数组公式（{dyn[sheet][0]}）。"
                          f"Excel 只把溢出区域左上角一格的结果存进文件，"
                          f"所以这张表的列名/数据可能读不全 —— 在模板里把结果"
                          f"区域「复制 → 粘贴为值」就能正常读。")
            ok, why, work = xlsx_recalc.prepare_cached(path, log=self._log)
            if not ok:
                self._log(f"提示：{why}")
            return work or path
        except Exception as e:
            self._log(f"重算失败（{e}），按原样读表头")
            return path

    def _auto_header_row(self, path, sheet, hr):
        """第 1 行全是列序号（24/3/6…）时，自动改用第 2 行当表头。

        只在用户没手工指定表头行（hr<=1）时才动手；手工指定的永远优先。
        识别错也没关系 —— 「表头行」里能改回来。
        """
        if hr > 1:
            return hr
        try:
            from mingdao_push import is_index_row
        except Exception:
            return hr
        try:
            row1 = self._read_row1(path, sheet, data_only=True, header_row=1)
            if not row1 or not is_index_row([v for _c, v in row1]):
                return hr
            row2 = self._read_row1(path, sheet, data_only=True, header_row=2)
            if not row2 or is_index_row([v for _c, v in row2]):
                return hr
            self._log(f"提示：[{os.path.basename(path)} / {sheet}] 第 1 行是列序号"
                      f"（{'/'.join(str(v) for _c, v in row1[:5])}…），"
                      f"已按第 2 行当表头。要改的话在「表头行」里填数字。")
            return 2
        except Exception:
            return hr

    @staticmethod
    def _drop_header_copy(work, path):
        """重算出来的临时副本用完就删（原文件不动）。"""
        if not work or work == path:
            return
        try:
            import xlsx_recalc
            xlsx_recalc.drop_copy(work, path)
        except Exception:
            pass

    @staticmethod
    def _read_row1(path, sheet, data_only=True, header_row=1):
        """读表头那行，返回 [(列字母, 值)]，空格子跳过（列字母按真实列号）。"""
        hr = max(1, int(header_row or 1))
        import openpyxl
        from openpyxl.utils import get_column_letter
        wb = openpyxl.load_workbook(path, read_only=True, data_only=data_only)
        try:
            if sheet not in wb.sheetnames:
                raise RuntimeError(f"[{os.path.basename(path)}] 里没有 sheet "
                                   f"[{sheet}]，可用: {wb.sheetnames}")
            return [(get_column_letter(c.column), c.value)
                    for c in next(wb[sheet].iter_rows(min_row=hr, max_row=hr), ())
                    if c.value not in (None, "")]
        finally:
            wb.close()

    def _read_header(self, path, sheet, header_row=None):
        """读某个 xlsx 里指定 sheet 的第 1 行表头（文本列表）。

        优先读**算好的值**；一个值都读不到时，才退回读公式原文（至少让
        用户看见「这里有个公式」，而不是一片空白）。
        """
        hr = self._cur_header_row(header_row)
        work = self._header_read_path(path, sheet, hr)
        try:
            hr = self._auto_header_row(work, sheet, hr)
            vals = self._read_row1(work, sheet, data_only=True, header_row=hr)
            if not vals:
                vals = self._read_row1(work, sheet, data_only=False,
                                       header_row=hr)
            return [str(v).strip() for _l, v in vals]
        finally:
            self._drop_header_copy(work, path)

    def _read_header_cells(self, path, sheet, header_row=None):
        """读表头，返回 [(列字母, 表头名)] —— 带位置，重名列才分得清。

        空表头列跳过但仍占位置（列字母按真实列号算，不会整体左移）。
        """
        hr = self._cur_header_row(header_row)
        work = self._header_read_path(path, sheet, hr)
        try:
            hr = self._auto_header_row(work, sheet, hr)
            vals = self._read_row1(work, sheet, data_only=True, header_row=hr)
            if not vals:
                vals = self._read_row1(work, sheet, data_only=False,
                                       header_row=hr)
            return [(col, str(v).strip()) for col, v in vals]
        finally:
            self._drop_header_copy(work, path)

    @staticmethod
    def _col_base(col):
        """``装维人员姓名@BQ`` → ``装维人员姓名``；普通列名原样返回。"""
        try:
            from mingdao_push import _base_name
            return _base_name(col)
        except Exception:
            s = str(col).rpartition("@")
            return s[0] if s[1] and s[2].isalpha() else str(col)

    def _read_header_samples(self, path, sheet, limit=300, header_row=None):
        """读表头 + 表头下面前 limit 个真实值（用来推断新字段的类型）。

        返回 (headers, {列名: [值, ...]})。空列按索引对齐，中间的空列不影响映射。
        表头是公式算出来的时候，会先让 Excel 重算一遍再读（不然全是空）。
        """
        import openpyxl
        hr = self._cur_header_row(header_row)
        work = self._header_read_path(path, sheet, hr)
        try:
            hr = self._auto_header_row(work, sheet, hr)
            wb = openpyxl.load_workbook(work, read_only=True, data_only=True)
            try:
                if sheet not in wb.sheetnames:
                    raise RuntimeError(
                        f"[{os.path.basename(work)}] 里没有 sheet [{sheet}]，"
                        f"可用: {wb.sheetnames}")
                it = wb[sheet].iter_rows(min_row=hr, max_row=hr + limit,
                                         values_only=True)
                head = next(it, ()) or ()
                idx = [(i, str(v).strip()) for i, v in enumerate(head)
                       if v not in (None, "")]
                headers = [name for _i, name in idx]
                samples = {name: [] for _i, name in idx}
                for row in it:
                    for i, name in idx:
                        if i < len(row) and row[i] not in (None, ""):
                            samples[name].append(row[i])
                # 表头读到了、下面却一条数据都没有 → 多半是 LET/FILTER 动态数组
                # 算出来的数据（Excel 不把溢出区域写进文件）。说明原因，
                # 否则用户只会看到「字段类型猜不出来 / 预览没数据」。
                if headers and not any(samples.values()):
                    try:
                        import xlsx_recalc
                        dyn = xlsx_recalc.dynamic_sheets(work)
                    except Exception:
                        dyn = {}
                    if sheet in dyn:
                        self._log(
                            f"注意：[{sheet}] 的数据由动态数组公式生成"
                            f"（{dyn[sheet][0]}），Excel 只把溢出区域左上角"
                            f"一格的结果存进文件，所以下面一条数据都读不到。"
                            f"在模板里把结果区域「复制 → 粘贴为值」后就正常了。")
                return headers, samples
            finally:
                wb.close()
        finally:
            self._drop_header_copy(work, path)

    @staticmethod
    def _safe_name(text, default="工作表"):
        """把工作表名清成能当文件名用的样子。"""
        s = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", str(text or "")).strip()
        return (s or default)[:60]

    def _export_dir(self):
        """导出文件放哪：优先成品输出目录，其次桌面。"""
        cands = []
        if getattr(self, "ed_tpl_out", None):
            cands.append(self.ed_tpl_out.text().strip())
        cands.append(os.path.dirname(
            (self.last_result or {}).get("output_xlsx") or ""))
        for p in cands:
            if p and os.path.isdir(p):
                return p
        desk = os.path.join(os.path.expanduser("~"), "Desktop")
        return desk if os.path.isdir(desk) else os.getcwd()

    def _current_col_map(self):
        """界面上「上传内容 → 明细」已选好的 {列名: controlId}。"""
        out = {}
        for r in range(self.tbl_detail.rowCount()):
            src = self._cell_text(self.tbl_detail, r, 0)
            cid = self._cell_text(self.tbl_detail, r, 1, prefer_data=True)
            if src and cid:
                out[src] = cid
        return out

    # ---------------- 写入筛选（成品表全量，只挑行写进明道云）

    def _filter_headers(self):
        """写入筛选可选的列：成品表表头 → 模板表头 → 已配的映射列。"""
        sheet = self.cmb_src_sheet.currentText().strip()
        for path in ((self.last_result or {}).get("output_xlsx") or "",
                     self.ed_template.text().strip()):
            if not (path and sheet and os.path.exists(path)):
                continue
            try:
                cols = self._read_header(path, sheet)
            except Exception as e:
                self._log(f"读表头失败（{os.path.basename(path)}）: {e}")
                continue
            if cols:
                return cols
        cols = [self._cell_text(self.tbl_detail, r, 0)
                for r in range(self.tbl_detail.rowCount())]
        return [c for c in cols if c]

    def _on_edit_push_filter(self):
        headers = self._filter_headers()
        dlg = PushFilterDialog(self._push_filter, headers, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        self._push_filter = dlg.values()
        self._refresh_push_filter_label()
        import row_filter as rf
        self._log("写入筛选已更新：" + rf.summary_text(self._push_filter))

    def _refresh_push_filter_label(self):
        try:
            import row_filter as rf
            txt = rf.summary_text(self._push_filter)
            on = rf.is_enabled(self._push_filter)
        except Exception as e:
            txt, on = f"（读取失败：{e}）", False
        self.lbl_push_filter.setText(txt)
        self.lbl_push_filter.setStyleSheet(
            "color:#0a7d32;" if on else "color:#888;")

    def _headers_for_compare(self):
        """给字段对照用的表头：成品表 → 模板 → 界面上已配的列。"""
        sheet = self.cmb_src_sheet.currentText().strip()
        out_path = (self.last_result or {}).get("output_xlsx") or ""
        tpl_path = self.ed_template.text().strip()
        for path, tag in ((out_path, "成品表"), (tpl_path, "模板")):
            if not (path and os.path.exists(path) and sheet):
                continue
            # 成品由 XML 引擎写时公式没有计算结果，样本值读出来是空 →
            # 「需新建」列的类型会被判成文本。这里只提示不重算
            # （重算要开 Excel，几十秒，卡界面没法接受）。
            try:
                import xlsx_recalc
                miss = xlsx_recalc.count_formula_no_cache(path)
                if miss:
                    self._log(
                        f"提示：{tag}里有 {miss} 个公式格子还没有计算结果"
                        f"（程序直写 XML 时只写公式不写值），这些列的类型推断"
                        f"和值都是空的。上传一次明道云会自动重算，之后导出的"
                        f"对照表就准了。")
            except Exception:
                pass
            try:
                headers, samples = self._read_header_samples(path, sheet)
            except Exception as e:
                self._log(f"读{tag}表头失败：{e}")
                continue
            if headers:
                return headers, samples, f"{tag}[{sheet}]"
        cols = [self._cell_text(self.tbl_detail, r, 0)
                for r in range(self.tbl_detail.rowCount())]
        cols = [c for c in cols if c]
        return cols, {}, "界面上已配的列"

    def _offer_open(self, title, path, text=""):
        """导出完成后给个「打开文件 / 打开文件夹」的选择。"""
        box = QMessageBox(self)
        box.setWindowTitle(title)
        box.setText(text or "已生成：")
        box.setInformativeText(path)
        b_open = box.addButton("打开文件", QMessageBox.ButtonRole.AcceptRole)
        b_dir = box.addButton("打开文件夹", QMessageBox.ButtonRole.ActionRole)
        box.addButton("关闭", QMessageBox.ButtonRole.RejectRole)
        box.exec()
        hit = box.clickedButton()
        try:
            if hit is b_open:
                os.startfile(path)
            elif hit is b_dir:
                os.startfile(os.path.dirname(path))
        except Exception as e:
            self._log(f"打开失败：{e}")

    def _on_export_compare(self):
        """导出「Excel 列 ↔ 明道云字段」对照表（只读，不改表结构）。"""
        headers, samples, src = self._headers_for_compare()
        if not headers:
            QMessageBox.warning(
                self, "提示",
                "没读到表头。\n\n"
                "先选好「源Sheet」并「开始处理」生成一次成品，\n"
                "或者点「从 Excel 选列…」挑一个文件；\n"
                "也可以先把列加进下面的映射表再导出。")
            return

        worksheet_id = self._ws_id()
        col_map = self._current_col_map()
        need_load = not self._ws_fields
        cfg = None
        if need_load:
            if not self._check_md_auth():
                return
            if not worksheet_id:
                QMessageBox.warning(
                    self, "提示",
                    "请先「加载工作表」选好目标工作表，"
                    "或直接在手填框里填 worksheetID")
                return
            cfg = self._md_client_cfg()
            self._md_log_auth_source(cfg)

        ws_name = self.cmb_ws.currentText().strip() or worksheet_id or "工作表"
        out = os.path.join(
            self._export_dir(),
            f"字段对照-{self._safe_name(ws_name)}-"
            f"{datetime.now().strftime('%Y%m%d-%H%M%S')}.xlsx")

        def job(log, progress):
            import md_compare as mcmp
            fields = self._ws_fields
            if need_load:
                from mingdao_push import make_client
                md = make_client(cfg)
                fields = md.get_worksheet_fields(worksheet_id, refresh=True)
                log(f"已读取工作表字段 {len(fields)} 个")
            res = mcmp.compare_rows(headers, fields, col_map=col_map,
                                    samples=samples)
            log(mcmp.summarize(res))
            meta = {
                "summary": mcmp.summarize(res),
                "task": os.path.basename(getattr(self, "task_path", "") or ""),
                "worksheet": ws_name,
                "worksheet_id": worksheet_id,
                "source": src,
                "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            mcmp.write_compare_xlsx(out, res, fields, meta=meta)
            return {"path": out, "res": res, "fields": fields}

        def done(r):
            self.progress.setValue(0)
            self._ws_fields = r["fields"]
            self._refresh_field_combos()
            c = r["res"]["counts"]
            self._log(f"字段对照表已导出：{r['path']}")
            self._offer_open(
                "字段对照表已导出", r["path"],
                f"共 {len(r['res']['rows'])} 列：已有 {c['已有']}、"
                f"需新建 {c['需新建']}、手工指定 {c['手工指定']}")

        self._run_worker(job, "导出字段对照表", done=done)

    def _on_export_md_rows(self):
        """把目标工作表的数据全量下载成 xlsx（只读）。"""
        if not self._check_md_auth():
            return
        worksheet_id = self._ws_id()
        if not worksheet_id:
            QMessageBox.warning(
                self, "提示",
                "请先「加载工作表」选好目标工作表，或直接填 worksheetID")
            return
        cfg = self._md_client_cfg()
        self._md_log_auth_source(cfg)
        ws_name = self.cmb_ws.currentText().strip() or worksheet_id
        out = os.path.join(
            self._export_dir(),
            f"明道云数据-{self._safe_name(ws_name)}-"
            f"{datetime.now().strftime('%Y%m%d-%H%M%S')}.xlsx")

        def job(log, progress):
            import md_compare as mcmp
            from mingdao_push import make_client
            md = make_client(cfg)
            fields = md.get_worksheet_fields(worksheet_id, refresh=True)
            log(f"工作表 {worksheet_id}：{len(fields)} 个字段，开始分页下载…")
            n, path = mcmp.export_rows_xlsx(md, worksheet_id, out,
                                            fields=fields, log=log,
                                            progress=progress)
            return {"n": n, "path": path, "fields": fields}

        def done(r):
            self.progress.setValue(0)
            self._ws_fields = r["fields"]
            self._refresh_field_combos()
            self._log(f"已下载 {r['n']} 行 → {r['path']}")
            self._offer_open("下载完成", r["path"],
                             f"已下载 {r['n']} 行，共 {len(r['fields'])} 个字段")

        self._run_worker(job, "下载明道云数据", done=done)

    def _sync_del_toggled(self, on):
        """一致模式没勾时，把「最多删 / 彻底删除」置灰，免得以为已经生效。"""
        for name in ("sp_sync_ratio", "ck_sync_thorough"):
            w = getattr(self, name, None)
            if w is not None:
                w.setEnabled(bool(on))

    def _on_auto_match_cols(self):
        """按成品表（或模板）的表头，自动对上明道云字段名。"""
        sheet = self.cmb_src_sheet.currentText().strip()
        if not sheet:
            QMessageBox.warning(self, "提示", "请先选择「源Sheet」")
            return

        headers, src = [], ""
        out_path = (self.last_result or {}).get("output_xlsx") or ""
        tpl_path = self.ed_template.text().strip()
        for path, tag in ((out_path, "成品表"), (tpl_path, "模板")):
            if not path or not os.path.exists(path):
                continue
            try:
                h = self._read_header(path, sheet)
            except Exception as e:
                self._log(f"读{tag}表头失败：{e}")
                continue
            if h:
                headers, src = h, tag
                break
        if not headers:
            QMessageBox.warning(
                self, "提示",
                f"没能读出 [{sheet}] 的表头。\n"
                "先「开始处理」生成一次成品，或在模板的这张 sheet 第 1 行写好表头。")
            return

        self._log(f"从{src}[{sheet}]读到 {len(headers)} 个表头："
                  + "、".join(headers[:12]) + ("…" if len(headers) > 12 else ""))
        if self._ws_fields:
            self._apply_auto_match(headers)
            return

        # 字段还没加载：顺手拉一次再匹配
        if not self._check_md_auth():
            return
        worksheet_id = self._ws_id()
        if not worksheet_id:
            QMessageBox.warning(
                self, "提示", "请先在「目标工作表」里选好工作表（或手填 ID）")
            return
        cfg = self._md_client_cfg()
        self._md_log_auth_source(cfg)

        def job(log, progress):
            from mingdao_push import make_client
            md = make_client(cfg)
            fields = md.get_worksheet_fields(worksheet_id, refresh=True)
            log(f"已加载 {len(fields)} 个字段，开始按表头匹配…")
            return fields

        def done(fields):
            self._ws_fields = fields
            self._refresh_field_combos()
            self._apply_auto_match(headers)

        self._run_worker(job, "加载字段并匹配", done=done)

    def _on_pick_excel_cols(self):
        """打开一个 Excel，勾选要上传的列 → 直接生成映射行（不用手打列名）。"""
        start_dir = ""
        for p in ((self.last_result or {}).get("output_xlsx") or "",
                  self.ed_template.text().strip(),
                  getattr(self, "ed_output_dir", None)
                  and self.ed_output_dir.text().strip()):
            if p and os.path.exists(p):
                start_dir = p
                break
        path, _ = QFileDialog.getOpenFileName(
            self, "选择要读取列的 Excel", start_dir or "",
            "Excel 文件 (*.xlsx *.xlsm);;所有文件 (*.*)")
        if not path:
            return

        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
            try:
                sheets = list(wb.sheetnames)
            finally:
                wb.close()
        except Exception as e:
            QMessageBox.critical(self, "读取失败", f"{path}\n\n{e}")
            return
        if not sheets:
            QMessageBox.warning(self, "提示", "这个文件里没有工作表")
            return

        sheet = sheets[0]
        if len(sheets) > 1:
            cur = self.cmb_src_sheet.currentText().strip()
            idx = sheets.index(cur) if cur in sheets else 0
            sheet, ok = QInputDialog.getItem(
                self, "选择工作表", "从哪一页读表头：", sheets, idx, False)
            if not ok:
                return

        try:
            cells = self._read_header_cells(path, sheet)
        except Exception as e:
            QMessageBox.critical(self, "读取失败", str(e))
            return
        headers = [n for _l, n in cells]
        if not headers:
            QMessageBox.warning(
                self, "提示", f"[{sheet}] 第 1 行没读到表头（要按列名对字段）")
            return

        cur_cols = [self._cell_text(self.tbl_detail, r, 0)
                    for r in range(self.tbl_detail.rowCount())]
        cur_cols = [c for c in cur_cols if c]
        dlg = ColumnPicker(
            self, headers, checked=cur_cols or None, cells=cells,
            source=f"{os.path.basename(path)} → {sheet}（{len(headers)} 列）")
        if not dlg.exec():
            return
        picked = dlg.picked()
        if not picked:
            QMessageBox.information(self, "提示", "没有勾选任何列")
            return

        # 表头从哪一页读的，上传就该用哪一页
        if sheet in (self._template_sheets or []):
            self.cmb_src_sheet.setCurrentText(sheet)
        elif self.cmb_src_sheet.currentText().strip() != sheet:
            self._log(f"注意：表头取自 [{sheet}]，而源Sheet 选的是 "
                      f"[{self.cmb_src_sheet.currentText().strip()}]，"
                      f"两者要一致才能读到数据")

        self._apply_auto_match(picked)
        self._log(f"已按勾选的 {len(picked)} 列生成映射（只上传这几列）："
                  + "、".join(picked[:12])
                  + ("…" if len(picked) > 12 else ""))

    def _apply_auto_match(self, headers):
        import md_field_match as mfm
        if not self._ws_fields:
            # 字段还没加载：照样把列铺出来，勾了「自动新建」就照列名建
            self.tbl_detail.setRowCount(0)
            for h in headers:
                self._add_detail_row(h, "")
            self._log(f"还没有加载明道云字段，先把 {len(headers)} 列铺出来。"
                      "点「重新加载字段」可自动对上；勾了「缺少的字段自动新建」"
                      "则按列名新建。")
            return
        # 列名可能写成「表头名@列字母」（重名列钉住具体一列），
        # 对明道云字段时要用去掉 @ 的原名去对
        bases = [self._col_base(h) for h in headers]
        res = mfm.auto_match(bases, self._ws_fields)
        self.tbl_detail.setRowCount(0)
        for h in headers:
            self._add_detail_row(h, res["map"].get(self._col_base(h), ""))
        self._log(mfm.summarize(res))
        key_cid = self.ed_md_key_field.text().strip()
        rows = [s for s, cid, _n, _h in res["matched"] if cid == key_cid]
        if key_cid and rows:
            self._log(f"关键字段（判重）对应源列：{rows[0]}")
        elif key_cid:
            self._log("提示：关键字段没有对上任何一列，需要手工在下拉里选一下")
        if res["unmatched"]:
            if self.ck_auto_create.isChecked():
                self._log(f"{len(res['unmatched'])} 列明道云上没有同名字段，"
                          f"上传时会自动新建："
                          + "、".join(res["unmatched"][:10]))
            else:
                self._log(f"还有 {len(res['unmatched'])} 列没对上，"
                          f"手工在下拉里选即可（或勾上「缺少的字段自动新建」）："
                          + "、".join(res["unmatched"][:10]))

    def _apply_pull_ui(self):
        """「回拉比对」没勾时，后面的匹配/并入设置全部灰掉（不生效）。"""
        if not hasattr(self, "ck_pre_pull"):
            return
        on = self.ck_pre_pull.isChecked()
        for w in (getattr(self, "ck_pre", None),
                  getattr(self, "ck_pre_at_push", None),
                  getattr(self, "ed_pre_match", None),
                  getattr(self, "cmb_pre_field", None),
                  getattr(self, "ed_pre_manual", None),
                  getattr(self, "ck_pre_extra", None),
                  getattr(self, "cmb_pre_onerr", None)):
            if w is not None:
                w.setEnabled(on)

    def _on_pre_filter_toggle(self, *_):
        """勾上「比对剔除」就把「并入多出字段」也勾上——多数人两个都要，
        取消勾选则保持用户自己的选择，不做反向联动。"""
        if self.ck_pre.isChecked() and not self.ck_pre_extra.isChecked():
            self.ck_pre_extra.setChecked(True)

    def _on_pull_toggle(self, *_):
        self._apply_pull_ui()

    def _refresh_field_combos(self):
        """工作表字段加载/切换后，刷新所有「明道云字段」下拉的选项。"""
        for tbl, col in ((self.tbl_fields, 2), (self.tbl_detail, 1)):
            for r in range(tbl.rowCount()):
                cmb = tbl.cellWidget(r, col)
                if not isinstance(cmb, QComboBox):
                    continue
                cur = cmb.currentData() or cmb.currentText()
                cmb.clear()
                for f in self._ws_fields:
                    cmb.addItem(f"{f['name']}（{f['control_id']}）",
                                userData=f["control_id"])
                # 原来是空映射就保持空：clear 之后 currentIndex 会回到 0，
                # 不显式清掉就会把「没选字段」悄悄变成第一个字段
                self._select_cid(cmb, cur if cur else None)
        for cmb in (self.cmb_key_field, self.cmb_pre_field):
            cur = cmb.currentData() or self.ed_md_key_field.text()
            cmb.clear()
            for f in self._ws_fields:
                cmb.addItem(f"{f['name']}（{f['control_id']}）",
                            userData=f["control_id"])
            if cur:
                i = cmb.findData(cur)
                if i >= 0:
                    cmb.setCurrentIndex(i)

    def _on_fill_fields_from_output(self):
        """从成品表第一个写入 sheet 读表头，自动生成汇总字段行（值留空）。"""
        if not self.last_result:
            QMessageBox.warning(self, "提示", "请先「开始处理」生成成品")
            return
        sheet = self._write_cell_text(0, 0) if self.tbl_write.rowCount() else ""
        if not sheet:
            QMessageBox.warning(self, "提示", "请先在③里配置写入 Sheet")
            return
        try:
            import openpyxl
            wb = openpyxl.load_workbook(self.last_result["output_xlsx"],
                                        read_only=True)
            ws = wb[sheet]
            hdr = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))
                   if c.value]
            wb.close()
        except Exception as e:
            QMessageBox.warning(self, "提示", f"读表头失败：{e}")
            return
        self.tbl_fields.setRowCount(0)
        for name in hdr:
            self._add_field_row(str(name), "", "")
        self._log(f"已从 [{sheet}] 读入 {len(hdr)} 个表头，请为要上传的字段选明道云字段")

    # ---------------- 定时任务

    def _build_notify_group(self):
        """⑦ 执行结果通知：托盘气泡 / 失败常驻窗口 / 独立企业微信机器人。"""
        n = notify.norm(self.cfg.get("notify"))
        box = QGroupBox("⑦ 执行结果通知")
        lay = QVBoxLayout(box)

        # --- 系统托盘气泡
        tray_box = QGroupBox("系统托盘（任务栏右下角）气泡通知")
        tlay = QVBoxLayout(tray_box)
        self.ck_tray_on = QCheckBox("任务跑完弹一条通知（不弹对话框、不打断操作）")
        self.ck_tray_on.setChecked(bool(n["tray"].get("enabled")))
        tlay.addWidget(self.ck_tray_on)
        row = QHBoxLayout()
        self.ck_tray_ok = QCheckBox("成功时")
        self.ck_tray_fail = QCheckBox("失败时")
        self.ck_tray_skip = QCheckBox("跳过时")
        for c, k in ((self.ck_tray_ok, "on_ok"), (self.ck_tray_fail, "on_failed"),
                     (self.ck_tray_skip, "on_skipped")):
            c.setChecked(bool(n["tray"].get(k)))
            row.addWidget(c)
        row.addStretch(1)
        tlay.addLayout(row)
        self.ck_tray_close = QCheckBox(
            "点窗口 ✕ 时收进托盘（默认开启；取消则关窗直接退出）")
        self.ck_tray_close.setChecked(bool(n["tray"].get("close_to_tray")))
        tlay.addWidget(self.ck_tray_close)
        lay.addWidget(tray_box)

        # --- 失败常驻
        fbox = QGroupBox("失败常驻通知")
        flay = QVBoxLayout(fbox)
        self.ck_failpop = QCheckBox(
            "任务失败时弹常驻通知（置顶、不会自动消失，点 ✕ 才关）")
        self.ck_failpop.setChecked(bool(n["failure_window"].get("enabled")))
        flay.addWidget(self.ck_failpop)
        self.ck_failpop_log = QCheckBox(
            "关闭常驻通知时，把本次完整日志输出到 logs 目录（方便事后排查）")
        self.ck_failpop_log.setChecked(bool(n["failure_window"].get("write_log")))
        flay.addWidget(self.ck_failpop_log)
        lay.addWidget(fbox)

        # --- 结果通知：独立的企业微信机器人
        rbox = QGroupBox("结果通知（单独的企业微信机器人）")
        rform = QFormLayout(rbox)
        self.ck_res_on = QCheckBox(
            "任务跑完发送执行结果（可以和⑤里的机器人不是同一个）")
        self.ck_res_on.setChecked(bool(n["wecom"].get("enabled")))
        rform.addRow(self.ck_res_on)

        row = QHBoxLayout()
        self.ed_res_key = QLineEdit(n["wecom"].get("key") or "")
        self.ed_res_key.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_res_key.setPlaceholderText("结果通知机器人的 webhook key")
        self.ck_res_show = QCheckBox("显示")
        self.ck_res_show.toggled.connect(
            lambda c: self.ed_res_key.setEchoMode(
                QLineEdit.EchoMode.Normal if c else QLineEdit.EchoMode.Password))
        row.addWidget(self.ed_res_key)
        row.addWidget(self.ck_res_show)
        rform.addRow("Key:", row)

        row = QHBoxLayout()
        self.ck_res_ok = QCheckBox("成功")
        self.ck_res_fail = QCheckBox("失败")
        self.ck_res_skip = QCheckBox("跳过")
        for c, k in ((self.ck_res_ok, "on_ok"), (self.ck_res_fail, "on_failed"),
                     (self.ck_res_skip, "on_skipped")):
            c.setChecked(bool(n["wecom"].get(k)))
            row.addWidget(c)
        row.addStretch(1)
        rform.addRow("通知时机:", row)

        self.ed_res_title = QLineEdit(n["wecom"].get("title") or "")
        self.ed_res_title.setPlaceholderText("消息标题前缀，如 装机清零通报")
        rform.addRow("标题:", self.ed_res_title)

        self.txt_res_text = QTextEdit()
        self.txt_res_text.setMaximumHeight(96)
        self.txt_res_text.setPlainText(n["wecom"].get("text") or DEFAULT_NOTIFY_TEXT)
        self.txt_res_text.setToolTip(
            "占位符：{title} {task} {status} {mark} {time} {duration} "
            "{rows} {images} {output} {error} {detail}")
        rform.addRow("正文模板:", self.txt_res_text)

        row = QHBoxLayout()
        self.btn_res_test = QPushButton("发送测试消息")
        self.btn_res_test.clicked.connect(self._on_test_result_notify)
        self.btn_res_tpl = QPushButton("恢复默认模板")
        self.btn_res_tpl.clicked.connect(self._on_reset_tpl)
        row.addWidget(self.btn_res_test)
        row.addWidget(self.btn_res_tpl)
        row.addStretch(1)
        rform.addRow("", row)

        rform.addRow("", QLabel(
            f"<span style='color:#666'>失败日志目录：{notify.LOGS_DIR}</span>"))
        lay.addWidget(rbox)
        return box

    def _build_app_group(self):
        """⑧ 程序设置：防休眠 / 程序锁 / 单实例 / ✕ 行为。"""
        box = QGroupBox("⑧ 程序设置（防休眠 / 程序锁 / 单实例）")
        lay = QVBoxLayout(box)
        ps = app_settings.prevent_sleep()

        self.ck_sleep = QCheckBox(
            "执行任务时阻止系统休眠（定时跑的时候不会睡过去导致卡住）")
        self.ck_sleep.setChecked(ps["enabled"])
        self.ck_sleep.toggled.connect(self._on_toggle_sleep)
        lay.addWidget(self.ck_sleep)

        self.ck_keep_display = QCheckBox(
            "连显示器也不关（更保险，但屏幕会一直亮）")
        self.ck_keep_display.setChecked(ps["keep_display"])
        self.ck_keep_display.setEnabled(ps["enabled"])
        self.ck_keep_display.toggled.connect(self._on_toggle_keep_display)
        lay.addWidget(self.ck_keep_display)

        row = QHBoxLayout()
        self.ck_lock = QCheckBox("程序锁（启动时要输密码）")
        self.ck_lock.setChecked(app_settings.lock_enabled())
        self.ck_lock.toggled.connect(self._on_toggle_lock)
        row.addWidget(self.ck_lock)
        self.btn_pwd = QPushButton("设置/修改密码…")
        self.btn_pwd.clicked.connect(self._on_change_password)
        row.addWidget(self.btn_pwd)
        row.addStretch(1)
        lay.addLayout(row)

        self.lbl_lock_status = QLabel("")
        self.lbl_lock_status.setStyleSheet("color:#666")
        lay.addWidget(self.lbl_lock_status)
        self._refresh_lock_label()

        # ---- 本任务的配置锁（和上面那个「程序锁」不是一回事：
        #      程序锁管「谁能开这个程序」，这里管「这个任务文件能不能被改」）
        lay.addWidget(QLabel(
            "<b>本任务配置锁</b>"
            "<span style='color:#666'>（只保护当前这个 .task.json："
            "锁上后界面只读，定时/后台照跑）</span>"))
        self.lbl_task_lock = QLabel("")
        self.lbl_task_lock.setWordWrap(True)
        lay.addWidget(self.lbl_task_lock)
        row_lock = QHBoxLayout()
        self.btn_task_pwd = QPushButton("改密码…")
        self.btn_task_pwd.setToolTip("给这个任务换一个密码（旧密码立即失效）")
        self.btn_task_pwd.clicked.connect(self._on_task_change_pwd)
        self.btn_task_unlock_off = QPushButton("取消锁…")
        self.btn_task_unlock_off.setToolTip("把密码锁去掉，这个任务又能被随手改")
        self.btn_task_unlock_off.clicked.connect(self._on_task_clear_lock)
        row_lock.addWidget(self.btn_task_pwd)
        row_lock.addWidget(self.btn_task_unlock_off)
        row_lock.addStretch(1)
        lay.addLayout(row_lock)
        self._refresh_task_lock_label()

        lay.addWidget(QLabel(
            "<span style='color:#666'>· 只能运行一个程序：再次双击会切到已开的窗口"
            "（不会开出第二个）<br>"
            "· 右上角 ✕ = 收进托盘，定时任务继续跑；托盘右键「退出」才真退出<br>"
            "· 双击托盘图标 = 回到主界面<br>"
            f"· 程序设置文件：{app_settings.SETTINGS_PATH}</span>"))
        return box

    # ---------------- ⑨ 抓取（接口取数 → 源表）

    # ---------------- ⑩ 站点登录（报表平台共用会话）

    def _build_site_login_group(self):
        """⑩ 站点登录：登录一次（账号 + 密码 + 短信码），全软件共用这个会话。

        为什么不在每个抓取项里各配一份账号：会话是站点级的，同一账号
        登录两次只会互相把会话顶掉。这里存一份，抓取项里选站点就行。
        账号/密码/会话都存 site_sessions.json，重开程序原样回显；
        换电脑的备份/移植也会带上（Cookie 在新机器多半要重新登一次）。
        """
        box = QGroupBox("⑩ 站点登录（内网报表平台，登录一次全软件共用）")
        lay = QVBoxLayout(box)

        r0 = QHBoxLayout()
        r0.addWidget(QLabel("站点地址："))
        self.ed_site_base = QLineEdit()
        self.ed_site_base.setPlaceholderText("http://report.example.com:8999")
        r0.addWidget(self.ed_site_base, 1)
        lay.addLayout(r0)

        r1 = QHBoxLayout()
        r1.addWidget(QLabel("账号："))
        self.ed_site_user = QLineEdit()
        self.ed_site_user.setPlaceholderText("登录账号")
        r1.addWidget(self.ed_site_user, 1)
        r1.addWidget(QLabel("密码："))
        self.ed_site_pwd = QLineEdit()
        self.ed_site_pwd.setEchoMode(QLineEdit.EchoMode.Password)
        r1.addWidget(self.ed_site_pwd, 1)
        lay.addLayout(r1)

        r2 = QHBoxLayout()
        self.btn_site_sms = QPushButton("获取验证码")
        self.btn_site_sms.setToolTip(
            "先填好账号密码再点。验证码发到注册手机，60 秒内不能重复发。")
        self.btn_site_sms.clicked.connect(self._on_site_send_sms)
        r2.addWidget(self.btn_site_sms)
        r2.addWidget(QLabel("短信码："))
        self.ed_site_vcode = QLineEdit()
        self.ed_site_vcode.setPlaceholderText("收到短信后填这里")
        self.ed_site_vcode.setFixedWidth(150)
        r2.addWidget(self.ed_site_vcode)
        self.btn_site_login = QPushButton("登 录")
        self.btn_site_login.setToolTip(
            "登录成功后所有选了这个站点的抓取项都自动带上会话。")
        self.btn_site_login.clicked.connect(self._on_site_login)
        r2.addWidget(self.btn_site_login)
        self.lbl_site_status = QLabel("")
        self.lbl_site_status.setStyleSheet("color:#666")
        r2.addWidget(self.lbl_site_status, 1)
        lay.addLayout(r2)

        lay.addWidget(QLabel(
            "<span style='color:#666'>登录成功后，「抓取」里的抓取项把"
            "<b>站点会话</b>选成这个地址，请求就自动带上登录会话。<br>"
            "短会话过期（约 30 分钟无操作）程序会自动续票，不用你管；"
            "<b>大票根也过期时</b>抓取会失败并走失败提醒，回这里重新登录一次即可。</span>"))

        self._site_worker = None
        self._fill_site_login()
        return box

    def _fill_site_login(self):
        """回显已保存的账号密码（重开程序要能原样回显 —— 用户定的规矩）。"""
        if not hasattr(self, "ed_site_base"):
            return
        sites = site_login.load_sites()
        if not sites:
            self.lbl_site_status.setText("未登录")
            return
        # 多个站点时优先显示已登录的那个（没登录的账号密码也回显，但别
        # 顶掉正用着的会话）；都没有就取最后配置的一个
        logged = {h: e for h, e in sites.items() if e.get("cookies")}
        host, ent = next(iter((logged or sites).items())) if logged else \
            list(sites.items())[-1]
        self.ed_site_base.setText(ent.get("base") or ("http://" + host))
        self.ed_site_user.setText(ent.get("username") or "")
        self.ed_site_pwd.setText(site_login._decode_pwd(ent))
        when = ent.get("login_time") or ""
        if ent.get("cookies"):
            self.lbl_site_status.setText(
                f"上次登录：{when}（掉了会自动提醒重新登录）")
        else:
            self.lbl_site_status.setText("还没登录过")

    def _on_site_send_sms(self):
        base = self.ed_site_base.text().strip()
        user = self.ed_site_user.text().strip()
        pwd = self.ed_site_pwd.text()
        if not base or not user or not pwd:
            QMessageBox.warning(self, "站点登录", "先填站点地址、账号和密码")
            return
        self.btn_site_sms.setEnabled(False)
        self._log(f"站点登录：给 {user} 发短信验证码…")

        def job(log, progress):
            # 账号密码在发验证码那一刻就落盘（填了就能存，登录成败不丢）
            site_login.save_credentials(base, user, pwd)
            return site_login.send_sms(base, user, pwd)

        w = Worker(job, self)
        w.log.connect(self._log)
        w.finished_ok.connect(self._on_site_sms_done)
        w.failed.connect(self._on_site_op_fail)
        w.finished.connect(lambda: self.btn_site_sms.setEnabled(True))
        self._site_worker = w
        w.start()

    def _on_site_sms_done(self, res):
        ok, msg = res
        self._log(("✔ " if ok else "✘ ") + msg)
        self.lbl_site_status.setText(msg)

    def _on_site_login(self):
        base = self.ed_site_base.text().strip()
        user = self.ed_site_user.text().strip()
        pwd = self.ed_site_pwd.text()
        vcode = self.ed_site_vcode.text().strip()
        if not base or not user or not pwd or not vcode:
            QMessageBox.warning(self, "站点登录",
                                "站点地址、账号、密码、短信码都要填")
            return
        self.btn_site_login.setEnabled(False)
        self._log("站点登录：提交登录…")

        def job(log, progress):
            return site_login.login(base, user, pwd, vcode)

        w = Worker(job, self)
        w.log.connect(self._log)
        w.finished_ok.connect(self._on_site_login_ok)
        w.failed.connect(self._on_site_op_fail)
        w.finished.connect(lambda: self.btn_site_login.setEnabled(True))
        self._site_worker = w
        w.start()

    def _on_site_login_ok(self, entry):
        entry = entry or {}
        self._log(f"✔ 站点登录成功：{entry.get('base', '')}（会话已保存，"
                  f"抓取项里把「站点会话」选成这个地址就能用）")
        self.lbl_site_status.setText(
            f"已登录（{entry.get('username', '')}，{entry.get('login_time', '')}）")
        self.ed_site_vcode.clear()
        self._refresh_site_choices()

    def _on_site_op_fail(self, tb):
        lines = [ln for ln in str(tb).strip().splitlines() if ln.strip()]
        msg = lines[-1] if lines else "未知错误"
        self._log(f"✘ 站点登录操作失败：{msg}")
        QMessageBox.warning(self, "站点登录", msg)

    def _refresh_site_choices(self, keep=None):
        """抓取项「站点会话」下拉的候选：已登录过的站点 +（不使用）。"""
        if not hasattr(self, "cmb_fetch_site"):
            return
        cur = keep if keep is not None else self.cmb_fetch_site.currentText()
        self.cmb_fetch_site.blockSignals(True)
        try:
            self.cmb_fetch_site.clear()
            self.cmb_fetch_site.addItem("（不使用）", "")
            for host, ent in sorted(site_login.load_sites().items()):
                mark = "" if ent.get("cookies") else "（未登录）"
                self.cmb_fetch_site.addItem(host + mark, ent.get("base") or host)
            idx = self.cmb_fetch_site.findText(cur)
            if idx >= 0:
                self.cmb_fetch_site.setCurrentIndex(idx)
            else:
                self.cmb_fetch_site.setEditText(cur)
        finally:
            self.cmb_fetch_site.blockSignals(False)

    def _fill_begin(self):
        """开始回填：这期间界面控件的任何变化都不许写回配置。

        为什么要计数而不是一个布尔标记：回填过程中会间接触发别的回填
        （改名字 → 刷新列表那一行 → 内部也要保护一次）。布尔的话内层一收尾
        就把外层保护关掉了，接着填「每页条数」「月初按上月算」这几个控件
        时，`_on_fetch_detail_changed` 会当成用户在改，拿界面上的旧默认值
        （0 / 不勾）覆盖掉配置 —— 这就是用户反馈的「每页 500、自动日期每次
        重新加载都变回默认，保存也没用」。
        """
        self._fetch_fill_depth = getattr(self, "_fetch_fill_depth", 0) + 1
        self._fetch_filling = True

    def _fill_end(self):
        self._fetch_fill_depth = max(0,
                                     getattr(self, "_fetch_fill_depth", 0) - 1)
        self._fetch_filling = self._fetch_fill_depth > 0

    def _build_fetch_group(self):
        """⑨ 抓取：一个任务可以配多个表，按顺序下载，各自存成自己的文件。

        为什么做成「列表 + 下面编辑选中项」：四个表就是四组接口地址和参数，
        全平铺在一页里根本看不清。列表一行一个表，点谁改谁。
        """
        box = QGroupBox("⑨ 接口抓取（JSON → 源表，可配多个表）")
        lay = QVBoxLayout(box)

        fcfg = fetch_json.norm_cfg(self.cfg)
        self._fetch_filling = False
        # 回填保护用**计数**（见 _fill_begin/_fill_end）：回填中途会嵌套触发
        # 别的回填函数，布尔标记会被内层提前关掉，导致后面的控件（每页条数、
        # 月初开关）拿「还没填的默认值」把配置覆盖回去。
        self._fetch_fill_depth = 0
        self._fetch_sel = 0
        self._fetch_last = {}          # 序号 -> "✔ 20 行 × 89 列"
        self._fetch_worker = None
        self._fetch_items = [fetch_json.norm_item(i) for i in fcfg["items"]]
        if not self._fetch_items:
            self._fetch_items = [fetch_json.norm_item({})]

        # ---- 总开关
        row = QHBoxLayout()
        self.ck_fetch_on = QCheckBox(
            "启用抓取（关掉 = 直接扫描 ① 里的源文件 / 文件夹）")
        self.ck_fetch_on.setChecked(fcfg["enabled"])
        self.ck_fetch_on.toggled.connect(self._apply_fetch_ui)
        row.addWidget(self.ck_fetch_on)
        self.ck_fetch_fail = QCheckBox(
            "有表抓不到就算任务失败（触发微信失败提醒）")
        self.ck_fetch_fail.setChecked(fcfg["fail_task"])
        self.ck_fetch_fail.setToolTip(
            "勾上：任何一个表失败 → 整个任务失败、不再往下生成表格，并推送失败提醒\n"
            "不勾：失败的跳过，用 ① 里已有的旧文件继续跑（有风险，慎用）")
        row.addWidget(self.ck_fetch_fail)
        row.addStretch(1)
        lay.addLayout(row)

        # ---- 保存目录
        drow = QHBoxLayout()
        drow.addWidget(QLabel("下载到："))
        self.ed_fetch_dir = QLineEdit(fcfg["save_dir"])
        self.ed_fetch_dir.setPlaceholderText(
            "留空 = 用 ① 里的源文件文件夹（推荐两边指同一个目录）")
        drow.addWidget(self.ed_fetch_dir, 1)
        btn_dir = QPushButton("选择…")
        btn_dir.clicked.connect(self._on_pick_fetch_dir)
        drow.addWidget(btn_dir)
        lay.addLayout(drow)

        self.lbl_fetch_hint = QLabel("")
        self.lbl_fetch_hint.setWordWrap(True)
        lay.addWidget(self.lbl_fetch_hint)

        # ---- 抓取项列表（一个表一行）
        self.tbl_fetch = QTableWidget(0, 4)
        self.tbl_fetch.setHorizontalHeaderLabels(
            ["启用", "名称", "输出文件", "上次结果"])
        self.tbl_fetch.verticalHeader().setVisible(False)
        self.tbl_fetch.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_fetch.setSelectionMode(
            QAbstractItemView.SelectionMode.SingleSelection)
        self.tbl_fetch.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked
            | QAbstractItemView.EditTrigger.SelectedClicked
            | QAbstractItemView.EditTrigger.EditKeyPressed)
        _hh = self.tbl_fetch.horizontalHeader()
        _hh.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        self.tbl_fetch.setColumnWidth(0, 46)
        _hh.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        _hh.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        _hh.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_fetch.setMinimumHeight(84)
        self.tbl_fetch.setMaximumHeight(160)
        self.tbl_fetch.itemChanged.connect(self._on_fetch_item_edited)
        self.tbl_fetch.currentCellChanged.connect(self._on_fetch_sel_changed)
        lay.addWidget(self.tbl_fetch)

        # ---- 列表按钮
        brow = QHBoxLayout()
        for text, tip, fn in (
                ("＋ 添加表", "加一个抓取项（第四个源表就点这里）",
                 self._on_fetch_add),
                ("复制", "复制选中项（同一个接口换 reportid 时最快）",
                 self._on_fetch_dup),
                ("删除", "删掉选中项", self._on_fetch_del),
                ("↑", "上移（下载顺序）", lambda: self._on_fetch_move(-1)),
                ("↓", "下移（下载顺序）", lambda: self._on_fetch_move(1))):
            b = QPushButton(text)
            b.setToolTip(tip)
            b.clicked.connect(fn)
            brow.addWidget(b)
        brow.addStretch(1)
        lay.addLayout(brow)

        # ---- 选中项设置
        self.grp_fetch_item = QGroupBox("选中项设置")
        fm = QFormLayout(self.grp_fetch_item)

        self.ed_fetch_name = QLineEdit()
        self.ed_fetch_name.setPlaceholderText("如：装机工单 / 超5天 / 待归档")
        self.ed_fetch_name.editingFinished.connect(self._on_fetch_detail_changed)
        fm.addRow("名称：", self.ed_fetch_name)

        self.ed_fetch_save = QLineEdit()
        self.ed_fetch_save.setPlaceholderText(
            "留空 = 名称.xlsx；可用 {today} {now} {month} 让文件名带日期")
        self.ed_fetch_save.editingFinished.connect(self._on_fetch_detail_changed)
        fm.addRow("输出文件名：", self.ed_fetch_save)

        urow = QHBoxLayout()
        self.ed_fetch_url = QLineEdit()
        self.ed_fetch_url.setPlaceholderText(
            "http://eoms.example.com:11081/ServiceOpenFrame/gate")
        self.ed_fetch_url.editingFinished.connect(self._on_fetch_detail_changed)
        urow.addWidget(self.ed_fetch_url, 1)
        self.cmb_fetch_method = QComboBox()
        self.cmb_fetch_method.addItem("POST", "POST")
        self.cmb_fetch_method.addItem("GET", "GET")
        self.cmb_fetch_method.currentIndexChanged.connect(
            self._on_fetch_detail_changed)
        urow.addWidget(self.cmb_fetch_method)
        self.cmb_fetch_mode = QComboBox()
        self.cmb_fetch_mode.addItem("JSON body", "json")
        self.cmb_fetch_mode.addItem("表单", "form")
        self.cmb_fetch_mode.setToolTip(
            "JSON body = 请求体是一个 JSON（本项目 EOMS 接口用这个）\n"
            "表单 = x-www-form-urlencoded，键值对拼在 body 里")
        self.cmb_fetch_mode.currentIndexChanged.connect(
            self._on_fetch_detail_changed)
        urow.addWidget(self.cmb_fetch_mode)
        self.sp_fetch_to = QSpinBox()
        self.sp_fetch_to.setRange(5, 1800)
        self.sp_fetch_to.setSuffix(" 秒")
        self.sp_fetch_to.setToolTip("单次请求超时；数据量大就调大")
        self.sp_fetch_to.valueChanged.connect(self._on_fetch_detail_changed)
        urow.addWidget(self.sp_fetch_to)
        fm.addRow("接口地址：", urow)

        # 响应处理：这个地址回来的是「数据」还是「文件」。
        # 网页上点「导出」走的是另一条路：一次请求回整个 xlsx，服务端生成的，
        # 比按 page=1&limit=20000 翻 10 页再自己拼表快得多。
        self.cmb_fetch_resp = QComboBox()
        self.cmb_fetch_resp.addItem("接口数据（JSON，按需翻页）", "json")
        self.cmb_fetch_resp.addItem("文件下载（网页「导出」那条路）", "file")
        self.cmb_fetch_resp.setToolTip(
            "接口数据 = 这个地址回的是 JSON 数据（现在这套，按页取全再写成表格）\n"
            "文件下载 = 这个地址回的是**文件**（xlsx/zip），一次拿完，不翻页、\n"
            "           不解析、也不自己写表；存盘时自动改成上面「输出文件名」\n\n"
            "怎么找这个地址：网页上点「导出」，F12「网络」里那条真正下载文件的\n"
            "请求（名字里常带 download / export / toExcel），把地址和参数抄过来。")
        self.cmb_fetch_resp.currentIndexChanged.connect(
            self._on_fetch_resp_changed)
        fm.addRow("响应处理：", self.cmb_fetch_resp)

        # 站点会话：选「⑩ 站点登录」里登录好的站点，请求自动带 Cookie。
        # 可编辑下拉：已登录的站点都在候选里，也可以直接手敲一个地址。
        self.cmb_fetch_site = QComboBox()
        self.cmb_fetch_site.setEditable(True)
        self.cmb_fetch_site.setToolTip(
            "选了站点：发请求前自动带上「⑩ 站点登录」里登录好的会话，\n"
            "掉线自动续票；续不上（要重新登录）会在日志里提醒。\n"
            "留「（不使用）」= 原样发请求（适合 EOMS 网关这种用 app_key 的）")
        self.cmb_fetch_site.currentIndexChanged.connect(
            self._on_fetch_detail_changed)
        self.cmb_fetch_site.editTextChanged.connect(
            self._on_fetch_detail_changed)
        self._refresh_site_choices()
        fm.addRow("站点会话：", self.cmb_fetch_site)

        # 请求头
        self.tbl_fh = QTableWidget(0, 2)
        self.tbl_fh.setHorizontalHeaderLabels(["请求头 key", "值"])
        self._setup_pair_table(self.tbl_fh)
        fm.addRow("请求头：", self._pair_box(self.tbl_fh, "h", paste=True))
        fm.addRow("", QLabel(
            "<span style='color:#666'>EOMS 网关（…/ServiceOpenFrame/gate）"
            "要在请求头里带 <b>app_key / app_secret / method / v</b> 四行，"
            "左边是参数名、右边是值；<b>少一个都返回「请求失败」</b>。"
            "从 Postman 抄的话点「粘贴多行…」。<br>"
            "app_key 这类值<b>不要</b>写进「请求头 key」那列。</span>"))
        lay.addWidget(self.grp_fetch_item)

        # 参数（JSON body 的字段）
        # 请求体：上面配请求头，这里直接贴一整段 JSON（和 Postman 的 Body 一样）
        self.grp_fetch_params = QGroupBox("请求体 JSON（POST 的 body）")
        pv = QVBoxLayout(self.grp_fetch_params)
        self.txt_fetch_body = QPlainTextEdit()
        self.txt_fetch_body.setPlaceholderText(
            '{\n'
            '  "start": "0",\n'
            '  "limit": "20",\n'
            '  "reportId": "<报表编号>",\n'
            '  "city_name,=": "青岛",\n'
            '  "form_state,in": "运行中",\n'
            '  "ywsl_time": "{{本月首日}} 00:00~~{{现在:%Y-%m-%d %H:%M}}@@ @//minute/"\n'
            '}')
        self.txt_fetch_body.setMinimumHeight(132)
        self.txt_fetch_body.setMaximumHeight(260)
        self.txt_fetch_body.setLineWrapMode(
            QPlainTextEdit.LineWrapMode.NoWrap)
        _mono = QFont("Consolas")
        _mono.setStyleHint(QFont.StyleHint.Monospace)
        _mono.setPointSize(9)
        self.txt_fetch_body.setFont(_mono)
        self.txt_fetch_body.textChanged.connect(self._on_fetch_detail_changed)
        pv.addWidget(self.txt_fetch_body)

        prow = QHBoxLayout()
        b_tpl = QPushButton("导入模板…")
        b_tpl.setToolTip(
            "选一个 .json / .txt，把里面的请求模板整段贴进上面的框（换接口时用）；"
            "导入后会自动把时间/状态这类字段提取成「可变字段」")
        b_tpl.clicked.connect(self._on_fetch_import_template)
        prow.addWidget(b_tpl)
        b_fmt = QPushButton("格式化")
        b_fmt.setToolTip("把这段 JSON 缩进对齐（语法错了会提示，不会改坏内容）")
        b_fmt.clicked.connect(self._on_fetch_format_json)
        prow.addWidget(b_fmt)
        b_chk = QPushButton("校验")
        b_chk.setToolTip("检查 JSON 是否合法，并把关键字段列出来")
        b_chk.clicked.connect(self._on_fetch_check_json)
        prow.addWidget(b_chk)
        prow.addStretch(1)
        pv.addLayout(prow)
        pv.addWidget(QLabel(
            "<span style='color:#666'>整段就是 POST 的 body，和 Postman 的 Body→raw 一样，"
            "可以直接从那边粘贴过来。<br>"
            "值里可以直接写时间占位符，跑的时候才换成真值："
            "<b>{{今日}}</b> <b>{{现在}}</b> <b>{{本月首日}}</b> "
            "<b>{{本月末日}}</b> <b>{{上月首日}}</b> <b>{{今日-7}}</b> "
            "<b>{{现在:%Y%m%d%H%M%S}}</b><br>"
            "四个表只有 reportid（或时间范围）不一样时，用「复制」再改这一段最快。</span>"))
        lay.addWidget(self.grp_fetch_params)

        # 可变字段：JSON 模板贴一次就不动，每次只在这里改时间和选项
        self.grp_fetch_vars = QGroupBox(
            "可变字段（每次运行前替换 JSON 里的这些字段，模板不用改）")
        vv = QVBoxLayout(self.grp_fetch_vars)
        self._fetch_vars = []
        self.tbl_fv = QTableWidget(0, 5)
        self.tbl_fv.setHorizontalHeaderLabels(
            ["字段", "方式", "值", "候选值（用 | 分隔）", "现在会填成"])
        self.tbl_fv.verticalHeader().setVisible(False)
        self.tbl_fv.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_fv.setSelectionMode(
            QAbstractItemView.SelectionMode.SingleSelection)
        self.tbl_fv.setEditTriggers(
            QAbstractItemView.EditTrigger.NoEditTriggers)
        _vh = self.tbl_fv.horizontalHeader()
        _vh.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        self.tbl_fv.setColumnWidth(0, 180)
        _vh.setSectionResizeMode(1, QHeaderView.ResizeMode.Fixed)
        self.tbl_fv.setColumnWidth(1, 84)
        _vh.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        _vh.setSectionResizeMode(3, QHeaderView.ResizeMode.Fixed)
        self.tbl_fv.setColumnWidth(3, 190)
        _vh.setSectionResizeMode(4, QHeaderView.ResizeMode.Fixed)
        self.tbl_fv.setColumnWidth(4, 190)
        self.tbl_fv.setMinimumHeight(92)
        self.tbl_fv.setMaximumHeight(190)
        vv.addWidget(self.tbl_fv)

        vrow = QHBoxLayout()
        b_ext = QPushButton("从请求体提取字段")
        b_ext.setToolTip("自动挑出时间字段、带 {{占位符}} 的字段、状态/报表编号这类"
                         "要经常改的，加进下面的表（app_key / method 这些不会加）。\n"
                         "EOMS 那种「开始~~结束@@ @//minute/」只把结尾换成「现在」，"
                         "~~ 和粒度原样留着。")
        b_ext.clicked.connect(self._on_fv_extract)
        vrow.addWidget(b_ext)
        b_add = QPushButton("＋ 加字段")
        b_add.setToolTip("手动加一行：字段名填 JSON 里的 key，支持 a.b 这种嵌套")
        b_add.clicked.connect(self._on_fv_add)
        vrow.addWidget(b_add)
        b_del = QPushButton("删除选中")
        b_del.clicked.connect(self._on_fv_del)
        vrow.addWidget(b_del)
        b_clear = QPushButton("全部清空")
        b_clear.clicked.connect(self._on_fv_clear)
        vrow.addWidget(b_clear)
        vrow.addStretch(1)
        self.lbl_fv_hint = QLabel("")
        self.lbl_fv_hint.setStyleSheet("color:#666")
        vrow.addWidget(self.lbl_fv_hint)
        vv.addLayout(vrow)
        mrow = QHBoxLayout()
        self.ck_fetch_mprev = QCheckBox("月初：「本月」按上月算")
        self.ck_fetch_mprev.setToolTip(
            "月头跑「当月报表」时当月还没有数据，取回来是空的。\n"
            "勾上后，每月「上月口径截止」号之前（含当天），{{本月首日}} / "
            "{{本月末日}} / {{本月}} 都按上月算"
            "（上月首日 ~~ 上月末），过了这一天完全不影响。\n"
            "只对值里写了 {{本月…}} 占位符的字段生效；写死日期的模板它管不着。\n"
            "这个开关是**按抓取项**存的：四个表可以各配各的。")
        self.ck_fetch_mprev.toggled.connect(self._on_fetch_detail_changed)
        mrow.addWidget(self.ck_fetch_mprev)
        self.ck_fetch_tprev = QCheckBox("月初：「今日」按上月最后一天算")
        self.ck_fetch_tprev.setToolTip(
            "月头跑「今日数据」其实就是跑空表——想看的往往是昨天（上月最后一天）。\n"
            "勾上后，每月「上月口径截止」号之前（含当天），{{今日}} / {{今天}} "
            "换成上月最后一天，过了这一天完全不影响。\n"
            "和左边那个开关各管各的，可以只开一个；也是按抓取项存的。")
        self.ck_fetch_tprev.toggled.connect(self._on_fetch_detail_changed)
        mrow.addWidget(self.ck_fetch_tprev)
        # 上月口径用到几号：1 = 只在 1 号（老行为）。月头几天补上月报表的话
        # 把它改大（比如 5），5 号之前跑出来的都是上个月的数据
        mrow.addWidget(QLabel("上月口径截止："))
        self.sp_fetch_rday = QSpinBox()
        self.sp_fetch_rday.setRange(1, 28)
        self.sp_fetch_rday.setValue(1)
        self.sp_fetch_rday.setSuffix(" 号")
        self.sp_fetch_rday.setToolTip(
            "上面两个「月初按上月算」的开关，用到每月几号（含当天）。\n"
            "1 = 只有 1 号（以前的作法）；填 5 = 每月 1~5 号都按上月算，\n"
            "6 号开始恢复正常。适合「报表月头几天才出齐，头几天都在补上月」的活。")
        self.sp_fetch_rday.valueChanged.connect(self._on_fetch_detail_changed)
        mrow.addWidget(self.sp_fetch_rday)
        mrow.addStretch(1)
        vv.addLayout(mrow)
        vv.addWidget(QLabel(
            "<span style='color:#666'>"
            "「方式」决定这里给什么控件：<b>固定值</b>=直接填（如 reportid=2）；"
            "<b>时间</b>=下拉选「本月第一天 / 上月最后一天」这类，跑的时候才按当天算；"
            "<b>选项</b>=下拉选「在途工单 / 已归档」这类，候选值写在右边一列。<br>"
            "值里也能手写 <b>{{今日}}</b> <b>{{本月首日}} 00:00:00</b> "
            "<b>{{本月+1月首日}}</b> <b>{{今日-7}}</b>。<br>"
            "整月的统计区间推荐用这对：<b>{{区间起}}</b> / <b>{{区间止}}</b> —— "
            "「上月口径截止」号之前自动取 上月1号 00:00:00 ~~ 上月最后一天 23:59:59，"
            "过了之后自动取 本月1号 00:00:00 ~~ 今天 00:00:00，"
            "配合「截止 5 号」就是你要的月头补上月、6 号起跑当月，勾选框都不用勾。"
            "没在这里配的字段，就照 JSON 模板原样发。<br>"
            "EOMS 的 <b>开始~~结束@@ @//minute/</b> 这种串：选了「时间」之后，"
            "下拉里会多两条「EOMS 区间」，只换一头、<b>~~</b> 和粒度不动。</span>"))
        lay.addWidget(self.grp_fetch_vars)

        # 解析设置（JSON 里的哪一段是表头、哪一段是数据）
        self.grp_fetch_parse = QGroupBox("解析设置（接口返回的 JSON 结构）")
        pf = QFormLayout(self.grp_fetch_parse)
        self.ed_fetch_tpath = QLineEdit()
        self.ed_fetch_tpath.setPlaceholderText("title（表头：字段名 → 中文列名）")
        self.ed_fetch_rpath = QLineEdit()
        self.ed_fetch_rpath.setPlaceholderText("data.root（数据行数组）")
        self.ed_fetch_totalp = QLineEdit()
        self.ed_fetch_totalp.setPlaceholderText("data.totalCount（总条数，可空）")
        for w in (self.ed_fetch_tpath, self.ed_fetch_rpath,
                  self.ed_fetch_totalp):
            w.editingFinished.connect(self._on_fetch_detail_changed)
        pf.addRow("表头路径：", self.ed_fetch_tpath)
        pf.addRow("数据行路径：", self.ed_fetch_rpath)
        pf.addRow("总条数路径：", self.ed_fetch_totalp)

        opt = QHBoxLayout()
        self.cmb_fetch_head = QComboBox()
        self.cmb_fetch_head.addItem("中文表头（用 title）", "title")
        self.cmb_fetch_head.addItem("英文字段名", "key")
        self.cmb_fetch_head.currentIndexChanged.connect(
            self._on_fetch_detail_changed)
        opt.addWidget(self.cmb_fetch_head)
        self.ck_fetch_extra = QCheckBox("保留 title 里没写的列")
        self.ck_fetch_extra.setToolTip(
            "比如 Oracle 的 ROWNUM_：不需要就别勾，免得成品表多一列没用的")
        self.ck_fetch_extra.toggled.connect(self._on_fetch_detail_changed)
        opt.addWidget(self.ck_fetch_extra)
        self.ck_fetch_serial = QCheckBox("补一列「序号」")
        self.ck_fetch_serial.setToolTip(
            "系统网页导出的表第一列都是「序号」，而模板里的公式、按列字母写的\n"
            "「写入列」都是按「序号 + 数据列」的位置算的 —— 少了它整体左移一列，\n"
            "全量工单的 A:L 公式、受理的写入列、需清理的 A:D 全部错位。\n"
            "要用抓下来的文件顶替网页导出的包，就勾上这一项。")
        self.ck_fetch_serial.toggled.connect(self._on_fetch_detail_changed)
        opt.addWidget(self.ck_fetch_serial)
        opt.addWidget(QLabel("最多取"))
        self.sp_fetch_max = QSpinBox()
        self.sp_fetch_max.setRange(0, 1000000)
        self.sp_fetch_max.setSpecialValueText("不限")
        self.sp_fetch_max.setToolTip("0 = 不限，接口返回多少行就存多少行")
        self.sp_fetch_max.valueChanged.connect(self._on_fetch_detail_changed)
        opt.addWidget(self.sp_fetch_max)
        opt.addWidget(QLabel("行"))
        opt.addStretch(1)
        pf.addRow("其它：", opt)

        # 分页：报表接口模板里常有 "start":"0","limit":"20"，一次只给 20 条，
        # 不翻页就只拿到第一页（成品看着正常但少了几万行，最难发现）
        self.cmb_fetch_page = QComboBox()
        self.cmb_fetch_page.addItem("自动（模板里有 start/limit 就翻）", "auto")
        self.cmb_fetch_page.addItem("翻页", "on")
        self.cmb_fetch_page.addItem("不翻（只请求一次）", "off")
        self.cmb_fetch_page.setToolTip(
            "接口一次给多少条由 limit 决定。自动 = 模板里出现了 start 和 limit "
            "就一页页取完（凑够 totalCount 或某页不满一页就停）。\n"
            "接口不认 start 时会在第二页发现内容和上一页一样，自动停下，不会死循环。")
        self.cmb_fetch_page.currentIndexChanged.connect(
            self._on_fetch_detail_changed)
        pgr = QHBoxLayout()
        pgr.addWidget(self.cmb_fetch_page)
        pgr.addWidget(QLabel("每页"))
        self.sp_fetch_psize = QSpinBox()
        self.sp_fetch_psize.setRange(0, 100000)
        self.sp_fetch_psize.setSpecialValueText("按模板")
        self.sp_fetch_psize.setToolTip("0 = 用模板里 limit 的现有值（模板写 20 就是 20）")
        self.sp_fetch_psize.valueChanged.connect(self._on_fetch_detail_changed)
        pgr.addWidget(self.sp_fetch_psize)
        pgr.addWidget(QLabel("条，最多"))
        self.sp_fetch_pmax = QSpinBox()
        self.sp_fetch_pmax.setRange(1, 100000)
        self.sp_fetch_pmax.setToolTip(
            "安全上限：万一接口永远返回满页，翻到这么多页就停（防止无限请求）")
        self.sp_fetch_pmax.valueChanged.connect(self._on_fetch_detail_changed)
        pgr.addWidget(self.sp_fetch_pmax)
        pgr.addWidget(QLabel("页"))
        self.lbl_fetch_page = QLabel("")
        self.lbl_fetch_page.setStyleSheet("color:#666")
        pgr.addWidget(self.lbl_fetch_page)
        pgr.addStretch(1)
        pf.addRow("分页：", pgr)

        # 缺页处理：某页反复失败时这张表就会缺行。默认「拒收」——
        # 一份少几千行的表看着和正常的没区别，拿去算通报会悄无声息地错。
        mrow = QHBoxLayout()
        self.sp_fetch_ptry = QSpinBox()
        self.sp_fetch_ptry.setRange(1, 9)
        self.sp_fetch_ptry.setToolTip(
            "同一页最多请求几次（含第一次）。接口偶尔 500 很常见，\n"
            "一次失败就放弃等于白丢一整页数据。默认 3。")
        self.sp_fetch_ptry.valueChanged.connect(self._on_fetch_detail_changed)
        mrow.addWidget(QLabel("每页最多试"))
        mrow.addWidget(self.sp_fetch_ptry)
        mrow.addWidget(QLabel("次，翻完再补抓"))
        self.sp_fetch_prepair = QSpinBox()
        self.sp_fetch_prepair.setRange(0, 5)
        self.sp_fetch_prepair.setSpecialValueText("不补")
        self.sp_fetch_prepair.setToolTip(
            "整轮翻完之后，对「试满次数仍没取到」的页再回头补几轮。\n"
            "补回来的页按原来的位置插回去（不是接在最后）。\n"
            "接口 500 多数是瞬时的，等几秒再来基本都能补上。默认 2 轮。")
        self.sp_fetch_prepair.valueChanged.connect(self._on_fetch_detail_changed)
        mrow.addWidget(self.sp_fetch_prepair)
        mrow.addWidget(QLabel("轮"))
        mrow.addSpacing(10)
        mrow.addWidget(QLabel("补完还缺页就："))
        self.cmb_fetch_missing = QComboBox()
        self.cmb_fetch_missing.addItem("拒收（不出这张表，算失败）", "abort")
        self.cmb_fetch_missing.addItem("照常生成，但提醒", "warn")
        self.cmb_fetch_missing.addItem("不处理，只记日志", "ignore")
        self.cmb_fetch_missing.setToolTip(
            "有页没取到 = 这张表少了一部分行，成品看着正常、数字却是偏低的。\n"
            "拒收：这张表当失败（不生成文件），拦下后面的生成/上传/发群，推荐。\n"
            "照常生成但提醒：先出一份能用的，日志和提醒里写明缺了多少页。\n"
            "不处理：只记日志，其余照旧（老做法）。")
        self.cmb_fetch_missing.currentIndexChanged.connect(
            self._on_fetch_detail_changed)
        mrow.addWidget(self.cmb_fetch_missing)
        mrow.addStretch(1)
        pf.addRow("缺页处理：", mrow)

        lay.addWidget(self.grp_fetch_parse)

        # 动作
        arow = QHBoxLayout()
        self.btn_fetch_preview = QPushButton("预览请求")
        self.btn_fetch_preview.setToolTip("只把「将要发出的地址/请求头/请求体」写进日志，不联网")
        self.btn_fetch_preview.clicked.connect(self._on_fetch_preview)
        arow.addWidget(self.btn_fetch_preview)
        self.btn_fetch_probe = QPushButton("试抓一次")
        self.btn_fetch_probe.setToolTip(
            "真的请求一次，只报行数/列数/前几行，不落盘")
        self.btn_fetch_probe.clicked.connect(self._on_fetch_probe_clicked)
        arow.addWidget(self.btn_fetch_probe)
        self.btn_fetch_import = QPushButton("导入 JSON…")
        self.btn_fetch_import.setToolTip(
            "把已经存下来的响应文本直接转成这张表（调试解析用，不联网）")
        self.btn_fetch_import.clicked.connect(self._on_fetch_import)
        arow.addWidget(self.btn_fetch_import)
        self.btn_fetch_all = QPushButton("全部抓一遍")
        self.btn_fetch_all.setToolTip("按列表顺序把勾选的表都下一次（会覆盖同名文件）")
        self.btn_fetch_all.clicked.connect(self._on_fetch_all_clicked)
        arow.addWidget(self.btn_fetch_all)
        self.btn_fetch_diag = QPushButton("诊断文件…")
        self.btn_fetch_diag.setToolTip(
            "每次抓取失败都会自动存一份现场（地址/请求头/请求体/HTTP 状态/响应原文），\n"
            "点这里打开那个文件夹。发不出去的内网环境，把这个 txt 发出去就能查。")
        self.btn_fetch_diag.clicked.connect(self._on_open_diag)
        arow.addWidget(self.btn_fetch_diag)
        arow.addStretch(1)
        self.lbl_fetch_sel = QLabel("")
        self.lbl_fetch_sel.setStyleSheet("color:#666")
        arow.addWidget(self.lbl_fetch_sel)
        lay.addLayout(arow)

        # ---- 初始填充
        self._fill_fetch_table(0)
        self._apply_fetch_ui()
        return box

    # ---- ⑨ 抓取：小工具

    @staticmethod
    def _setup_pair_table(tbl):
        tbl.verticalHeader().setVisible(False)
        tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        tbl.setMinimumHeight(64)
        tbl.setMaximumHeight(168)      # 四行网关参数要能一眼看全，不用滚
        hh = tbl.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        hh.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)

    def _pair_box(self, tbl, tag, paste=False):
        """key/value 表格 + 增删按钮，请求头用。

        paste=True 多一个「粘贴多行」：从 Postman / 接口文档里把
        `app_key: xxx` 这样的整段抄进来，一行一个。
        """
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(2)
        v.addWidget(tbl)
        row = QHBoxLayout()
        b1 = QPushButton("＋ 加一行")
        b1.clicked.connect(lambda _=False, t=tbl: self._add_pair_row(t))
        row.addWidget(b1)
        b2 = QPushButton("删除选中行")
        b2.clicked.connect(lambda _=False, t=tbl: self._del_pair_row(t))
        row.addWidget(b2)
        if paste:
            b3 = QPushButton("粘贴多行…")
            b3.setToolTip("从 Postman / 接口文档把\n"
                          "app_key: <你的 app_key>\napp_secret: <你的 app_secret>\n"
                          "这样几行整段粘进来，按第一个冒号或等号拆成「参数名 / 值」。\n"
                          "只粘一整行也行，参数名里带冒号的会自动拆开")
            b3.clicked.connect(lambda _=False, t=tbl: self._paste_pairs(t))
            row.addWidget(b3)
        if tag == "h":
            b4 = QPushButton("修好请求头")
            b4.setToolTip(
                "参数名那列填成了值（一串 GUID / 密钥）时点这里：\n"
                "自动拆成 app_key / app_secret / method / v 四行，\n"
                "缺的用上次跑通的那套补齐，日志会说还差什么")
            b4.clicked.connect(lambda _=False, t=tbl: self._on_fix_headers(t))
            row.addWidget(b4)
            if tbl is self.tbl_fh:
                self.btn_fix_headers = b4
        row.addStretch(1)
        v.addLayout(row)
        return w

    def _paste_pairs(self, tbl):
        """多行「key: value」一次填进表格。"""
        dlg = QDialog(self)
        dlg.setWindowTitle("粘贴「参数名: 值」")
        dlg.resize(600, 340)
        v = QVBoxLayout(dlg)
        v.addWidget(QLabel(
            "一行一个，冒号或等号分开（直接贴 Postman 的 Header 列表就行）：<br>"
            "<span style='color:#666'>app_key: &lt;你的 app_key&gt;<br>"
            "app_secret: &lt;你的 app_secret&gt;<br>"
            "method: eoms.report.platformkpi<br>v: 2</span>"))
        ed = QPlainTextEdit()
        ed.setPlaceholderText(
            "app_key: 0f1e2d3c-xxxx-xxxx-xxxx-xxxxxxxxxxxx\n"
            "app_secret: xxxxxxxxxxxxxxxx\n"
            "method: eoms.report.platformkpi\n"
            "v: 2")
        _mono = QFont("Consolas")
        _mono.setStyleHint(QFont.StyleHint.Monospace)
        ed.setFont(_mono)
        v.addWidget(ed, 1)
        row = QHBoxLayout()
        row.addStretch(1)
        bok = QPushButton("填进表格")
        bok.setDefault(True)
        bok.clicked.connect(dlg.accept)
        row.addWidget(bok)
        bno = QPushButton("取消")
        bno.clicked.connect(dlg.reject)
        row.addWidget(bno)
        v.addLayout(row)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        n = 0
        for line in ed.toPlainText().splitlines():
            line = line.strip().strip(",")
            if not line or line.startswith("#"):
                continue
            k, val = fetch_json._split_kv(line, "")
            if not k:
                continue
            tbl.insertRow(tbl.rowCount())
            r = tbl.rowCount() - 1
            tbl.setItem(r, 0, QTableWidgetItem(k))
            tbl.setItem(r, 1, QTableWidgetItem(val))
            n += 1
        if n:
            self._log(f"粘进来 {n} 行参数（左参数名、右值），记得核对一下")
        self._on_fetch_detail_changed()

    def _on_fix_headers(self, tbl=None):
        """把填错位置的请求头一次修好（参数名那列填了值 / 缺 method 这类）。"""
        tbl = tbl or self.tbl_fh
        cur = self._read_pairs(tbl, split=True)
        new, notes = fetch_json.repair_headers(cur, app_settings.gate_headers())
        for n in notes:
            self._log("  " + n)
        if new == cur:
            self._log("请求头没动：app_key / app_secret / method / v 都在，"
                      "要改哪一行直接在下表里点着改")
            return
        self._fill_pairs(tbl, new)
        self._on_fetch_detail_changed()
        self._log("请求头已修成四行（左参数名、右值）：app_key / app_secret / "
                  "method / v —— 核对 method 后再点「试抓一次」")

    def _remember_gate_headers(self):
        """把当前这套网关公共参数记进程序设置，下次新增抓取项时直接带上。"""
        try:
            pairs = self._read_pairs(self.tbl_fh, split=True)
        except Exception:
            return
        got = [p for p in pairs
               if str(p.get("key") or "").strip().lower() in fetch_json.GATE_KEYS]
        if any(str(p.get("value") or "").strip() for p in got):
            app_settings.set_gate_headers(got)

    def _add_pair_row(self, tbl):
        tbl.insertRow(tbl.rowCount())
        self._on_fetch_detail_changed()

    def _del_pair_row(self, tbl):
        r = tbl.currentRow()
        if r < 0 and tbl.rowCount():
            r = tbl.rowCount() - 1
        if r >= 0:
            tbl.removeRow(r)
            self._on_fetch_detail_changed()

    @staticmethod
    def _fill_pairs(tbl, pairs):
        tbl.setRowCount(0)
        for p in (pairs or []):
            r = tbl.rowCount()
            tbl.insertRow(r)
            tbl.setItem(r, 0, QTableWidgetItem(str(p.get("key") or "")))
            tbl.setItem(r, 1, QTableWidgetItem(str(p.get("value") or "")))

    @staticmethod
    def _read_pairs(tbl, split=False):
        out = []
        for r in range(tbl.rowCount()):
            k = (tbl.item(r, 0).text().strip() if tbl.item(r, 0) else "")
            if not k:
                continue
            v = tbl.item(r, 1).text() if tbl.item(r, 1) else ""
            if split:
                k, v = fetch_json._split_kv(k, v)
            out.append({"key": k, "value": v, "checked": True})
        return out

    @staticmethod
    def _pairs_to_json(pairs):
        """老配置的 key/value 参数 → 一段 JSON 文本（打开时铺进请求体框）。"""
        obj = {str(p.get("key")): p.get("value", "")
               for p in (pairs or []) if str(p.get("key") or "").strip()}
        if not obj:
            return ""
        return json.dumps(obj, ensure_ascii=False, indent=2)

    # ---- ⑨ 抓取：可变字段（JSON 模板不动，只改这几项）

    def _fetch_body_keys(self):
        """请求体里能当字段名的 key（含一层嵌套，写成 a.b）。"""
        try:
            obj = json.loads(self.txt_fetch_body.toPlainText().strip() or "{}")
        except Exception:
            return []
        if not isinstance(obj, dict):
            return []
        keys = list(obj.keys())
        for k, v in obj.items():
            if isinstance(v, dict):
                keys.extend(f"{k}.{k2}" for k2 in v.keys())
        return keys

    @staticmethod
    def _fv_preview(v):
        """这一行现在会填成什么（按点击那一刻的日期算）。

        EOMS 那种长串只显示「开始 ～ 结束」两头：整串塞进一格看不出重点。
        """
        raw = str(v.get("value") or "")
        got = fetch_vars.expand(raw)
        if fetch_vars.eoms_split(raw):
            p = fetch_vars.eoms_split(str(got)) or {}
            return "%s ～ %s" % (p.get("start", ""), p.get("end", ""))
        return str(got) if str(got).strip() else "（空）"

    @staticmethod
    def _fill_fv_value(cb, v):
        """「值」下拉：时间给预设、选项给候选值，两种都能手输。"""
        cb.blockSignals(True)
        try:
            cb.clear()
            mode = v.get("mode") or "text"
            if mode == "time":
                for label, expr in fetch_vars.PRESETS:
                    cb.addItem(label, expr)
                    cb.setItemData(
                        cb.count() - 1,
                        f"{expr}  →  {fetch_vars.expand(expr)}",
                        Qt.ItemDataRole.ToolTipRole)
                # EOMS 那种「开始~~结束@@ @//minute/」整串换不了，单独给两项：
                # 只动其中一头，~~ / @@ / 粒度原样留着
                if fetch_vars.eoms_split(str(v.get("value") or "")):
                    cb.insertSeparator(cb.count())
                    cb.addItem("EOMS 区间：只把结尾改成本次运行时间",
                               "__eoms_now__")
                    cb.addItem("EOMS 区间：起点=本月第一天，结尾=现在",
                               "__eoms_month__")
                cb.insertSeparator(cb.count())
                cb.addItem("自定义时间（日期 + 几点几分）…", "__custom__")
            elif mode == "option":
                for o in (v.get("options") or []):
                    cb.addItem(o, o)
            cb.setEditable(True)
            cb.setCurrentText(str(v.get("value") or ""))
            cb.setToolTip("可以直接从下拉里选，也可以手写 {{本月首日}} 00:00:00")
        finally:
            cb.blockSignals(False)

    def _fill_fetch_vars(self):
        """按 self._fetch_vars 重建「可变字段」表（控件都放在单元格里）。"""
        if not hasattr(self, "tbl_fv"):
            return
        t = self.tbl_fv
        keys = self._fetch_body_keys()
        self._fill_begin()
        try:
            t.setRowCount(0)
            for i, v in enumerate(self._fetch_vars):
                t.insertRow(i)
                t.setRowHeight(i, 30)

                cb = QComboBox()
                cb.setEditable(True)
                cb.addItems(keys)
                cb.setCurrentText(str(v.get("key") or ""))
                cb.setToolTip("JSON 里的字段名；嵌套字段写 a.b")
                cb.currentTextChanged.connect(
                    lambda s, r=i: self._on_fv_changed(r, "key", s))
                t.setCellWidget(i, 0, cb)

                m = QComboBox()
                for label, data in (("固定值", "text"), ("时间", "time"),
                                    ("选项", "option")):
                    m.addItem(label, data)
                m.setCurrentIndex({"text": 0, "time": 1, "option": 2}.get(
                    str(v.get("mode") or "text"), 0))
                m.currentIndexChanged.connect(lambda _x, r=i: self._on_fv_mode(r))
                t.setCellWidget(i, 1, m)

                val = QComboBox()
                self._fill_fv_value(val, v)
                val.currentTextChanged.connect(
                    lambda s, r=i: self._on_fv_changed(r, "value", s))
                t.setCellWidget(i, 2, val)

                ed = QLineEdit("|".join(v.get("options") or []))
                ed.setPlaceholderText("全部|在途工单|已归档")
                ed.setToolTip("「选项」方式才会用到：下拉里给哪几个值")
                ed.editingFinished.connect(lambda r=i: self._on_fv_options(r))
                t.setCellWidget(i, 3, ed)

                lb = QLabel(self._fv_preview(v))
                lb.setStyleSheet("color:#0a7a3d")
                t.setCellWidget(i, 4, lb)
        finally:
            self._fill_end()
        self._update_fv_hint()

    def _update_fv_hint(self):
        if not hasattr(self, "lbl_fv_hint"):
            return
        n = len(self._fetch_vars)
        self.lbl_fv_hint.setText(
            f"共 {n} 个字段会覆盖模板" if n else "还没配：点「从请求体提取字段」")

    def _refresh_fv_preview(self, row):
        lb = self.tbl_fv.cellWidget(row, 4)
        if isinstance(lb, QLabel) and 0 <= row < len(self._fetch_vars):
            lb.setText(self._fv_preview(self._fetch_vars[row]))

    @staticmethod
    def _fv_expr_of(cb, text, v):
        """下拉里显示的是中文（本月第一天），真正要存的是表达式（{{本月首日}}）。

        顺手把原值末尾的时分秒带过去：模板写的是「{{本月首日}} 00:00:00」，
        选完不该变成光秃秃的「2026-10-01」，否则接口要 datetime 的会报参数错。
        """
        for i in range(cb.count()):
            if cb.itemText(i) != text:
                continue
            expr = cb.itemData(i)
            if expr is None:
                return text
            expr = str(expr)
            mt = re.search(r"(\s+\d{1,2}:\d{2}(?::\d{2})?)\s*$",
                           str(v.get("value") or ""))
            if mt and not re.search(r"\d{1,2}:\d{2}", expr):
                expr += mt.group(1)
            return expr
        return text

    def _on_fv_changed(self, row, field, text):
        if getattr(self, "_fetch_filling", False):
            return
        if row < 0 or row >= len(self._fetch_vars):
            return
        v = self._fetch_vars[row]
        text = str(text or "")
        # 时间/选项的下拉项文字是中文别名，落到配置里必须是表达式
        if field == "value" and str(v.get("mode") or "") in ("time", "option"):
            cb = self.tbl_fv.cellWidget(row, 2)
            if isinstance(cb, QComboBox):
                picked = (cb.itemData(cb.currentIndex())
                          if cb.currentIndex() >= 0 else None)
                if picked == "__custom__" or text.startswith("自定义时间"):
                    self._open_fv_time_dialog(row, cb)
                    return
                if picked in ("__eoms_now__", "__eoms_month__"):
                    # EOMS 的「开始~~结束@@ 粒度」：整串换掉就废了，只换一头
                    mode = "month" if picked == "__eoms_month__" else "now"
                    v["value"] = fetch_vars.eoms_retime(
                        str(v.get("value") or ""), mode)
                    self._fill_begin()
                    try:
                        self._fill_fv_value(cb, v)
                        cb.setCurrentText(v["value"])
                    finally:
                        self._fill_end()
                    self._refresh_fv_preview(row)
                    self._on_fetch_detail_changed()
                    return
                text = self._fv_expr_of(cb, text, v)
                if cb.currentText() != text:
                    self._fill_begin()
                    try:
                        cb.setCurrentText(text)
                    finally:
                        self._fill_end()
        v[field] = text
        self._refresh_fv_preview(row)
        self._on_fetch_detail_changed()

    def _open_fv_time_dialog(self, row, cb):
        """「几点到几点」这种：选个日期基准 + 时分秒，拼成 {{本月首日}} 08:30:00。

        用户原话是「我修改完之后（比如几点到几点），你自动填充进去」，
        所以这里只让他点两下，表达式由程序拼。
        """
        v = self._fetch_vars[row]
        cur = str(v.get("value") or "").strip()
        mt = re.search(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", cur)
        hh = int(mt.group(1)) if mt else 0
        mm = int(mt.group(2)) if mt else 0
        ss = int(mt.group(3) or 0) if mt else 0
        base = cur[:mt.start()].strip() if mt else cur

        dlg = QDialog(self)
        dlg.setWindowTitle(f"设置「{v.get('key') or '?'}」的时间")
        dlg.setMinimumWidth(460)
        lay = QVBoxLayout(dlg)

        cmb = QComboBox()
        for label, expr in fetch_vars.DATE_BASES:
            cmb.addItem(label, expr)
        hit = next((i for i in range(cmb.count())
                    if cmb.itemData(i) == base), -1)
        if hit >= 0:
            cmb.setCurrentIndex(hit)
        else:
            cmb.setEditable(True)
            cmb.setCurrentText(base or "{{今日}}")
        te = QTimeEdit()
        te.setDisplayFormat("HH:mm:ss")
        te.setTime(QTime(hh, mm, ss))
        te.setToolTip("要「几点到几点」就配两条字段：开始一条、结束一条")

        fm = QFormLayout()
        fm.addRow("哪一天：", cmb)
        fm.addRow("几点几分：", te)
        lay.addLayout(fm)

        lb = QLabel("")
        lb.setWordWrap(True)
        lay.addWidget(lb)

        def _expr():
            b = str(cmb.currentData() or cmb.currentText() or "").strip()
            t = te.time()
            return fetch_vars.with_time(b, t.hour(), t.minute(), t.second())

        def _upd(*_):
            lb.setText(f"会写成：<b>{_expr()}</b><br>今天算出来是："
                       f"{fetch_vars.expand(_expr())}")

        cmb.currentTextChanged.connect(_upd)
        te.timeChanged.connect(_upd)
        _upd()

        bar = QHBoxLayout()
        bar.addStretch(1)
        b_ok = QPushButton("确定")
        b_ok.setDefault(True)
        b_ok.clicked.connect(dlg.accept)
        bar.addWidget(b_ok)
        b_no = QPushButton("取消")
        b_no.clicked.connect(dlg.reject)
        bar.addWidget(b_no)
        lay.addLayout(bar)

        if dlg.exec() != QDialog.DialogCode.Accepted:
            # 取消：把下拉恢复成原来的值，别停在「自定义时间…」这一项上
            self._fill_begin()
            try:
                self._fill_fv_value(cb, v)
            finally:
                self._fill_end()
            return
        expr = _expr()
        v["value"] = expr
        self._fill_begin()
        try:
            self._fill_fv_value(cb, v)
            cb.setCurrentText(expr)
        finally:
            self._fill_end()
        self._refresh_fv_preview(row)
        self._on_fetch_detail_changed()

    def _on_fv_mode(self, row):
        """切换方式：换掉「值」那个控件的下拉内容，已填的值尽量留着。"""
        if getattr(self, "_fetch_filling", False):
            return
        if row < 0 or row >= len(self._fetch_vars):
            return
        m = self.tbl_fv.cellWidget(row, 1)
        mode = (m.currentData() if isinstance(m, QComboBox) else "text") or "text"
        v = self._fetch_vars[row]
        v["mode"] = mode
        cb = self.tbl_fv.cellWidget(row, 2)
        if isinstance(cb, QComboBox):
            cur = cb.currentText() or v.get("value") or ""
            self._fill_begin()
            try:
                self._fill_fv_value(cb, v)
                cb.setCurrentText(cur)
            finally:
                self._fill_end()
            v["value"] = cb.currentText()
        self._refresh_fv_preview(row)
        self._on_fetch_detail_changed()

    def _on_fv_options(self, row):
        """候选值改完，重新灌进「值」下拉（只对选项方式有意义）。"""
        if getattr(self, "_fetch_filling", False):
            return
        if row < 0 or row >= len(self._fetch_vars):
            return
        ed = self.tbl_fv.cellWidget(row, 3)
        if not isinstance(ed, QLineEdit):
            return
        v = self._fetch_vars[row]
        v["options"] = [x.strip() for x in re.split(r"[|,，\n]", ed.text())
                        if x.strip()]
        cb = self.tbl_fv.cellWidget(row, 2)
        if isinstance(cb, QComboBox) and str(v.get("mode")) == "option":
            cur = cb.currentText() or v.get("value") or ""
            self._fill_begin()
            try:
                self._fill_fv_value(cb, v)
                cb.setCurrentText(cur)
            finally:
                self._fill_end()
        self._refresh_fv_preview(row)
        self._on_fetch_detail_changed()

    def _persist_fetch(self):
        """把 ⑨ 抓取段（请求模板 + 可变字段）写回任务文件。

        为什么要单独一个：导入模板、提取字段这类操作改的是「配置本身」，
        用户不会想到还要再点一次「保存任务」；不落盘的话重开就白导了。
        """
        if not self.task_path or not os.path.exists(self.task_path):
            self._log("  （当前没有任务文件，配置没落盘）")
            return
        try:
            cfg = self._collect_config()
            self.cfg = cfg
            task_store.write_task(self.task_path, cfg)
            self._log(f"  已写进任务配置：{os.path.basename(self.task_path)}"
                      f"（下次打开直接回显，不用再导）")
        except Exception as e:
            self._log(f"  ⚠ 配置落盘失败：{e}")

    def _apply_pending_url_fix(self):
        """把「抓取时猜中的导出地址」写回界面并落盘（主线程调用）。

        文件下载模式下，如果用户填的还是**查数据**那个地址（回的是 HTML 或
        JSON），程序会自己推出导出接口试出来。不存下来的话下次运行还得再
        猜一遍（多一次无效请求 + 一次 judge 预热）；而且日志写着「存进配置」
        却没存，等于骗人。
        """
        fixes = getattr(self, "_pending_url_fix", None) or []
        self._pending_url_fix = []
        if not fixes or not getattr(self, "ed_fetch_url", None):
            return
        # 先把手上的界面改动刷进 _fetch_items，免得下面被反向覆盖
        try:
            self._fetch_sync_detail()
        except Exception:
            pass
        hit = []
        for name, new_url in fixes:
            if not new_url:
                continue
            for i, raw in enumerate(self._fetch_items or []):
                it = fetch_json.norm_item(raw)
                if str(it.get("name") or "") != name:
                    continue
                if str(it.get("url") or "") == new_url:
                    break           # 之前就存过了，不用再改
                self._fetch_items[i]["url"] = new_url
                hit.append(name)
                break
        if not hit:
            return
        self._fill_fetch_table(self._fetch_sel)
        self._log("  ↔ 这些抓取项的地址已改成导出接口（直接下整个文件）："
                  + "、".join(f"「{x}」" for x in hit)
                  + "，下次直接用这条，不用再猜")
        self._persist_fetch()

    def _on_fetch_import_template(self):
        """导入一份请求模板文件（.json/.txt），替换当前这项的请求体。

        和「导入 JSON…」不是一回事：那个是拿响应转表格，这个是换请求模板。
        """
        path, _ = QFileDialog.getOpenFileName(
            self, "选择请求模板（一个 JSON 文件）", "",
            "JSON / 文本 (*.json *.txt);;所有文件 (*.*)")
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
                text = f.read()
        except Exception as e:
            QMessageBox.warning(self, "读取失败", str(e))
            return
        try:
            obj = json.loads(text)
        except Exception as e:
            QMessageBox.warning(self, "不是合法 JSON",
                                f"这个文件解析不了：\n{e}")
            return
        if not isinstance(obj, dict) or not obj:
            QMessageBox.warning(
                self, "不是请求模板",
                "这个文件不是 JSON 对象（外面要是 { }）。\n"
                "如果它是接口返回的响应，请用「导入 JSON…」把它转成表格。")
            return
        self.txt_fetch_body.setPlainText(
            json.dumps(obj, ensure_ascii=False, indent=2))
        # 换了模板，旧的可变字段就没意义了（字段名可能完全不一样）
        self._fetch_vars = []
        self._fill_fetch_vars()
        self._on_fetch_detail_changed()
        self._log(f"已导入请求模板：{os.path.basename(path)}"
                  f"（{len(obj)} 个字段）")
        self._extract_fv(save=False)
        # 导入 = 改了这个任务的配置，直接落盘（下次打开不用再导一遍）
        self._persist_fetch()

    def _on_fv_extract(self, *_):
        self._extract_fv(save=True)

    def _extract_fv(self, save=True):
        """从请求体里挑出「会变的那几个字段」，一键加进表里。"""
        self._fetch_sync_detail()
        it = self._fetch_items[self._fetch_sel]
        # 必须用「模板原文」：展开过的 JSON 里时间已经变成死值，
        # 提取出来的字段就全变成「{{今日}}」，模板里原本的月范围就丢了
        raw = self.txt_fetch_body.toPlainText().strip()
        try:
            body = json.loads(raw or "{}")
        except Exception as e:
            QMessageBox.warning(self, "提示",
                                f"请求体还不是合法 JSON，先修好再提取：\n{e}")
            return
        if not isinstance(body, dict) or not body:
            QMessageBox.warning(self, "提示", "请求体是空的，先把 JSON 模板贴进来")
            return
        have = {v.get("key") for v in self._fetch_vars}
        added, fixed = [], []
        for g in fetch_json.guess_vars(body):
            if g["key"] in have:
                # 老版本不认 EOMS 的「开始~~结束@@ 粒度」，会把这串整段换成
                # {{本月首日}} 00:00:00（~~ 和粒度全丢了）。模板原文还是区间形状的
                # 就顺手修回来 —— 只修这一种，用户手填的别的值不动。
                cur = next(v for v in self._fetch_vars
                           if v.get("key") == g["key"])
                if "~~" in str(g.get("value") or "") \
                        and "~~" not in str(cur.get("value") or ""):
                    cur["value"] = g["value"]
                    cur["mode"] = "time"
                    fixed.append(g["key"])
                continue
            self._fetch_vars.append(dict(g))
            have.add(g["key"])
            added.append(g["key"])
        self._fill_fetch_vars()
        self._on_fetch_detail_changed()
        if fixed:
            self._log("修好了 " + "、".join(fixed) + " 的区间写法：老版本把 "
                      "~~ 和 @@ 粒度丢了，已改回「开始不动、结尾=现在」")
        if added:
            self._log(f"从请求体提取了 {len(added)} 个可变字段："
                      + "、".join(added))
            self._log("  时间字段已经按「本月第一天 / 本月最后一天」预设好，"
                      "换个选项、改个 reportid 就行")
            eoms = [v.get("key") for v in self._fetch_vars
                    if fetch_vars.eoms_split(str(v.get("value") or ""))]
            if eoms:
                self._log("  " + "、".join(eoms) + " 是 EOMS 的「开始~~结束@@ "
                          "粒度」写法：提取时只把结尾换成了「现在」，开始时间和 "
                          "@@ @//minute/ 原样留着；要连开始一起改，"
                          "在「值」下拉里选「EOMS 区间：起点=本月第一天」")
        else:
            if not fixed:
                self._log("没有新的可变字段可提取：这些字段看着都是固定值，"
                          "要覆盖某个字段就用「＋ 加字段」手填")
        if save:
            self._persist_fetch()

    def _on_fv_add(self):
        keys = self._fetch_body_keys()
        used = {v.get("key") for v in self._fetch_vars}
        free = next((k for k in keys if k not in used), "")
        name = free or f"newField{len(self._fetch_vars) + 1}"
        self._fetch_vars.append({"key": name, "mode": "text",
                                 "value": "", "options": []})
        self._fill_fetch_vars()
        self.tbl_fv.selectRow(len(self._fetch_vars) - 1)
        self._on_fetch_detail_changed()

    def _on_fv_del(self):
        r = self.tbl_fv.currentRow()
        if r < 0 or r >= len(self._fetch_vars):
            return
        key = self._fetch_vars[r].get("key") or ""
        self._fetch_vars.pop(r)
        self._fill_fetch_vars()
        self._on_fetch_detail_changed()
        self._log(f"已去掉可变字段「{key}」：这个字段改回照模板原样发")

    def _on_fv_clear(self):
        if not self._fetch_vars:
            return
        if QMessageBox.question(
                self, "确认", "清空所有可变字段？JSON 模板不受影响。") \
                != QMessageBox.StandardButton.Yes:
            return
        self._fetch_vars = []
        self._fill_fetch_vars()
        self._on_fetch_detail_changed()

    def _on_fetch_format_json(self):
        text = self.txt_fetch_body.toPlainText().strip()
        if not text:
            return
        try:
            obj = json.loads(text)
        except Exception as e:
            self._log(f"✘ 这段 JSON 有语法错误，没敢动它：{e}")
            return
        self.txt_fetch_body.setPlainText(
            json.dumps(obj, ensure_ascii=False, indent=2))

    def _on_fetch_check_json(self):
        """校验 JSON，并按「现在这一刻」列出真正会发出去的字段。"""
        self._fetch_sync_detail()
        it = fetch_json.norm_item(self._fetch_items[self._fetch_sel])
        if not it["body"]:
            self._log("请求体是空的：这一项会发一个空 body（不带任何参数）")
            return
        try:
            obj = fetch_json.body_obj(it)
        except Exception as e:
            self._log(f"✘ 请求体不是合法 JSON：{e}")
            return
        if not isinstance(obj, dict) or not obj:
            self._log("✘ 请求体必须是一个 JSON 对象（外面是 { }）")
            return
        override = {v["key"] for v in (it.get("vars") or [])}
        self._log(f"✔ 请求体合法：{len(obj)} 个字段"
                  + (f"，其中 {len(override)} 个由「可变字段」覆盖" if override
                     else "（没有配可变字段，全按模板原样发）"))
        for k, v in list(obj.items())[:24]:
            self._log(f"   {k} = {v}" + ("   ← 可变字段" if k in override else ""))
        if len(obj) > 24:
            self._log(f"   …另有 {len(obj) - 24} 个字段")

    # ---- ⑨ 抓取：列表 ↔ 明细

    def _fill_fetch_table(self, keep=None):
        """按 self._fetch_items 重建列表；keep = 重建后选中的行。"""
        t = self.tbl_fetch
        n = len(self._fetch_items)
        pick = self._fetch_sel if keep is None else keep
        pick = max(0, min(int(pick or 0), n - 1)) if n else 0
        self._fill_begin()
        try:
            t.setRowCount(0)
            for i, it in enumerate(self._fetch_items):
                t.insertRow(i)
                ck = QTableWidgetItem("")
                ck.setFlags(Qt.ItemFlag.ItemIsUserCheckable
                            | Qt.ItemFlag.ItemIsEnabled
                            | Qt.ItemFlag.ItemIsSelectable)
                ck.setCheckState(Qt.CheckState.Checked
                                 if it.get("enabled", True)
                                 else Qt.CheckState.Unchecked)
                t.setItem(i, 0, ck)
                t.setItem(i, 1, QTableWidgetItem(str(it.get("name") or "")))
                t.setItem(i, 2, QTableWidgetItem(fetch_json.out_name(it)))
                res = QTableWidgetItem(self._fetch_last.get(i) or "—")
                res.setFlags(Qt.ItemFlag.ItemIsEnabled)
                t.setItem(i, 3, res)
            if n:
                self._fetch_sel = pick
                t.selectRow(pick)
        finally:
            self._fill_end()
        if n:
            self._fill_fetch_detail(pick)

    def _fill_fetch_detail(self, i):
        if not hasattr(self, "ed_fetch_url"):
            return
        if i < 0 or i >= len(self._fetch_items):
            return
        it = fetch_json.norm_item(self._fetch_items[i])
        self._fetch_items[i] = it
        self._fill_begin()
        try:
            self.ed_fetch_name.setText(it["name"])
            self.ed_fetch_save.setText(it["save_name"])
            self.ed_fetch_url.setText(it["url"])
            self.cmb_fetch_method.setCurrentIndex(
                0 if it["method"] == "POST" else 1)
            self.cmb_fetch_mode.setCurrentIndex(
                0 if it["body_mode"] == "json" else 1)
            self.cmb_fetch_resp.setCurrentIndex(
                0 if it.get("resp_mode") != "file" else 1)
            self.sp_fetch_to.setValue(int(it["timeout"]))
            self._refresh_site_choices(keep=str(it.get("site_session") or "")
                                       or "（不使用）")
            self._fill_pairs(self.tbl_fh, it["headers"])
            # 老任务文件里参数是 key/value 列表：自动铺成 JSON 文本，不用手抄
            body_text = it["body"] or self._pairs_to_json(it["params"])
            self.txt_fetch_body.setPlainText(body_text)
            self._fetch_vars = [dict(v) for v in it.get("vars") or []]
            self._fill_fetch_vars()
            tb = it["table"]
            self.ed_fetch_tpath.setText(str(tb.get("title_path") or ""))
            self.ed_fetch_rpath.setText(str(tb.get("rows_path") or ""))
            self.ed_fetch_totalp.setText(str(tb.get("total_path") or ""))
            self.ck_fetch_extra.setChecked(bool(tb.get("keep_extra")))
            self.ck_fetch_serial.setChecked(bool(it.get("serial_col")))
            self.cmb_fetch_head.setCurrentIndex(
                0 if str(tb.get("header") or "title") == "title" else 1)
            self.sp_fetch_max.setValue(int(tb.get("max_rows") or 0))
            pgg = it["paging"]
            self.cmb_fetch_page.setCurrentIndex(
                {"auto": 0, "on": 1, "off": 2}.get(pgg["enabled"], 0))
            self.sp_fetch_psize.setValue(int(pgg["size"]))
            self.sp_fetch_pmax.setValue(int(pgg["max_pages"]))
            self.sp_fetch_ptry.setValue(int(pgg.get("page_retry") or 3))
            self.sp_fetch_prepair.setValue(int(pgg.get("missing_retry") or 0))
            self.cmb_fetch_missing.setCurrentIndex(
                {"abort": 0, "warn": 1, "ignore": 2}.get(
                    str(pgg.get("on_incomplete") or "abort"), 0))
            self.ck_fetch_mprev.setChecked(bool(it.get("month_rollover")))
            self.ck_fetch_tprev.setChecked(bool(it.get("today_rollover")))
            self.sp_fetch_rday.setValue(fetch_json._rollover_day(it))
            self._update_page_hint(it)
            self.lbl_fetch_sel.setText(
                f"第 {i + 1}/{len(self._fetch_items)} 项：{it['name']}")
        finally:
            self._fill_end()

    def _update_page_hint(self, it):
        """分页那一行右边的小字：这一项到底会不会翻、每页多少。"""
        if not hasattr(self, "lbl_fetch_page"):
            return
        try:
            plan = fetch_json.page_plan(it)
        except Exception:
            self.lbl_fetch_page.setText("")
            return
        if plan["on"]:
            mode = {"abort": "拒收", "warn": "只提醒"}.get(
                str((it.get("paging") or {}).get("on_incomplete") or "abort"),
                "不拦")
            self.lbl_fetch_page.setText(
                f"会翻页：每页 {plan['size']} 条（{plan['start_key']}/"
                f"{plan['limit_key']}）；缺页{mode}")
        else:
            self.lbl_fetch_page.setText("不翻页：" + plan["why"])

    def _fetch_sync_detail(self, idx=None):
        """把下面明细区里的值写回 self._fetch_items[idx]。"""
        if getattr(self, "_fetch_filling", True):
            return
        if not hasattr(self, "ed_fetch_url"):
            return
        i = self._fetch_sel if idx is None else idx
        if i < 0 or i >= len(self._fetch_items):
            return
        it = self._fetch_items[i]
        it["name"] = self.ed_fetch_name.text().strip() or "抓取项"
        it["save_name"] = self.ed_fetch_save.text().strip()
        it["url"] = self.ed_fetch_url.text().strip()
        it["method"] = self.cmb_fetch_method.currentData() or "POST"
        it["body_mode"] = self.cmb_fetch_mode.currentData() or "json"
        it["resp_mode"] = self.cmb_fetch_resp.currentData() or "json"
        it["timeout"] = int(self.sp_fetch_to.value())
        site_txt = self.cmb_fetch_site.currentText().strip()
        it["site_session"] = "" if (
            not site_txt or site_txt.startswith("（不使用")) else site_txt
        it["headers"] = self._read_pairs(self.tbl_fh, split=True)
        # 请求体就是这一段 JSON 原文；老的 params 保持不动（body 优先）
        it["body"] = self.txt_fetch_body.toPlainText().strip()
        it["vars"] = copy.deepcopy(getattr(self, "_fetch_vars", []))
        tb = dict(it.get("table") or {})
        tb["title_path"] = self.ed_fetch_tpath.text().strip()
        tb["rows_path"] = self.ed_fetch_rpath.text().strip()
        tb["total_path"] = self.ed_fetch_totalp.text().strip()
        tb["keep_extra"] = bool(self.ck_fetch_extra.isChecked())
        it["serial_col"] = bool(self.ck_fetch_serial.isChecked())
        tb["header"] = self.cmb_fetch_head.currentData() or "title"
        tb["max_rows"] = int(self.sp_fetch_max.value())
        it["table"] = tb
        it["paging"] = {
            "enabled": self.cmb_fetch_page.currentData() or "auto",
            "start_key": (it.get("paging") or {}).get("start_key") or "start",
            "limit_key": (it.get("paging") or {}).get("limit_key") or "limit",
            # 页号式参数界面不露出，从旧配置透传（改任务 JSON 文件来配）
            "start_from": int((it.get("paging") or {}).get("start_from") or 0),
            "start_step": int((it.get("paging") or {}).get("start_step") or 0),
            "size": int(self.sp_fetch_psize.value()),
            "max_pages": int(self.sp_fetch_pmax.value()),
            # 这三个是缺页控制：少一个键就会在保存时被默认值盖掉
            # （跟以前 allow_keyless / round_digits 一样的坑）
            "page_retry": int(self.sp_fetch_ptry.value()),
            "missing_retry": int(self.sp_fetch_prepair.value()),
            "on_incomplete": self.cmb_fetch_missing.currentData() or "abort",
        }
        it["month_rollover"] = bool(self.ck_fetch_mprev.isChecked())
        it["today_rollover"] = bool(self.ck_fetch_tprev.isChecked())
        it["rollover_day"] = int(self.sp_fetch_rday.value())
        self._update_page_hint(it)

    def _on_fetch_resp_changed(self, *_):
        """切换「接口数据 / 文件下载」：落盘 + 说清哪些设置不再起作用。"""
        if getattr(self, "_fetch_filling", False):
            return
        self._fetch_sync_detail()
        self._refresh_fetch_row(self._fetch_sel)
        it = fetch_json.norm_item(self._fetch_items[self._fetch_sel])
        if it.get("resp_mode") == "file":
            self._log("这一项改成「文件下载」：请求回来的是整个文件，"
                      "翻页设置和下面的「表头/数据行路径」都不再使用；"
                      "存盘时自动改名成「"
                      + fetch_json.out_name(it) + "」，① 那段照旧按文件名找。")
            self._log("  先在网页上找到「导出」那条请求：F12 → 网络 → 点导出 → "
                      "看 Name 里带 download/export 的那条，把地址和参数抄过来，"
                      "然后点「试抓一次」——它会真下一次，文件直接存到 ① 的目录。")

    def _on_fetch_detail_changed(self, *_):
        if getattr(self, "_fetch_filling", False):
            return
        self._fetch_sync_detail()
        self._refresh_fetch_row(self._fetch_sel)

    def _refresh_fetch_row(self, i):
        """明细里改了名字 / 输出文件名，列表那一行要立刻跟着变。"""
        if not hasattr(self, "tbl_fetch"):
            return
        if i < 0 or i >= len(self._fetch_items) or i >= self.tbl_fetch.rowCount():
            return
        it = self._fetch_items[i]
        self._fill_begin()
        try:
            self.tbl_fetch.item(i, 1).setText(str(it.get("name") or ""))
            self.tbl_fetch.item(i, 2).setText(fetch_json.out_name(it))
        finally:
            self._fill_end()

    def _on_fetch_item_edited(self, it):
        if self._fetch_filling or it is None:
            return
        r, c = it.row(), it.column()
        if r < 0 or r >= len(self._fetch_items):
            return
        cur = self._fetch_items[r]
        if c == 0:
            cur["enabled"] = it.checkState() == Qt.CheckState.Checked
            return
        if c == 1:
            cur["name"] = it.text().strip() or "抓取项"
            if r == self._fetch_sel and hasattr(self, "ed_fetch_name"):
                self._fill_begin()
                try:
                    self.ed_fetch_name.setText(cur["name"])
                finally:
                    self._fill_end()
        elif c == 2:
            cur["save_name"] = it.text().strip()
        else:
            return
        # 名字/文件名改完立刻规范化回显（补 .xlsx、去非法字符）
        self._fill_begin()
        try:
            if c == 2:
                self.tbl_fetch.item(r, 2).setText(fetch_json.out_name(cur))
        finally:
            self._fill_end()

    def _on_fetch_sel_changed(self, cur, col, prev, pcol):
        if getattr(self, "_fetch_filling", False):
            return
        if 0 <= prev < len(self._fetch_items) and prev != cur:
            self._fetch_sync_detail(prev)
        if 0 <= cur < len(self._fetch_items):
            self._fetch_sel = cur
            self._fill_fetch_detail(cur)

    # ---- ⑨ 抓取：列表增删改序

    def _on_fetch_add(self):
        self._fetch_sync_detail()
        n = len(self._fetch_items)
        name = f"抓取项{n + 1}"
        # 网关公共参数（app_key/app_secret/method/v）同一个网关都一样，
        # 上次填对了就直接带上，省得每个表都抄一遍
        item = fetch_json.norm_item({"name": name,
                                     "headers": app_settings.gate_headers()})
        self._fetch_items.append(item)
        self._fill_fetch_table(len(self._fetch_items) - 1)
        self._log(f"已添加抓取项「{name}」，填好接口地址和参数后点「试抓一次」")

    def _on_fetch_dup(self):
        self._fetch_sync_detail()
        if not self._fetch_items:
            return
        src = copy.deepcopy(self._fetch_items[self._fetch_sel])
        src["name"] = (src.get("name") or "抓取项") + "-副本"
        src["save_name"] = ""          # 副本别跟原件写同一个文件
        self._fetch_items.insert(self._fetch_sel + 1, src)
        self._fetch_last.clear()       # 序号往后挪了，旧结果别错位
        self._fill_fetch_table(self._fetch_sel + 1)
        self._log(f"已复制为「{src['name']}」：改 reportid / 时间范围就多一张表")

    def _on_fetch_del(self):
        if len(self._fetch_items) <= 1:
            QMessageBox.information(self, "提示",
                                    "至少留一个抓取项；不想抓就取消「启用抓取」。")
            return
        i = self._fetch_sel
        name = self._fetch_items[i].get("name") or ""
        self._fetch_items.pop(i)
        self._fetch_last.clear()
        self._fill_fetch_table(max(0, min(i, len(self._fetch_items) - 1)))
        self._log(f"已删除抓取项「{name}」")

    def _on_fetch_move(self, delta):
        self._fetch_sync_detail()
        i = self._fetch_sel
        j = i + delta
        if i < 0 or j < 0 or j >= len(self._fetch_items):
            return
        self._fetch_items[i], self._fetch_items[j] = \
            self._fetch_items[j], self._fetch_items[i]
        self._fetch_last.clear()
        self._fill_fetch_table(j)

    def _on_pick_fetch_dir(self):
        d = QFileDialog.getExistingDirectory(
            self, "选择下载保存目录（建议和①的源文件文件夹同一个）",
            self.ed_fetch_dir.text().strip() or os.getcwd())
        if d:
            self.ed_fetch_dir.setText(d)

    def _apply_fetch_ui(self, *_):
        """按总开关更新提示；控件不禁用（先配好再启用也行）。"""
        if not hasattr(self, "lbl_fetch_hint"):
            return
        on = self.ck_fetch_on.isChecked()
        n = len(fetch_json.active_items(self._fetch_config()))
        if on:
            self.lbl_fetch_hint.setText(
                f"<span style='color:#0a7a3d'>✔ 抓取已启用：每次运行先下载 "
                f"{n} 个表，再按 ① 里的规则取最新文件。</span>")
        else:
            self.lbl_fetch_hint.setText(
                "<span style='color:#8a6d3b'>抓取未启用：直接扫描 ① 里的"
                "源文件 / 文件夹（和以前一样）。</span>")

    def _fetch_config(self):
        """把整个抓取段收成一个 dict（不依赖 _collect_config 的其它段）。"""
        self._fetch_sync_detail()
        return {
            "enabled": self.ck_fetch_on.isChecked(),
            "save_dir": self.ed_fetch_dir.text().strip(),
            "fail_task": self.ck_fetch_fail.isChecked(),
            "items": copy.deepcopy(self._fetch_items),
        }

    # ---- ⑨ 抓取：动作

    def _on_fetch_preview(self):
        self._fetch_sync_detail()
        it = self._fetch_items[self._fetch_sel]
        if not str(it.get("url") or "").strip():
            QMessageBox.warning(self, "提示", "先填接口地址")
            return
        self._log("—— 这条抓取项实际会发的内容 ——")
        txt = fetch_json.preview(it)
        for line in txt.splitlines():
            self._log("  " + line)
        if "填成了值" in txt:
            self._log("  → 点请求头表格下面的「修好请求头」，自动拆成 "
                      "app_key / app_secret / method / v 四行")
        self._log("—— 结束（以上是占位符已替换成当前时间的真实请求）——")

    def _on_open_diag(self):
        """打开诊断文件夹：失败时自动存的现场都在这里。"""
        d = fetch_json.diag_dir()
        self._log("诊断文件夹：" + d)
        try:
            os.startfile(d)          # noqa: S606 —— 只是打开资源管理器
        except Exception as e:
            QMessageBox.information(
                self, "诊断文件夹",
                f"打不开资源管理器（{e}）。手动打开这个路径：\n{d}")

    def _on_fetch_probe_clicked(self):
        """用户手点「试抓一次」：清掉连弹计数，并记住「登录成功后重试哪一步」。

        续跑入口必须指回 _on_fetch_probe（不是这个包装），否则会把连弹计数
        清成 0，登录成功但会话还是不通时对话框会一直弹下去。
        """
        self._site_login_tries = 0
        self._retry_after_login = self._on_fetch_probe
        self._on_fetch_probe()

    def _on_fetch_probe(self):
        self._fetch_sync_detail()
        it = fetch_json.norm_item(self._fetch_items[self._fetch_sel])
        if not it["url"]:
            QMessageBox.warning(self, "提示", "先填接口地址")
            return
        self._remember_gate_headers()
        self.btn_fetch_probe.setEnabled(False)
        self._log(f"试抓「{it['name']}」：{it['url']}")

        def job(log, progress):
            return fetch_json.probe(it)

        w = Worker(job, self)
        w.log.connect(self._log)
        w.finished_ok.connect(self._on_fetch_probe_ok)
        w.failed.connect(self._on_fetch_probe_fail)
        w.finished.connect(lambda: self.btn_fetch_probe.setEnabled(True))
        self._fetch_worker = w          # 别让它被回收，线程跑到一半就没了
        w.start()

    def _on_fetch_probe_ok(self, res):
        r = res or {}
        if r.get("file_mode"):
            # 文件下载模式：试抓就是真下一次，所以这里只说「下了多大、存哪了」
            size = fetch_json.size_text(r.get("bytes"))
            self._log(f"✔ 下载成功：{os.path.basename(str(r.get('path') or ''))}"
                      f"（{size}）")
            self._log(f"  已存到：{r.get('path')}")
            if r.get("page_note"):
                self._log("  " + str(r["page_note"]))
            if r.get("url_fix"):
                # 猜中的导出地址要写回界面并落盘，否则定时任务还用旧地址
                self.ed_fetch_url.setText(str(r["url_fix"]))
                self._on_fetch_detail_changed()
                self._persist_fetch()
                self._log("  ↔ 地址已改成导出接口并存进任务配置")
            if r.get("note"):
                self._log("  ⚠ " + str(r["note"]))
            self._fetch_last[self._fetch_sel] = f"✔ {size}"
            self._fill_fetch_table(self._fetch_sel)
            return
        pages = int(r.get("pages") or 1)
        self._log(f"✔ 抓到了：{r.get('rows')} 行 × {r.get('cols')} 列"
                  + (f"，接口说共 {r.get('total')} 条"
                     if r.get("total") not in (None, "") else "")
                  + (f"，翻了 {pages} 页" if pages > 1 else ""))
        if r.get("page_note"):
            self._log("  ⚠ " + str(r["page_note"]))
        fix = r.get("mode_fix") or {}
        if fix:
            # 换发法才通的（原发法服务端 500）：写回界面并落盘，
            # 否则定时任务还是按老发法跑，照样一页都抓不到
            self.cmb_fetch_mode.setCurrentIndex(
                0 if fix.get("body_mode") == "json" else 1)
            self.cmb_fetch_method.setCurrentIndex(
                0 if fix.get("method") == "POST" else 1)
            self._on_fetch_detail_changed()
            self._persist_fetch()
            self._log("  ↔ 已经把这一项的发法改成「%s + %s」并存进任务配置"
                      % ("JSON body" if fix.get("body_mode") == "json" else "表单",
                         fix.get("method") or "POST"))
        for note in (r.get("header_notes") or []):
            self._log("  ⚠ " + str(note))
        if r.get("auto_rows"):
            # 配的路径取不到、靠结构猜出来的：写回界面并落盘，
            # 否则跑批时每次都要重猜，用户看到的配置和实际用的还不一致
            used = str(r.get("rows_path") or "")
            tpath = str(r.get("auto_title") or "")
            self._log(f"  配置的「数据行路径」取不到，已按结构改成 {used}"
                      + (f"，表头路径改成 {tpath}" if tpath else "")
                      + "（顺手写进任务配置了）")
            self.ed_fetch_rpath.setText(used)
            if tpath:
                self.ed_fetch_tpath.setText(tpath)
            self._on_fetch_detail_changed()
            self._persist_fetch()
        heads = r.get("headers") or []
        if heads:
            self._log("  表头：" + "、".join(str(h) for h in heads[:12])
                      + ("…" if len(heads) > 12 else ""))
        for i, row in enumerate(r.get("sample") or [], 1):
            self._log(f"  第{i}行：" + " | ".join(str(c) for c in row))
        self._fetch_last[self._fetch_sel] = (
            f"✔ {r.get('rows')} 行 × {r.get('cols')} 列")
        self._fill_fetch_table(self._fetch_sel)

    def _on_fetch_probe_fail(self, msg):
        lines = [x for x in str(msg or "").strip().splitlines() if x.strip()]
        short = lines[0] if lines else "未知错误"
        self._log(f"✘ 试抓失败：{short}")
        # 后面几行是「响应到底长什么样」「诊断文件在哪」，这才是能动手的地方，别截掉
        rest = lines[1:]
        for line in rest[:24]:
            self._log("  " + line)
        diag = [x for x in rest if "诊断文件" in x]
        if diag and len(rest) > 24:
            self._log("  " + diag[0])
        self._fetch_last[self._fetch_sel] = "✘ " + short[:40]
        self._fill_fetch_table(self._fetch_sel)
        # 登录态过期就别让用户自己去 ⑩ 那边摸：直接弹登录框，登完自动重抓
        self._pending_fetch_err = ""     # 试抓的报错已经全在 msg 里了
        if self._maybe_site_login(str(msg or "")):
            return
        # 只有「请求头本身配错了」才推「修好请求头」；
        # 500 里也提到请求头（说的是「先别动」），别一看到这三个字就推
        if any(w in msg for w in ("填成了值", "缺了", "像是拼错了")):
            self._log("  → 点请求头表格下面的「修好请求头」，"
                      "自动拆成 app_key / app_secret / method / v 四行")

    def _on_fetch_import(self):
        self._fetch_sync_detail()
        it = fetch_json.norm_item(self._fetch_items[self._fetch_sel])
        path, _ = QFileDialog.getOpenFileName(
            self, "选择响应文本（.json / .txt）", "", "JSON / 文本 (*.json *.txt);;所有文件 (*.*)")
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
                text = f.read()
            res = fetch_json.run_text(it, text,
                                      self.ed_fetch_dir.text().strip())
        except Exception as e:
            QMessageBox.warning(self, "导入失败", str(e))
            self._log(f"✘ 导入 JSON 失败：{e}")
            return
        self._log(f"✔ 已按这段 JSON 生成表格：{res['path']}"
                  f"（{res['rows']} 行 × {res['cols']} 列）")
        self._fetch_last[self._fetch_sel] = (
            f"✔ {res['rows']} 行 × {res['cols']} 列")
        self._fill_fetch_table(self._fetch_sel)

    def _on_fetch_all_clicked(self):
        """用户手点「全部抓一遍」：清连弹计数，续跑入口指回 _on_fetch_all。"""
        self._site_login_tries = 0
        self._retry_after_login = self._on_fetch_all
        self._on_fetch_all()

    def _on_fetch_all(self):
        """把列表里勾选的表全抓一遍（手动跑，不生成成品表）。"""
        self._fetch_sync_detail()
        cfg = {"fetch": self._fetch_config()}
        if not fetch_json.active_items(cfg):
            QMessageBox.warning(self, "提示",
                                "没有可抓的项（要有地址，并且勾了启用）")
            return
        n = len(fetch_json.active_items(cfg))
        self._remember_gate_headers()
        self._log(f"开始抓取 {n} 个表…")
        # 登录态过期时弹窗登录后自动重抓的就是这一步
        self._retry_after_login = self._on_fetch_all
        self.btn_fetch_all.setEnabled(False)

        def job(log, progress):
            return fetch_json.run_batch(cfg, log=log)

        w = Worker(job, self)
        w.log.connect(self._log)
        w.progress.connect(self.progress.setValue)
        w.finished_ok.connect(self._on_fetch_all_ok)
        w.failed.connect(self._on_fetch_all_fail)
        w.finished.connect(lambda: self.btn_fetch_all.setEnabled(True))
        self._fetch_worker = w
        w.start()

    def _name_index(self):
        """抓取项名 → 在 _fetch_items 里的下标。

        run_batch 返回的顺序是 **启用中的项**，和全部项目的下标不对应
        （中间可能有没勾启用的），所以结果一律按名字对回来。
        """
        out = {}
        for i, raw in enumerate(self._fetch_items or []):
            n = str(fetch_json.norm_item(raw).get("name") or "")
            out.setdefault(n, i)          # 重名取最左，和别处口径一致
        return out

    def _on_fetch_all_ok(self, batch):
        b = batch or {}
        # 这一批的失败原因下面自己拼（全部项），别混进上次运行留下的
        self._pending_fetch_err = ""
        idx = self._name_index()
        for r in (b.get("items") or []):
            i = idx.get(str(r.get("name") or ""))
            if i is None:
                continue
            if r.get("ok"):
                self._fetch_last[i] = (
                    f"✔ {fetch_json.size_text(r.get('bytes'))}"
                    if r.get("file_mode")
                    else f"✔ {r['rows']} 行 × {r['cols']} 列")
            else:
                self._fetch_last[i] = "✘ " + str(r.get("error") or "")[:40]
        self._fill_fetch_table(self._fetch_sel)
        # 「原地址回的不是文件 → 自动改成导出接口」的地址记进配置，
        # 和「开始处理」走同一条路（下次不用再猜）
        self._pending_url_fix = [
            (str(r.get("name") or ""), str(r.get("url_fix") or ""))
            for r in (b.get("items") or []) if r.get("url_fix")]
        self._apply_pending_url_fix()
        if b.get("ok"):
            self._log(f"✔ 抓取完成：{b.get('done')} 个表 → "
                      f"{b.get('save_dir') or '当前目录'}")
        else:
            txt = fetch_json.fail_text(b)
            self._log("✘ 抓取有失败：" + txt.replace("\n", "；"))
            # 如果只是登录态过期，弹登录框；登完自动重抓，不用再点一次。
            # 判据要看**全部**失败项：fail_text 只挑前 6 条，会话过期那条
            # 排在第 7 个就漏了（多表时前面几条常是别的原因）。
            self._maybe_site_login(txt + "\n"
                                   + fetch_json.all_errors_text(b))

    def _on_fetch_all_fail(self, msg):
        last = str(msg or "").strip().splitlines()
        self._log("✘ 抓取出错：" + (last[-1] if last else "未知错误"))
        # 整批抛异常（比如建会话时就炸了）同样弹登录框
        self._pending_fetch_err = ""
        self._maybe_site_login(str(msg or ""))

    def _check_fetch_dups(self):
        """两个表写成同一个文件名 → 后下的覆盖前面的，必须提前喊一声。"""
        try:
            cfg = {"fetch": self._fetch_config()}
            dups = fetch_json.dup_names(cfg)
        except Exception:
            return
        if dups:
            self._log("⚠ 抓取项的输出文件名重复：" + "、".join(dups)
                      + "（后下载的会覆盖前面的，改一下「输出文件名」）")

    # ---------------- 程序设置回调

    def _refresh_lock_label(self):
        if not hasattr(self, "lbl_lock_status"):
            return
        if not app_settings.has_password():
            self.lbl_lock_status.setText("程序锁状态：未设置密码（点「设置/修改密码」）")
        elif app_settings.lock_enabled():
            self.lbl_lock_status.setText("程序锁状态：✔ 已启用，下次启动需要密码")
        else:
            self.lbl_lock_status.setText("程序锁状态：已设置密码但未启用")

    def _on_toggle_sleep(self, checked):
        app_settings.set_prevent_sleep(checked,
                                       self.ck_keep_display.isChecked())
        self.ck_keep_display.setEnabled(checked)
        if not checked:
            self._awake_off(force=True)
        self._log(("已开启" if checked else "已关闭") + "「执行任务时阻止系统休眠」")

    def _on_toggle_keep_display(self, checked):
        app_settings.set_prevent_sleep(self.ck_sleep.isChecked(), checked)
        if self._awake_depth:      # 正在跑，立刻按新设置重设一次
            power.keep_awake(checked)

    def _ask_password(self):
        """设置密码：两次输入一致才生效。"""
        pw, ok = QInputDialog.getText(self, "设置程序密码", "新密码：",
                                      QLineEdit.EchoMode.Password)
        if not ok or not pw:
            return False
        pw2, ok2 = QInputDialog.getText(self, "设置程序密码", "再输一次确认：",
                                        QLineEdit.EchoMode.Password)
        if not ok2:
            return False
        if pw != pw2:
            QMessageBox.warning(self, "提示", "两次输入不一致，密码未修改")
            return False
        hint, _ = QInputDialog.getText(
            self, "密码提示（可选）", "忘记密码时的提示语（可留空）：")
        if not app_settings.set_password(pw, hint or ""):
            QMessageBox.warning(self, "提示", "写程序设置文件失败，密码未保存")
            return False
        self._log("程序密码已设置（只保存哈希，不存明文）")
        return True

    def _on_toggle_lock(self, checked):
        if self._lock_guard:
            return
        self._lock_guard = True
        try:
            if checked:
                if not app_settings.has_password():
                    if not self._ask_password():
                        self.ck_lock.setChecked(False)
                        return
                elif not app_settings.set_lock_enabled(True):
                    QMessageBox.warning(self, "提示",
                                        "启用程序锁失败（写配置文件出错）")
                    self.ck_lock.setChecked(False)
                    return
                self._log("程序锁已启用：下次启动需要输入密码")
            else:
                # 关锁也要验密码，否则谁点一下就把锁关了
                pw, ok = QInputDialog.getText(self, "关闭程序锁",
                                              "请输入当前密码：",
                                              QLineEdit.EchoMode.Password)
                if not ok:
                    self.ck_lock.setChecked(True)
                    return
                if not app_settings.verify(pw):
                    QMessageBox.warning(self, "提示", "密码不对，程序锁保持启用")
                    self.ck_lock.setChecked(True)
                    return
                app_settings.set_lock_enabled(False)
                self._log("程序锁已关闭")
        finally:
            self._lock_guard = False
            self._refresh_lock_label()

    def _on_change_password(self):
        if app_settings.has_password():
            pw, ok = QInputDialog.getText(self, "修改密码",
                                          "请输入当前密码：",
                                          QLineEdit.EchoMode.Password)
            if not ok:
                return
            if not app_settings.verify(pw):
                QMessageBox.warning(self, "提示", "当前密码不对")
                return
        self._ask_password()
        self._refresh_lock_label()

    # ---------------- 防休眠（任务执行期间）

    def _awake_on(self):
        """任务开始：阻止系统休眠（设置里可关）。"""
        cfg = app_settings.prevent_sleep()
        if not cfg["enabled"]:
            return
        self._awake_depth += 1
        if self._awake_depth == 1:
            if power.keep_awake(cfg["keep_display"]):
                self._log("已阻止系统休眠（任务结束后自动恢复）")
            else:
                self._log("提示: 阻止系统休眠没成功（系统不支持时忽略）")

    def _awake_off(self, force=False):
        """任务结束：恢复系统休眠策略。"""
        was = self._awake_depth
        self._awake_depth = 0 if force else max(0, self._awake_depth - 1)
        if was and not self._awake_depth:
            power.allow_sleep()
            self._log("任务结束，已恢复系统休眠策略")

    def _build_schedule_group(self):
        """运行方式：定时设置就写在本任务的配置文件里。"""
        box = QGroupBox("⑥ 运行方式 / 定时（本任务自己的设置；每个任务都能单独启用）")
        lay = QVBoxLayout(box)
        sched = self.cfg.get("schedule") or {}

        def _t2q(text, default):
            t = normalize_time(text or "") or default
            return QTime(int(t[:2]), int(t[3:]))

        row = QHBoxLayout()
        self.ck_sched_on = QCheckBox("启用定时（本任务在后台跑，不用一直开着它）")
        self.ck_sched_on.setChecked(bool(sched.get("enabled")))
        self.ck_sched_on.toggled.connect(self._save_task_schedule)
        row.addWidget(self.ck_sched_on)

        row.addWidget(QLabel("方式:"))
        self.cmb_sched_mode = QComboBox()
        self.cmb_sched_mode.addItems(["每天固定时间", "时间段内每 N 分钟"])
        self.cmb_sched_mode.setCurrentIndex(
            1 if norm_mode(sched.get("mode")) == "interval" else 0)
        self.cmb_sched_mode.setToolTip(
            "每天固定时间：一天跑一次（如 08:30）\n"
            "时间段内每 N 分钟：在起止时间内循环跑（如 08:00-18:00 每 30 分钟）")
        self.cmb_sched_mode.currentIndexChanged.connect(
            self._on_sched_mode_changed)
        row.addWidget(self.cmb_sched_mode)

        self.ck_sched_push = QCheckBox("跑完自动推送")
        self.ck_sched_push.setChecked(bool(sched.get("push", True)))
        self.ck_sched_push.toggled.connect(self._save_task_schedule)
        row.addWidget(self.ck_sched_push)
        row.addStretch(1)
        lay.addLayout(row)

        # ---- 方式一：每天固定时间（时间点可以有多个）
        # 以前一个任务只能一个时间点，想多跑一次就得「另存为一个任务」，
        # 结果两份配置要各改一遍、极容易改漏。现在一个任务能挂多个时间点。
        times = normalize_times(sched.get("times"), sched.get("time") or "")
        if not times:
            times = ["08:30"]
        self._sched_times = list(times)
        self.w_daily = QWidget()
        dlay = QVBoxLayout(self.w_daily)
        dlay.setContentsMargins(0, 0, 0, 0)
        dlay.setSpacing(4)
        drow = QHBoxLayout()
        drow.addWidget(QLabel("每天"))
        self.te_sched_time = QTimeEdit()
        self.te_sched_time.setDisplayFormat("HH:mm")
        self.te_sched_time.setTime(_t2q(times[0], "08:30"))
        self.te_sched_time.setToolTip(
            "在这里挑一个时间，点右边「＋ 添加这个时间」加进下面的列表。\n"
            "要改已有的时间点：双击列表里的那一行直接改。")
        drow.addWidget(self.te_sched_time)
        self.btn_add_time = QPushButton("＋ 添加这个时间")
        self.btn_add_time.setToolTip(
            "把左边这个时间加进列表：一个任务一天可以在多个固定时刻各跑一次\n"
            "（比如 08:30 发一次、17:30 再发一次）")
        self.btn_add_time.clicked.connect(self._on_add_sched_time)
        drow.addWidget(self.btn_add_time)
        self.btn_del_time = QPushButton("删除选中时间")
        self.btn_del_time.setToolTip("删掉列表里选中的那个时间点（至少要留一个）")
        self.btn_del_time.clicked.connect(self._on_del_sched_time)
        drow.addWidget(self.btn_del_time)
        drow.addWidget(QLabel("执行一次"))
        drow.addStretch(1)
        dlay.addLayout(drow)

        self.tbl_times = QTableWidget(0, 1)
        self.tbl_times.setHorizontalHeaderLabels(
            ["执行时间点（可多个；双击可改，全部跑完后等第二天）"])
        self.tbl_times.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.ResizeMode.Stretch)
        self.tbl_times.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows)
        self.tbl_times.setSelectionMode(
            QTableWidget.SelectionMode.SingleSelection)
        self.tbl_times.setEditTriggers(
            QTableWidget.EditTrigger.DoubleClicked
            | QTableWidget.EditTrigger.SelectedClicked
            | QTableWidget.EditTrigger.EditKeyPressed)
        self.tbl_times.itemChanged.connect(self._on_sched_time_edited)
        dlay.addWidget(self.tbl_times)
        self._fill_times_table(times)
        lay.addWidget(self.w_daily)

        # ---- 方式二：时间段内每 N 分钟
        iv = norm_interval(sched.get("interval"))
        self.w_interval = QWidget()
        ilay = QHBoxLayout(self.w_interval)
        ilay.setContentsMargins(0, 0, 0, 0)
        ilay.addWidget(QLabel("从"))
        self.te_iv_start = QTimeEdit()
        self.te_iv_start.setDisplayFormat("HH:mm")
        self.te_iv_start.setTime(_t2q(iv["start"], "08:00"))
        self.te_iv_start.timeChanged.connect(self._save_task_schedule)
        ilay.addWidget(self.te_iv_start)
        ilay.addWidget(QLabel("到"))
        self.te_iv_end = QTimeEdit()
        self.te_iv_end.setDisplayFormat("HH:mm")
        self.te_iv_end.setTime(_t2q(iv["end"], "18:00"))
        self.te_iv_end.timeChanged.connect(self._save_task_schedule)
        ilay.addWidget(self.te_iv_end)
        ilay.addWidget(QLabel("每隔"))
        self.sp_iv_every = QSpinBox()
        self.sp_iv_every.setRange(1, 1440)
        self.sp_iv_every.setValue(int(iv["every_min"]))
        self.sp_iv_every.setSuffix(" 分钟")
        self.sp_iv_every.valueChanged.connect(self._save_task_schedule)
        ilay.addWidget(self.sp_iv_every)
        ilay.addStretch(1)
        lay.addWidget(self.w_interval)
        self._apply_sched_mode_ui()

        row2 = QHBoxLayout()
        row2.addWidget(QLabel("单任务最大运行:"))
        self.sp_runtime = QSpinBox()
        self.sp_runtime.setRange(1, 240)
        self.sp_runtime.setValue(
            max(1, int(sched.get("max_runtime_sec") or 1800) // 60))
        self.sp_runtime.setSuffix(" 分钟")
        self.sp_runtime.valueChanged.connect(self._save_task_schedule)
        row2.addWidget(self.sp_runtime)
        row2.addWidget(QLabel("（超时强杀，防卡死）"))
        row2.addStretch(1)
        self.lbl_sched_status = QLabel("队列空闲")
        row2.addWidget(self.lbl_sched_status)
        lay.addLayout(row2)

        # ---- 失败自动重试（手动「开始处理」和后台定时共用这一组设置）
        rp = retry_policy.plan(self.cfg)
        row_retry = QHBoxLayout()
        row_retry.addWidget(QLabel("失败自动重试:"))
        self.sp_retry_times = QSpinBox()
        self.sp_retry_times.setRange(0, retry_policy.MAX_TIMES)
        self.sp_retry_times.setValue(int(rp["times"]))
        self.sp_retry_times.setSuffix(" 次")
        self.sp_retry_times.setSpecialValueText("不重试")
        self.sp_retry_times.setToolTip(
            "整个任务跑失败后，隔一会儿自动再跑一遍（抓取 + 生成 + 推送全重来）。\n"
            "翻页失败、接口 500、文件被 Excel 占着这类「过一会儿就好」的错误会重试；\n"
            "模板/文件夹路径不存在这类重试也没用的，直接报错不重试。\n"
            "0 = 关掉自动重试。")
        self.sp_retry_times.valueChanged.connect(self._save_task_schedule)
        row_retry.addWidget(self.sp_retry_times)
        row_retry.addWidget(QLabel("每次间隔"))
        self.sp_retry_gap = QSpinBox()
        self.sp_retry_gap.setRange(1, 60)
        self.sp_retry_gap.setValue(max(1, int(rp["gap_sec"]) // 60))
        self.sp_retry_gap.setSuffix(" 分钟")
        self.sp_retry_gap.valueChanged.connect(self._save_task_schedule)
        row_retry.addWidget(self.sp_retry_gap)
        row_retry.addWidget(QLabel("（手动运行和定时任务都生效）"))
        row_retry.addStretch(1)
        lay.addLayout(row_retry)

        lay.addWidget(QLabel(
            "<b>所有任务</b>　勾选左边的框＝这个任务在<b>后台</b>按设定时间跑"
            "（不用切换到它）；双击某行＝切到该任务编辑"))
        self.tbl_sched = QTableWidget(0, 6)
        self.tbl_sched.setHorizontalHeaderLabels(
            ["启用定时", "任务名", "运行方式", "推送", "上次运行", "下次运行"])
        self.tbl_sched.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows)
        self.tbl_sched.setSelectionMode(
            QTableWidget.SelectionMode.SingleSelection)
        self.tbl_sched.setEditTriggers(
            QTableWidget.EditTrigger.NoEditTriggers)
        self.tbl_sched.horizontalHeader().setSectionResizeMode(
            1, QHeaderView.ResizeMode.Stretch)
        self.tbl_sched.itemChanged.connect(self._on_sched_item_changed)
        self.tbl_sched.cellDoubleClicked.connect(self._on_sched_row_dblclick)
        lay.addWidget(self.tbl_sched)

        btns = QHBoxLayout()
        self.btn_sched_new = QPushButton("＋ 新建任务")
        self.btn_sched_new.setStyleSheet("font-weight:bold")
        self.btn_sched_new.setToolTip(
            "以当前任务的全部配置为蓝本新建一条独立任务，时间可以设成别的。\n"
            "（只是想给同一个任务加个执行时间点，不用新建任务 —— "
            "上面「＋ 添加这个时间」就行）")
        self.btn_sched_new.clicked.connect(self._on_sched_new_task)
        btns.addWidget(self.btn_sched_new)
        self.btn_sched_switch = QPushButton("切换到选中任务")
        self.btn_sched_switch.clicked.connect(self._on_sched_switch)
        btns.addWidget(self.btn_sched_switch)
        self.btn_all_on = QPushButton("全部启用")
        self.btn_all_on.setToolTip("所有任务都参与后台定时运行")
        self.btn_all_on.clicked.connect(lambda: self._on_enable_all(True))
        btns.addWidget(self.btn_all_on)
        self.btn_all_off = QPushButton("全部停用")
        self.btn_all_off.setToolTip("全部停止后台定时运行")
        self.btn_all_off.clicked.connect(lambda: self._on_enable_all(False))
        btns.addWidget(self.btn_all_off)
        self.btn_sched_run = QPushButton("立即运行选中")
        self.btn_sched_run.clicked.connect(self._on_run_sched_now)
        btns.addWidget(self.btn_sched_run)
        self.btn_sched_del = QPushButton("删除选中")
        self.btn_sched_del.clicked.connect(self._on_del_sched_task)
        btns.addWidget(self.btn_sched_del)
        self.btn_sched_refresh = QPushButton("刷新")
        self.btn_sched_refresh.clicked.connect(self._on_sched_refresh)
        btns.addWidget(self.btn_sched_refresh)
        btns.addStretch(1)
        lay.addLayout(btns)

        lay.addWidget(QLabel(
            "说明：① 每个任务的配置和运行方式都在同一个 "
            "tasks/&lt;任务名&gt;.task.json 里，改完点顶部「保存任务」；"
            "② 方式有两种：每天固定时间（<b>时间点可以加多个</b>，"
            "比如 08:30 和 17:30 各跑一次）／时间段内每隔 N 分钟跑一次；"
            "③ 勾选「启用定时」后，程序开着（哪怕收在托盘）就会在后台跑，"
            "不用切换到这个任务界面；"
            "④ 多个任务同时到点会排队等待、逐个执行（避免同时写通报表），"
            "排队不会丢任务；"
            "⑤ 单任务超时强制结束并标记，队列继续；"
            "⑥ 错过的时间点会在下次启动时补跑一次。"))
        return box

    def _refresh_sched_table(self):
        """重建任务表（此时以 tasks 目录为准，每 tick 现扫，不会有陈旧状态）。"""
        self._sched_refreshing = True
        try:
            keep = self.tbl_sched.currentRow()
            self.tbl_sched.setRowCount(0)
            cur = os.path.abspath(self.task_path or "")
            for t in self.schedule.get("tasks", []):
                r = self.tbl_sched.rowCount()
                self.tbl_sched.insertRow(r)
                it = QTableWidgetItem("")
                it.setFlags(Qt.ItemFlag.ItemIsUserCheckable
                            | Qt.ItemFlag.ItemIsEnabled)
                it.setCheckState(Qt.CheckState.Checked if t.get("enabled")
                                 else Qt.CheckState.Unchecked)
                self.tbl_sched.setItem(r, 0, it)
                mark = "▶ " if os.path.abspath(
                    t.get("config_path") or "") == cur else ""
                self.tbl_sched.setItem(r, 1, QTableWidgetItem(
                    mark + (t.get("name") or "")))
                self.tbl_sched.setItem(r, 2, QTableWidgetItem(mode_text(t)))
                self.tbl_sched.setItem(r, 3, QTableWidgetItem(
                    "是" if t.get("push") else "否"))
                self.tbl_sched.setItem(r, 4, QTableWidgetItem(
                    last_run_text(t)))
                self.tbl_sched.setItem(r, 5, QTableWidgetItem(
                    next_run_text(t)))
            if 0 <= keep < self.tbl_sched.rowCount():
                self.tbl_sched.selectRow(keep)
        finally:
            self._sched_refreshing = False

    def _sched_task_at(self, r):
        tasks = self.schedule.get("tasks") or []
        return tasks[r] if 0 <= r < len(tasks) else None

    def _on_enable_all(self, enabled):
        """一键启用/停用全部任务的后台定时。"""
        n = 0
        skipped = []
        for t in load_schedule().get("tasks", []):
            if bool(t.get("enabled")) != enabled:
                p = t.get("config_path") or ""
                if task_lock.is_locked_file(p) and not task_lock.is_unlocked(p):
                    skipped.append(t.get("name") or "")
                    continue
                t["enabled"] = enabled
                persist_task(t)
                n += 1
        # 当前任务勾选框跟着同步（改的是磁盘上的文件，这里只是刷新界面）
        if self.task_path and os.path.exists(self.task_path):
            sch = (task_store.read_task(self.task_path).get("schedule") or {})
            self.cfg["schedule"] = sch
            self.ck_sched_on.blockSignals(True)
            self.ck_sched_on.setChecked(bool(sch.get("enabled")))
            self.ck_sched_on.blockSignals(False)
        self._refresh_sched_table()
        if skipped:
            self._log(f"⚠ 有 {len(skipped)} 个任务已上锁（只读），这次没动它的定时："
                      + "、".join(skipped[:6])
                      + ("…" if len(skipped) > 6 else "")
                      + "　→ 打开那个任务并解锁后再改")
        self._log(f"已{'启用' if enabled else '停用'}全部任务的后台定时"
                  f"（共 {n} 个有改动）")

    def _on_sched_refresh(self):
        self.schedule = load_schedule()
        self._refresh_sched_table()

    def _on_sched_item_changed(self, item):
        """表格里勾「启用」= 直接改那个任务文件里的 enabled。"""
        if self._sched_refreshing or item.column() != 0:
            return
        t = self._sched_task_at(item.row())
        if not t:
            return
        p = t.get("config_path") or ""
        if task_lock.is_locked_file(p) and not task_lock.is_unlocked(p):
            # 这张表能勾任何任务（包括不是当前这个的），锁定任务一律不认
            self._sched_refreshing = True
            item.setCheckState(Qt.CheckState.Checked if t.get("enabled")
                               else Qt.CheckState.Unchecked)
            self._sched_refreshing = False
            self._log(f"任务 [{t.get('name')}] 已上锁（只读）："
                      "启用/停用它的定时要先打开它并解锁")
            return
        t["enabled"] = item.checkState() == Qt.CheckState.Checked
        persist_task(t)
        if os.path.abspath(t.get("config_path") or "") == os.path.abspath(
                self.task_path or ""):
            self.ck_sched_on.setChecked(t["enabled"])
        self._refresh_sched_table()

    def _on_sched_row_dblclick(self, row, col):
        t = self._sched_task_at(row)
        if t and t.get("config_path"):
            self._open_task(t["config_path"])

    def _on_sched_switch(self):
        r = self.tbl_sched.currentRow()
        t = self._sched_task_at(r)
        if not t:
            QMessageBox.warning(self, "提示", "请先选中一个任务")
            return
        self._open_task(t["config_path"])

    def _on_del_sched_task(self):
        r = self.tbl_sched.currentRow()
        t = self._sched_task_at(r)
        if not t:
            QMessageBox.warning(self, "提示", "请先选中一个任务")
            return
        name = t.get("name") or "?"
        is_cur = os.path.abspath(t.get("config_path") or "") == os.path.abspath(
            self.task_path or "")
        if is_cur:
            self._on_task_delete()
            return
        if QMessageBox.question(
                self, "删除任务",
                f"删除任务 [{name}]？\n\n会删除配置文件：\n"
                f"{t.get('config_path')}\n（不可恢复）"
        ) != QMessageBox.StandardButton.Yes:
            return
        try:
            task_store.delete_task(t["config_path"])
        except Exception as e:
            QMessageBox.warning(self, "删除失败", str(e))
            return
        self._log(f"已删除任务 [{name}]")
        self.schedule = load_schedule()
        self._refresh_sched_table()
        self._fill_task_combo()

    def _on_run_sched_now(self):
        r = self.tbl_sched.currentRow()
        t = self._sched_task_at(r)
        if not t:
            QMessageBox.warning(self, "提示", "请先选中一个任务")
            return
        if self._sched_busy:
            QMessageBox.warning(self, "提示", "队列正在执行，请稍候")
            return
        if any(w.isRunning() for w in self.workers):
            QMessageBox.warning(self, "提示", "有手动任务正在执行，请稍候")
            return
        # 跑之前先把界面改动存盘，否则跑的是磁盘上的旧配置
        if os.path.abspath(t.get("config_path") or "") == os.path.abspath(
                self.task_path or ""):
            self._collect_config()
        if not os.path.exists(t.get("config_path") or ""):
            QMessageBox.warning(self, "提示",
                                f"任务文件不存在: {t.get('config_path')}")
            return
        mark_started(t)
        persist_task(t)
        self._submit_sched([t])

    def _sched_tick(self):
        # 每轮现扫目录：别的窗口改过任务、新建的任务都能立刻被发现
        self.schedule = load_schedule()
        self._refresh_sched_table()
        if any(w.isRunning() for w in self.workers):
            return   # 手动点的任务在跑，先不抢，免得同时写同一张表
        # 注意：这里不再因为「队列忙」直接返回。
        # 多个任务同时到点时要全部进队列排队等待，一个一个跑，
        # 否则先跑完的那个会让后面的时间点被白白跳过。
        due = due_tasks(self.schedule)
        if not due:
            return
        for t in due:
            mark_started(t)      # 先标记，防止下一 tick 重复提交
            persist_task(t)
        self._submit_sched(due)

    def _submit_sched(self, tasks):
        if not tasks:
            return
        self._ensure_runner()
        for t in tasks:
            self.runner.submit(t)
        self._sched_busy = True
        waiting = self.runner.pending()
        self.lbl_sched_status.setText(
            f"排队等待 {waiting} 个任务" if waiting else "正在执行")
        self._log("定时执行: %d 个任务入队（%s）%s"
                  % (len(tasks), "、".join(t.get("name", "?") for t in tasks),
                     "，正在跑的任务结束后依次执行" if waiting else ""))

    def _ensure_runner(self):
        if self.runner is None or not self.runner.isRunning():
            self.runner = ScheduleRunner(1800, self)
            self.runner.task_started.connect(self._on_sched_task_started)
            self.runner.task_log.connect(
                lambda s: self._log(f"[定时] {s}"))
            self.runner.task_finished.connect(self._on_sched_task_done)
            self.runner.all_done.connect(self._on_sched_all_done)
            self.runner.start()

    def _on_sched_task_started(self, task):
        self.lbl_sched_status.setText(f"正在执行: {task.get('name', '?')}")
        self._log(f"定时任务开始: {task.get('name', '?')}")
        if getattr(self, "btn_stop", None) is not None:
            self.btn_stop.setEnabled(True)      # 定时任务也能停（杀子进程）
        # 通知用：重置本次运行状态
        self._run_kind = "schedule"
        self._run_t0 = time.time()
        self._run_lines = [f"任务：{task.get('name', '?')}"]
        self._awake_on()

    def _on_sched_task_done(self, task, status, error):
        self._awake_off()
        # 用户点了「停止」→ 子进程是被我们杀的，别记成「失败」（会发失败提醒）
        if getattr(self, "_sched_stopping", False) and status not in ("ok", "skipped"):
            self._sched_stopping = False
            status, error = "stopped", "用户点了停止"
        mark_finished(task, status, error)
        persist_task(task)          # 只写回该任务文件的 schedule 段
        self._refresh_sched_table()
        name = task.get("name", "?")
        if status == "ok":
            self._log(f"定时任务完成: {name}")
        elif status == "skipped":
            self._log(f"定时任务跳过: {name} — {error}")
        elif status == "stopped":
            self._log(f"定时任务已停止: {name}（用户取消，不算失败）")
        else:
            self._log(f"【定时任务{status}】{name}: {error}")
        # 任务结果通知：托盘气泡 + 结果企微 + （失败时）常驻通知
        # 用户主动停止的不发 —— 他知道自己刚点了什么
        if status != "stopped":
            self._notify_run(status, task=task, error=error)
        # 队列里没活了就复位——否则 _sched_busy 一直 True，
        # 往后再到点的任务全被挡住（只跑一次就停的经典坑）
        left = self.runner.pending() if self.runner is not None else 0
        if left == 0:
            self._sched_busy = False
            self.lbl_sched_status.setText("队列空闲")
            if getattr(self, "btn_stop", None) is not None:
                self.btn_stop.setEnabled(bool(self._busy))
        else:
            self.lbl_sched_status.setText(f"还有 {left} 个任务排队等待")

    def _on_sched_all_done(self):
        self._awake_off(force=True)     # 队列空了兜底复位，别一直阻止休眠
        self._sched_busy = False
        self.lbl_sched_status.setText("队列空闲")
        if getattr(self, "btn_stop", None) is not None:
            self.btn_stop.setEnabled(bool(self._busy))
        self._refresh_sched_table()

    # ---------------- 系统托盘 / 执行结果通知

    TRAY_TIP = app_paths.APP_NAME

    def _init_tray(self):
        """任务栏（系统托盘）图标：气泡通知 + 右键菜单。"""
        try:
            if not QSystemTrayIcon.isSystemTrayAvailable():
                self.tray = None
                self._log("提示: 当前环境没有系统托盘，气泡通知将跳过（日志照常记录）")
                return
            self.tray = QSystemTrayIcon(self)
            self.tray.setIcon(self._tray_icon("idle"))
            self.tray.setToolTip(self.TRAY_TIP)
            menu = QMenu()
            menu.addAction("显示主窗口", self._show_from_tray)
            menu.addAction("立即运行当前任务", self._on_run_pipeline)
            menu.addAction("选择任务…", self._on_pick_task)
            menu.addSeparator()
            menu.addAction("打开日志文件夹", self._open_logs_dir)
            menu.addSeparator()
            menu.addAction("退出", self._quit_app)
            self.tray.setContextMenu(menu)
            self.tray.activated.connect(self._on_tray_activated)
            self.tray.show()
            self._update_tray_tip()
        except Exception as e:      # 远程桌面/无托盘环境下不能影响主功能
            self.tray = None
            self._log(f"提示: 托盘图标不可用（{e}）")

    # 运行状态 → 托盘图标右下角的小圆点颜色（图标本身用 assets 里的程序图标）
    STATUS_COLORS = {"ok": "#2e7d32", "failed": "#c62828",
                     "timeout": "#e65100", "skipped": "#607d8b",
                     "running": "#1565c0"}
    STATUS_DEFAULT = "#455a64"

    def _tray_icon(self, status="idle"):
        """托盘图标：优先用 assets 里的程序图标 + 右下角状态圆点；
        图标资源缺失时退回「画个圆圈写个清字」，保证任何环境都有图标。"""
        color = self.STATUS_COLORS.get(status, "")
        path = app_paths.icon_png()
        if path:
            base = QPixmap(path)
            if not base.isNull():
                pm = base.scaled(64, 64,
                                 Qt.AspectRatioMode.KeepAspectRatio,
                                 Qt.TransformationMode.SmoothTransformation)
                if color:                      # 只有非空闲态才画状态点
                    p = QPainter(pm)
                    try:
                        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
                        p.setPen(QPen(QColor("#ffffff"), 3))
                        p.setBrush(QColor(color))
                        p.drawEllipse(40, 40, 22, 22)
                    finally:
                        p.end()
                return QIcon(pm)
        # ------- 兜底：老办法，运行时画 -------
        pm = QPixmap(64, 64)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        try:
            p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(color or self.STATUS_DEFAULT))
            p.drawEllipse(4, 4, 56, 56)
            p.setPen(QColor("#ffffff"))
            f = QFont("Microsoft YaHei", 24)
            f.setBold(True)
            p.setFont(f)
            p.drawText(pm.rect(), Qt.AlignmentFlag.AlignCenter, "清")
        finally:
            p.end()
        return QIcon(pm)

    def _set_tray_icon(self, status="idle"):
        if self.tray is None:
            return
        try:
            self.tray.setIcon(self._tray_icon(status))
            self._update_tray_tip(status)
        except Exception:
            pass

    def _update_tray_tip(self, status=None):
        if self.tray is None:
            return
        name = task_store.task_name(self.task_path) if self.task_path else "—"
        nxt = ""
        for t in (self.schedule.get("tasks") or []):
            if os.path.abspath(t.get("config_path") or "") == \
                    os.path.abspath(self.task_path or ""):
                nxt = next_run_text(t)
                break
        bits = [f"{self.TRAY_TIP} — {name}"]
        if status:
            bits.append(f"上次: {notify.STATUS_CN.get(status, status)}")
        if nxt:
            bits.append(f"下次: {nxt}")
        try:
            self.tray.setToolTip(" ｜ ".join(bits))
        except Exception:
            pass

    def _show_balloon(self, title, msg, status="ok", ms=8000):
        """弹托盘气泡，返回是否真的弹了（没有托盘时返回 False）。"""
        if self.tray is None or not self.tray.isVisible():
            return False
        icon = (QSystemTrayIcon.MessageIcon.Warning
                if status in ("failed", "timeout")
                else QSystemTrayIcon.MessageIcon.Information)
        try:
            self.tray.showMessage(title, msg, icon, max(2000, int(ms or 8000)))
            return True
        except Exception:
            return False

    def _on_tray_activated(self, reason):
        if reason in (QSystemTrayIcon.ActivationReason.DoubleClick,
                      QSystemTrayIcon.ActivationReason.Trigger):
            self._show_from_tray()

    def _show_from_tray(self):
        self.showNormal()
        self.raise_()
        self.activateWindow()

    def _quit_app(self):
        self._really_quit = True
        self.close()

    def _open_logs_dir(self):
        try:
            os.makedirs(notify.LOGS_DIR, exist_ok=True)
            os.startfile(notify.LOGS_DIR)
        except Exception as e:
            self._log(f"打开日志目录失败: {e}")

    def _notify_run(self, status, task=None, error="", result=None,
                    scope="run"):
        """任务结束的统一出口，返回托盘气泡是否弹出。

        scope="run"：托盘气泡 + 结果企微 + （失败时）常驻通知 —— 任务执行结果
        scope="op" ：只弹托盘气泡 —— 推送、测试连接这类附带操作
        """
        n = notify.norm(self.cfg.get("notify"))
        name = (task or {}).get("name") if isinstance(task, dict) else ""
        name = name or (task_store.task_name(self.task_path)
                        if self.task_path else "当前任务")
        dur = (time.time() - self._run_t0) if self._run_t0 else 0
        info = {
            "status": status,
            "task": name,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "duration": int(dur),
            "error": error or "",
        }
        if result:
            info.update({
                "rows": result.get("row_count"),
                "images": len(result.get("images") or []),
                "output": result.get("output_xlsx") or "",
            })
        self._set_tray_icon(status)

        # ① 托盘气泡
        shown = False
        if notify.enabled_for(n["tray"], status):
            title = (f"{notify.STATUS_MARK.get(status, '•')} {name} · "
                     f"{notify.STATUS_CN.get(status, status)}")
            shown = self._show_balloon(
                title, notify.one_line(notify.build_text(n, info)),
                status, n["tray"].get("duration_ms"))
            if not shown:
                self._log(f"[通知] {title}：{notify.one_line(notify.build_text(n, info), 120)}")

        # ② 失败时闪一下任务栏按钮（窗口不在前台才看得到效果）
        if status in ("failed", "timeout") and not self.isActiveWindow():
            QApplication.alert(self, 5000)

        if scope != "run":
            return shown

        # ③ 结果通知：独立的企业微信机器人（放后台线程发，绝不卡界面）
        if n["wecom"].get("enabled"):
            def job(log, progress):
                return notify.send_result(n, info, log=log)

            def done(res):
                state, detail = res
                if state == "sent":
                    self._log("[结果通知] 已发送到企业微信")
                elif state == "error":
                    self._log(f"警告: 结果通知发送失败（{detail}）")
                else:
                    self._log(f"[结果通知] 未发送：{detail}")
            self._run_bg(job, done, "结果通知")

        # ⑤ 失败提醒：把「错在哪 + 最近几行日志」发到单独的微信群
        #    （跟上面的发送清单无关，清单发的是成品，这个是给自己看的）
        if status in ("failed", "timeout"):
            self._send_wx_fail_alert(status, info)

        # ④ 失败常驻通知（不自动消失，点 ✕ 时才把日志落盘）
        if status in ("failed", "timeout") \
                and n["failure_window"].get("enabled"):
            self._show_failure_popup(info, n)
        return shown

    def _send_wx_fail_alert(self, status, info):
        """任务挂了 → 把「错在哪 + 最近几行日志」发到单独的提醒群。

        跟「发送清单」是两条独立的线：清单发的是给业务看的成品报表，
        这条只在失败时发，收件群通常也不一样（自己/值班群）。
        放后台线程发，宁可晚两秒，也不让界面卡住。
        """
        wx_cfg = self.cfg.get("wechat") or {}
        fa = wx_cfg.get("fail_alert") or {}
        if not fa.get("enabled"):
            return
        if status == "timeout" and not fa.get("on_timeout", True):
            return
        if not str(fa.get("groups") or "").strip():
            self._log("[失败提醒] 勾了「任务失败时发到提醒群」，但没填提醒群名")
            return
        lines = list(getattr(self, "_run_lines", None) or [])
        md_cfg = self.cfg.get("mingdao") or {}

        def job(log, progress):
            return wxwork_push.send_fail_alert(
                wx_cfg, md_cfg, info, lines, log=log)

        def done(res):
            state, detail = res
            if state == "sent":
                self._log(f"[失败提醒] 已发到：{detail}")
            elif state == "error":
                self._log(f"警告: 失败提醒没发出去（{detail}）")
            else:
                self._log(f"[失败提醒] 未发送：{detail}")

        self._run_bg(job, done, "失败提醒")

    def _show_failure_popup(self, info, ncfg):
        try:
            pop = FailurePopup(
                info, self._run_lines,
                write_log=bool(ncfg["failure_window"].get("write_log", True)),
                on_closed=self._on_failure_popup_closed)
            self._popups.append(pop)
            pop.show()
            pop.raise_()
            pop.activateWindow()
            self._log(f"[通知] 已弹出失败常驻通知（点 ✕ 关闭时输出日志）")
            return pop
        except Exception as e:
            self._log(f"警告: 失败常驻通知打开失败（{e}）")
            return None

    def _on_failure_popup_closed(self, pop):
        name = pop.info.get("task") or "任务"
        if pop.log_file:
            self._log(f"[{name}] 常驻通知已关闭，日志已输出：{pop.log_file}")
        else:
            self._log(f"[{name}] 常驻通知已关闭（未开启日志输出）")
        if pop in self._popups:
            self._popups.remove(pop)

    def _run_bg(self, fn, done=None, label=""):
        """后台跑个小活（发通知这类网络请求），绝不占界面线程。"""
        w = Worker(fn)
        w.log.connect(self._log)
        if done is not None:
            w.finished_ok.connect(done)
        w.failed.connect(
            lambda tb: self._log(f"警告: {label or '后台任务'}异常"
                                 f"（{tb.strip().splitlines()[-1]}）"))
        w.finished.connect(lambda: self._bg_workers.remove(w)
                           if w in self._bg_workers else None)
        self._bg_workers.append(w)
        w.start()
        return w

    def _on_test_result_notify(self):
        """发一条测试消息，确认结果通知机器人配对了。"""
        cfg = self._collect_config()
        n = notify.norm(cfg.get("notify"))
        if not (n["wecom"].get("key") or "").strip():
            QMessageBox.warning(self, "提示", "请先填写结果通知机器人的 Key")
            return
        n["wecom"]["enabled"] = True          # 测试时无视「启用」开关
        info = {
            "status": "ok",
            "task": (task_store.task_name(self.task_path)
                     if self.task_path else "测试任务") + "（测试）",
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "duration": 95, "rows": 10918, "images": 3,
            "output": "示例-已更新.xlsx",
        }

        def job(log, progress):
            return notify.send_result(n, info, log=log)

        def done(res):
            state, detail = res
            if state == "sent":
                self._log("[结果通知] 测试消息已发送，请到企业微信群里确认")
                QMessageBox.information(self, "结果通知", "测试消息已发送")
            else:
                self._log(f"[结果通知] 测试未发送（{detail}）")
                QMessageBox.warning(self, "结果通知", f"未发送：{detail}")

        self._run_bg(job, done, "结果通知测试")

    def _on_reset_tpl(self):
        self.txt_res_text.setPlainText(DEFAULT_NOTIFY_TEXT)

    def _on_pick_task(self):
        """界面里弹框选任务（替代原来 start.bat 的 CMD 菜单）。"""
        dlg = TaskPicker(self.task_path, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        p = dlg.selected_task()
        if p and os.path.abspath(p) != os.path.abspath(self.task_path or ""):
            self._open_task(p)

    def closeEvent(self, event):
        # 勾了「收进托盘」：关窗只是隐藏，定时任务继续按时跑（托盘右键才真退出）
        tray_cfg = notify.norm(self.cfg.get("notify"))["tray"]
        if (not self._really_quit) and tray_cfg.get("close_to_tray") \
                and self.tray is not None and self.tray.isVisible():
            event.ignore()
            self.hide()
            self._show_balloon("仍在后台运行",
                               "定时任务会继续按时执行；右键托盘图标可退出。",
                               "ok", 6000)
            return
        if self.runner is not None and self.runner.isRunning():
            self._log("正在停止定时任务队列…")
            self.runner.stop()
            if not self.runner.wait(5000):
                self.runner.terminate()
        self._save_config(silent=True)
        if self.tray is not None:
            self.tray.hide()
        super().closeEvent(event)
        app = QApplication.instance()
        if app is not None:
            app.quit()

    # ---------------- 事件

    def _pick_zip(self):
        """选单个文件：压缩包任务选 .zip，表格任务选 xlsx/xls/csv。"""
        if self._source_type() == "table":
            path, _ = QFileDialog.getOpenFileName(
                self, "选择原始表表格文件",
                filter="表格 (*.xlsx *.xlsm *.xls *.csv *.tsv);;所有文件 (*.*)")
        else:
            path, _ = QFileDialog.getOpenFileName(
                self, "选择原始表压缩包",
                filter="ZIP (*.zip);;所有文件 (*.*)")
        if path:
            self.ed_zip.setText(path)

    def _pick_zip_dir(self):
        path = QFileDialog.getExistingDirectory(
            self, "选择原始表所在文件夹（网页下载目录）")
        if path:
            self.ed_zip_dir.setText(path)
            self._on_detect_zip()

    def _pick_dir(self):
        path = QFileDialog.getExistingDirectory(self, "选择解压输出目录")
        if path:
            self.ed_outdir.setText(path)

    def _pick_template(self):
        path, _ = QFileDialog.getOpenFileName(self, "选择通报模板",
                                              filter="Excel (*.xlsx *.xls)")
        if path:
            self.ed_template.setText(path)

    def _pick_out_dir(self):
        path = QFileDialog.getExistingDirectory(self, "选择成品输出目录")
        if path:
            self.ed_tpl_out.setText(path)

    def _pick_mingdao_cfg(self):
        path, _ = QFileDialog.getOpenFileName(self, "选择明道云接口配置",
                                              filter="JSON (*.json)")
        if path:
            self.ed_md_cfg.setText(path)

    def _collect_push_filter(self):
        """把界面上的写入筛选整理成要落盘的配置。

        界面没建过（老任务 / 刚打开别的任务）时回落到 cfg 里原有的值，
        不能直接给空 —— 否则一保存就把配好的条件抹掉了。
        """
        pf = getattr(self, "_push_filter", None)
        if not isinstance(pf, dict):
            pf = (self.cfg.get("mingdao") or {}).get("push_filter") or {}
        conds = []
        for c in (pf.get("conditions") or []):
            if not isinstance(c, dict):
                continue
            col = str(c.get("column") or "").strip()
            if not col:
                continue
            conds.append({
                "column": col,
                "op": str(c.get("op") or "eq").strip().lower(),
                "value": "" if c.get("value") is None else str(c.get("value")),
            })
        return {
            "enabled": bool(pf.get("enabled")),
            "logic": "or" if str(pf.get("logic") or "and").lower() == "or"
                     else "and",
            "conditions": conds,
        }

    def _collect_config(self):
        """把界面上的值收回配置字典。"""
        images = []
        for r in range(self.tbl_images.rowCount()):
            sheet_w = self.tbl_images.cellWidget(r, 2)
            sheet_text = (sheet_w.currentText() if sheet_w is not None
                          and hasattr(sheet_w, "currentText")
                          else (self.tbl_images.item(r, 2).text()
                                if self.tbl_images.item(r, 2) else ""))
            images.append({
                "checked": self.tbl_images.item(r, 0).checkState()
                == Qt.CheckState.Checked,
                "name": self.tbl_images.item(r, 1).text(),
                "sheet": sheet_text.strip(),
                "range": self.tbl_images.item(r, 3).text(),
            })
        src_type = self._source_type()
        self.cfg["zip"] = {
            "mode": "file" if self.rb_file.isChecked() else "folder",
            # 来源类型：zip=压缩包（解压） / table=直接表格文件（不解压）
            "source_type": src_type,
            "dir": self.ed_zip_dir.text().strip(),
            "pattern": self.ed_zip_pat.text().strip()
            or ("*.zip" if src_type == "zip" else TABLE_PATTERN),
            "name_contains": self.ed_zip_contains.text().strip(),
            # 是否连子文件夹一起监控
            "recursive": self.ck_zip_sub.isChecked(),
            "min_age_sec": self.sp_zip_age.value(),
            "skip_same": self.ck_zip_skip.isChecked(),
            "path": self.ed_zip.text().strip(),
            # 表格文件不需要密码：切过去时保留已填的密码，切回来不用重填
            "password": self.ed_pwd.text(),
            "out_dir": self.ed_outdir.text().strip(),
        }
        # 源文件里的哪一页（空=第一个）；每段可以不一样
        self.cfg["source_sheet"] = (self.ed_source_sheet.text().strip()
                                    if hasattr(self, "ed_source_sheet") else "")
        # ② 原始表预筛：通用条件（列 + 条件 + 值），跟写入筛选同一个结构。
        # 老字段一律写空，避免升级后同一份条件被应用两次
        _sf = dict(getattr(self, "_source_filter", None) or {})
        self.cfg["filter"] = {
            "enabled": bool(self.ck_filter_on.isChecked()),
            "logic": (_sf.get("logic") or "and"),
            "conditions": list(_sf.get("conditions") or []),
            # 删除列：源表这几列不进成品表。跟上面的「启用原始表预筛」
            # 是两个独立开关（那个筛行、这个删列），各勾各的。
            "drop_enabled": bool(self.ck_drop_on.isChecked()),
            "drop_cols": [str(c).strip()
                          for c in (_sf.get("drop_cols") or [])
                          if str(c).strip()],
            "date_column": "", "start_date": "", "end_date": "",
            "county_column": "", "counties": "", "status_column": "",
            "statuses": "",
        }
        self.cfg["template"]["path"] = self.ed_template.text().strip()
        self.cfg["template"]["output_dir"] = self.ed_tpl_out.text().strip() \
            or "output"
        self.cfg["template"]["keep_outputs"] = int(self.sp_keep.value())
        self.cfg["template"]["freeze_values"] = bool(self.ck_freeze.isChecked())
        self.cfg["template"]["sheets"] = self._collect_write_items()
        self.cfg["images"] = images
        self.cfg["wecom"] = {
            # 启用开关：关掉后定时任务也不会推企业微信
            "enabled": self.ck_wc_enabled.isChecked(),
            "key": self.ed_wecom_key.text().strip(),
            "send_text": self.ck_wc_text.isChecked(),
            "send_images": self.ck_wc_img.isChecked(),
            "send_file": self.ck_wc_file.isChecked(),
            "push_text": self.ed_push_text.text().strip(),
        }
        # ---- 微信群：token 从明道云字段现读，发送清单按顺序发
        self.cfg["wechat"] = self._wx_cfg()
        # ---- 发送用表格：发原表 / 发精选表（微信、企微共用这一份设置）
        self.cfg["send_book"] = self._send_book_cfg()
        # ---- 明道云：接口授权 + 工作表 + 字段对照 + 上传模式
        field_map, summary_cells = {}, {}
        for r in range(self.tbl_fields.rowCount()):
            name = self._cell_text(self.tbl_fields, r, 0)
            if not name:
                continue
            cid = self._cell_text(self.tbl_fields, r, 2, prefer_data=True)
            cell = self._cell_text(self.tbl_fields, r, 1)
            if cid:
                field_map[name] = cid
            if cell:
                summary_cells[name] = cell
        if not summary_cells:
            summary_cells = {"日期": "通报!A1"}

        auto_create = bool(self.ck_auto_create.isChecked())
        col_map, auto_cols = {}, []
        for r in range(self.tbl_detail.rowCount()):
            src = self._cell_text(self.tbl_detail, r, 0)
            cid = self._cell_text(self.tbl_detail, r, 1, prefer_data=True)
            if not src:
                continue
            if cid:
                col_map[src] = cid
            else:
                # 下拉留空的列一律记住（建不建字段由 auto_create 决定）。
                # 以前只在勾了自动新建时才记，导致「选了列但没勾」保存后列就没了。
                auto_cols.append(src)

        key_cid = self.ed_md_key_field.text().strip()
        if not key_cid:
            i = self.cmb_key_field.currentIndex()
            key_cid = (self.cmb_key_field.itemData(i)
                       or self.cmb_key_field.currentText().split("（")[-1]
                       .rstrip("）")).strip() if i >= 0 else ""
        idx = self.cmb_pre_field.currentIndex()
        if idx >= 0:
            pre_cid = (self.cmb_pre_field.itemData(idx)
                       or self.cmb_pre_field.currentText().split("（")[-1]
                       .rstrip("）")).strip()
        else:
            pre_cid = self.cmb_pre_field.currentText().strip()

        _auth_cfg = self._md_client_cfg()
        self.cfg["mingdao"] = {
            # 启用开关：关掉后不往明道云写数据（回拉比对不受影响）
            "push_enabled": self.ck_md_enabled.isChecked(),
            # 地址/AppKey 统一走 _md_client_cfg：粘了整条 URL 时那里的
            # appKey 是从地址里解析出来的，这里要是直接读输入框就丢了
            "base_url": _auth_cfg.get("base_url") or self._md_base_clean(),
            "app_key": (_auth_cfg.get("app_key") or "").strip(),
            "secret_key": self.ed_md_secret.text(),
            "sign_mode": self.cfg["mingdao"].get("sign_mode", "auto"),
            "sign_algo": self.cfg["mingdao"].get("sign_algo", "sha256"),
            "sign_order": self.cfg["mingdao"].get(
                "sign_order", ["secret_key", "app_key", "timestamp"]),
            "sign_use_timestamp": self.cfg["mingdao"].get(
                "sign_use_timestamp", True),
            "sign_hmac": self.cfg["mingdao"].get("sign_hmac", False),
            "sign_ts_unit": self.cfg["mingdao"].get("sign_ts_unit", "ms"),
            # 粘贴整条 URL 时带过来的现成 sign，优先于自己算
            "sign_override": self._md_url_override()[0] or "",
            "sign_ts_override": self._md_url_override()[1] or "",
            "config_path": self.ed_md_cfg.text().strip(),
            # 写入时触发明道云工作流（triggerWorkflow 参数）
            "trigger_workflow": self.ck_md_trigger.isChecked(),
        }
        # ---- 上传目标（一个目标 = 成品里的一张 sheet → 一张明道云表）
        # 和数据段解耦：同一张本地 sheet 可以挂多个目标，各写各的明道云表、
        # 各用各的比对字段，不用把整段（源文件/筛选/映射）复制一遍。
        md_target = {
            "worksheet_id": self._ws_id(),
            # 表名一起存：下次载入任务能直接显示「表名（ID）」，
            # 不用点「加载工作表」也认得出是哪张表
            "worksheet_name": self._ws_name(),
            "view_id": ((self.cmb_md_view.currentData()
                         or self.cmb_md_view.currentText().strip())
                        if self.cmb_md_view.currentIndex() > 0 else ""),
            "option_value_type": 2 if self.ck_opt_new.isChecked() else 1,
            # 写入时触发明道云工作流：**每个上传目标自己一份**
            # （有的表挂了「新增/更新时」工作流，有的没挂）。
            # 早先它被当成全局键，勾一个目标其它目标跟着变，用户报了才改。
            "trigger_workflow": self.ck_md_trigger.isChecked(),
            "key_control_id": key_cid,
            "field_map": field_map,
            "summary_cells": summary_cells,
            "mode": "detail" if self.tabs_upload.currentIndex() == 1
                    else "summary",
            "detail": {
                "sheet": self.cmb_src_sheet.currentText().strip(),
                "start_row": self.sp_src_row.value(),
                # 列名在第几行（有些表第 1 行是列序号/标题，真正的表头在第 2 行）
                "header_row": self.sp_head_row.value(),
                "col_map": col_map,
                # 下拉留空的列：勾了自动新建就按列名建字段再写
                "auto_create": auto_create,
                "auto_cols": auto_cols,
                # 关键字段对上已有行时：update=覆盖 / skip=跳过只新增
                "on_existing": (self.cmb_on_existing.currentData() or "update"),
                # 一致模式：写完把明道云上「生成表里没有的行」删掉
                "sync_delete": bool(self.ck_sync_delete.isChecked()),
                "sync_delete_max_ratio": self.sp_sync_ratio.value() / 100.0,
                "sync_delete_thorough": bool(self.ck_sync_thorough.isChecked()),
                # 没有关键字段值的历史行也删掉（默认 True，见 defaults 注释）
                "sync_delete_keyless": stages_mod._truthy(
                    (self.cfg.get("mingdao") or {}).get("detail", {})
                    .get("sync_delete_keyless"), True),
                # 小数位数不写在这里：它是全局的，写在 mingdao 顶层。
                # （老任务文件里 detail.round_digits 还认，但保存一次就会被
                #   清掉，否则界面上改了顶层也压不过它）
                # 明道云上「有行但判重字段整列是空的」时是否照写。
                # 没有界面：默认 False（拦住，免得每次多一批重复行），
                # 想从零灌空表就手工把任务文件里这个值改成 true。
                # 注意默认值必须和 defaults.py 一致（False）—— 以前这里写成
                # True，导致每保存一次就把用户手改的 false 悄悄变回 true。
                "allow_keyless": stages_mod._truthy(
                    (self.cfg.get("mingdao") or {}).get("detail", {})
                    .get("allow_keyless"), False),
            },
            # 写入筛选：成品表全量生成，只挑符合条件的行写进明道云
            "push_filter": self._collect_push_filter(),
            # 明道云预过滤（增量生成）配置
            "prefilter": {
                "pull": self.ck_pre_pull.isChecked(),
                "enabled": self.ck_pre.isChecked(),
                # push=只影响明道云写入（本地全量）/ generate=老行为，成品表也剔
                "apply_at": ("push" if self.ck_pre_at_push.isChecked()
                             else "generate"),
                "worksheet_id": self._ws_id(),
                "remote_control_id": pre_cid,
                "manual_control_id": self.ed_pre_manual.text().strip(),
                "extra_fields": self.ck_pre_extra.isChecked(),
                "match_field": self.ed_pre_match.text().strip(),
                "on_error": "fail" if self.cmb_pre_onerr.currentIndex() == 1
                            else "keep_all",
            },
        }
        # 每个目标都是独立的一份配置，必须深拷贝：浅拷贝会让两个目标
        # 共用同一个 mingdao/detail 对象，改一个另一个跟着变。
        ups = [copy.deepcopy(u) for u in (getattr(self, "_uploads", None) or [])]
        if not ups:
            ups = stages_mod.normalize_uploads(self.cfg)
        _ui = max(0, min(int(getattr(self, "_upload_idx", 0) or 0), len(ups) - 1))
        cur = dict(ups[_ui]) if ups else {}
        cur["name"] = str(cur.get("name") or f"上传目标{_ui + 1}")
        if hasattr(self, "ck_upload_on"):
            cur["enabled"] = self.ck_upload_on.isChecked()
        cur.setdefault("enabled", True)
        cur["sheet"] = md_target["detail"]["sheet"]
        # 上传前静态化（LET/FILTER 动态数组表必须先转成普通表才能读到行）
        _st_on = bool(getattr(self, "ck_static", None)
                      and self.ck_static.isChecked())
        cur["static"] = {
            "mode": (str(self.cmb_static_mode.currentData() or "auto")
                     if _st_on else "off"),
            "source": (self.cmb_static_src.currentText().strip()
                       if _st_on else ""),
            "name": self.ed_static_name.text().strip(),
            "keep": bool(self.ck_static_keep.isChecked()),
        }
        cur["mingdao"] = copy.deepcopy(md_target)
        if ups:
            cur.setdefault("stage", None)
            ups[_ui] = cur
        self._uploads = ups
        self.cfg["mingdao"] = {
            # 启用开关：关掉后不往明道云写数据（回拉比对不受影响）
            "push_enabled": self.ck_md_enabled.isChecked(),
            # 数值列保留几位小数：**全局一份**，汇总上传 + 明细上传都吃它。
            # 不勾 = 0 = 原样上传。以前写在每个目标的 detail 里，换个目标
            # （或者走汇总上传那条路）就失效了，只有明细那张表会取整。
            "round_digits": (self.sp_round_digits.value()
                             if self.ck_round.isChecked() else 0),
            # 地址/AppKey 统一走 _md_client_cfg：粘了整条 URL 时那里的
            # appKey 是从地址里解析出来的，这里要是直接读输入框就丢了
            "base_url": _auth_cfg.get("base_url") or self._md_base_clean(),
            "app_key": (_auth_cfg.get("app_key") or "").strip(),
            "secret_key": self.ed_md_secret.text(),
            "sign_mode": self.cfg["mingdao"].get("sign_mode", "auto"),
            "sign_algo": self.cfg["mingdao"].get("sign_algo", "sha256"),
            "sign_order": self.cfg["mingdao"].get(
                "sign_order", ["secret_key", "app_key", "timestamp"]),
            "sign_use_timestamp": self.cfg["mingdao"].get(
                "sign_use_timestamp", True),
            "sign_hmac": self.cfg["mingdao"].get("sign_hmac", False),
            "sign_ts_unit": self.cfg["mingdao"].get("sign_ts_unit", "ms"),
            # 粘贴整条 URL 时带过来的现成 sign，优先于自己算
            "sign_override": self._md_url_override()[0] or "",
            "sign_ts_override": self._md_url_override()[1] or "",
            "config_path": self.ed_md_cfg.text().strip(),
            # 写入时触发明道云工作流（triggerWorkflow 参数）：任务级开关
            "trigger_workflow": self.ck_md_trigger.isChecked(),
            # 顶层这份 = 当前正在编辑的目标，老版本程序/旧代码照样能读
            **copy.deepcopy(md_target),
            "uploads": ups,
        }
        # ---- 执行结果通知（托盘 / 失败常驻 / 独立企微）
        old_n = self.cfg.get("notify") or {}
        self.cfg["notify"] = {
            "tray": {
                "enabled": self.ck_tray_on.isChecked(),
                "on_ok": self.ck_tray_ok.isChecked(),
                "on_failed": self.ck_tray_fail.isChecked(),
                "on_skipped": self.ck_tray_skip.isChecked(),
                "close_to_tray": self.ck_tray_close.isChecked(),
                "duration_ms": int((old_n.get("tray") or {})
                                   .get("duration_ms") or 8000),
            },
            "failure_window": {
                "enabled": self.ck_failpop.isChecked(),
                "write_log": self.ck_failpop_log.isChecked(),
            },
            "wecom": {
                "enabled": self.ck_res_on.isChecked(),
                "key": self.ed_res_key.text().strip(),
                "on_ok": self.ck_res_ok.isChecked(),
                "on_failed": self.ck_res_fail.isChecked(),
                "on_skipped": self.ck_res_skip.isChecked(),
                "title": self.ed_res_title.text().strip(),
                "text": self.txt_res_text.toPlainText().strip(),
            },
        }
        # ---- ⑨ 抓取：先下源表再走流水线（一个任务可配多个表）
        if hasattr(self, "tbl_fetch"):
            self.cfg["fetch"] = self._fetch_config()
        # 界面上的控件只对应「当前数据段」：写回 stages，并同步顶层镜像
        self._sync_stages(self.cfg)
        self._save_config()
        return self.cfg

    @staticmethod
    def _cell_text(tbl, r, c, prefer_data=False):
        """读表格单元格文本；下拉框可取 userData（controlId）。"""
        w = tbl.cellWidget(r, c)
        if w is not None and hasattr(w, "currentText"):
            if prefer_data:
                d = w.currentData()
                if d:
                    return str(d)
                txt = w.currentText()
                # 形如 "字段名（controlId）" → 取括号里的 controlId
                if "（" in txt and txt.endswith("）"):
                    return txt.split("（")[-1][:-1]
                return txt.strip()
            return w.currentText().strip()
        it = tbl.item(r, c)
        return it.text().strip() if it else ""

    def _on_run_clicked(self):
        """用户手点「开始处理」：清掉弹窗登录的连弹计数，并记住续跑入口。"""
        self._site_login_tries = 0
        self._retry_after_login = self._on_run_pipeline
        self._on_run_pipeline()

    def _on_run_pipeline(self):
        cfg = self._collect_config()
        self._cancel.clear()          # 上一轮的「停止」标记别带到这一轮
        z = cfg["zip"]
        src_type = norm_source_type(z.get("source_type"))
        label = source_label(src_type)
        # ⑨ 抓取开着：源表是刚下下来的，别再做「文件夹里有没有旧文件」的预检，
        # 也别让 min_age 把刚写完的文件当成「还在下载」跳过
        fetch_items = fetch_json.active_items(cfg)
        fetch_on = bool(fetch_items)
        if fetch_on and not cfg["fetch"].get("enabled"):
            fetch_on = False
        if fetch_on:
            self._check_fetch_dups()
            self._log(f"抓取已启用：本次先下载 {len(fetch_items)} 个源表"
                      f"（{'、'.join(i['name'] for i in fetch_items[:6])}"
                      f"{'…' if len(fetch_items) > 6 else ''}）")
        if z.get("mode") == "file":
            if not z.get("path"):
                QMessageBox.warning(self, "提示", f"请先选择原始表{label}")
                return
            if not os.path.exists(z["path"]):
                QMessageBox.warning(self, "提示",
                                    f"{label}不存在：\n{z['path']}")
                return
        else:
            if not z.get("dir"):
                QMessageBox.warning(
                    self, "提示",
                    f"请先选择「{label}文件夹」"
                    f"（定时运行靠它自动取最新文件）")
                return
            if not os.path.isdir(z["dir"]):
                QMessageBox.warning(
                    self, "提示",
                    f"{label}文件夹不存在：\n{z['dir']}\n\n"
                    "换电脑、改用户名或文件夹挪过位置时，任务里存的还是"
                    "旧路径。\n请点「选择文件夹」重新指到本机的目录，"
                    "再点「保存任务」。\n\n"
                    "（其它设置不用重配）")
                return
            # 跑之前先确认目录里真有可处理的文件，别等流水线跑起来才报错
            if fetch_on:
                self._log("源表由抓取生成，跳过「文件夹里有没有文件」的预检")
            else:
                found, desc = find_latest_source(
                    z["dir"], source_type=src_type,
                    pattern=z.get("pattern") or "",
                    name_contains=z.get("name_contains", ""),
                    min_age_sec=int(z.get("min_age_sec") or 0),
                    recursive=bool(z.get("recursive")))
                if not found:
                    QMessageBox.warning(self, "提示",
                                        f"文件夹里没有可处理的{label}：\n{desc}")
                    return
                self.lbl_zip_found.setText("✔ " + desc)
                self._log(f"本次处理: {desc}")
        if not cfg["template"]["path"]:
            QMessageBox.warning(self, "提示", "请先选择通报表模板")
            return
        if not os.path.exists(cfg["template"]["path"]):
            QMessageBox.warning(
                self, "提示",
                f"模板文件不存在：\n{cfg['template']['path']}\n\n"
                "换电脑、改用户名或文件挪过位置时，任务里存的还是旧路径。\n"
                "请点「选择模板」重新指到本机的模板文件，再点「保存任务」。\n\n"
                "（其它设置不用重配）")
            return
        if not cfg["template"]["sheets"]:
            QMessageBox.warning(self, "提示",
                                "请至少配置一条写入设置（Sheet/起始列/公式列）")
            return
        pre = cfg["mingdao"].get("prefilter") or {}
        need_pull = bool(pre.get("pull", True)) and (
            bool(pre.get("enabled")) or bool(pre.get("extra_fields")))
        if need_pull:
            missing = []
            if not pre.get("match_field"):
                missing.append("匹配字段(源表列名)")
            if not pre.get("remote_control_id"):
                missing.append("明道云关键字段(controlId)")
            if not pre.get("worksheet_id"):
                missing.append("目标工作表")
            if missing:
                QMessageBox.warning(
                    self, "提示",
                    "已勾选「回拉明道云数据比对」，但还缺：\n  - "
                    + "\n  - ".join(missing))
                return
        self._set_busy(True)
        self.progress.setValue(5)
        # 通知用：记开始时间、清空本次日志、标记是流水线任务
        self._run_kind = "pipeline"
        self._run_t0 = time.time()
        self._run_lines = []
        self._awake_on()
        # 注意：Worker 按 fn(log, progress) 调用，run_pipeline 的签名是
        # (cfg, log=print, progress=None)——直接把 run_pipeline 交给 Worker
        # 会让 cfg 变成 log.emit（内置方法），报
        # "'builtin_function_or_method' object has no attribute 'get'"。
        # 这里必须包一层把 cfg 绑进去，并把 progress 真正传下去（不然进度条
        # 从头到尾停在 5%）。
        worker = Worker(
            lambda log, progress: self._run_with_retry(cfg, log, progress,
                                                       fetch_on))
        worker.log.connect(self._log)
        worker.progress.connect(self.progress.setValue)
        worker.finished_ok.connect(self._on_pipeline_done)
        worker.failed.connect(self._on_worker_failed)
        self.workers.append(worker)
        worker.start()

    def _run_with_retry(self, cfg, log, progress, fetch_on):
        """手动「开始处理」：失败按任务配置自动重试（次数/间隔在 ⑥ 里设）。

        手动跑也一样重试 —— 但界面上人会盯着，所以多打两行日志说明
        「现在是在等重试，不是卡死了」。每次回调都看一眼「停止」标记，
        点了停止就把异常抛出去（RunCancelled），不会继续跑下一轮。
        """
        self._pending_url_fix = []       # 本次运行猜中的导出地址，跑完再落盘
        self._pending_fetch_err = ""     # 本次抓取的全部失败原因（判登录过期用）
        pol = retry_policy.plan(cfg)

        def _check():
            if self._cancel.is_set():
                raise RunCancelled("用户点了停止")

        def glog(msg):
            _check()
            log(msg)

        def gprog(v):
            _check()
            progress(v)

        attempt = 0
        while True:
            _check()
            try:
                return self._run_with_fetch(cfg, glog, gprog, fetch_on)
            except RunCancelled:
                raise
            except Exception as e:
                # 会话过期（大票根过期）重试多少次都一样：立刻抛出去，让
                # 失败处理弹「站点登录」框（登完自动续跑）。否则用户先得
                # 盯着三轮「60 秒后自动重试」的倒计时，才看到登录框。
                if self._need_site_login(str(e)):
                    log("✘ 站点会话过期，不再等自动重试，直接弹登录框")
                    raise
                if attempt >= pol["times"] or not retry_policy.is_retryable(e):
                    if attempt and pol["times"] > 0:
                        log(f"  已自动重试 {attempt} 次仍失败，放弃")
                    raise
                attempt += 1
                log(f"✘ 本次失败：{retry_policy.err_text(e)}")
                log(f"  {pol['gap_sec']} 秒后自动重试（第 {attempt}/"
                    f"{pol['times']} 次），这期间没有卡死，是在等下一次"
                    "（点「停止」可取消）")

                def _tick(done, total):
                    if done and done % 30 == 0 and done < total:
                        log(f"  重试倒计时：还剩 {total - done} 秒")

                if not retry_policy.wait(pol["gap_sec"],
                                         should_stop=self._cancel.is_set,
                                         on_tick=_tick):
                    raise RunCancelled("用户点了停止")
                progress(2)

    def _run_with_fetch(self, cfg, log, progress, fetch_on):
        """⑨ 抓取 → 流水线（界面「开始处理」和定时任务走同一套）。

        抓取失败默认 = 任务失败（不再拿旧文件凑一份错的通报），
        这样失败提醒里能看到是哪张表没抓到。

        跑在 Worker 线程里，所以这里只把「猜中的导出地址」记到
        ``self._pending_url_fix``，真正的写界面 + 落盘交给主线程的
        ``_apply_pending_url_fix()``（Qt 控件不能跨线程碰）。
        """
        c = dict(cfg)
        c["zip"] = dict(cfg.get("zip") or {})
        if fetch_on:
            progress(3)
            batch = fetch_json.run_batch(cfg, log=log)
            # 「原地址回的不是文件 → 自动改成导出接口」这种，当场记下来，
            # 跑完统一写进任务配置。不记的话每次都要重猜一遍（多一次
            # 无效请求 + 一次 judge 预热）。
            got_fix = [(str(r.get("name") or ""), str(r.get("url_fix") or ""))
                       for r in (batch.get("items") or []) if r.get("url_fix")]
            if got_fix:
                # 重试时第 2 轮可能没有（地址已经是对的），别把第 1 轮的覆盖掉
                cur = list(getattr(self, "_pending_url_fix", None) or [])
                self._pending_url_fix = cur + [g for g in got_fix
                                               if g not in cur]
            if not batch["ok"]:
                if (cfg.get("fetch") or {}).get("fail_task", True):
                    # 全量失败清单单独存一份：判「要不要弹站点登录框」时要用它
                    # （fail_text 只挑前 6 条，会话过期那条可能排第 7）。
                    # 但异常消息里只带 fail_text —— 10 个表全挂时把 10 条原文
                    # 在日志里重复列两遍纯属噪音。
                    self._pending_fetch_err = fetch_json.all_errors_text(batch)
                    raise PipelineError(
                        "抓取失败：" + fetch_json.fail_text(batch))
                log("⚠ 有表没抓到，但没勾「失败算任务失败」→ 用 ① 里已有文件继续")
            # 刚下下来的文件 mtime 就是现在，别被「太新先跳过」挡在门外
            c["zip"]["min_age_sec"] = 0
            sts = []
            for st in (cfg.get("stages") or []):
                s2 = dict(st)
                z2 = dict(st.get("zip") or {})
                z2["min_age_sec"] = 0
                s2["zip"] = z2
                sts.append(s2)
            if sts:
                c["stages"] = sts
            progress(8)
        return run_pipeline(c, log=log, progress=progress)

    def _on_stop_run(self):
        """用户点「停止」：中断手动运行 / 结束正在跑的定时任务。

        为什么不能立刻强杀：写表 / WPS 算公式是外部进程在动，中途杀掉会留下
        写坏的 xlsx 或锁住的文件。所以这里只是「不再往下走」—— 每个阶段的
        日志、进度回调都会检查这个标记，做完手上这一步就停。
        定时任务是隔离子进程，可以直接杀（ScheduleRunner.stop 就是这么做的）。
        """
        running_sched = bool(self.runner is not None and self.runner.isRunning()
                             and (self._sched_busy or self.runner.pending()))
        if not self._busy and not running_sched:
            self._log("当前没有在跑的任务")
            self.btn_stop.setEnabled(False)
            return
        self._cancel.set()
        self.btn_stop.setEnabled(False)
        self._log("已请求停止：正在进行的这一步做完就停"
                  "（抓取中会立刻断；写表/算公式要等这一步结束）")
        if self.runner is not None and self.runner.isRunning():
            self._sched_stopping = True
            self.runner.stop()        # 杀当前子进程 + 清空排队
            self._log("定时任务：已结束当前子进程，排队中的任务不再执行")

    def _on_pipeline_done(self, result):
        self.last_result = result
        self.progress.setValue(100)
        self._set_busy(False)
        self._awake_off()
        # 抓取时自动推出来的导出地址，跑完写进任务配置（不然每次都重猜一遍）
        self._apply_pending_url_fix()
        self._log(f"处理完成：{result['row_count']} 行，"
                  f"{len(result['images'])} 张截图 → {result['output_xlsx']}")
        self._save_run_log("ok")
        # 成功：托盘气泡 + 结果企微；没有托盘（远程桌面/服务环境）才弹对话框
        if not self._notify_run("ok", result=result):
            QMessageBox.information(
                self, "完成",
                f"通报表已生成：\n{result['output_xlsx']}\n\n"
                f"截图 {len(result['images'])} 张，"
                f"可在下方推送到企业微信/明道云")
        # 和定时任务对齐：勾了「跑完自动推送」就直接推，不用再手点
        self._auto_push_after_run()

    def _auto_push_after_run(self):
        """界面跑完后按任务的「跑完自动推送」自动上传明道云 / 发企微。

        以前只有定时任务（run_once.py --push）会自动推，界面点「开始处理」
        跑完还得再点两个按钮——两套行为，容易漏。现在统一成一套：
        勾了「跑完自动推送」就自动串行推一次，不想推就取消勾选。
        """
        if not self.ck_sched_push.isChecked():
            self._log("未勾选「跑完自动推送」→ 本次不推企业微信/明道云"
                      "（需要时点左边按钮手动推）")
            return
        if not self.last_result:
            return
        cfg = self._collect_config()
        wc = cfg.get("wecom") or {}
        wx = cfg.get("wechat") or {}
        md = cfg.get("mingdao") or {}
        do_wc = bool(wc.get("enabled") and wc.get("key"))
        do_wx = bool(wx.get("enabled")
                     and wxwork_push.split_groups(wx.get("groups")))
        do_md = bool(md.get("push_enabled"))
        if not (do_wc or do_wx or do_md):
            self._log("企业微信/微信/明道云都是关闭状态 → 跳过自动推送")
            return
        out_xlsx = self.last_result.get("output_xlsx")
        images = list(self.last_result.get("images") or [])
        wx_info = self._wx_run_info()
        self._log("按「跑完自动推送」自动处理："
                  + "、".join(n for n, on in (("企业微信", do_wc),
                                              ("微信群", do_wx),
                                              ("明道云", do_md)) if on))

        def job(log, progress):
            msgs = []
            if do_wc:
                try:
                    robot = WecomRobot(wc["key"], log=log)
                    now = datetime.now()
                    text = (wc.get("push_text") or "装机清零通报-{date}").format(
                        date=now.strftime("%Y-%m-%d"),
                        time=now.strftime("%H:%M"))
                    msgs.append("企业微信：" + str(
                        _push_wecom_file(robot, out_xlsx if wc.get("send_file")
                                         else None,
                                         cfg.get("send_book"), log,
                                         text=text if wc.get("send_text") else "",
                                         images=images if wc.get("send_images")
                                         else None)))
                except Exception as e:
                    log(f"企业微信推送失败：{e}")
                    msgs.append(f"企业微信失败：{e}")
            if do_wx:
                try:
                    msgs.append("微信群：" + str(wxwork_push.send_all(
                        wx, md, wx_info, log=log,
                        book_cfg=cfg.get("send_book"))))
                except Exception as e:
                    log(f"微信群发送失败：{e}")
                    msgs.append(f"微信群失败：{e}")
            if do_md:
                try:
                    from mingdao_push import push_stages
                    # 多段：每段传自己的工作表；单段：等价于以前的一次 push
                    msgs.append("明道云：" + str(push_stages(
                        cfg, out_xlsx, (self.last_result or {}).get("stages"),
                        log=log)))
                except Exception as e:
                    log(f"明道云上传失败：{e}")
                    msgs.append(f"明道云失败：{e}")
            return "；".join(msgs) or "没有需要推送的内容"

        def done(msg):
            # 自动推送里任何一路挂了都要喊备用群：job 把异常吃掉了
            #（多路推送不能一路失败把其他路的成功信息盖掉），所以在这里判
            text = str(msg or "")
            if "失败" in text:
                self._send_wx_fail_alert("failed", {
                    "status": "failed",
                    "task": (task_store.task_name(self.task_path)
                             if self.task_path else "当前任务") + "（自动推送）",
                    "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "error": text,
                })

        self._run_worker(job, "自动推送", done=done)

    def _on_push_wecom(self):
        if not self.ck_wc_enabled.isChecked():
            QMessageBox.information(
                self, "提示",
                "企业微信发送当前是关闭状态。\n\n"
                "要发送请先勾上「启用企业微信发送」。")
            return
        if not self.last_result:
            QMessageBox.warning(self, "提示", "请先「开始处理」生成通报表和截图")
            return
        cfg = self._collect_config()
        if not cfg["wecom"]["key"]:
            QMessageBox.warning(self, "提示", "请先填写企业微信机器人 key")
            return

        def job(log, progress):
            robot = WecomRobot(cfg["wecom"]["key"], log=log)
            now = datetime.now()
            text = cfg["wecom"]["push_text"].format(
                date=now.strftime("%Y-%m-%d"), time=now.strftime("%H:%M"))
            return _push_wecom_file(
                robot,
                self.last_result["output_xlsx"] if cfg["wecom"]["send_file"]
                else None,
                cfg.get("send_book"), log,
                text=text if cfg["wecom"]["send_text"] else "",
                images=(self.last_result["images"]
                        if cfg["wecom"]["send_images"] else None))

        self._run_worker(job, "企业微信推送", alert_on_fail=True)

    def _wx_run_info(self):
        """给微信模板用的运行信息（时间类占位符在发送那一刻才算）。"""
        r = self.last_result or {}
        return {
            "status": "ok",
            "task": (task_store.task_name(self.task_path)
                     if self.task_path else "当前任务"),
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "rows": r.get("row_count"),
            "images": r.get("images") or [],
            "output": r.get("output_xlsx") or "",
        }

    def _on_push_wechat(self):
        if not self.ck_wx_enabled.isChecked():
            QMessageBox.information(
                self, "提示",
                "微信群发送当前是关闭状态。\n\n"
                "要发送请先勾上「启用微信群发送」。")
            return
        if not self.last_result:
            QMessageBox.warning(self, "提示", "请先「开始处理」生成通报表和截图")
            return
        cfg = self._collect_config()
        wx = cfg.get("wechat") or {}
        if not wxwork_push.split_groups(wx.get("groups")):
            QMessageBox.warning(self, "提示",
                                "请先填要发到哪个群（客户端里的群名）")
            return
        if str(wx.get("token_mode") or "mingdao").lower() == "mingdao" \
                and not self._check_md_auth():
            return
        info = self._wx_run_info()
        md_cfg = self._md_client_cfg()

        def job(log, progress):
            return wxwork_push.send_all(wx, md_cfg, info, log=log,
                                        book_cfg=cfg.get("send_book"))

        def done(msg):
            QMessageBox.information(self, "微信群发送完成", str(msg))

        self._run_worker(job, "微信群发送", done=done, alert_on_fail=True)

    def _wx_test_send(self, kind):
        """「测试发文字/图片/文件」三个按钮共用的发送逻辑。

        只发「发到群」里填的**第一个**群 —— 测的是接口通不通、群号对不对，
        不用把每个群都吵一遍。图片/文件的临时文件在界面线程先生成
        （QPixmap 只能在界面线程用），真正的读 token / 上传 / 发送放后台。
        """
        groups = wxwork_push.split_groups(self.ed_wx_groups.text())
        if not groups:
            QMessageBox.warning(self, "提示", "请先在「发到群」里填群名")
            return
        group = groups[0]
        wx = self._wx_cfg()
        md_cfg = self._md_client_cfg()
        cn = {"text": "文字", "image": "图片", "file": "文件"}[kind]

        tmps = []
        if kind == "image":
            import tempfile
            pm = QPixmap(460, 130)
            pm.fill(QColor("#ffffff"))
            p = QPainter(pm)
            p.setPen(QColor("#222222"))
            f = QFont()
            f.setPointSize(13)
            p.setFont(f)
            p.drawText(pm.rect().adjusted(14, 10, -14, -10),
                       int(Qt.AlignmentFlag.AlignCenter),
                       "微信群接口测试图片\n"
                       + datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
            p.end()
            path = os.path.join(tempfile.gettempdir(), "wx_test_image.png")
            pm.save(path, "PNG")
            tmps.append(path)
        elif kind == "file":
            import tempfile
            import openpyxl
            path = os.path.join(tempfile.gettempdir(), "wx_test_file.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"] = "微信群接口测试文件"
            ws["A2"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            wb.save(path)
            tmps.append(path)

        self._log(f"[微信群测试] 开始发测试{cn}到「{group}」…")

        def job(log, progress):
            token = wxwork_push.read_token(md_cfg, wx, log=log)
            api = wxwork_push.WechatApi(
                token, wx.get("base_url"), wx.get("robot_id"), log=log,
                timeout=wx.get("timeout"),
                max_upload_mb=wx.get("max_upload_mb"),
                file_timeout=wx.get("file_timeout"),
                send_retries=wx.get("send_retries"))
            if kind == "text":
                api.send_text(group,
                              "微信群接口测试文字 "
                              + datetime.now().strftime("%H:%M:%S")
                              + "（收到说明文字接口和群号都对）")
            elif kind == "image":
                url = api.upload(tmps[0])
                api.send_image(group, url)
            else:
                url = api.upload(tmps[0])
                api.send_file(group, url, os.path.basename(tmps[0]))
            return f"测试{cn}已发到「{group}」，请到微信里确认收到没"

        def done(msg):
            for t in tmps:
                try:
                    os.remove(t)
                except OSError:
                    pass
            QMessageBox.information(self, "微信群测试", str(msg))

        self._run_worker(job, f"微信测试·{cn}", done=done)

    def _on_paste_sign(self):
        """从剪贴板粘 sign：粘的是整条 URL 就顺手把 appKey 也填上。"""
        text = QApplication.clipboard().text().strip()
        if not text:
            QMessageBox.information(self, "提示", "剪贴板是空的")
            return
        from mingdao_client import parse_open_url
        p = None
        try:
            p = parse_open_url(text)
        except Exception:
            p = None
        if p and p.get("sign"):
            self.ed_md_sign.setText(p["sign"])
            if p.get("app_key") and not self.ed_md_appkey.text().strip():
                self.ed_md_appkey.setText(p["app_key"])
            self._md_pasted = {"sign": p["sign"], "timestamp": p.get("timestamp"),
                               "app_key": p.get("app_key") or ""}
            self._log(f"已从地址里取出 sign={p['sign'][:10]}…"
                      f"（共 {len(p['sign'])} 位）"
                      + (f"，AppKey={p['app_key']}" if p.get("app_key") else ""))
        else:
            self.ed_md_sign.setText(text)
            self._md_pasted = {"sign": text, "timestamp": None, "app_key": ""}
            self._log(f"已填入 sign（共 {len(text)} 位）；"
                      "AppKey 还需要单独填（签名 sign 本身不含 appKey）")
        # 一眼看出长度对不对：88 位才是 base64(sha256 hex) 的正常长度
        n = len(self.ed_md_sign.text().strip())
        if n and not 60 <= n <= 120:
            self._log(f"提示：sign 长度 {n} 位，正常应为 88 位"
                      "（复制不完整或粘错了东西）")

    def _md_url_override(self):
        """取现成的 sign：优先「签名 sign」框，其次「服务地址」里粘的整条 URL。

        平台只提供「生成/授权 sign」、不给 SecretKey 时，「签名 sign」框
        就是唯一入口；文档页点「复制」拿到整条地址的场合则用第二条。
        """
        box = getattr(self, "ed_md_sign", None)
        manual = box.text().strip() if box is not None else ""
        if manual:
            # 允许把整条 URL 也粘到 sign 框里（自动抠出 sign / timestamp）
            try:
                from mingdao_client import parse_open_url
                p = parse_open_url(manual)
            except Exception:
                p = None
            if p and p.get("sign"):
                return p["sign"], p.get("timestamp")
            return manual, None
        try:
            from mingdao_client import parse_open_url
            p = parse_open_url(self.ed_md_base.text().strip())
        except Exception:
            p = None
        if not p or not p.get("sign"):
            return None, None
        return p["sign"], p.get("timestamp")

    def _md_base_clean(self):
        """服务地址只留 host + /nocode/api（粘了整条 URL 也自动剪干净）。"""
        from mingdao_client import _normalize_base
        return _normalize_base(self.ed_md_base.text().strip())

    def _md_client_cfg(self):
        """界面上的明道云授权（不落盘，直接给客户端用）。

        关键增强：允许把明道云文档页「复制」出来的整条地址
        （.../v1/open/app/get?appKey=..&sign=..）直接粘在「服务地址」框里。
        这种地址里的 sign 是调试台现算的、能调通，直接拿来用就不用管
        签名算法对不对了 —— 现场 10102 折腾不动时的兜底。
        """
        base_raw = self.ed_md_base.text().strip()
        app_key = self.ed_md_appkey.text().strip()
        sign_override, ts_override = self._md_url_override()
        cfg = {
            "base_url": self._md_base_clean(),
            "app_key": app_key,
            "secret_key": self.ed_md_secret.text(),
            "config_path": self.ed_md_cfg.text().strip(),
            "sign_mode": self.cfg["mingdao"].get("sign_mode", "auto"),
            "sign_algo": self.cfg["mingdao"].get("sign_algo", "sha256"),
            "sign_order": self.cfg["mingdao"].get("sign_order"),
            "sign_use_timestamp": self.cfg["mingdao"].get(
                "sign_use_timestamp", True),
            "sign_hmac": self.cfg["mingdao"].get("sign_hmac", False),
            "sign_ts_unit": self.cfg["mingdao"].get("sign_ts_unit", "ms"),
            "option_value_type": 2 if self.ck_opt_new.isChecked() else 1,
            # 手动「更新到明道云」按钮也要带上工作流触发设置
            "trigger_workflow": self.ck_md_trigger.isChecked(),
        }
        if sign_override:
            cfg["sign_override"] = sign_override
            cfg["sign_ts_override"] = ts_override
            if not cfg["app_key"]:
                # sign 框里可能粘的是整条 URL，AppKey 就在里面
                from mingdao_client import parse_open_url
                sources = []
                box = getattr(self, "ed_md_sign", None)
                if box is not None and box.text().strip():
                    sources.append(box.text().strip())
                sources.append(base_raw)
                for src in sources:
                    try:
                        got = (parse_open_url(src) or {}).get("app_key") or ""
                    except Exception:
                        got = ""
                    if got:
                        cfg["app_key"] = got
                        break
            # 解析出来的 AppKey 直接回填到输入框：不然界面上空着、日志里却
            # 有值，人要手动再抄一遍，保存任务时还容易丢
            if cfg["app_key"] and not self.ed_md_appkey.text().strip():
                self.ed_md_appkey.setText(cfg["app_key"])
            self._md_pasted = {"sign": sign_override, "timestamp": ts_override,
                               "app_key": cfg["app_key"]}
        else:
            self._md_pasted = None
        return cfg

    def _md_log_auth_source(self, cfg):
        """把「这次用哪套授权、sign 从哪来」写进日志，避免瞎猜。"""
        from mingdao_client import mask_secret, mask_sign, _normalize_base
        pasted = getattr(self, "_md_pasted", None)
        self._log(f"明道云地址：{_normalize_base(cfg.get('base_url'))}")
        self._log(f"AppKey：{cfg.get('app_key') or '(空)'}　"
                  f"SecretKey：{mask_secret(cfg.get('secret_key'))}")
        if cfg.get("sign_override"):
            box = getattr(self, "ed_md_sign", None)
            src = ("「签名 sign」框"
                   if box is not None and box.text().strip()
                   else "「服务地址」里粘的整条地址")
            ts = cfg.get("sign_ts_override")
            self._log(f"签名来源：{src} → "
                      f"sign={mask_sign(cfg['sign_override'])}"
                      + (f"，timestamp={ts}" if ts else "，无 timestamp")
                      + "　→ 原样发出，不自己算")
        else:
            self._log(f"签名方式：{cfg.get('sign_mode')}（自己算 sign）")
            if not (cfg.get("secret_key") or "").strip():
                self._log("警告：签名密钥是空的，也没填 sign —— "
                          "请求一定会被 10102 拒绝。要么填平台给的 sign，"
                          "要么填 SecretKey，要么把带 ?appKey=..&sign=.. "
                          "的整条地址粘进「服务地址」")

    def _check_md_auth(self):
        """AppKey 是必需的（sign 本身不含 appKey）；缺了就先提示。"""
        if self.ed_md_appkey.text().strip():
            return True
        # 若 sign 框 / 服务地址里粘的是整条 URL，appKey 就在里面
        from mingdao_client import parse_open_url
        for src in (self.ed_md_sign.text().strip(),
                    self.ed_md_base.text().strip()):
            try:
                if (parse_open_url(src) or {}).get("app_key"):
                    return True
            except Exception:
                pass
        has_sign = bool(self.ed_md_sign.text().strip())
        QMessageBox.warning(
            self, "提示",
            ("已经填了 sign，但还缺 AppKey。\n"
             "sign 只是一串签名结果，里面不含 appKey，两者必须一起发。"
             "请把平台上的 AppKey（如 0123456789abcdef）填进「AppKey」框。"
             if has_sign else
             "请先在「接口授权」里填写 AppKey，再选一种签名方式：\n"
             "  · 平台给了 SecretKey → 填「签名密钥」\n"
             "  · 平台只给 sign → 把 sign 粘进「签名 sign」框\n"
             "  · 也可以把文档里点「复制」的整条地址粘进「服务地址」"))
        return False

    def _on_md_test(self):
        if not self._check_md_auth():
            return
        cfg = self._md_client_cfg()
        self._md_log_auth_source(cfg)

        def job(log, progress):
            from mingdao_push import make_client
            md = make_client(cfg)
            log(f"签名：{md.describe_sign()}")
            msg = md.test_connection()
            for s in md.list_worksheets()[:20]:
                log(f"  · {s['name']}  id={s['worksheet_id']}")
            return msg

        self._run_worker(job, "测试连接")

    def _on_md_save_cfg(self):
        """把界面上的授权写到接口配置文件（给定时任务/命令行复用）。"""
        path = self.ed_md_cfg.text().strip() or "mingdao_config.json"
        if not os.path.isabs(path):
            path = os.path.join(BASE_DIR, path)
        cfg = self._md_client_cfg()
        data = {
            "base_url": self._md_base_clean(),
            "app_key": cfg["app_key"],
            "secret_key": cfg["secret_key"],
            "sign_mode": cfg.get("sign_mode", "auto"),
            "sign_algo": cfg["sign_algo"],
            "sign_order": cfg["sign_order"] or
            ["secret_key", "app_key", "timestamp"],
            "sign_use_timestamp": cfg["sign_use_timestamp"],
            "sign_hmac": cfg.get("sign_hmac", False),
            "sign_ts_unit": cfg.get("sign_ts_unit", "ms"),
            "use_control_id": True,
        }
        if cfg.get("sign_override"):
            data["sign_override"] = cfg["sign_override"]
            data["sign_ts_override"] = cfg.get("sign_ts_override") or ""
            data["sign_mode"] = "paste"
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            self._log(f"接口授权已写入 {path}")
            QMessageBox.information(self, "完成", f"已保存到：\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "保存失败", str(e))

    def _ws_id(self):
        """当前工作表 ID：手填优先，其次下拉选中项，再从「名称（ID）」里取。"""
        txt = self.cmb_ws.currentText().strip()
        idx = self.cmb_ws.currentIndex()
        # 用户手改过编辑框（文本和当前项对不上）→ 以文本为准，
        # 否则会拿旧选中项的 ID 去覆盖他刚填的（保存完跟界面显示不符）
        if txt and (idx < 0 or self.cmb_ws.itemText(idx) != txt):
            if txt.endswith("）") and "（" in txt:
                inner = txt[txt.rfind("（") + 1:-1].strip()
                if inner:
                    return inner
            return txt
        data = self.cmb_ws.currentData()
        if data:
            return str(data).strip()
        if txt.endswith("）") and "（" in txt:
            inner = txt[txt.rfind("（") + 1:-1].strip()
            if inner:
                return inner
        return txt

    def _ws_name(self):
        """当前工作表名称。下拉是「表名（ID）」时取表名，只有 ID 时返回空串。

        存在任务里，下次载入就能直接显示表名，不必点「加载工作表」。
        """
        txt = self.cmb_ws.currentText().strip()
        if not txt:
            return ""
        if txt.endswith("）") and "（" in txt:
            name = txt[:txt.rfind("（")].strip()
            inner = txt[txt.rfind("（") + 1:-1].strip()
            # 名字恰好等于 ID（老配置只剩 ID）→ 当作没有名字
            if name and name != inner:
                return name
        return ""

    def _on_load_worksheets(self):
        if not self._check_md_auth():
            return
        cfg = self._md_client_cfg()

        def job(log, progress):
            from mingdao_push import make_client
            md = make_client(cfg)
            sheets = md.list_worksheets()
            log(f"加载到 {len(sheets)} 个工作表")
            return sheets

        keep = self._ws_id()

        def done(sheets):
            if not sheets:
                # 这里千万不能先 clear：接口临时不通就把下拉清空，
                # 用户随后点保存，worksheet_id 会被写成空，定时跑直接报
                # 「未选择目标工作表」。原选择一律保留。
                # 之前这里什么都不提示，看着就像「下拉坏了」
                self._log("没读到任何工作表：检查服务地址/AppKey/密钥，"
                          "或直接在「工作表」框里手填 worksheetID")
                QMessageBox.information(
                    self, "没有读到工作表",
                    "接口没有返回工作表列表。\n\n"
                    "可以先点「测试连接」看授权对不对；\n"
                    "也可以直接在「工作表」输入框里手填 worksheetID\n\n"
                    "（原来选中的工作表保持不变，不会丢）")
                return
            keep_name = self._ws_name()
            self.cmb_ws.blockSignals(True)
            self.cmb_ws.clear()
            for s in sheets:
                self.cmb_ws.addItem(
                    f"{s['name']}（{s['alias'] or s['worksheet_id']}）",
                    userData=s["worksheet_id"])
            self.cmb_ws.blockSignals(False)
            # 恢复之前选中的那张表，不要每次都跳回第一个
            idx = self.cmb_ws.findData(keep) if keep else -1
            if idx >= 0:
                self.cmb_ws.setCurrentIndex(idx)
            elif keep:
                # 存的 ID 已经不在列表里（表被删/改了 alias）：按表名再找一次
                if keep_name:
                    for i in range(self.cmb_ws.count()):
                        if self.cmb_ws.itemText(i).startswith(keep_name + "（"):
                            idx = i
                            break
                if idx >= 0:
                    self.cmb_ws.setCurrentIndex(idx)
                    self._log(f"原工作表 ID {keep} 已不在列表里，"
                              f"按表名「{keep_name}」重新选中")
                else:
                    self.cmb_ws.setEditText(keep)
                    self._log(f"下拉里没有 {keep} 这张表（可能已删除），"
                              "已保留手填的 ID")
            self._log(f"工作表列表已加载（{len(sheets)} 个），"
                      "选中目标工作表后点「加载字段」拿字段清单")
            self._on_load_ws_fields()

        self._run_worker(job, "加载工作表", done=done)

    def _on_load_ws_fields(self):
        """加载当前工作表的字段：填关键字段/预过滤/两处映射表的字段下拉。"""
        if not self._check_md_auth():
            return
        worksheet_id = self._ws_id()
        if not worksheet_id:
            QMessageBox.warning(
                self, "提示",
                "请先「加载工作表」并在下拉里选，"
                "或者直接在「工作表」框里手填 worksheetID")
            return
        cfg = self._md_client_cfg()

        def job(log, progress):
            from mingdao_push import make_client
            md = make_client(cfg)
            fields = md.get_worksheet_fields(worksheet_id, refresh=True)
            views = md.get_views(worksheet_id)
            vid = md.get_view_id(worksheet_id)
            log(f"工作表 {worksheet_id}：{len(fields)} 个字段，"
                f"{len(views)} 个视图")
            return {"fields": fields, "views": views, "view_id": vid}

        def done(res):
            self._ws_fields = res["fields"]
            # 视图下拉：空=自动（优先「全部」），其余列出全部视图
            keep = self.cmb_md_view.currentData() or ""
            self.cmb_md_view.blockSignals(True)
            self.cmb_md_view.clear()
            self.cmb_md_view.addItem("（自动：优先「全部」视图）", userData="")
            for v in res["views"]:
                self.cmb_md_view.addItem(f"{v['name']}（{v['view_id']}）",
                                         userData=v["view_id"])
            if keep:
                i = self.cmb_md_view.findData(keep)
                if i >= 0:
                    self.cmb_md_view.setCurrentIndex(i)
            self.cmb_md_view.blockSignals(False)
            self._refresh_field_combos()
            if self._ws_fields:
                self._log(f"字段已加载（{len(self._ws_fields)} 个）："
                          + "、".join(
                              f"{f['name']}[{f['type_name']}]"
                              for f in self._ws_fields[:12]))

        self._run_worker(job, "加载字段", done=done)

    def _on_md_clear(self):
        """清空目标工作表的所有行（换数据/重灌前用）。

        两道保险：确认框默认焦点在「取消」上（回车不会误触发）；
        真正的删除在 Worker 里跑，跑之前日志里再打一遍目标表 ID。
        """
        if not self._check_md_auth():
            return
        worksheet_id = self._ws_id()
        if not worksheet_id:
            QMessageBox.warning(
                self, "提示",
                "请先在「② 目标工作表」里选好要清空的表（或手填工作表 ID）")
            return
        ws_name = self.cmb_ws.currentText().strip() or worksheet_id
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Warning)
        box.setWindowTitle("确认清空明道云工作表")
        box.setText(
            f"即将删除明道云工作表「{ws_name}」里的所有行！\n\n"
            f"· 删除的是这张表的全部数据，包括别人手填的内容\n"
            f"· 不走「一致模式」的比对和删除量保护，表里有就全删\n"
            f"· 删除后进明道云回收站，还能找回来")
        btn_yes = box.addButton("确认清空", QMessageBox.ButtonRole.DestructiveRole)
        btn_no = box.addButton("取消", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(btn_no)
        box.exec()
        if box.clickedButton() is not btn_yes:
            self._log("已取消清空，明道云上没有动")
            return
        cfg = self._md_client_cfg()
        self._md_log_auth_source(cfg)

        def job(log, progress):
            from mingdao_push import clear_worksheet
            return clear_worksheet(cfg, worksheet_id, log=log)

        self._log(f"开始清空明道云工作表 [{ws_name}] (ID={worksheet_id})…")
        self._run_worker(job, "清空明道云表")

    def _on_push_mingdao(self):
        if not self.ck_md_enabled.isChecked():
            QMessageBox.information(
                self, "提示",
                "上传明道云当前是关闭状态。\n\n"
                "要上传请先勾上「启用上传到明道云」。")
            return
        if not self.last_result:
            QMessageBox.warning(self, "提示", "请先「开始处理」生成通报表")
            return
        if not self._check_md_auth():
            return
        cfg = self._collect_config()
        md_cfg = cfg["mingdao"]
        # 多段任务：每段的目标可能不同，别拿「当前段」的条件去拦其他段
        _on_stages = [s for s in stages_mod.normalize_stages(cfg)
                      if s.get("enabled")]
        if len(_on_stages) > 1:
            if not any(str((s.get("mingdao") or {}).get("worksheet_id") or "").strip()
                       for s in _on_stages):
                QMessageBox.warning(
                    self, "提示",
                    "这个任务有多个数据段，但都还没选明道云目标工作表。\n"
                    "切到每一段，在「明道云 → ② 目标工作表」里各选一张。")
                return

            def job_multi(log, progress):
                from mingdao_push import push_stages
                return push_stages(cfg, self.last_result["output_xlsx"],
                                   self.last_result.get("stages"), log=log)

            self._run_worker(job_multi, "明道云上传（多段）")
            return
        if not md_cfg.get("worksheet_id"):
            QMessageBox.warning(self, "提示",
                                "请先「加载工作表」并选择目标工作表")
            return
        mode = md_cfg.get("mode")
        if mode == "detail":
            det = md_cfg.get("detail") or {}
            if not det.get("col_map") and not (det.get("auto_create")
                                               and det.get("auto_cols")):
                QMessageBox.warning(
                    self, "提示",
                    "明细上传还没配列映射：切到「明细上传」标签，"
                    "点「从 Excel 选列…」勾一下要传的列（或给每列选明道云字段）")
                return
        elif not md_cfg.get("field_map"):
            QMessageBox.warning(
                self, "提示",
                "汇总上传还没配字段：在「汇总上传」里填字段名、单元格，"
                "并选对应的明道云字段")
            return
        if not md_cfg.get("key_control_id"):
            QMessageBox.warning(self, "提示",
                                "请设置关键字段（判重用：按它找同一行）")
            return

        def job(log, progress):
            from mingdao_push import push, push_stages
            # 多段任务：每段各自传自己的明道云工作表（重算只做一次）
            multi = len([s for s in stages_mod.normalize_stages(cfg)
                         if s.get("enabled")]) > 1
            if multi:
                return push_stages(cfg, self.last_result["output_xlsx"],
                                   self.last_result.get("stages"), log=log)
            return push(md_cfg, self.last_result["output_xlsx"], log=log)

        self._run_worker(job, "明道云上传")

    # ---------------- 通用

    def _run_worker(self, job, title, done=None, alert_on_fail=False):
        self._set_busy(True)
        worker = Worker(job)
        worker.log.connect(self._log)

        def _finished(result):
            self._set_busy(False)
            if done:
                done(result)
            else:
                self._log(f"[{title}] 完成: {result}")

        worker.finished_ok.connect(_finished)
        worker.failed.connect(
            lambda tb: self._on_worker_failed(tb,
                                              alert_on_fail=alert_on_fail))
        self.workers.append(worker)
        worker.start()

    def _save_run_log(self, tag="run"):
        """每次运行结束把本次日志落一份到 logs 目录。

        以前只有「失败常驻通知被手动关闭」时才写盘，导致出问题只能靠截屏。
        现在无论成功还是失败都留一份，排查时直接看文件。
        返回文件路径（失败返回空串）。
        """
        try:
            lines = getattr(self, "_run_lines", None) or []
            if not lines:
                return ""
            os.makedirs(notify.LOGS_DIR, exist_ok=True)
            fn = os.path.join(
                notify.LOGS_DIR,
                f"{tag}-{datetime.now().strftime('%Y%m%d-%H%M%S')}.log")
            with open(fn, "w", encoding="utf-8") as f:
                f.write("\n".join(lines))
            self._log(f"本次日志已保存：{fn}")
            return fn
        except Exception as e:
            print("保存运行日志失败:", e, flush=True)
            return ""

    # 老版本这里只认下面这几句原文，抓取那边换/加了措辞就漏（「站点会话
    # 没有生效」「导出接口回的是网页…」都弹不出来）。现在统一走
    # site_login.looks_login_expired()，这几句留作兜底，多认一点不吃亏。
    _SITE_LOGIN_HINTS = ("登录会话已失效", "应用会话没能建立",
                         "站点登录态失效", "请打开软件「站点登录」重新登录")

    def _need_site_login(self, text):
        t = str(text or "")
        # 抓取那一路的完整失败清单（见 _run_with_fetch）：异常消息里只放了
        # 前 6 条，光看它可能漏掉排在后面的会话过期
        extra = str(getattr(self, "_pending_fetch_err", "") or "")
        if extra:
            t = t + "\n" + extra
        if not t:
            return False
        try:
            if site_login.looks_login_expired(t):
                return True
        except Exception:
            pass
        return any(h in t for h in self._SITE_LOGIN_HINTS)

    def _site_login_target(self):
        """猜这次要登录哪个站点：抓取项 → ⑩ 那一栏 → 已保存的会话。"""
        try:
            for it in (fetch_json.active_items({"fetch": self._fetch_config()})
                       or []):
                v = str(it.get("site_session") or "").strip()
                if not v:
                    continue
                ent = site_login.get_site(v) or {}
                return (ent.get("base") or v, ent.get("username") or "",
                        site_login._decode_pwd(ent))
        except Exception:
            pass
        if getattr(self, "ed_site_base", None) is not None:
            b = self.ed_site_base.text().strip()
            if b:
                return (b, self.ed_site_user.text().strip(),
                        self.ed_site_pwd.text())
        sites = site_login.load_sites()
        if sites:
            logged = {h: e for h, e in sites.items() if e.get("cookies")}
            h, ent = (next(iter(logged.items())) if logged
                      else list(sites.items())[-1])
            return (ent.get("base") or h, ent.get("username") or "",
                    site_login._decode_pwd(ent))
        return "", "", ""

    def _maybe_site_login(self, text):
        """失败原因是会话过期就弹登录框；登录成功返回 True（并自动续跑）。

        最多连弹 2 次：登录成功了但业务还是失败（比如账号没权限）时
        不能死循环，第二次之后老实把报错交出去。
        """
        if not self._need_site_login(text):
            return False
        if getattr(self, "_site_login_tries", 0) >= 2:
            self._log("⚠ 已经重新登录过 2 次仍然失败，这次不再弹登录框")
            return False
        base, user, pwd = self._site_login_target()
        dlg = SiteLoginDialog(
            self, base, user, pwd,
            reason="这次运行发现站点会话已经失效（大票根过期），"
                   "或者这个站点还没登录过。\n"
                   "在这里登录一次就行：登录成功后会自动继续刚才的操作，"
                   "不用回去重新点「开始处理」/「试抓一次」。\n"
                   "账号密码已经自动填好，改过的话会一起存下来。")
        code = dlg.exec()
        self._site_login_tries = getattr(self, "_site_login_tries", 0) + 1
        if code != QDialog.DialogCode.Accepted:
            self._log("站点登录：已取消，本次没有继续执行")
            return True                  # 已经给过机会，别再弹报错框
        ent = dlg.entry()
        self._log(f"✔ 站点已重新登录：{ent.get('base') or base}"
                  " → 正在继续刚才的操作…")
        if getattr(self, "ed_site_base", None) is not None and \
                ent.get("base"):
            self.ed_site_base.setText(ent.get("base") or "")
            self.ed_site_user.setText(ent.get("username") or "")
            self.ed_site_pwd.setText(site_login._decode_pwd(ent))
            self.lbl_site_status.setText(
                f"已登录（{ent.get('username', '')}，"
                f"{ent.get('login_time', '')}）")
        try:
            self._refresh_site_choices()
        except Exception:
            pass
        # 抓取项没填「站点会话」时，光登录也没用（请求根本不带 Cookie）。
        # 同站点、且用户没自己选过的那些项，顺手补上 —— 否则登完再跑还是
        # 一句「站点会话没有生效」，用户会以为登录没成功。
        try:
            self._attach_site_to_fetch(ent.get("base") or base)
        except Exception as e:
            print("补站点会话失败:", e, flush=True)
        cb = getattr(self, "_retry_after_login", None)
        if cb:
            QTimer.singleShot(0, cb)
        return True

    def _attach_site_to_fetch(self, base):
        """登录成功后，把站点地址补进「同站点、还没选站点」的抓取项。

        只填空的、只填同 host 的，用户自己选过的一律不动。
        """
        base = str(base or "").strip()
        if not base or not hasattr(self, "_fetch_items"):
            return
        m = re.match(r"^https?://([^/:]+(?::\d+)?)", base, re.IGNORECASE)
        host = (m.group(1) if m else base).lower()
        self._fetch_sync_detail()
        hit = []
        for i, raw in enumerate(self._fetch_items or []):
            it = fetch_json.norm_item(raw)
            if str(it.get("site_session") or "").strip():
                continue
            u = str(it.get("url") or "")
            if host and host in u.lower():
                # 存 host 这种写法（不带 http://）：下拉里列的就是它，
                # 重开界面能直接对上，不会变成一条「手敲的自定义值」。
                self._fetch_items[i]["site_session"] = host
                hit.append(it.get("name") or f"第 {i + 1} 项")
        if hit:
            self._fill_fetch_table(self._fetch_sel)
            if hasattr(self, "_persist_fetch"):
                self._persist_fetch()
            self._log("  ↔ 这些抓取项的「站点会话」原本空着，已补成 "
                      f"{host}：{'、'.join(hit)}（否则请求不带 Cookie）")

    def _on_worker_failed(self, tb_text, alert_on_fail=False):
        # 点「停止」也是从这里出来（RunCancelled），但它不是错误：
        # 不打 traceback、不发失败提醒、不弹报错框。
        if "RunCancelled" in tb_text or "用户点了停止" in tb_text:
            self._set_busy(False)
            self.progress.setValue(0)
            self._log("已停止：本次没有生成结果，也没有推送")
            self._save_run_log("stopped")
            if self._run_kind == "pipeline":
                self._awake_off()
                # 停止前已经确定的导出地址也存下来（下次直接命中）
                self._apply_pending_url_fix()
            self.last_result = None
            return
        self._set_busy(False)
        self.progress.setValue(0)
        self._log("【出错】\n" + tb_text)
        self._save_run_log("failed")
        if self._run_kind == "pipeline":
            self._awake_off()
            # 已经猜中的导出地址先存下来：哪怕这次因为别的原因失败，
            # 下次也不用再猜（会话过期重试时也一样受益）
            self._apply_pending_url_fix()
            # 会话过期别甩一堆 red 字给用户：直接弹登录框，登完自动续跑
            if self._maybe_site_login(tb_text):
                return
            # 流水线失败：托盘气泡 + 结果企微 + 失败常驻通知（不弹模态框，
            # 模态框会挡住界面，而且点掉就没了，常驻窗口才能一直提醒）
            self._notify_run("failed", error=tb_text)
            return
        # 其他操作（推送、测试连接…）失败：托盘提示 + 完整报错对话框，
        # 不算任务结果。必须显示全文——只显示最后一行会把真正的线索吃掉。
        if alert_on_fail:
            # 推送类按钮（微信/企微/明道云）挂了也要往备用群喊一嗓子：
            # 2026-11-04 发群超时，备用群一点动静没有，用户以为程序静默了。
            self._send_wx_fail_alert("failed", {
                "status": "failed",
                "task": (task_store.task_name(self.task_path)
                         if self.task_path else "当前任务") + "（推送）",
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "error": tb_text.strip().splitlines()[-1] if tb_text else "",
            })
        self._notify_run("failed", error=tb_text, scope="op")
        try:
            ErrorDialog(self, "出错", tb_text).exec()
        except Exception:
            QMessageBox.critical(self, "出错", tb_text[-1500:])

    def _set_busy(self, busy):
        self._busy = bool(busy)
        btn = getattr(self, "btn_stop", None)
        if btn is not None:
            btn.setEnabled(bool(busy) or bool(getattr(self, "_sched_busy", False)))
        self._refresh_push_buttons()

    def _refresh_push_buttons(self):
        """按钮可用性 = 没在跑 && 对应功能已启用。

        _build_push_group() 建得比「开始处理」按钮早，取不到就跳过。
        """
        busy = bool(getattr(self, "_busy", False))

        def _on(name):
            """开关控件还没建出来（分组正在构造）时按「关」算。"""
            w = getattr(self, name, None)
            return bool(w is not None and w.isChecked())

        for name, enabled in (
                ("btn_run", True),
                ("btn_wecom", _on("ck_wc_enabled")),
                ("btn_wx_send", _on("ck_wx_enabled")),
                ("btn_md", _on("ck_md_enabled")),
                # 清空是独立的危险操作，不跟「启用上传」联动（上传关着也可能
                # 需要清表重灌），但跑任务时必须禁掉，免得边写边删
                ("btn_md_clear", True),
                # 导出是对明道云的只读操作，跟上传开关无关，但忙时要禁掉，
                # 否则两个后台线程同时读写字段缓存容易互相踩
                ("btn_cmp", True),
                ("btn_dump", True),
                ("btn_reload_fields", True)):
            b = getattr(self, name, None)
            if b is not None:
                b.setEnabled(not busy and enabled)

    def _apply_wc_ui(self, *_):
        """企业微信开关：关掉就把整块设置灰掉（配置内容仍留在任务文件里）。"""
        on = self.ck_wc_enabled.isChecked()
        self.w_wc_body.setEnabled(on)
        self._refresh_push_buttons()

    # ---------------- 上传目标（一份成品 → 多张明道云表）

    def _refresh_upload_hint(self):
        if not hasattr(self, "lbl_upload_hint"):
            return
        ups = list(getattr(self, "_uploads", None) or [])
        if not ups:
            self.lbl_upload_hint.setText("")
            return
        i = max(0, min(int(getattr(self, "_upload_idx", 0) or 0), len(ups) - 1))
        u = ups[i]
        md = u.get("mingdao") or {}
        sheet = str(u.get("sheet") or (md.get("detail") or {}).get("sheet")
                    or "").strip()
        ws = str(md.get("worksheet_name") or md.get("worksheet_id") or "").strip()
        src = f"读成品 sheet「{sheet}」" if sheet else "还没选读哪张 sheet"
        dst = f"→ 明道云「{ws}」" if ws else "→ 还没选明道云工作表"
        extra = (f"；共 {len(ups)} 个目标（和数据段数量无关）"
                 if len(ups) > 1 else "")
        self.lbl_upload_hint.setText(f"当前目标：{src} {dst}{extra}")

    def _apply_static_ui(self, *_):
        """「静态化」那几个控件谁可编辑：关掉就整体灰掉，免得配了不生效。"""
        on = bool(getattr(self, "ck_static", None)
                  and self.ck_static.isChecked())
        manual = on and str(
            self.cmb_static_mode.currentData() or "auto") == "manual"
        for w in (self.cmb_static_mode, self.ed_static_name,
                  self.ck_static_keep):
            w.setEnabled(on)
        self.cmb_static_src.setEnabled(manual)

    def _on_upload_changed(self, idx):
        """切换上传目标：存下当前这个，再按新目标重建界面。

        和目标相关的控件有好几处（工作表、字段对照、sheet、比对、筛选），
        逐个回填容易漏，直接整体重建最稳 —— 和切换任务同一套逻辑。
        """
        if getattr(self, "_rebuilding", False) or \
                getattr(self, "_upload_switching", False):
            return
        if idx < 0 or idx == getattr(self, "_upload_idx", -1):
            return
        self._upload_switching = True
        try:
            self._collect_config()      # 把当前编辑内容写回它自己的目标
            self._upload_idx = int(idx)
        finally:
            self._upload_switching = False
        self._rebuild_ui()

    def _uploads_now(self):
        """当前所有上传目标的一份独立副本（改它不会碰到界面/已保存的）。"""
        ups = [copy.deepcopy(u)
               for u in (getattr(self, "_uploads", None) or [])]
        if not ups:
            ups = stages_mod.normalize_uploads(self.cfg)
        return ups or [{"name": "上传目标1", "enabled": True, "stage": None,
                        "sheet": "", "mingdao": {}}]

    def _on_upload_add(self):
        self._collect_config()
        ups = self._uploads_now()
        i = max(0, min(int(getattr(self, "_upload_idx", 0) or 0), len(ups) - 1))
        new = copy.deepcopy(ups[i])
        new["name"] = f"上传目标{len(ups) + 1}"
        ups.insert(i + 1, new)
        self.cfg.setdefault("mingdao", {})["uploads"] = ups
        self._upload_idx = i + 1
        self._save_config(silent=True)
        self._rebuild_ui()
        self._log(f"已新增上传目标「{new['name']}」：配置是复制来的，但和原目标"
                  f"完全独立（改它的源 sheet / 目标工作表 / 字段对照 / 比对，"
                  f"不会影响那个）")

    def _on_upload_rename(self):
        ups = self._uploads_now()
        i = max(0, min(int(getattr(self, "_upload_idx", 0) or 0), len(ups) - 1))
        old = str(ups[i].get("name") or f"上传目标{i + 1}")
        name, ok = QInputDialog.getText(self, "上传目标改名",
                                        "名字（自己认得出就行）：", text=old)
        if not ok or not name.strip():
            return
        self._collect_config()
        ups = self._uploads_now()
        ups[i]["name"] = name.strip()
        self.cfg.setdefault("mingdao", {})["uploads"] = ups
        self._save_config(silent=True)
        self._rebuild_ui()

    def _on_upload_del(self):
        ups = self._uploads_now()
        if len(ups) <= 1:
            QMessageBox.information(
                self, "提示",
                "至少要留一个上传目标。\n"
                "不想传的话，取消勾选右边的「启用」就行（本地表格照常生成）。")
            return
        i = max(0, min(int(getattr(self, "_upload_idx", 0) or 0), len(ups) - 1))
        name = str(ups[i].get("name") or f"上传目标{i + 1}")
        if QMessageBox.question(
                self, "删除上传目标",
                f"删掉「{name}」？\n（只影响上传，本地表格生成不受影响）"
        ) != QMessageBox.StandardButton.Yes:
            return
        self._collect_config()
        ups = self._uploads_now()
        ups.pop(i)
        self.cfg.setdefault("mingdao", {})["uploads"] = ups
        self._upload_idx = max(0, i - 1)
        self._save_config(silent=True)
        self._rebuild_ui()
        self._log(f"已删除上传目标「{name}」")

    def _on_upload_enabled(self, on):
        ups = list(getattr(self, "_uploads", None) or [])
        if not ups:
            return
        i = max(0, min(int(getattr(self, "_upload_idx", 0) or 0), len(ups) - 1))
        ups[i]["enabled"] = bool(on)
        self.cfg.setdefault("mingdao", {})["uploads"] = ups
        if hasattr(self, "cmb_upload") and self.cmb_upload.count() > i:
            base = stages_mod.upload_titles([ups[i]])[0]
            self.cmb_upload.setItemText(
                i, f"{i + 1}. {base}" + ("" if on else "（已关闭）"))
        self._refresh_upload_hint()

    def _apply_md_push_ui(self, *_):
        """明道云上传开关：只灰掉上传内容，接口授权 / 回拉比对照常可用。"""
        on = self.ck_md_enabled.isChecked()
        self.map_box.setEnabled(on)
        self._refresh_push_buttons()

    def _log(self, text):
        line = f"[{datetime.now().strftime('%H:%M:%S')}] {text}"
        # 顺手记进「本次运行日志」，失败常驻通知关闭时落盘用
        lines = getattr(self, "_run_lines", None)
        if lines is not None:
            lines.append(line)
            if len(lines) > 5000:      # 别让长跑任务把内存吃满
                del lines[:1000]
        # 界面还没建完时（如构建控件触发检测）先打控制台，别崩
        if not hasattr(self, "log_view"):
            print(line, flush=True)
            return
        self.log_view.append(line)


def _task_arg(argv):
    """从命令行取任务文件：--task x / -t x / 直接给一个 .json 路径。"""
    args = list(argv or [])
    for i, a in enumerate(args):
        if a in ("--task", "-t") and i + 1 < len(args):
            return args[i + 1]
    for a in args:
        if not a.startswith("-") and a.lower().endswith(".json"):
            return a
    return None


def check_env():
    """环境自检：打包后确认依赖、目录、任务文件都正常（不弹界面）。"""
    print("=== 自动推送 环境自检 ===", flush=True)
    lines = ["=== 自动推送 环境自检 ==="]
    ok = True

    def out(text):
        print(text, flush=True)
        lines.append(text)

    out(f"Python  : {sys.version.split()[0]}")
    out(f"打包运行: {IS_FROZEN}")
    out(f"程序目录: {BASE_DIR}")
    out(f"任务目录: {task_store.TASKS_DIR}")
    out(f"日志目录: {notify.LOGS_DIR}")
    for mod in ("PyQt6.QtWidgets", "pandas", "openpyxl", "xlwings",
                "pythoncom", "win32api", "win32event", "pyzipper", "requests"):
        try:
            __import__(mod)
            out(f"  OK   {mod}")
        except Exception as e:
            ok = False
            out(f"  FAIL {mod}: {e}")
    try:
        task_store.ensure_dir()
        probe = os.path.join(BASE_DIR, "_env_check.tmp")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
        out("  OK   程序目录可写")
    except Exception as e:
        ok = False
        out(f"  FAIL 程序目录不可写: {e}")
    try:
        _app = QApplication.instance() or QApplication([])
        out("  OK   系统托盘可用" if QSystemTrayIcon.isSystemTrayAvailable()
            else "  WARN 当前环境没有系统托盘（托盘通知会跳过）")
    except Exception as e:
        out(f"  WARN 托盘检测失败: {e}")
    try:
        out("  OK   单实例锁可用" if _acquire_single_instance()[0]
            else "  WARN 已有实例在运行（正常：说明单实例生效）")
    except Exception as e:
        out(f"  WARN 单实例检测失败: {e}")
    # 读表引擎自检：现写一张小 xlsx，两种引擎各读一次。
    # 打包版 calamine 曾经只剩 .pyd、没有 CalamineWorkbook 属性，导致
    # 所有 xlsx 源表读不进来（1.0.4~1.0.6）。这条自检就是盯这个缝。
    try:
        import openpyxl as _opx
        import pandas as _pd
        probe_x = os.path.join(tempfile.gettempdir(), "_env_read_check.xlsx")
        _wb = _opx.Workbook()
        _ws = _wb.active
        _ws.append(["地市", "串号", "数量"])
        _ws.append(["青岛", "041607000076618", 12])
        _wb.save(probe_x)
        _wb.close()
        _df = _pd.read_excel(probe_x, engine="openpyxl")
        out(f"  OK   读表 openpyxl（{_df.shape[0]} 行 × {_df.shape[1]} 列）")
        if calamine_usable():
            _df2 = _pd.read_excel(probe_x, engine="calamine")
            same = (list(_df2.columns) == list(_df.columns)
                    and _df2.shape == _df.shape)
            if same:
                out("  OK   读表 calamine 可用（比 openpyxl 快 6~8 倍）")
            else:
                ok = False
                out("  FAIL calamine 读出来的列名/形状和 openpyxl 不一致")
        else:
            out("  WARN calamine 不可用 → 回退 openpyxl"
                "（18 万行的表要多花约 2 分钟）")
        try:
            os.remove(probe_x)
        except Exception:
            pass
    except Exception as e:
        ok = False
        out(f"  FAIL 读表自检失败: {e}")
    tasks = task_store.list_task_files()
    out(f"任务文件: {len(tasks)} 个")
    for p in tasks:
        out(f"  - {os.path.basename(p)}")
    out("结果: " + ("全部通过" if ok else "有问题，见上面 FAIL"))
    try:      # 打包成 GUI 程序后看不到控制台，另存一份报告
        rp = os.path.join(BASE_DIR, "环境自检.txt")
        with open(rp, "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
        print(f"报告已写入: {rp}", flush=True)
    except Exception:
        pass
    return 0 if ok else 1


APP_ID = "qingling-tool-single-instance-7f3a91"


def _acquire_single_instance(send="show"):
    """单实例：抢到返回 (True, server)，已有实例在跑返回 (False, None)。

    ``send``：给已有实例的指令，``show``＝把窗口叫到前面（双击第二个图标），
    ``quit``＝让它真的退出（安装程序 / ``--quit`` 用）。
    """
    sock = QLocalSocket()
    sock.connectToServer(APP_ID)
    if sock.waitForConnected(500):
        # 已有实例：发一句指令，然后自己退出
        try:
            sock.write((str(send or "show").strip() + "\n").encode("utf-8"))
            sock.flush()
            sock.waitForBytesWritten(300)
            sock.disconnectFromServer()
        except Exception:
            pass
        return False, None
    QLocalServer.removeServer(APP_ID)
    srv = QLocalServer()
    if not srv.listen(APP_ID):
        # 极端情况（管道名被占）：不把人挡在外面，继续单开
        return True, None
    return True, srv


def _tell_running_quit(wait_ms=2500):
    """让正在运行的实例退出（含「收进托盘」那种）。

    返回 True＝确实找到了一个实例并让它退；False＝本来就没在跑。
    安装程序在覆盖文件前会调用 ``自动推送.exe --quit``，避免「明明点了 ✕
    却提示程序正在运行」——因为 ✕ 只是把窗口收进托盘，进程还活着。
    """
    sock = QLocalSocket()
    sock.connectToServer(APP_ID)
    if not sock.waitForConnected(800):
        return False
    try:
        sock.write(b"quit\n")
        sock.flush()
        sock.waitForBytesWritten(500)
        # 等对方回一句 bye，确认它真的开始退了（不是消息丢了）
        sock.waitForReadyRead(wait_ms)
        sock.readAll()
    except Exception:
        pass
    try:
        sock.disconnectFromServer()
    except Exception:
        pass
    return True


def _serve_msg(server, win):
    """第二个实例连进来时：``show`` 把主窗口从托盘叫出来，``quit`` 直接退出。"""
    while server.hasPendingConnections():
        conn = server.nextPendingConnection()
        msg = ""
        try:
            if conn.waitForReadyRead(400):
                msg = bytes(conn.readAll()).decode("utf-8", "ignore").strip()
        except Exception:
            pass
        if msg == "quit":
            try:
                conn.write(b"bye\n")
                conn.flush()
                conn.waitForBytesWritten(600)
                conn.disconnectFromServer()
            except Exception:
                pass
            try:
                win._log("收到退出指令：程序正在退出（安装 / 手动关闭）")
            except Exception:
                pass
            win._quit_app()
            return
        try:
            conn.disconnectFromServer()
        except Exception:
            pass
        try:
            win.showNormal()
            win.raise_()
            win.activateWindow()
        except Exception:
            pass


# 旧名字保留：外部若还引用 _serve_show 不至于断
_serve_show = _serve_msg


def main():
    argv = sys.argv[1:]
    # 先把自己那几个标准句柄修好：程序被安装器 / 开机自启 / 任务计划拉起来时，
    # 它们可能是坏句柄，子进程继承过去会 [WinError 6] 句柄无效（起不来）。
    # 只补坏的，从 cmd 里跑时输出照旧。
    proc_spawn.ensure_std_handles()
    # 定时子进程模式：同一个 exe 不弹界面，只跑一次流水线
    # （打包后没有 run_once.py 可启动，ScheduleRunner 会这样调用自己）
    if "--run-once" in argv or "--fetch-only" in argv:
        import run_once
        return run_once.main([a for a in argv if a != "--run-once"])
    if "--check-env" in argv:
        return check_env()

    app = QApplication(sys.argv)
    # 任务栏/Alt+Tab 里的程序图标；exe 的图标在打包时用 --windows-icon-from-ico 写进文件
    app.setWindowIcon(app_icon())
    # 紧凑排版：控件高度、分组间距整体收紧（小屏不用一直拖滚动条）
    try:
        app.setStyleSheet(app_qss())
    except Exception:
        pass
    # 关窗后不自动退出：✕ 是「收进托盘」，定时任务还要继续跑，
    # 真退出统一走托盘右键 / 任务栏的「退出程序」
    app.setQuitOnLastWindowClosed(False)

    # 「让后台那个退出」：安装程序覆盖文件前会调它。
    # 不看界面、不弹框，找到就通知它退出；本来没在跑也算成功。
    if "--quit" in argv:
        found = _tell_running_quit()
        print("已通知后台程序退出。" if found else "没有正在运行的程序。",
              flush=True)
        return 0

    # ① 只能运行一个程序：第二次双击就切到已开的窗口
    first, server = _acquire_single_instance()
    if not first:
        print("已有实例在运行，已切换到那个窗口。", flush=True)
        return 0

    # ② 程序锁
    if app_settings.lock_enabled():
        dlg = LockDialog(app_settings.lock_hint())
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return 0

    task = _task_arg(argv)
    if task:
        p = task if os.path.isabs(task) else os.path.join(BASE_DIR, task)
        if os.path.exists(p):
            task = p
        else:
            QMessageBox.warning(None, "提示", f"任务文件不存在：{p}")
            task = None
    # 没指定任务 / 带 --pick：先弹任务选择框（替代原来的 CMD 菜单）
    if "--pick" in argv or not task:
        dlg = TaskPicker(task or task_store.get_last_task() or None)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            task = dlg.selected_task() or task
        else:
            task = task or task_store.get_last_task() or None

    try:
        win = MainWindow(task)
    except Exception:
        # 启动就炸（打包环境缺东西、任务文件里有怪值……）：别让窗口静默消失，
        # 把栈写到 logs 下并弹一句人话，用户至少能把这个文件发出来。
        err = traceback.format_exc()
        path = ""
        try:
            os.makedirs(notify.LOGS_DIR, exist_ok=True)
            path = os.path.join(
                notify.LOGS_DIR,
                time.strftime("_启动失败_%Y%m%d-%H%M%S.txt"))
            with open(path, "w", encoding="utf-8") as f:
                f.write(err)
        except Exception:
            print(err, flush=True)
        QMessageBox.critical(
            None, "启动失败",
            "程序启动时出错了（界面没建起来）。\n\n"
            f"详细原因已写到：\n{path or '（写文件也失败了，见控制台）'}\n\n"
            "把这个文件发出来就能定位。")
        return 1
    if server is not None:
        server.newConnection.connect(lambda: _serve_msg(server, win))
    win.show()
    # 双击 .apbk 备份文件进来（--import <文件>）：主窗口照常开，再弹导入框
    if "--import" in argv:
        i = argv.index("--import")
        fp = argv[i + 1] if len(argv) > i + 1 else ""
        if fp and os.path.exists(fp):
            MigrateDialog(win, import_path=fp).exec()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
