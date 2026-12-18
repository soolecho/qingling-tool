# -*- coding: utf-8 -*-
"""终端流程查询 by春风予Lu —— PyQt6 主程序。

做什么：导入一份「串号」表格 → 挨个到内网终端管理平台（/usi-ntelligent-terminal/）
查设备并取回它的完整流程记录 → 存进本机 SQLite（orbit.db）→ 以后按串号 /
操作人 / 流程内容随时查，也能导出 Excel。

登录沿用主软件「自动推送」的 CAS 短信登录（site_login.py），并共享它的
site_sessions.json：主软件登过就能直接用；这边过期了点「站点登录」获取
验证码登录，登完自动接着刚才没干完的活。
"""

import html
import os
import sys
import time
import traceback
from datetime import datetime

from PyQt6.QtCore import QThread, QTimer, Qt, pyqtSignal
from PyQt6.QtGui import QBrush, QColor, QFont, QIcon
from PyQt6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QComboBox, QDialog,
    QDoubleSpinBox, QFileDialog, QFormLayout, QHBoxLayout, QHeaderView,
    QLabel, QLineEdit, QMainWindow, QMessageBox, QPlainTextEdit, QProgressBar,
    QPushButton, QSpinBox, QSplitter, QTableWidget, QTableWidgetItem,
    QTabWidget, QVBoxLayout, QWidget,
)

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import app_paths                      # noqa: E402
import orbit_api                      # noqa: E402
import orbit_import                   # noqa: E402
import orbit_store                    # noqa: E402
import site_login                     # noqa: E402


def app_icon():
    p = app_paths.icon_png()
    if p:
        ic = QIcon(p)
        if not ic.isNull():
            return ic
    return QIcon()


def _short_err(e):
    s = str(e or "").strip()
    if not s:
        return "未知错误"
    lines = [x.strip() for x in s.splitlines() if x.strip()]
    return lines[-1][:220] if lines else "未知错误"


# ============================================================ 后台线程

class Worker(QThread):
    """通用后台执行器：跑一个函数，把日志/进度/结果/异常用信号发回来。"""

    log = pyqtSignal(str)
    progress = pyqtSignal(int)
    finished_ok = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(self, fn, parent=None):
        super().__init__(parent)
        self.fn = fn

    def run(self):
        try:
            res = self.fn(self.log.emit, self.progress.emit)
            self.finished_ok.emit(res)
        except Exception:
            self.failed.emit(traceback.format_exc())


class BatchWorker(QThread):
    """批量抓串号：每个串号 搜索→取流程→写库，串行 + 间隔。"""

    sig_log = pyqtSignal(str)
    # idx, sn, kind(ok/not_found/fail), 新增流程数, 该设备总流程数, 备注/错误
    sig_item = pyqtSignal(int, str, str, int, int, str)
    sig_login = pyqtSignal(str)

    def __init__(self, base, sns, interval, retries, db_path,
                 force_cookie=False, parent=None):
        super().__init__(parent)
        self.base = base
        self.sns = list(sns)
        self.interval = float(interval)
        self.retries = int(retries)
        self.db_path = db_path
        self.force_cookie = bool(force_cookie)
        self._stop = False
        self.stopped = False
        self.login_msg = None

    def stop(self):
        self._stop = True

    def run(self):
        try:
            store = orbit_store.OrbitStore(self.db_path)
        except Exception as e:
            self.sig_log.emit("✘ 打不开本地数据库：" + str(e))
            return
        cookie = ""
        first = True
        for i, sn in enumerate(self.sns):
            if self._stop:
                self.stopped = True
                break
            try:
                if not cookie:
                    cookie = orbit_api.get_cookie(
                        self.base, force=(self.force_cookie and first), sn=sn)
                first = False
                res = orbit_api.fetch_one(self.base, sn, cookie,
                                          retries=self.retries)
            except orbit_api.OrbitLoginError as e:
                self.login_msg = str(e)
                break
            except Exception as e:
                self.sig_item.emit(i, sn, "fail", 0, 0, _short_err(e))
                continue
            if not res.get("found"):
                self.sig_item.emit(i, sn, "not_found", 0, 0,
                                   str(res.get("note") or "没搜到这个串号"))
                continue
            try:
                new_cnt, total = store.save_result(res)
            except Exception as e:
                self.sig_item.emit(i, sn, "fail", 0, 0,
                                   "存库失败：" + str(e)[:160])
                continue
            self.sig_item.emit(i, sn, "ok", int(new_cnt), int(total),
                               str(res.get("note") or ""))
            if self.interval > 0 and i + 1 < len(self.sns):
                time.sleep(self.interval)
        if self.login_msg:
            self.sig_login.emit(self.login_msg)


# ============================================================ 站点登录弹窗

class SiteLoginDialog(QDialog):
    """站点登录弹窗：获取验证码 → 填短信码 → 登录（与主软件同一套流程）。"""

    def __init__(self, parent, base="", user="", pwd="", reason=""):
        super().__init__(parent)
        self.setWindowTitle("站点登录 — " + app_paths.APP_NAME_SHORT)
        self.setWindowIcon(app_icon())
        self.setModal(True)
        self.resize(580, 310)
        self._entry = None
        self._worker = None

        lay = QVBoxLayout(self)

        head = QLabel("登录内网终端管理平台（CAS 单点登录）")
        head.setStyleSheet("font-size:15px;font-weight:bold;color:#c62828")
        lay.addWidget(head)

        tip = QLabel(reason or "输入账号密码，点「获取验证码」，把收到的短信码"
                               "填进来再点「登录」。")
        tip.setWordWrap(True)
        tip.setStyleSheet("color:#555")
        lay.addWidget(tip)

        form = QFormLayout()
        self.ed_base = QLineEdit(base or "")
        self.ed_base.setPlaceholderText("http://站点地址:8999")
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
        self.ed_vcode.setFixedWidth(140)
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


# ============================================================ 导入预览弹窗

class ImportPreviewDialog(QDialog):
    """选工作表 / 哪一列是串号 / 首行是不是表头，带前 20 行预览。"""

    def __init__(self, parent, path):
        super().__init__(parent)
        self.setWindowTitle("导入串号表格 — 确认列")
        self.setWindowIcon(app_icon())
        self.resize(820, 580)
        self.path = path
        self._rows = []
        self._loading = False
        self.result = None
        self.sns = []

        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("文件：" + path))

        row = QHBoxLayout()
        row.addWidget(QLabel("工作表："))
        self.cmb_sheet = QComboBox()
        self.cmb_sheet.addItems(orbit_import.list_sheets(path))
        row.addWidget(self.cmb_sheet)
        self.chk_header = QCheckBox("首行是表头")
        self.chk_header.setChecked(True)
        row.addWidget(self.chk_header)
        row.addWidget(QLabel("串号列："))
        self.cmb_col = QComboBox()
        self.cmb_col.setMinimumWidth(220)
        row.addWidget(self.cmb_col)
        row.addStretch(1)
        lay.addLayout(row)

        self.tbl = QTableWidget()
        self.tbl.setEditTriggers(
            QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl.setAlternatingRowColors(True)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.horizontalHeader().setStretchLastSection(True)
        lay.addWidget(self.tbl, 1)

        self.lbl_stat = QLabel("")
        self.lbl_stat.setWordWrap(True)
        self.lbl_stat.setStyleSheet("color:#333")
        lay.addWidget(self.lbl_stat)

        btns = QHBoxLayout()
        btns.addStretch(1)
        self.btn_ok = QPushButton("确定并带入")
        self.btn_ok.setDefault(True)
        self.btn_ok.setEnabled(False)
        self.btn_ok.clicked.connect(self._on_ok)
        btns.addWidget(self.btn_ok)
        b_cancel = QPushButton("取消")
        b_cancel.clicked.connect(self.reject)
        btns.addWidget(b_cancel)
        lay.addLayout(btns)

        self.cmb_sheet.currentIndexChanged.connect(self._on_sheet_changed)
        self.chk_header.toggled.connect(self._on_header_toggled)
        self.cmb_col.currentIndexChanged.connect(self._on_col_changed)

        self._load_sheet(guess=True)

    # ---- 读表
    def _sheet_name(self):
        s = self.cmb_sheet.currentText()
        return None if s == "(CSV)" else s

    def _load_sheet(self, guess=True):
        self._loading = True
        try:
            rows = orbit_import.read_rows(self.path, self._sheet_name())
        except Exception as e:
            self._rows = []
            self._loading = False
            self.lbl_stat.setText("读取失败：" + str(e))
            self.btn_ok.setEnabled(False)
            return
        self._rows = rows
        if not rows:
            self._loading = False
            self.tbl.setRowCount(0)
            self.tbl.setColumnCount(0)
            self.cmb_col.clear()
            self.lbl_stat.setText("这个工作表是空的")
            self.btn_ok.setEnabled(False)
            return
        if guess:
            has = orbit_import.guess_has_header(rows)
            self.chk_header.blockSignals(True)
            self.chk_header.setChecked(has)
            self.chk_header.blockSignals(False)
        self._fill_col_combo(guess_col=guess)
        self._loading = False
        self._refresh_preview()

    def _fill_col_combo(self, guess_col=True):
        rows = self._rows
        has = self.chk_header.isChecked()
        head = rows[0] if (has and rows) else []
        width = max((len(r) for r in rows[:300]), default=0) or 1
        cur = self.cmb_col.currentIndex()
        self.cmb_col.blockSignals(True)
        self.cmb_col.clear()
        for j in range(width):
            txt = f"{orbit_import.col_letter(j)} 列"
            if j < len(head) and str(head[j]).strip():
                txt += "（" + str(head[j]).strip()[:14] + "）"
            self.cmb_col.addItem(txt)
        if guess_col:
            idx = orbit_import.guess_sn_column(rows, has)
        else:
            idx = cur
        idx = max(0, min(int(idx or 0), width - 1))
        self.cmb_col.setCurrentIndex(idx)
        self.cmb_col.blockSignals(False)

    def _on_sheet_changed(self, _i):
        if not self._loading:
            self._load_sheet(guess=True)

    def _on_header_toggled(self, _checked):
        if self._loading or not self._rows:
            return
        self._fill_col_combo(guess_col=False)
        self._refresh_preview()

    def _on_col_changed(self, _i):
        if not self._loading and self._rows:
            self._refresh_preview()

    def _refresh_preview(self):
        rows = self._rows
        if not rows:
            self.tbl.setRowCount(0)
            self.lbl_stat.setText("这个工作表是空的")
            self.btn_ok.setEnabled(False)
            return
        has = self.chk_header.isChecked()
        col = max(0, self.cmb_col.currentIndex())
        sns = orbit_import.extract_sns(rows, col, has)
        self.sns = sns
        nrow = min(20, len(rows))
        ncol = min(12, max((len(r) for r in rows[:nrow]), default=0))
        ncol = max(1, ncol)
        self.tbl.clear()
        self.tbl.setRowCount(nrow)
        self.tbl.setColumnCount(ncol)
        self.tbl.setHorizontalHeaderLabels(
            [orbit_import.col_letter(j) for j in range(ncol)])
        hi = QBrush(QColor("#fff3bf"))
        for i in range(nrow):
            r = rows[i]
            for j in range(ncol):
                v = r[j] if j < len(r) else ""
                it = QTableWidgetItem(str(v))
                if j == col:
                    it.setBackground(hi)
                self.tbl.setItem(i, j, it)
        self.tbl.resizeColumnsToContents()
        if sns:
            sample = "、".join(sns[:4])
            tail = " …" if len(sns) > 4 else ""
            self.lbl_stat.setText(
                f"✔ 共 {len(rows)} 行，按 {orbit_import.col_letter(col)} 列"
                f"提取到 {len(sns)} 个串号（已去重）。样例：{sample}{tail}")
            self.btn_ok.setEnabled(True)
        else:
            self.lbl_stat.setText(
                "✘ 这一列没提取出像串号的值（6~32 位字母数字）。换一列，"
                "或取消/勾选「首行是表头」再试")
            self.btn_ok.setEnabled(False)

    def _on_ok(self):
        if not self.sns:
            return
        self.result = {
            "path": self.path,
            "sheet": self.cmb_sheet.currentText(),
            "col": max(0, self.cmb_col.currentIndex()),
            "has_header": self.chk_header.isChecked(),
            "sns": list(self.sns),
        }
        self.accept()


# ============================================================ 主窗口

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.settings = app_paths.load_settings()
        self.db_path = app_paths.db_path(self.settings)
        self.store = orbit_store.OrbitStore(self.db_path)

        self._cur_sn = ""
        self._filling = False
        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.timeout.connect(self.refresh_devices)

        self._batch_sns = []
        self._batch_source = ""
        self._batch_state = None
        self._batch_worker = None
        self._batch_ok_log = 0
        self._batch_failed = []
        self._batch_login_msg = ""
        self._online_worker = None
        self._online_busy = False
        self._online_retry = False

        self.setWindowTitle(app_paths.APP_NAME)
        self.setWindowIcon(app_icon())
        self.resize(1180, 760)

        self._build_ui()
        self._init_sites()
        self._refresh_login_label()
        self._refresh_stats()
        self.refresh_devices()

        self._log("程序目录：" + app_paths.base_dir())
        self._log("数据库：" + self.db_path + "（" +
                  app_paths.sessions_source_text(self.settings) + "）")
        st = self.store.stats()
        self._log(f"已有 {st['devices']} 台设备、{st['events']} 条流程记录")

    # ---------------------------------------------------------- 界面

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(10, 8, 10, 8)
        root.setSpacing(6)

        # 顶部：站点 + 登录
        top = QHBoxLayout()
        top.addWidget(QLabel("站点："))
        self.cmb_site = QComboBox()
        self.cmb_site.setEditable(True)
        self.cmb_site.setMinimumWidth(280)
        self.cmb_site.lineEdit().setPlaceholderText(
            "http://站点地址:8999（主软件登录过的会自动出现在下拉里）")
        self.cmb_site.activated.connect(self._on_site_changed)
        self.cmb_site.lineEdit().editingFinished.connect(self._on_site_changed)
        top.addWidget(self.cmb_site)
        self.btn_login = QPushButton("站点登录…")
        self.btn_login.clicked.connect(self._on_login_clicked)
        top.addWidget(self.btn_login)
        self.lbl_login = QLabel("")
        self.lbl_login.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse)
        top.addWidget(self.lbl_login)
        top.addStretch(1)
        self.lbl_db = QLabel("")
        self.lbl_db.setStyleSheet("color:#666")
        top.addWidget(self.lbl_db)
        root.addLayout(top)

        split = QSplitter(Qt.Orientation.Vertical)

        self.tabs = QTabWidget()
        self.tabs.addTab(self._build_query_tab(), "流程查询")
        self.tabs.addTab(self._build_batch_tab(), "批量抓取")
        split.addWidget(self.tabs)

        log_box = QWidget()
        lv = QVBoxLayout(log_box)
        lv.setContentsMargins(0, 4, 0, 0)
        lv.setSpacing(2)
        lv.addWidget(QLabel("运行日志："))
        self.txt_log = QPlainTextEdit()
        self.txt_log.setReadOnly(True)
        self.txt_log.setMaximumBlockCount(4000)
        self.txt_log.setFont(QFont("Consolas", 9))
        lv.addWidget(self.txt_log, 1)
        split.addWidget(log_box)
        split.setStretchFactor(0, 4)
        split.setStretchFactor(1, 1)
        split.setSizes([560, 160])
        root.addWidget(split, 1)

        self.statusBar().showMessage("就绪")

    def _build_query_tab(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(6, 8, 6, 4)

        row = QHBoxLayout()
        row.addWidget(QLabel("搜索："))
        self.ed_query = QLineEdit()
        self.ed_query.setPlaceholderText(
            "串号 / 操作人 / 仓库 / 流程内容关键字筛选本地记录；"
            "填完整串号可点右边「联网查询」")
        self.ed_query.setClearButtonEnabled(True)
        self.ed_query.textChanged.connect(self._on_query_text_changed)
        self.ed_query.returnPressed.connect(self._on_online_query)
        row.addWidget(self.ed_query, 1)
        self.btn_online = QPushButton("联网查询")
        self.btn_online.setToolTip(
            "把搜索框里的串号拿到平台查一遍（设备 + 流程），存进本地并显示")
        self.btn_online.clicked.connect(self._on_online_query)
        row.addWidget(self.btn_online)
        self.btn_export_all = QPushButton("导出全部…")
        self.btn_export_all.clicked.connect(self._on_export_all)
        row.addWidget(self.btn_export_all)
        self.btn_export_filter = QPushButton("导出筛选结果…")
        self.btn_export_filter.setToolTip("只导出左边当前筛选出来的设备")
        self.btn_export_filter.setEnabled(False)
        self.btn_export_filter.clicked.connect(self._on_export_filter)
        row.addWidget(self.btn_export_filter)
        self.btn_export_db = QPushButton("导出数据库…")
        self.btn_export_db.setToolTip(
            "把全部设备与流程导出成一个 .db 文件，可用「查询版」绿色软件打开查询")
        self.btn_export_db.clicked.connect(self._on_export_db)
        row.addWidget(self.btn_export_db)
        self.btn_clear_all = QPushButton("清空全部记录…")
        self.btn_clear_all.setToolTip(
            "删除本地保存的全部设备与流程记录（不影响平台；设置和登录不动）")
        self.btn_clear_all.clicked.connect(self._on_clear_all)
        row.addWidget(self.btn_clear_all)
        lay.addLayout(row)

        split = QSplitter(Qt.Orientation.Horizontal)

        left = QWidget()
        lv = QVBoxLayout(left)
        lv.setContentsMargins(0, 0, 0, 0)
        lv.setSpacing(4)
        self.lbl_dev_count = QLabel("设备列表")
        self.lbl_dev_count.setStyleSheet("color:#666")
        lv.addWidget(self.lbl_dev_count)
        self.tbl_dev = QTableWidget(0, 6)
        self.tbl_dev.setHorizontalHeaderLabels(
            ["串号", "设备类型", "状态", "所在仓库", "流程", "最后查询"])
        self._setup_table(self.tbl_dev, stretch_col=3)
        self.tbl_dev.setColumnWidth(0, 154)
        self.tbl_dev.setColumnWidth(1, 92)
        self.tbl_dev.setColumnWidth(2, 72)
        self.tbl_dev.setColumnWidth(4, 48)
        self.tbl_dev.setColumnWidth(5, 142)
        self.tbl_dev.itemSelectionChanged.connect(self._on_dev_sel)
        lv.addWidget(self.tbl_dev, 1)
        split.addWidget(left)

        right = QWidget()
        rv = QVBoxLayout(right)
        rv.setContentsMargins(4, 0, 0, 0)
        rv.setSpacing(4)
        self.lbl_dev = QLabel("在左边选一台设备，这里显示它的状态和完整流程")
        self.lbl_dev.setWordWrap(True)
        self.lbl_dev.setTextFormat(Qt.TextFormat.RichText)
        self.lbl_dev.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse)
        self.lbl_dev.setStyleSheet("padding:6px;background:#f6f8fa;"
                                   "border:1px solid #dfe3e8;border-radius:4px")
        rv.addWidget(self.lbl_dev)

        self.tbl_flow = QTableWidget(0, 4)
        self.tbl_flow.setHorizontalHeaderLabels(
            ["时间", "流程节点", "操作人", "流程内容"])
        self._setup_table(self.tbl_flow, stretch_col=3)
        self.tbl_flow.setColumnWidth(0, 152)
        self.tbl_flow.setColumnWidth(1, 96)
        self.tbl_flow.setColumnWidth(2, 138)
        self.tbl_flow.setWordWrap(True)
        rv.addWidget(self.tbl_flow, 1)

        frow = QHBoxLayout()
        self.btn_export_cur = QPushButton("导出此设备…")
        self.btn_export_cur.clicked.connect(self._on_export_cur)
        frow.addWidget(self.btn_export_cur)
        self.btn_copy_flow = QPushButton("复制流程文本")
        self.btn_copy_flow.setToolTip("按网页上那种「时间 操作人 内容」的格式复制全部流程")
        self.btn_copy_flow.clicked.connect(self._on_copy_flow)
        frow.addWidget(self.btn_copy_flow)
        frow.addStretch(1)
        self.btn_del_dev = QPushButton("删除此设备")
        self.btn_del_dev.setToolTip("从本地库里删掉这台设备及其流程记录")
        self.btn_del_dev.clicked.connect(self._on_delete_dev)
        frow.addWidget(self.btn_del_dev)
        rv.addLayout(frow)
        split.addWidget(right)
        split.setStretchFactor(0, 3)
        split.setStretchFactor(1, 4)
        split.setSizes([420, 640])
        lay.addWidget(split, 1)
        return w

    def _build_batch_tab(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(6, 8, 6, 4)
        lay.setSpacing(6)

        row1 = QHBoxLayout()
        self.btn_import = QPushButton("导入串号表格…")
        self.btn_import.setToolTip("支持 xlsx / xlsm / csv；导入后可选工作表与串号列")
        self.btn_import.clicked.connect(self._on_import)
        row1.addWidget(self.btn_import)
        self.lbl_import = QLabel("还没有导入串号表格")
        self.lbl_import.setWordWrap(True)
        self.lbl_import.setStyleSheet("color:#444")
        row1.addWidget(self.lbl_import, 1)
        lay.addLayout(row1)

        row2 = QHBoxLayout()
        self.btn_start = QPushButton("开始抓取")
        self.btn_start.setMinimumHeight(30)
        self.btn_start.setStyleSheet("font-weight:bold")
        self.btn_start.setEnabled(False)
        self.btn_start.clicked.connect(self._on_start_batch)
        row2.addWidget(self.btn_start)
        self.btn_stop = QPushButton("停止")
        self.btn_stop.setEnabled(False)
        self.btn_stop.clicked.connect(self._on_stop_batch)
        row2.addWidget(self.btn_stop)
        row2.addSpacing(10)
        row2.addWidget(QLabel("每个串号间隔："))
        self.sp_interval = QDoubleSpinBox()
        self.sp_interval.setRange(0.0, 5.0)
        self.sp_interval.setSingleStep(0.1)
        self.sp_interval.setDecimals(2)
        self.sp_interval.setSuffix(" 秒")
        self.sp_interval.setValue(float(self.settings.get("interval", 0.25)))
        row2.addWidget(self.sp_interval)
        row2.addWidget(QLabel("失败重试："))
        self.sp_retry = QSpinBox()
        self.sp_retry.setRange(0, 3)
        self.sp_retry.setValue(int(self.settings.get("retries", 1)))
        row2.addWidget(self.sp_retry)
        row2.addSpacing(10)
        self.pb_batch = QProgressBar()
        self.pb_batch.setRange(0, 100)
        self.pb_batch.setValue(0)
        self.pb_batch.setTextVisible(True)
        self.pb_batch.setMinimumWidth(180)
        row2.addWidget(self.pb_batch, 1)
        lay.addLayout(row2)

        row2b = QHBoxLayout()
        self.ck_skip = QCheckBox(
            "跳过已抓过的串号（只抓没查过 / 上次失败的，可断点续跑）")
        self.ck_skip.setChecked(bool(self.settings.get("skip_existing", True)))
        self.ck_skip.setToolTip(
            "勾选：本地已有记录的串号不再重抓，停止后重新开始只抓剩下的。\n"
            "取消勾选：全部重新抓一遍（旧记录保留，新增的流程会补进去）。")
        row2b.addWidget(self.ck_skip)
        row2b.addStretch(1)
        lay.addLayout(row2b)

        self.lbl_batch_stat = QLabel("导入表格后点「开始抓取」，会挨个查串号：先搜设备，"
                                     "再取它的完整流程记录，存进本地库。")
        self.lbl_batch_stat.setStyleSheet("color:#555")
        lay.addWidget(self.lbl_batch_stat)

        lay.addWidget(QLabel("待抓取串号预览（前 120 个）："))
        self.txt_batch_sns = QPlainTextEdit()
        self.txt_batch_sns.setReadOnly(True)
        self.txt_batch_sns.setMinimumHeight(80)
        self.txt_batch_sns.setFont(QFont("Consolas", 9))
        self.txt_batch_sns.setPlaceholderText("（导入后显示）")
        lay.addWidget(self.txt_batch_sns, 1)

        row3 = QHBoxLayout()
        self.lbl_batch_result = QLabel("")
        self.lbl_batch_result.setWordWrap(True)
        self.lbl_batch_result.setStyleSheet("color:#0a5d2e;font-weight:bold")
        row3.addWidget(self.lbl_batch_result, 1)
        self.btn_export_fail = QPushButton("导出失败串号…")
        self.btn_export_fail.setEnabled(False)
        self.btn_export_fail.clicked.connect(self._on_export_failed)
        row3.addWidget(self.btn_export_fail)
        lay.addLayout(row3)
        return w

    @staticmethod
    def _setup_table(tbl, stretch_col=0):
        tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        tbl.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        tbl.setAlternatingRowColors(True)
        tbl.verticalHeader().setVisible(False)
        hh = tbl.horizontalHeader()
        hh.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        if stretch_col is not None:
            hh.setSectionResizeMode(stretch_col, QHeaderView.ResizeMode.Stretch)

    # ---------------------------------------------------------- 站点/登录

    def _init_sites(self):
        seen = []
        try:
            sites = site_login.load_sites() or {}
        except Exception:
            sites = {}
        for host, ent in sites.items():
            b = (ent or {}).get("base") or ("http://" + str(host))
            if b not in seen:
                seen.append(b)
        cur = str(self.settings.get("base") or "").strip()
        if cur and cur not in seen:
            seen.insert(0, cur)
        self.cmb_site.blockSignals(True)
        self.cmb_site.clear()
        self.cmb_site.addItems(seen)
        if cur:
            self.cmb_site.setCurrentText(cur)
        elif seen:
            self.cmb_site.setCurrentText(seen[0])
            self.settings["base"] = seen[0]
        self.cmb_site.blockSignals(False)

    def _site_base(self):
        return orbit_api.norm_base(self.cmb_site.currentText())

    def _on_site_changed(self, *_a):
        b = self._site_base()
        if b != str(self.settings.get("base") or ""):
            self.settings["base"] = b
            app_paths.save_settings(self.settings)
        self._refresh_login_label()

    def _refresh_login_label(self):
        base = self._site_base()
        if not base:
            self.lbl_login.setText("● 未填站点")
            self.lbl_login.setStyleSheet("color:#c62828")
            self.lbl_login.setToolTip(app_paths.sessions_source_text(self.settings))
            return
        ok, txt = orbit_api.login_status(base)
        self.lbl_login.setText(("● " if ok else "○ ") + txt)
        self.lbl_login.setStyleSheet(
            "color:#0a7a3d" if ok else "color:#c62828")
        self.lbl_login.setToolTip(app_paths.sessions_source_text(self.settings))

    def _prompt_login(self, reason=""):
        """弹出站点登录框；登录成功返回 True。"""
        base = self._site_base()
        if not base:
            QMessageBox.warning(self, "站点登录",
                                "先在窗口顶部填站点地址（如 http://站点:8999）")
            return False
        ent = site_login.get_site(base) or {}
        user = ent.get("username") or ""
        try:
            pwd = site_login._decode_pwd(ent)
        except Exception:
            pwd = ""
        dlg = SiteLoginDialog(self, base, user, pwd, reason=reason)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            e = dlg.entry() or {}
            nb = e.get("base") or base
            self.settings["base"] = nb
            app_paths.save_settings(self.settings)
            if nb not in [self.cmb_site.itemText(i)
                          for i in range(self.cmb_site.count())]:
                self.cmb_site.addItem(nb)
            self.cmb_site.blockSignals(True)
            self.cmb_site.setCurrentText(nb)
            self.cmb_site.blockSignals(False)
            self._refresh_login_label()
            self._log(f"✔ 站点登录成功：{e.get('username') or user}（{nb}）")
            return True
        self._log("站点登录：已取消")
        return False

    def _on_login_clicked(self):
        self._prompt_login("输入账号密码 → 获取验证码 → 填短信码 → 登录。\n"
                           "主软件「自动推送」登过的会话这里直接共用；"
                           "在这里登录也会写回同一份会话文件。")

    # ---------------------------------------------------------- 日志/统计

    def _log(self, text):
        ts = datetime.now().strftime("%H:%M:%S")
        self.txt_log.appendPlainText(f"[{ts}] {text}")

    def _refresh_stats(self):
        try:
            st = self.store.stats()
        except Exception as e:
            self.lbl_db.setText("数据库读不了：" + str(e)[:60])
            return
        self.lbl_db.setText(f"{st['devices']} 台设备 ｜ {st['events']} 条流程")
        self.statusBar().showMessage(
            f"数据库：{self.db_path} ｜ {app_paths.sessions_source_text(self.settings)}")

    def _clear_detail(self):
        self._cur_sn = ""
        self.lbl_dev.setText("在左边选一台设备，这里显示它的状态和完整流程")
        self.tbl_flow.setRowCount(0)

    # ---------------------------------------------------------- 设备列表

    def _on_query_text_changed(self, _t):
        self._search_timer.start(280)

    def refresh_devices(self, select_sn=None):
        kw = self.ed_query.text().strip()
        try:
            rows = self.store.list_devices(kw, 1000)
        except Exception as e:
            self._log("✘ 读设备列表失败：" + str(e))
            return
        self._filling = True
        tbl = self.tbl_dev
        tbl.setRowCount(len(rows))
        for i, r in enumerate(rows):
            vals = [
                r.get("terminal_no") or "",
                r.get("dev_code") or "",
                r.get("status_usable") or "",
                r.get("godown_code") or "",
                str(r.get("event_count") or 0),
                r.get("last_query_at") or "",
            ]
            for j, v in enumerate(vals):
                tbl.setItem(i, j, QTableWidgetItem(v))
        self._filling = False
        more = "（仅显示前 1000 条，可加筛选词）" if len(rows) >= 1000 else ""
        if kw:
            self.lbl_dev_count.setText(
                f"筛选「{kw}」：{len(rows)} 台设备{more}")
        else:
            self.lbl_dev_count.setText(f"设备列表：{len(rows)} 台{more}")
        try:
            self.btn_export_filter.setEnabled(bool(kw) and len(rows) > 0)
        except Exception:
            pass

        target = orbit_api.norm_sn(select_sn) if select_sn else self._cur_sn
        pick = -1
        if target:
            for i, r in enumerate(rows):
                if r.get("terminal_no") == target:
                    pick = i
                    break
        if pick < 0 and rows:
            pick = 0
        if pick >= 0:
            tbl.blockSignals(True)
            tbl.selectRow(pick)
            tbl.blockSignals(False)
            self.show_device(rows[pick]["terminal_no"])
        else:
            self._clear_detail()

    def _on_dev_sel(self):
        if self._filling:
            return
        sel = self.tbl_dev.selectionModel().selectedRows()
        if not sel:
            return
        row = sel[0].row()
        it = self.tbl_dev.item(row, 0)
        if it is not None:
            self.show_device(it.text())

    @staticmethod
    def _esc(v):
        return html.escape("" if v is None else str(v))

    def show_device(self, sn):
        sn = orbit_api.norm_sn(sn)
        d = self.store.get_device(sn)
        if not d:
            self._clear_detail()
            return
        evs = self.store.get_events(sn)
        self._cur_sn = sn
        e = self._esc
        bits = []
        bits.append(f"<b>串号</b> {e(sn)} &nbsp;&nbsp; <b>设备类型</b> "
                    f"{e(d.get('dev_code') or '—')} &nbsp;&nbsp; "
                    f"<b>设备状态</b> {e(d.get('status_usable') or '—')}"
                    f" &nbsp;&nbsp; <b>库存状态</b> "
                    f"{e(d.get('status_trip') or '—')} &nbsp;&nbsp; "
                    f"<b>最近节点</b> {e(d.get('history') or '—')}")
        bits.append(f"<b>所在仓库</b> {e(d.get('godown_code') or '—')}"
                    f" &nbsp;&nbsp; <b>区县</b> {e(d.get('county_code') or '—')}"
                    f" &nbsp;&nbsp; <b>责任人</b> {e(d.get('staff_id') or '—')}"
                    f" &nbsp;&nbsp; <b>物料编码</b> "
                    f"{e(d.get('material_code') or '—')}")
        bits.append(f"<b>入库时间</b> {e(d.get('order_time') or '—')}"
                    f" &nbsp;&nbsp; <b>更新时间</b> {e(d.get('upd_time') or '—')}"
                    f" &nbsp;&nbsp; <b>工单号</b> {e(d.get('order_id') or '—')}")
        last_ev = evs[0].get("ope_at") if evs else ""
        bits.append(f"<span style='color:#666'>流程 {len(evs)} 条 ｜ "
                    f"最后流程 {e(last_ev or '—')} ｜ 最后查询 "
                    f"{e(d.get('last_query_at') or '—')}</span>")
        self.lbl_dev.setText("<br>".join(bits))

        tbl = self.tbl_flow
        tbl.setRowCount(len(evs))
        for i, evv in enumerate(evs):
            vals = [
                evv.get("ope_at") or evv.get("ope_time") or "",
                evv.get("node") or "",
                evv.get("operator") or "",
                evv.get("content") or "",
            ]
            for j, v in enumerate(vals):
                it = QTableWidgetItem(str(v))
                if j == 3:
                    it.setToolTip(str(v))
                tbl.setItem(i, j, it)
        tbl.resizeRowsToContents()

    # ---------------------------------------------------------- 联网查单个

    def _set_online_busy(self, busy):
        self.btn_online.setEnabled(not busy)
        self.btn_online.setText("查询中…" if busy else "联网查询")

    def _on_online_query(self):
        if self._online_busy:
            return
        raw = self.ed_query.text().strip()
        sn = orbit_api.norm_sn(raw)
        if not orbit_import.looks_like_sn(sn):
            QMessageBox.information(
                self, "联网查询",
                "在搜索框里填一个完整串号（6~32 位字母数字，如 FHTTC28CB8B9），"
                "再点「联网查询」。\n\n只查本地记录可以直接输入关键字筛选。")
            return
        base = self._site_base()
        if not base:
            QMessageBox.warning(self, "联网查询", "先填右上角的站点地址")
            return
        self._online_busy = True
        self._set_online_busy(True)
        self._log(f"联网查询 {sn} …（站点 {base}）")
        retries = int(self.sp_retry.value())

        def job(log, progress):
            cookie = orbit_api.get_cookie(base, sn=sn)
            return orbit_api.fetch_one(base, sn, cookie, retries=retries)

        w = Worker(job, self)
        self._online_worker = w
        w.finished_ok.connect(lambda res: self._online_ok(sn, res))
        w.failed.connect(lambda tb: self._online_fail(sn, tb))
        w.finished.connect(self._online_done)
        w.start()

    def _online_done(self):
        self._online_worker = None
        self._online_busy = False
        self._set_online_busy(False)
        if self._online_retry:
            self._online_retry = False
            QTimer.singleShot(0, self._on_online_query)

    def _online_ok(self, sn, res):
        if not res or not res.get("found"):
            self._log(f"－ {sn} 没搜到这个串号（平台返回 0 条）")
            QMessageBox.information(self, "联网查询", f"平台没搜到串号 {sn}")
            return
        real_sn = orbit_api.norm_sn(res.get("sn") or sn)
        new_cnt, total = self.store.save_result(res)
        note = str(res.get("note") or "")
        ev_cnt = len(res.get("events") or [])
        self._log(f"✔ {real_sn}：{ev_cnt} 条流程（新增 {new_cnt} 条，库内共 "
                  f"{total} 条）" + (f"；{note}" if note else ""))
        self.ed_query.blockSignals(True)
        self.ed_query.setText(real_sn)
        self.ed_query.blockSignals(False)
        self.refresh_devices(select_sn=real_sn)
        self._refresh_stats()

    def _online_fail(self, sn, tb):
        text = str(tb or "")
        tail = _short_err(text)
        self._log("✘ 联网查询失败：" + tail)
        if site_login.looks_login_expired(text):
            self._online_retry = True
            self._log("→ 是站点登录失效，弹登录框；登完自动重查这个串号")
            ok = self._prompt_login(
                "查串号时发现站点登录会话已失效，需要重新登录一次。\n"
                "登录成功后会自动重新查刚才那个串号，不用再点一次。")
            if not ok:
                self._online_retry = False
                return
            # 弹框期间 QThread.finished 的槽可能已经跑完（嵌套事件循环）：
            # 这时得自己补一次重查；否则 _online_done 会替我们重查
            if not self._online_busy and self._online_retry:
                self._online_retry = False
                QTimer.singleShot(0, self._on_online_query)
            return
        QMessageBox.warning(self, "联网查询失败", tail)

    # ---------------------------------------------------------- 导出/复制/删除

    def _export(self, path, sns=None):
        try:
            r = orbit_store.export_excel(self.store, path, sns,
                                         log=self._log)
        except Exception as e:
            QMessageBox.warning(self, "导出失败", str(e))
            return
        self._log(f"✔ 导出完成：{r['devices']} 台设备、{r['events']} 条流程 → {path}")

    def _default_export_name(self, tag):
        d = str(self.settings.get("last_export_dir") or "")
        ts = datetime.now().strftime("%Y%m%d-%H%M%S")
        base = os.path.join(d, f"终端流程-{tag}-{ts}.xlsx")
        return base

    def _ask_save_path(self, default_path):
        path, _ = QFileDialog.getSaveFileName(
            self, "导出 Excel", default_path, "Excel 文件 (*.xlsx)")
        if not path:
            return ""
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        self.settings["last_export_dir"] = os.path.dirname(path)
        app_paths.save_settings(self.settings)
        return path

    def _on_export_all(self):
        if self.store.stats()["devices"] <= 0:
            QMessageBox.information(self, "导出", "本地还没有设备记录")
            return
        path = self._ask_save_path(self._default_export_name("全部"))
        if path:
            self._export(path, None)

    def _on_export_filter(self):
        kw = self.ed_query.text().strip()
        if not kw:
            QMessageBox.information(self, "导出筛选结果",
                                    "先在搜索框里输入筛选词（如操作人、仓库、"
                                    "关键字或串号片段），再导出筛选结果")
            return
        rows = self.store.list_devices(kw, limit=100000)
        sns = [r["terminal_no"] for r in rows]
        if not sns:
            QMessageBox.information(self, "导出筛选结果",
                                    f"筛选「{kw}」没有匹配到设备")
            return
        path = self._ask_save_path(self._default_export_name("筛选"))
        if path:
            self._log(f"导出筛选「{kw}」：{len(sns)} 台设备")
            self._export(path, sns)

    def _on_export_db(self):
        s = self.store.stats()
        if s["devices"] <= 0 and s["events"] <= 0:
            QMessageBox.information(self, "导出数据库", "本地还没有记录可导出")
            return
        d = str(self.settings.get("last_export_dir") or "")
        ts = datetime.now().strftime("%Y%m%d-%H%M%S")
        path, _ = QFileDialog.getSaveFileName(
            self, "导出数据库文件（给查询版用）",
            os.path.join(d, f"终端流程库-{ts}.db"),
            "SQLite 数据库 (*.db)")
        if not path:
            return
        if not path.lower().endswith(".db"):
            path += ".db"
        self.settings["last_export_dir"] = os.path.dirname(path)
        app_paths.save_settings(self.settings)
        try:
            self.store.backup_to(path)
        except Exception as e:
            QMessageBox.warning(self, "导出失败", str(e))
            return
        self._log(f"✔ 已导出数据库：{path}（{s['devices']} 台设备、"
                  f"{s['events']} 条流程）—— 用查询版「打开数据库」即可查询")

    def _on_clear_all(self):
        s = self.store.stats()
        if s["devices"] <= 0 and s["events"] <= 0:
            QMessageBox.information(self, "清空记录",
                                    "本地库里已经没有设备/流程记录了")
            return
        ans = QMessageBox.warning(
            self, "清空全部记录",
            f"即将删除本地保存的全部 {s['devices']} 台设备、{s['events']} 条"
            "流程记录，以及所有批次记录。\n\n"
            "只清本机数据，不影响平台上的数据；删除后无法恢复"
            "（需要的话可以重新抓取）。\n"
            "站点地址、导出目录等设置和登录会话不会动。",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if ans != QMessageBox.StandardButton.Yes:
            return
        ans2 = QMessageBox.question(
            self, "再次确认",
            "真的清空全部记录吗？清空后本地库就空了，此操作不可恢复。",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if ans2 != QMessageBox.StandardButton.Yes:
            return
        try:
            self.store.clear_all()
        except Exception as e:
            QMessageBox.warning(self, "清空失败", str(e))
            return
        self._cur_sn = ""
        self.refresh_devices()
        self._refresh_stats()
        self._log(f"已清空本地全部记录（{s['devices']} 台设备、"
                  f"{s['events']} 条流程）")

    def _on_export_cur(self):
        sn = self._cur_sn
        if not sn:
            QMessageBox.information(self, "导出", "先在左边选一台设备")
            return
        path = self._ask_save_path(self._default_export_name(sn))
        if path:
            self._export(path, [sn])

    def _on_copy_flow(self):
        sn = self._cur_sn
        if not sn:
            QMessageBox.information(self, "复制流程", "先在左边选一台设备")
            return
        d = self.store.get_device(sn) or {}
        evs = self.store.get_events(sn)
        lines = [f"{sn} ｜ {d.get('dev_code') or ''} ｜ "
                 f"{d.get('status_usable') or ''} ｜ "
                 f"{d.get('godown_code') or ''}", "-" * 60]
        for e in evs:
            node = e.get("node") or ""
            content = e.get("content") or ""
            lines.append((f"[{node}] " if node else "") + content)
        text = "\n".join(lines)
        QApplication.clipboard().setText(text)
        self._log(f"已复制 {sn} 的 {len(evs)} 条流程文本到剪贴板")
        self.statusBar().showMessage("流程文本已复制到剪贴板", 3000)

    def _on_delete_dev(self):
        sn = self._cur_sn
        if not sn:
            return
        ans = QMessageBox.question(
            self, "删除设备",
            f"确定从本地库删掉 {sn} 及其全部流程记录吗？\n"
            "（只是删本地记录，不影响平台上的数据；以后可以重新抓）")
        if ans != QMessageBox.StandardButton.Yes:
            return
        self.store.delete_device(sn)
        self._log(f"已删除本地记录：{sn}")
        self._cur_sn = ""
        self.refresh_devices()
        self._refresh_stats()

    # ---------------------------------------------------------- 批量抓取

    def _on_import(self):
        d = str(self.settings.get("last_import_dir") or "")
        path, _ = QFileDialog.getOpenFileName(
            self, "选择串号表格", d,
            "表格文件 (*.xlsx *.xlsm *.csv);;所有文件 (*.*)")
        if not path:
            return
        try:
            dlg = ImportPreviewDialog(self, path)
        except Exception as e:
            QMessageBox.warning(self, "导入失败", str(e))
            return
        if dlg.exec() != QDialog.DialogCode.Accepted or not dlg.result:
            return
        r = dlg.result
        self.settings["last_import_dir"] = os.path.dirname(path)
        app_paths.save_settings(self.settings)
        self._apply_import(path, r)

    def _apply_import(self, path, r):
        sns = list(r.get("sns") or [])
        sheet = r.get("sheet") or ""
        col = int(r.get("col") or 0)
        has_header = bool(r.get("has_header"))
        self._batch_sns = sns
        self._batch_source = os.path.basename(path)
        desc = (f"文件：{os.path.basename(path)} ｜ 工作表：{sheet} ｜ "
                f"串号列：{orbit_import.col_letter(col)} 列"
                + ("（首行是表头）" if has_header else "（无表头）")
                + f" ｜ 共 {len(sns)} 个串号")
        self.lbl_import.setText(desc)
        preview = "、".join(sns[:120]) + (" …" if len(sns) > 120 else "")
        self.txt_batch_sns.setPlainText(preview)
        self.lbl_batch_result.setText("")
        self.btn_export_fail.setEnabled(False)
        self.btn_start.setEnabled(bool(sns) and self._batch_worker is None)
        self.lbl_batch_stat.setText(
            f"已导入 {len(sns)} 个串号，点「开始抓取」逐个查设备并保存流程记录")
        self._log(f"已导入串号表格：{path} → {len(sns)} 个串号"
                  f"（工作表 {sheet}，{orbit_import.col_letter(col)} 列）")

    def _set_batch_busy(self, busy):
        self.btn_start.setEnabled((not busy) and bool(self._batch_sns))
        self.btn_stop.setEnabled(busy)
        self.btn_import.setEnabled(not busy)
        self.sp_interval.setEnabled(not busy)
        self.sp_retry.setEnabled(not busy)
        self.ck_skip.setEnabled(not busy)

    def _on_start_batch(self):
        if self._batch_worker is not None:
            return
        sns = list(self._batch_sns or [])
        if not sns:
            QMessageBox.information(self, "批量抓取", "先导入一份串号表格")
            return
        base = self._site_base()
        if not base:
            QMessageBox.warning(self, "批量抓取", "先填右上角的站点地址")
            return
        skip_existing = self.ck_skip.isChecked()
        self.settings["skip_existing"] = skip_existing
        todo = list(sns)
        skipped = 0
        if skip_existing:
            try:
                have = self.store.existing_sns(sns)
            except Exception:
                have = set()
            todo = [x for x in sns if orbit_api.norm_sn(x) not in have]
            skipped = len(sns) - len(todo)
        if not todo:
            QMessageBox.information(
                self, "批量抓取",
                f"这 {len(sns)} 个串号本地都已经有记录了，没有需要抓的。\n"
                "如果想全部重新抓一遍更新数据，取消勾选"
                "「跳过已抓过的串号」再点开始。")
            return
        run_id = None
        try:
            run_id = self.store.start_run("导入表格：" + (self._batch_source or ""))
        except Exception:
            pass
        self._batch_state = {
            "all": todo, "done": set(), "ok": 0, "nf": 0, "fail": 0,
            "new_events": 0, "failed": [], "t0": time.time(),
            "total": len(todo), "run_id": run_id, "skipped": skipped,
        }
        self._batch_ok_log = 0
        self._batch_failed = []
        self._batch_login_msg = ""
        self.pb_batch.setValue(0)
        self.lbl_batch_result.setText("")
        skip_note = f"（跳过已抓过 {skipped} 个）" if skipped else ""
        self.lbl_batch_stat.setText(
            f"共 {len(sns)} 个串号{skip_note}，本次抓 {len(todo)} 个，开始抓取…")
        interval = float(self.sp_interval.value())
        self.settings["interval"] = interval
        self.settings["retries"] = int(self.sp_retry.value())
        app_paths.save_settings(self.settings)
        self._log(f"开始批量抓取：表格共 {len(sns)} 个串号{skip_note}，"
                  f"本次抓 {len(todo)} 个 ｜ 站点 {base} ｜ "
                  f"间隔 {interval:.2f} 秒 ｜ 重试 {int(self.sp_retry.value())} 次")
        self._set_batch_busy(True)
        self._start_batch_worker(todo, force_cookie=False)

    def _start_batch_worker(self, sns, force_cookie=False):
        base = self._site_base()
        w = BatchWorker(base, sns, float(self.sp_interval.value()),
                        int(self.sp_retry.value()), self.db_path,
                        force_cookie=force_cookie, parent=self)
        w.sig_log.connect(self._log)
        w.sig_item.connect(self._on_batch_item)
        w.sig_login.connect(self._on_batch_login)
        w.finished.connect(self._on_batch_worker_finished)
        self._batch_worker = w
        w.start()

    def _on_batch_item(self, idx, sn, kind, new_cnt, total, msg):
        st = self._batch_state
        if not st:
            return
        st["done"].add(sn)
        if kind == "ok":
            st["ok"] += 1
            st["new_events"] += int(new_cnt)
            self._batch_ok_log += 1
            if msg:
                self._log(f"· {sn}：{msg}")
            if self._batch_ok_log % 25 == 0:
                self._log(f"… 已处理 {len(st['done'])}/{st['total']}："
                          f"成功 {st['ok']}、未找到 {st['nf']}、失败 {st['fail']}")
        elif kind == "not_found":
            st["nf"] += 1
            self._log(f"－ {sn} 没搜到这个串号")
        else:
            st["fail"] += 1
            st["failed"].append((sn, msg))
            self._log(f"✘ {sn} 失败：{msg}")
        n = len(st["done"])
        self.pb_batch.setValue(int(n * 100 / max(1, st["total"])))
        self.lbl_batch_stat.setText(
            f"已处理 {n}/{st['total']} ｜ 成功 {st['ok']} ｜ "
            f"未找到 {st['nf']} ｜ 失败 {st['fail']}")

    def _on_batch_login(self, msg):
        self._batch_login_msg = str(msg or "")
        self._log("⚠ 抓取中发现站点登录失效：" + _short_err(msg))

    def _on_batch_worker_finished(self):
        w = self._batch_worker
        self._batch_worker = None
        st = self._batch_state
        if w is not None and w.isRunning():
            w.wait(1500)
        if not st:
            self._set_batch_busy(False)
            return
        if w is not None and getattr(w, "stopped", False) and \
                not getattr(w, "login_msg", None):
            self._finish_batch("手动停止")
            return
        if w is not None and getattr(w, "login_msg", None):
            done = st["done"]
            remaining = [x for x in st["all"] if x not in done]
            if remaining:
                ok = self._prompt_login(
                    "批量抓取过程中发现站点登录会话已失效，需要重新登录一次。\n"
                    f"登录成功后会自动继续抓剩下的 {len(remaining)} 个串号，"
                    "已经抓好的不会重做。")
                if ok:
                    self._log(f"→ 登录完成，继续抓剩下的 {len(remaining)} 个串号")
                    self._start_batch_worker(remaining, force_cookie=True)
                    return
                self._finish_batch(f"登录失效已停止，剩 {len(remaining)} 个没抓")
                return
        self._finish_batch("完成")

    def _finish_batch(self, note):
        st = self._batch_state
        self._batch_state = None
        if not st:
            return
        elapsed = time.time() - st["t0"]
        if st.get("run_id"):
            try:
                self.store.finish_run(st["run_id"], len(st["done"]),
                                      st["ok"], st["nf"], st["fail"],
                                      st["new_events"], note)
                for sn, msg in st["failed"]:
                    self.store.add_run_item(st["run_id"], sn, "fail", msg)
            except Exception:
                pass
        skip_txt = (f"，跳过已抓过 {st['skipped']} 个"
                    if st.get("skipped") else "")
        summary = (f"批次结束（{note}）{skip_txt}：成功 {st['ok']}、未找到 "
                   f"{st['nf']}、失败 {st['fail']}，新增流程 {st['new_events']} 条，"
                   f"耗时 {elapsed:.1f} 秒")
        self._log(summary)
        self.lbl_batch_result.setText(summary)
        self._batch_failed = list(st["failed"])
        self.btn_export_fail.setEnabled(bool(st["failed"]))
        self._set_batch_busy(False)
        self._refresh_stats()
        self.refresh_devices()

    def _on_stop_batch(self):
        w = self._batch_worker
        if w is not None:
            w.stop()
            self.btn_stop.setEnabled(False)
            self._log("已请求停止：当前这个串号处理完就停")

    def _on_export_failed(self):
        if not self._batch_failed:
            QMessageBox.information(self, "导出失败串号", "没有失败的串号")
            return
        d = str(self.settings.get("last_export_dir") or "")
        ts = datetime.now().strftime("%Y%m%d-%H%M%S")
        path, _ = QFileDialog.getSaveFileName(
            self, "导出失败串号", os.path.join(d, f"失败串号-{ts}.txt"),
            "文本文件 (*.txt)")
        if not path:
            return
        self.settings["last_export_dir"] = os.path.dirname(path)
        app_paths.save_settings(self.settings)
        try:
            with open(path, "w", encoding="utf-8-sig") as f:
                for sn, msg in self._batch_failed:
                    f.write(f"{sn}\t{msg}\n")
            self._log(f"已导出失败串号 {len(self._batch_failed)} 个 → {path}")
        except Exception as e:
            QMessageBox.warning(self, "写入失败", str(e))

    # ---------------------------------------------------------- 收尾

    def closeEvent(self, event):
        try:
            self.settings["base"] = self._site_base()
            self.settings["interval"] = float(self.sp_interval.value())
            self.settings["retries"] = int(self.sp_retry.value())
            app_paths.save_settings(self.settings)
        except Exception:
            pass
        if self._batch_worker is not None:
            try:
                self._batch_worker.stop()
                self._batch_worker.wait(3000)
            except Exception:
                pass
        if self._online_worker is not None:
            try:
                self._online_worker.wait(1500)
            except Exception:
                pass
        event.accept()


# ============================================================ 自检 / 入口

def self_check():
    """打包后 `终端流程查询.exe --check-env`：不弹界面，写 环境自检.txt。"""
    lines = [f"{app_paths.APP_NAME} 环境自检", f"时间：{datetime.now():%Y-%m-%d %H:%M:%S}",
             f"版本：{_read_version()}", f"程序目录：{app_paths.base_dir()}"]
    ok = True

    def add(name, passed, detail=""):
        nonlocal ok
        lines.append(f"{'✔' if passed else '✘'} {name}" + (f"：{detail}" if detail else ""))
        if not passed:
            ok = False

    try:
        import requests
        add("requests", True, requests.__version__)
    except Exception as e:
        add("requests", False, str(e))
    try:
        import openpyxl
        add("openpyxl", True, openpyxl.__version__)
    except Exception as e:
        add("openpyxl", False, str(e))
    try:
        from PyQt6 import QtCore
        add("PyQt6", True, QtCore.PYQT_VERSION_STR)
    except Exception as e:
        add("PyQt6", False, str(e))
    try:
        dbp = app_paths.db_path()
        st = orbit_store.OrbitStore(dbp)
        s = st.stats()
        add("数据库可写", True, f"{dbp}（{s['devices']} 台 / {s['events']} 条）")
    except Exception as e:
        add("数据库可写", False, str(e))
    try:
        sf = app_paths.sessions_file()
        n = len(site_login.load_sites() or {})
        add("会话文件", True, f"{sf}（已登录站点 {n} 个）")
    except Exception as e:
        add("会话文件", False, str(e))
    main_dir = app_paths.find_main_app_dir()
    lines.append("ℹ 主软件目录：" + (
        main_dir + "（共享它的登录会话）" if main_dir
        else "未找到（用独立会话文件，照样能用；装上主软件后自动共享登录）"))
    lines.append("")
    lines.append("结果：" + ("全部通过" if ok else "有失败项，见上"))
    text = "\n".join(lines)
    try:
        with open(os.path.join(app_paths.base_dir(), "环境自检.txt"), "w",
                  encoding="utf-8") as f:
            f.write(text)
    except Exception:
        pass
    print(text)
    return ok


def _read_version():
    try:
        p = os.path.join(app_paths.base_dir(), "version.txt")
        if os.path.isfile(p):
            with open(p, "r", encoding="utf-8") as f:
                v = f.read().strip()
                if v:
                    return v
    except Exception:
        pass
    try:
        p = os.path.join(HERE, "installer", "orbit.iss")
        with open(p, "r", encoding="utf-8-sig") as f:
            for line in f:
                if "MyAppVersion" in line and '"' in line:
                    return line.split('"')[1]
    except Exception:
        pass
    return "dev"


def main():
    if "--check-env" in sys.argv:
        sys.exit(0 if self_check() else 1)
    app = QApplication(sys.argv)
    app.setApplicationName(app_paths.APP_NAME_SHORT)
    app.setWindowIcon(app_icon())
    w = MainWindow()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
