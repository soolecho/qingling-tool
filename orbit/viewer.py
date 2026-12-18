# -*- coding: utf-8 -*-
"""终端流程查询·查询版 by春风予Lu —— 绿色免安装的纯查询程序。

用途：在「终端流程查询」里点「导出数据库…」拿到一个 .db 文件，拷到任何
Windows 电脑上，用这个查询版「打开数据库」就能按串号 / 操作人 / 仓库 /
流程内容筛选、查看完整流程，并导出 Excel（设备清单 / 流程汇总 / 流程明细）。

· 只读打开 .db：不改原库、不联网、不需要登录，也不需要站点地址。
· 不写数据库文件：设置单独存在 viewer_settings.json（exe 同目录）。
"""

import html
import json
import os
import sys
from datetime import datetime

from PyQt6.QtCore import QTimer, Qt
from PyQt6.QtGui import QFont, QIcon
from PyQt6.QtWidgets import (
    QAbstractItemView, QApplication, QFileDialog, QHBoxLayout, QHeaderView,
    QLabel, QLineEdit, QMainWindow, QMessageBox, QPushButton, QSplitter,
    QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import app_paths          # noqa: E402
import orbit_api          # noqa: E402
import orbit_store        # noqa: E402

APP_TITLE = "终端流程查询·查询版 by春风予Lu"
SETTINGS_NAME = "viewer_settings.json"


def _base_dir():
    """源码运行 = 本文件目录；打成 exe = exe 所在目录（绿色：设置放旁边）。"""
    if getattr(sys, "frozen", False) or "__compiled__" in globals():
        exe = os.path.abspath(sys.argv[0] or sys.executable)
        return os.path.dirname(exe)
    return HERE


def _settings_path():
    return os.path.join(_base_dir(), SETTINGS_NAME)


def load_viewer_settings():
    out = {"last_db": "", "last_dir": ""}
    try:
        with open(_settings_path(), "r", encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, dict):
            for k in out:
                if isinstance(d.get(k), str):
                    out[k] = d[k]
    except Exception:
        pass
    return out


def save_viewer_settings(d):
    try:
        with open(_settings_path(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def app_icon():
    p = app_paths.icon_png()
    if p:
        ic = QIcon(p)
        if not ic.isNull():
            return ic
    return QIcon()


class ViewerWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.settings = load_viewer_settings()
        self.store = None
        self.db_file = ""
        self._cur_sn = ""
        self._filling = False
        self.setWindowTitle(APP_TITLE)
        self.setWindowIcon(app_icon())
        self.resize(1180, 760)

        root = QWidget()
        lay = QVBoxLayout(root)
        lay.setContentsMargins(8, 8, 8, 6)
        lay.setSpacing(6)

        top = QHBoxLayout()
        self.btn_open = QPushButton("打开数据库…")
        self.btn_open.setMinimumHeight(28)
        self.btn_open.setToolTip("选择「终端流程查询」里导出的 .db 文件")
        self.btn_open.clicked.connect(self._on_open_db)
        top.addWidget(self.btn_open)
        self.lbl_db = QLabel("还没有打开数据库 —— 点左边「打开数据库…」选一个 .db 文件")
        self.lbl_db.setStyleSheet("color:#555")
        self.lbl_db.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse)
        top.addWidget(self.lbl_db, 1)
        self.btn_export_all = QPushButton("导出全部…")
        self.btn_export_all.clicked.connect(self._on_export_all)
        top.addWidget(self.btn_export_all)
        self.btn_export_filter = QPushButton("导出筛选结果…")
        self.btn_export_filter.setToolTip("只导出左边当前筛选出来的设备")
        self.btn_export_filter.setEnabled(False)
        self.btn_export_filter.clicked.connect(self._on_export_filter)
        top.addWidget(self.btn_export_filter)
        lay.addLayout(top)

        row = QHBoxLayout()
        row.addWidget(QLabel("搜索："))
        self.ed_query = QLineEdit()
        self.ed_query.setPlaceholderText(
            "串号 / 操作人 / 仓库 / 流程节点 / 流程内容关键字，输入即筛选")
        self.ed_query.setClearButtonEnabled(True)
        self.ed_query.textChanged.connect(self._on_query_changed)
        row.addWidget(self.ed_query, 1)
        self.lbl_count = QLabel("")
        self.lbl_count.setStyleSheet("color:#666")
        row.addWidget(self.lbl_count)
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
        self.btn_copy_flow.setToolTip("按「时间 操作人 内容」的格式复制全部流程")
        self.btn_copy_flow.clicked.connect(self._on_copy_flow)
        frow.addWidget(self.btn_copy_flow)
        frow.addStretch(1)
        rv.addLayout(frow)
        split.addWidget(right)
        split.setStretchFactor(0, 3)
        split.setStretchFactor(1, 4)
        split.setSizes([430, 650])
        lay.addWidget(split, 1)

        self.lbl_status = QLabel("查询版：只读打开 .db，不联网、不改原库")
        self.lbl_status.setStyleSheet("color:#444;padding:2px 4px")
        lay.addWidget(self.lbl_status)

        self.setCentralWidget(root)
        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.timeout.connect(self.refresh_devices)

        self._update_db_buttons()

        # 启动时自动打开：命令行参数 > 上次打开的库
        arg = ""
        for a in sys.argv[1:]:
            if a.lower().endswith(".db") and os.path.isfile(a):
                arg = a
                break
        start = arg or str(self.settings.get("last_db") or "")
        if start and os.path.isfile(start):
            QTimer.singleShot(0, lambda p=start: self.open_db(p, quiet=True))

    # ------------------------------------------------------------- 基础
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

    def _update_db_buttons(self):
        has = self.store is not None
        self.btn_export_all.setEnabled(has)
        self.btn_export_cur.setEnabled(has)
        self.btn_copy_flow.setEnabled(has)

    def _status(self, text):
        self.lbl_status.setText(text)

    # ------------------------------------------------------------- 打开数据库
    def _on_open_db(self):
        start_dir = str(self.settings.get("last_dir") or "")
        if not start_dir and self.db_file:
            start_dir = os.path.dirname(self.db_file)
        path, _ = QFileDialog.getOpenFileName(
            self, "打开流程数据库（.db）", start_dir,
            "流程数据库 (*.db);;所有文件 (*.*)")
        if not path:
            return
        self.open_db(path, quiet=False)

    def open_db(self, path, quiet=False):
        path = os.path.abspath(path)
        try:
            st = orbit_store.OrbitStore(path, readonly=True)
            s = st.stats()
        except Exception as e:
            if not quiet:
                QMessageBox.warning(
                    self, "打不开数据库",
                    f"{path}\n\n不是有效的流程数据库，或者文件损坏、被占用。\n{e}")
            return False
        self.store = st
        self.db_file = path
        self._cur_sn = ""
        self.settings["last_db"] = path
        self.settings["last_dir"] = os.path.dirname(path)
        save_viewer_settings(self.settings)
        self.ed_query.blockSignals(True)
        self.ed_query.setText("")
        self.ed_query.blockSignals(False)
        self.lbl_db.setText(
            f"已打开：{os.path.basename(path)} ｜ {s['devices']} 台设备、"
            f"{s['events']} 条流程 ｜ {path}")
        self.lbl_db.setToolTip(path)
        self._update_db_buttons()
        self._status(f"已打开数据库（只读）：{path}")
        self.refresh_devices()
        return True

    # ------------------------------------------------------------- 查询显示
    def _on_query_changed(self, _t):
        self._search_timer.start(280)

    @staticmethod
    def _esc(v):
        return html.escape("" if v is None else str(v))

    def refresh_devices(self, select_sn=None):
        if self.store is None:
            self.tbl_dev.setRowCount(0)
            self._clear_detail()
            return
        kw = self.ed_query.text().strip()
        try:
            rows = self.store.list_devices(kw, 5000)
        except Exception as e:
            QMessageBox.warning(self, "查询失败", str(e))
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
        more = "（仅显示前 5000 条，可加筛选词）" if len(rows) >= 5000 else ""
        if kw:
            self.lbl_dev_count.setText(
                f"筛选「{kw}」：{len(rows)} 台设备{more}")
        else:
            self.lbl_dev_count.setText(f"设备列表：{len(rows)} 台{more}")
        self.btn_export_filter.setEnabled(bool(kw) and len(rows) > 0)
        try:
            st = self.store.stats()
            self.lbl_count.setText(
                f"共 {st['devices']} 台设备 / {st['events']} 条流程")
        except Exception:
            self.lbl_count.setText("")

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
        it = self.tbl_dev.item(sel[0].row(), 0)
        if it is not None:
            self.show_device(it.text())

    def _clear_detail(self):
        self._cur_sn = ""
        self.lbl_dev.setText("在左边选一台设备，这里显示它的状态和完整流程")
        self.tbl_flow.setRowCount(0)

    def show_device(self, sn):
        sn = orbit_api.norm_sn(sn)
        if self.store is None:
            return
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
        for i, ev in enumerate(evs):
            vals = [
                ev.get("ope_at") or ev.get("ope_time") or "",
                ev.get("node") or "",
                ev.get("operator") or "",
                ev.get("content") or "",
            ]
            for j, v in enumerate(vals):
                it = QTableWidgetItem(str(v))
                if j == 3:
                    it.setToolTip(str(v))
                tbl.setItem(i, j, it)
        tbl.resizeRowsToContents()

    # ------------------------------------------------------------- 复制 / 导出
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
        for ev in evs:
            node = ev.get("node") or ""
            content = ev.get("content") or ""
            lines.append((f"[{node}] " if node else "") + content)
        QApplication.clipboard().setText("\n".join(lines))
        self._status(f"已复制 {sn} 的 {len(evs)} 条流程文本到剪贴板")
        self.statusBar().showMessage("流程文本已复制到剪贴板", 3000)

    def _ask_save(self, tag):
        d = str(self.settings.get("last_dir") or "")
        ts = datetime.now().strftime("%Y%m%d-%H%M%S")
        path, _ = QFileDialog.getSaveFileName(
            self, "导出 Excel", os.path.join(d, f"{tag}-{ts}.xlsx"),
            "Excel 文件 (*.xlsx)")
        if not path:
            return ""
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        self.settings["last_dir"] = os.path.dirname(path)
        save_viewer_settings(self.settings)
        return path

    def _do_export(self, path, sns=None):
        try:
            r = orbit_store.export_excel(self.store, path, sns)
        except Exception as e:
            QMessageBox.warning(self, "导出失败", str(e))
            return
        msg = (f"导出完成：{r['devices']} 台设备、{r['events']} 条流程 → "
               f"{path}")
        self._status(msg)
        self.statusBar().showMessage(msg, 5000)

    def _on_export_all(self):
        if self.store is None:
            return
        path = self._ask_save("终端流程-全部")
        if path:
            self._do_export(path, None)

    def _on_export_filter(self):
        kw = self.ed_query.text().strip()
        if not kw:
            return
        rows = self.store.list_devices(kw, 100000)
        sns = [r["terminal_no"] for r in rows]
        if not sns:
            QMessageBox.information(self, "导出筛选结果", f"筛选「{kw}」没有设备")
            return
        path = self._ask_save("终端流程-筛选")
        if path:
            self._do_export(path, sns)

    def _on_export_cur(self):
        sn = self._cur_sn
        if not sn:
            QMessageBox.information(self, "导出", "先在左边选一台设备")
            return
        path = self._ask_save(f"终端流程-{sn}")
        if path:
            self._do_export(path, [sn])


def main():
    app = QApplication(sys.argv)
    app.setApplicationName(APP_TITLE)
    app.setWindowIcon(app_icon())
    app.setStyle("Fusion")
    app.setFont(QFont("Microsoft YaHei UI", 9))
    win = ViewerWindow()
    win.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
