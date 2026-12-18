# -*- coding: utf-8 -*-
"""流程记录的本地存储 —— SQLite 单文件（orbit.db，放在程序目录）。

为什么用 SQLite 而不是一个串号一个 JSON/Excel：
  · 单文件、免安装、拷走就能带走全部数据（备份就是拷 orbit.db）；
  · 按串号、操作人、流程节点、内容关键字都能直接查（几万条也毫秒级）；
  · 重复抓同一台设备是**按事件 id 幂等 upsert**，不会重复堆记录，
    也不会把之前抓到、这次接口没返回的旧事件弄丢（历史只增不减）。

两张主表：
  devices       一台设备一行（最近一次查到的状态、仓库、责任人…）
  orbit_events  一条流程一行（串号 + 事件键 唯一；时间 / 节点 / 操作人 / 内容）

event_key：接口里每条轨迹都带 id（如 "641385110"），直接用它；万一没 id
就用 时间+操作人+内容的 sha1 前 16 位兜底。
"""

import hashlib
import os
import sqlite3
from datetime import datetime

import orbit_api

SCHEMA = """
CREATE TABLE IF NOT EXISTS devices (
    terminal_no      TEXT PRIMARY KEY,
    city_code        TEXT,
    dev_code         TEXT,
    county_code      TEXT,
    order_time       TEXT,
    upd_time         TEXT,
    godown_code      TEXT,
    staff_id         TEXT,
    task_type        TEXT,
    history          TEXT,
    status_trip      TEXT,
    status_usable    TEXT,
    account          TEXT,
    material_code    TEXT,
    org_name         TEXT,
    order_id         TEXT,
    batch            TEXT,
    raw_json         TEXT,
    first_seen_at    TEXT,
    last_query_at    TEXT
);
CREATE TABLE IF NOT EXISTS orbit_events (
    terminal_no   TEXT NOT NULL,
    event_key     TEXT NOT NULL,
    event_id      TEXT,
    ope_time      TEXT,
    ope_at        TEXT,
    operator      TEXT,
    ope_mode      TEXT,
    node          TEXT,
    content       TEXT,
    remarks       TEXT,
    first_seen_at TEXT,
    last_seen_at  TEXT,
    PRIMARY KEY (terminal_no, event_key)
);
CREATE INDEX IF NOT EXISTS idx_ev_time
    ON orbit_events(terminal_no, ope_at);
CREATE INDEX IF NOT EXISTS idx_ev_op
    ON orbit_events(operator);
CREATE TABLE IF NOT EXISTS runs (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    source      TEXT,
    started_at  TEXT,
    ended_at    TEXT,
    total       INTEGER DEFAULT 0,
    ok          INTEGER DEFAULT 0,
    not_found   INTEGER DEFAULT 0,
    fail        INTEGER DEFAULT 0,
    new_events  INTEGER DEFAULT 0,
    note        TEXT
);
CREATE TABLE IF NOT EXISTS run_items (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id      INTEGER,
    terminal_no TEXT,
    result      TEXT,
    message     TEXT,
    at          TEXT
);
"""


def now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _s(v):
    """任意值 → 去空白的字符串；None/空 → None（方便 COALESCE 保留旧值）。"""
    if v is None:
        return None
    t = str(v).strip()
    return t if t else None


def _event_key(ev):
    eid = _s((ev or {}).get("id"))
    if eid:
        return "id:" + eid
    raw = "|".join([str(ev.get("opeTme") or ""), str(ev.get("operator") or ""),
                    str(ev.get("opeContent") or "")])
    return "h:" + hashlib.sha1(raw.encode("utf-8")).hexdigest()[:16]


def _dev_fields(dev):
    d = dev or {}
    return {
        "terminal_no": orbit_api.norm_sn(d.get("terminalNo")),
        "city_code": _s(d.get("cityCode")),
        "dev_code": _s(d.get("devCode")),
        "county_code": _s(d.get("countyCode")),
        "order_time": _s(d.get("orderTime")),
        "upd_time": _s(d.get("updTime")),
        "godown_code": _s(d.get("godownCode")),
        "staff_id": _s(d.get("staffId")),
        "task_type": _s(d.get("taskType")),
        "history": _s(d.get("history")),
        "status_trip": _s(d.get("statusTrip")),
        "status_usable": _s(d.get("statusUsable")),
        "account": _s(d.get("account")),
        "material_code": _s(d.get("materielcode")),
        "org_name": _s(d.get("orgName")),
        "order_id": _s(d.get("orderId")),
        "batch": _s(d.get("batch")),
    }


class OrbitStore:
    def __init__(self, path):
        self.path = str(path)
        d = os.path.dirname(os.path.abspath(self.path))
        if d and not os.path.isdir(d):
            os.makedirs(d, exist_ok=True)
        with self._con() as con:
            con.executescript(SCHEMA)
            try:
                con.execute("PRAGMA journal_mode=WAL")
            except Exception:
                pass

    def _con(self):
        con = sqlite3.connect(self.path, timeout=30)
        con.row_factory = sqlite3.Row
        return con

    # ---------------------------------------------------------- 写入

    def save_result(self, res, now=None):
        """把 fetch_one 的结果落库。返回 (本次新出现的事件数, 该设备事件总数)。

        found=False 时不改库（没查到可能只是输入有误/设备不存在，旧记录留着）。
        """
        now = now or now_text()
        if not res or not res.get("found"):
            return 0, 0
        dev = _dev_fields(res.get("device") or {})
        sn = orbit_api.norm_sn(res.get("sn") or dev.get("terminal_no"))
        if not sn:
            return 0, 0
        dev["terminal_no"] = sn
        raw = res.get("device") or {}
        cols = ["city_code", "dev_code", "county_code", "order_time",
                "upd_time", "godown_code", "staff_id", "task_type",
                "history", "status_trip", "status_usable", "account",
                "material_code", "org_name", "order_id", "batch"]
        events = res.get("events") or []
        new_cnt = 0
        with self._con() as con:
            cur = con.execute("SELECT 1 FROM devices WHERE terminal_no=?",
                              (sn,))
            exists = cur.fetchone() is not None
            if exists:
                sets = ", ".join(f"{c}=COALESCE(?, {c})" for c in cols)
                con.execute(
                    f"UPDATE devices SET {sets}, raw_json=?, last_query_at=? "
                    f"WHERE terminal_no=?",
                    [dev.get(c) for c in cols] + [str(raw), now, sn])
            else:
                con.execute(
                    "INSERT INTO devices(terminal_no, city_code, dev_code, "
                    "county_code, order_time, upd_time, godown_code, staff_id, "
                    "task_type, history, status_trip, status_usable, account, "
                    "material_code, org_name, order_id, batch, raw_json, "
                    "first_seen_at, last_query_at) VALUES (" +
                    ",".join(["?"] * 20) + ")",
                    [sn] + [dev.get(c) for c in cols] + [str(raw), now, now])

            for ev in events:
                if not isinstance(ev, dict):
                    continue
                key = _event_key(ev)
                eid = _s(ev.get("id"))
                ope_at = orbit_api.event_time(ev)
                ope_time = _s(ev.get("opeTme")) or \
                    (ope_at.split(" ")[0] if ope_at else None)
                vals = [sn, key, eid, ope_time, ope_at or None,
                        _s(ev.get("operator")), _s(ev.get("opeMode")),
                        _s(ev.get("staus")), _s(ev.get("opeContent")),
                        _s(ev.get("remarks"))]
                cur = con.execute(
                    "SELECT 1 FROM orbit_events WHERE terminal_no=? AND "
                    "event_key=?", (sn, key))
                if cur.fetchone() is None:
                    con.execute(
                        "INSERT INTO orbit_events(terminal_no, event_key, "
                        "event_id, ope_time, ope_at, operator, ope_mode, node, "
                        "content, remarks, first_seen_at, last_seen_at) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                        vals + [now, now])
                    new_cnt += 1
                else:
                    con.execute(
                        "UPDATE orbit_events SET event_id=COALESCE(?, event_id), "
                        "ope_time=COALESCE(?, ope_time), "
                        "ope_at=COALESCE(?, ope_at), "
                        "operator=COALESCE(?, operator), "
                        "ope_mode=COALESCE(?, ope_mode), "
                        "node=COALESCE(?, node), "
                        "content=COALESCE(?, content), "
                        "remarks=COALESCE(?, remarks), last_seen_at=? "
                        "WHERE terminal_no=? AND event_key=?",
                        [eid, ope_time or None, ope_at or None,
                         _s(ev.get("operator")), _s(ev.get("opeMode")),
                         _s(ev.get("staus")), _s(ev.get("opeContent")),
                         _s(ev.get("remarks")), now, sn, key])
            total = con.execute(
                "SELECT COUNT(*) FROM orbit_events WHERE terminal_no=?",
                (sn,)).fetchone()[0]
        return new_cnt, int(total)

    def delete_device(self, sn):
        sn = orbit_api.norm_sn(sn)
        with self._con() as con:
            con.execute("DELETE FROM orbit_events WHERE terminal_no=?", (sn,))
            con.execute("DELETE FROM devices WHERE terminal_no=?", (sn,))

    # ---------------------------------------------------------- 查询

    def stats(self):
        with self._con() as con:
            d = con.execute("SELECT COUNT(*) FROM devices").fetchone()[0]
            e = con.execute("SELECT COUNT(*) FROM orbit_events").fetchone()[0]
            last = con.execute(
                "SELECT MAX(last_query_at) FROM devices").fetchone()[0]
        return {"devices": int(d), "events": int(e),
                "last_query": last or ""}

    def get_device(self, sn):
        sn = orbit_api.norm_sn(sn)
        with self._con() as con:
            r = con.execute("SELECT * FROM devices WHERE terminal_no=?",
                            (sn,)).fetchone()
        return dict(r) if r else None

    def get_events(self, sn):
        sn = orbit_api.norm_sn(sn)
        with self._con() as con:
            rows = con.execute(
                "SELECT * FROM orbit_events WHERE terminal_no=? "
                "ORDER BY ope_at DESC, CAST(event_id AS INTEGER) DESC, "
                "event_key DESC", (sn,)).fetchall()
        return [dict(x) for x in rows]

    def list_devices(self, keyword="", limit=1000):
        """设备列表。keyword 同时匹配设备字段和它的流程内容/操作人/节点。"""
        kw = str(keyword or "").strip()
        params = []
        where = ""
        if kw:
            like = "%" + kw.replace("\\", "\\\\").replace("%", "\\%") \
                .replace("_", "\\_") + "%"
            dev_cols = ["terminal_no", "dev_code", "county_code",
                        "godown_code", "staff_id", "status_trip",
                        "status_usable", "history", "account",
                        "material_code", "org_name", "order_id"]
            parts = [f"d.{c} LIKE ? ESCAPE '\\'" for c in dev_cols]
            for c in dev_cols:
                params.append(like)
            parts.append(
                "d.terminal_no IN (SELECT terminal_no FROM orbit_events "
                "WHERE content LIKE ? ESCAPE '\\' OR operator LIKE ? "
                "ESCAPE '\\' OR node LIKE ? ESCAPE '\\' OR remarks LIKE ? "
                "ESCAPE '\\')")
            params += [like, like, like, like]
            where = "WHERE (" + " OR ".join(parts) + ")"
        sql = (
            "SELECT d.*, (SELECT COUNT(*) FROM orbit_events e "
            "            WHERE e.terminal_no=d.terminal_no) AS event_count, "
            "           (SELECT MAX(e.ope_at) FROM orbit_events e "
            "            WHERE e.terminal_no=d.terminal_no) AS last_event_at "
            f"FROM devices d {where} "
            "ORDER BY d.last_query_at DESC, d.terminal_no LIMIT ?")
        with self._con() as con:
            rows = con.execute(sql, params + [int(limit)]).fetchall()
        return [dict(x) for x in rows]

    # ---------------------------------------------------------- 任务记录

    def start_run(self, source=""):
        now = now_text()
        with self._con() as con:
            cur = con.execute(
                "INSERT INTO runs(source, started_at) VALUES (?,?)",
                (str(source or "")[:200], now))
            return cur.lastrowid

    def finish_run(self, run_id, total=0, ok=0, not_found=0, fail=0,
                   new_events=0, note=""):
        if not run_id:
            return
        with self._con() as con:
            con.execute(
                "UPDATE runs SET ended_at=?, total=?, ok=?, not_found=?, "
                "fail=?, new_events=?, note=? WHERE id=?",
                (now_text(), int(total), int(ok), int(not_found), int(fail),
                 int(new_events), str(note or "")[:500], run_id))

    def add_run_item(self, run_id, sn, result, message=""):
        if not run_id:
            return
        with self._con() as con:
            con.execute(
                "INSERT INTO run_items(run_id, terminal_no, result, message, at) "
                "VALUES (?,?,?,?,?)",
                (run_id, str(sn), str(result), str(message or "")[:500],
                 now_text()))


# ================================================================ 导出 Excel

DEVICE_COLS = [
    ("terminal_no", "串号", 20),
    ("dev_code", "设备类型", 14),
    ("status_usable", "设备状态", 12),
    ("status_trip", "库存状态", 10),
    ("history", "最近节点", 14),
    ("godown_code", "所在仓库", 26),
    ("county_code", "区县", 16),
    ("staff_id", "责任人", 16),
    ("material_code", "物料编码", 14),
    ("account", "账号", 14),
    ("order_id", "工单号", 26),
    ("org_name", "组织", 18),
    ("order_time", "入库时间", 20),
    ("upd_time", "更新时间", 20),
    ("last_query_at", "最后查询时间", 20),
    ("event_count", "流程条数", 10),
    ("last_event_at", "最后流程时间", 20),
]

EVENT_COLS = [
    ("terminal_no", "串号", 20),
    ("dev_code", "设备类型", 14),
    ("ope_at", "时间", 20),
    ("node", "流程节点", 12),
    ("operator", "操作人", 18),
    ("content", "流程内容", 80),
    ("remarks", "备注", 20),
    ("event_id", "记录ID", 12),
]


def export_excel(store, path, sns=None, log=None):
    """把设备 + 流程导出成一个 xlsx：sheet1 设备清单，sheet2 流程明细。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    if sns is None:
        devices = store.list_devices("", limit=100000)
        sns = [d["terminal_no"] for d in devices]
    sns = [orbit_api.norm_sn(x) for x in sns if orbit_api.norm_sn(x)]
    devs = []
    for sn in sns:
        d = store.get_device(sn)
        if not d:
            continue
        d["event_count"] = len(store.get_events(sn))
        evs = store.get_events(sn)
        d["last_event_at"] = max((e.get("ope_at") or "" for e in evs),
                                 default="")
        d["_dev_code"] = d.get("dev_code") or ""
        devs.append(d)

    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="305496")

    def sheet(title, cols, rows):
        ws = wb.create_sheet(title)
        for j, (_, name, width) in enumerate(cols, 1):
            c = ws.cell(row=1, column=j, value=name)
            c.font = head_font
            c.fill = head_fill
            c.alignment = Alignment(vertical="center")
            ws.column_dimensions[get_column_letter(j)].width = width
        for i, row in enumerate(rows, 2):
            for j, (key, _, _) in enumerate(cols, 1):
                v = row.get(key)
                cell = ws.cell(row=i, column=j,
                               value="" if v is None else str(v))
                cell.alignment = Alignment(vertical="top", wrap_text=False)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = (f"A1:{get_column_letter(len(cols))}"
                              f"{max(1, len(rows) + 1)}")
        return ws

    ws1 = sheet("设备清单", DEVICE_COLS, devs)
    ev_rows = []
    for sn in sns:
        d = store.get_device(sn) or {}
        for e in store.get_events(sn):
            r = dict(e)
            r["dev_code"] = d.get("dev_code") or ""
            ev_rows.append(r)
    sheet("流程明细", EVENT_COLS, ev_rows)
    # 删掉 Workbook 自带的空白 Sheet（设备清单在前、流程明细在后）
    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)
    if log:
        log(f"已导出 Excel：{path}（{len(devs)} 台设备，{len(ev_rows)} 条流程）")
    return {"devices": len(devs), "events": len(ev_rows)}
