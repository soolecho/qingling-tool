# -*- coding: utf-8 -*-
"""orbit（终端流程查询）离线测试：存储 / 接口 / 导入 / 会话共享 / 界面 / 批量线程。

全离线：接口用本地假 HTTP 服务端（127.0.0.1 随机端口）复刻 HAR 里的响应。
运行：python test_orbit.py（Qt 用 offscreen 平台，不弹窗口）
"""

import json
import os
import shutil
import sys
import tempfile
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import app_paths        # noqa: E402
import orbit_api        # noqa: E402
import orbit_import     # noqa: E402
import orbit_store      # noqa: E402
import site_login       # noqa: E402

PASS = 0
FAIL = 0


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  ✔ {name}")
    else:
        FAIL += 1
        print(f"  ✘ {name}  {detail}")


# ------------------------------------------------------------ 假的平台数据
# 结构和字段照抄 HAR（2026-12-18，D:\个人仓库\10.214.52.71.har）
DEVICE = {
    "terminalId": None, "terminalNo": "FHTTC28CB8B9", "devCode": "FTTR主设备",
    "isStand": "FTTR主设备", "cityCode": "SD.LB", "countyCode": "青岛高新区",
    "orderTime": "2026-11-10 09:23:02", "purchaseOrder": None,
    "orderId": "IRMS532202611302012497019029", "preOder": None, "batch": "0",
    "price": None, "godownCode": "高新区红岛红岛装维网格",
    "staffId": "13708992523", "taskType": "1", "updTime": "2026-11-30 20:12:49",
    "remarks": None, "history": "快速调配录入", "subsId": None,
    "statusTrip": "出库", "statusUsable": "在用", "renovateLabel": None,
    "sellLabel": None, "faultLabel": None, "renovateNum": None, "boxNo": None,
    "terminalStatus": None, "account": None, "examinrevamp": "否",
    "materielcode": "HG3142F2", "onlinestatus": None, "scmorderid": None,
    "ck": None, "rk": None, "faultnum": None, "orgName": None,
    "exceptionLabel": None,
}

EVENTS = [
    {"id": "641385110", "terminalNO": "FHTTC28CB8B9", "opeTme": "2026-11-30",
     "operator": "dw3_zc_chenglu", "opeMode": "1",
     "opeContent": "2026-11-30 20:12:49 dw3_zc_chenglu 装维FTTR装机归档,工单号为：SD-851-349163-11145-1702",
     "staus": "在用", "remarks": None},
    {"id": "637303536", "terminalNO": "FHTTC28CB8B9", "opeTme": "2026-11-18",
     "operator": "dw3_zc_chenglu", "opeMode": "22",
     "opeContent": "2026-11-18 08:17:41 装维人员(dw3_zc_chenglu)领用该设备,设备状态变为领用,设备所属仓库变更为:高新区红岛红岛装维网格",
     "staus": "装维领用", "remarks": None},
    {"id": "635668600", "terminalNO": "FHTTC28CB8B9", "opeTme": "2026-11-10",
     "operator": "qdgxtietong", "opeMode": "9",
     "opeContent": "2026-11-10 10:44:39qdgxtietong通过app调拨功能将设备入库",
     "staus": "可用", "remarks": None},
    {"id": "635656878", "terminalNO": "FHTTC28CB8B9", "opeTme": "2026-11-10",
     "operator": "qdgxtietong", "opeMode": "9",
     "opeContent": "2026-11-10 10:22:01 qdgxtietong通过app调拨功能将设备送审",
     "staus": "可用", "remarks": None},
    {"id": "635652624", "terminalNO": "FHTTC28CB8B9", "opeTme": "2026-11-10",
     "operator": "qdgxtietong", "opeMode": "9",
     "opeContent": "2026-11-10 10:13:33 qdgxtietong通过app调拨设备,从(高新区县仓库),调拨至(高新区铁通装维)",
     "staus": "可用", "remarks": None},
    {"id": "635633181", "terminalNO": "FHTTC28CB8B9", "opeTme": "2026-11-10",
     "operator": "JOB999", "opeMode": "17",
     "opeContent": "2026-11-10 09:23:02  BOSS系统工单推送将快速调配设备入库了",
     "staus": "串码确认前", "remarks": None},
]

RES_OK = {"sn": "FHTTC28CB8B9", "queried_sn": "FHTTC28CB8B9", "found": True,
          "device": DEVICE, "events": EVENTS, "note": ""}


# ============================================================ 假平台 HTTP

LAST_REQ = {}


class FakeHandler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, code, body, ct="application/json;charset=UTF-8"):
        b = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ct)
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def _cookie_ok(self):
        return "JSESSIONID=GOODCOOKIE" in (self.headers.get("Cookie") or "")

    def do_GET(self):
        u = urlparse(self.path)
        LAST_REQ["path"] = u.path
        LAST_REQ["query"] = parse_qs(u.query)
        LAST_REQ["headers"] = dict(self.headers)
        if u.path.endswith("getTMQueryDataQuest"):
            if not self._cookie_ok():
                self._send(200, "<html><head><title>登录</title></head>"
                                "<body>请登录</body></html>", "text/html")
                return
            q = parse_qs(u.query)
            sn = (q.get("paramCode") or [""])[0]
            if sn == "LOGINJSON":
                self._send(200, json.dumps({"code": "-1", "msg": "未登录，请重新登录"},
                                           ensure_ascii=False))
                return
            if sn == "SRV500":
                self._send(500, "boom", "text/plain")
                return
            if sn == "FHTTC28CB8B9":
                self._send(200, json.dumps(
                    {"code": "0", "msg": "查询成功", "count": "1",
                     "data": [DEVICE]}, ensure_ascii=False))
                return
            self._send(200, json.dumps(
                {"code": "0", "msg": "查询成功", "count": "0", "data": []},
                ensure_ascii=False))
            return
        self._send(404, "not found", "text/plain")

    def do_POST(self):
        u = urlparse(self.path)
        LAST_REQ["path"] = u.path
        LAST_REQ["headers"] = dict(self.headers)
        n = int(self.headers.get("Content-Length") or 0)
        body = self.rfile.read(n).decode("utf-8", "replace")
        LAST_REQ["body"] = parse_qs(body)
        if u.path.endswith("getOrbitListData"):
            if not self._cookie_ok():
                self._send(200, "<html><title>登录</title>请登录</html>",
                           "text/html")
                return
            q = parse_qs(body)
            sn = (q.get("terminalNO") or [""])[0]
            city = (q.get("cityCode") or [""])[0]
            if sn != "FHTTC28CB8B9" or city != "SD.LB":
                self._send(200, json.dumps({"success": False, "root": [],
                                            "msg": "参数不对"},
                                           ensure_ascii=False))
                return
            self._send(200, json.dumps(
                {"totalProperty": len(EVENTS), "success": True,
                 "root": EVENTS}, ensure_ascii=False))
            return
        self._send(404, "not found", "text/plain")


def start_fake():
    srv = ThreadingHTTPServer(("127.0.0.1", 0), FakeHandler)
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    return srv, f"http://127.0.0.1:{srv.server_address[1]}"


# ============================================================ 测试

def test_api(base):
    print("1) 接口解析（对着 HAR 复刻的假服务端）")
    import orbit_api
    check("norm_base 补 http、去尾斜杠",
          orbit_api.norm_base("10.0.0.1:8999/") == "http://10.0.0.1:8999")
    check("norm_sn 去空格转大写全角",
          orbit_api.norm_sn(" fhttc28cb8b9 ") == "FHTTC28CB8B9"
          and orbit_api.norm_sn("ＦＨＴＴＣ２８ＣＢ８Ｂ９") == "FHTTC28CB8B9")
    check("event_time 从 opeContent 抠时间",
          orbit_api.event_time(EVENTS[2]) == "2026-11-10 10:44:39")
    check("event_time 无时间前缀回退 opeTme",
          orbit_api.event_time({"opeTme": "2026-11-10",
                                "opeContent": "xx"}) == "2026-11-10 00:00:00")

    ck = "JSESSIONID=GOODCOOKIE"
    res = orbit_api.fetch_one(base, "FHTTC28CB8B9", ck)
    check("fetch_one 查到设备", res["found"] and res["sn"] == "FHTTC28CB8B9")
    check("取到 6 条流程", len(res["events"]) == 6, str(len(res["events"])))
    check("设备字段带上", res["device"].get("cityCode") == "SD.LB")
    check("搜索请求 path 是双斜杠老样子",
          LAST_REQ.get("path") == "/usi-ntelligent-terminal//getOrbitListData")
    check("Referer 指向查询页（带串号）",
          "terminal_queryIndexQuery" in
          (LAST_REQ["headers"].get("Referer") or "")
          and "FHTTC28CB8B9" in (LAST_REQ["headers"].get("Referer") or ""))
    check("X-Requested-With 带了",
          LAST_REQ["headers"].get("X-Requested-With") == "XMLHttpRequest")
    check("POST 表单带 terminalNO + cityCode",
          LAST_REQ["body"].get("terminalNO") == ["FHTTC28CB8B9"]
          and LAST_REQ["body"].get("cityCode") == ["SD.LB"])

    res = orbit_api.fetch_one(base, "NOPE12345", ck)
    check("查不到 → found=False", res["found"] is False and not res["events"])

    try:
        orbit_api.fetch_one(base, "FHTTC28CB8B9", "")
        check("回网页 → OrbitLoginError", False, "没抛")
    except orbit_api.OrbitLoginError as e:
        check("回网页 → OrbitLoginError", "登录" in str(e), str(e))

    try:
        orbit_api.search_devices(base, "LOGINJSON", ck)
        check("JSON 说未登录 → OrbitLoginError", False, "没抛")
    except orbit_api.OrbitLoginError as e:
        check("JSON 说未登录 → OrbitLoginError", "未登录" in str(e), str(e))

    try:
        orbit_api.search_devices(base, "SRV500", ck, retries=1)
        check("HTTP 500 → OrbitApiError", False, "没抛")
    except orbit_api.OrbitApiError as e:
        check("HTTP 500 → OrbitApiError", "500" in str(e), str(e))

    # get_cookie：站点没登录过 → 明确提示去点「站点登录」
    tmp = tempfile.mkdtemp()
    import app_paths
    old_base, old_find = app_paths.base_dir, app_paths.find_main_app_dir
    app_paths.base_dir = lambda: tmp
    app_paths.find_main_app_dir = lambda *a, **k: ""
    try:
        try:
            orbit_api.get_cookie(base, sn="X12345678")
            check("没登录过 → OrbitLoginError", False, "没抛")
        except orbit_api.OrbitLoginError as e:
            check("没登录过 → OrbitLoginError", "站点登录" in str(e), str(e))
    finally:
        app_paths.base_dir, app_paths.find_main_app_dir = old_base, old_find
        shutil.rmtree(tmp, ignore_errors=True)

    # get_cookie 正常：直接 stub cookie_header_for
    import site_login
    old = site_login.cookie_header_for
    seen = {}

    def fake_h(url, **kw):
        seen["url"] = url
        seen["kw"] = kw
        return "JSESSIONID=GOODCOOKIE"

    site_login.cookie_header_for = fake_h
    try:
        got = orbit_api.get_cookie(base, sn="FHTTC28CB8B9")
        check("get_cookie 返回 Cookie 头", got == "JSESSIONID=GOODCOOKIE")
        check("get_cookie 用的是流程接口地址建会话",
              seen["url"].endswith("/usi-ntelligent-terminal//getOrbitListData"),
              seen.get("url"))
        check("get_cookie 带了 verify 探针和调用页",
              callable(seen["kw"].get("verify")) and
              "terminal_queryIndexQuery" in (seen["kw"].get("page_url") or ""))
    finally:
        site_login.cookie_header_for = old


def test_store():
    print("2) 本地存储（SQLite）")
    import orbit_store
    tmp = tempfile.mkdtemp()
    db = os.path.join(tmp, "orbit.db")
    try:
        st = orbit_store.OrbitStore(db)
        n1, t1 = st.save_result(RES_OK)
        check("首次入库 6 条流程", (n1, t1) == (6, 6), f"{n1},{t1}")
        n2, t2 = st.save_result(RES_OK)
        check("重复抓同一台 → 幂等不重复", (n2, t2) == (0, 6), f"{n2},{t2}")
        n3, t3 = st.save_result({"sn": "NOPE12345", "found": False})
        check("没查到不写库", (n3, t3) == (0, 0) and
              st.get_device("NOPE12345") is None)

        # 平台又多了一条流程（新 id）→ 只加新的，旧的都在
        more = dict(RES_OK)
        ev_new = {"id": "999999001", "terminalNO": "FHTTC28CB8B9",
                  "opeTme": "2026-12-01", "operator": "dw3_zc_chenglu",
                  "opeMode": "1",
                  "opeContent": "2026-12-01 10:00:00 dw3_zc_chenglu 测试新增流程",
                  "staus": "在用", "remarks": None}
        more["events"] = [ev_new] + EVENTS
        n4, t4 = st.save_result(more)
        check("新增 1 条、旧的留着", (n4, t4) == (1, 7), f"{n4},{t4}")

        dev = st.get_device("FHTTC28CB8B9")
        check("设备字段存下（仓库/责任人）",
              dev["godown_code"] == "高新区红岛红岛装维网格"
              and dev["staff_id"] == "13708992523"
              and dev["status_usable"] == "在用")
        evs = st.get_events("FHTTC28CB8B9")
        check("流程按时间倒序（最新在前）",
              evs[0]["ope_at"] == "2026-12-01 10:00:00"
              and evs[-1]["ope_at"] == "2026-11-10 09:23:02",
              evs[0]["ope_at"] + " / " + evs[-1]["ope_at"])
        check("流程节点/操作人/内容都在",
              evs[1]["node"] == "在用" and evs[1]["operator"] == "dw3_zc_chenglu"
              and "装维FTTR装机归档" in evs[1]["content"])

        lst = st.list_devices("")
        check("设备列表 1 台、带流程数", len(lst) == 1 and
              lst[0]["event_count"] == 7)
        check("清单带最后流程时间",
              lst[0]["last_event_at"] == "2026-12-01 10:00:00")
        check("按串号片段搜", len(st.list_devices("28CB8")) == 1)
        check("按操作人搜（命中流程表）",
              len(st.list_devices("dw3_zc_chenglu")) == 1)
        check("按流程内容搜（工单号）",
              len(st.list_devices("SD-851-349163")) == 1)
        check("按仓库搜", len(st.list_devices("红岛装维")) == 1)
        check("按节点搜", len(st.list_devices("装维领用")) == 1)
        check("搜不到 → 0", len(st.list_devices("绝对没有这个词")) == 0)
        check("LIKE 特殊符号不炸", len(st.list_devices("%_%")) == 0)

        # 导出 Excel
        out = os.path.join(tmp, "导出.xlsx")
        import orbit_store as os2
        r = os2.export_excel(st, out, None)
        check("导出返回设备/流程数", r["devices"] == 1 and r["events"] == 7,
              str(r))
        from openpyxl import load_workbook
        wb = load_workbook(out)
        check("导出三个 sheet（清单/汇总/明细）",
              wb.sheetnames == ["设备清单", "流程汇总", "流程明细"],
              str(wb.sheetnames))
        ws1, wsm, ws2 = (wb["设备清单"], wb["流程汇总"], wb["流程明细"])
        check("设备清单 1 行 + 表头", ws1.max_row == 2)
        check("设备清单首列是串号", ws1.cell(2, 1).value == "FHTTC28CB8B9")
        check("流程明细 7 行 + 表头", ws2.max_row == 8, str(ws2.max_row))
        check("流程汇总 1 台设备 1 行 + 表头", wsm.max_row == 2,
              str(wsm.max_row))
        check("流程汇总首列是串号", wsm.cell(2, 1).value == "FHTTC28CB8B9")
        ft = wsm.cell(2, 8).value or ""
        check("流程汇总把 7 条流程合成多行文本", ft.count("\n") == 6,
              str(ft.count("\n")))
        check("汇总文本最新在前、带节点/操作人/内容",
              ft.split("\n")[0].startswith("2026-12-01 10:00:00")
              and "[在用]" in ft.split("\n")[1]
              and "装维FTTR装机归档" in ft, ft[:120])
        check("汇总文本单元格自动换行",
              wsm.cell(2, 8).alignment.wrap_text is True)
        check("汇总行调高了行高",
              (wsm.row_dimensions[2].height or 0) > 20,
              str(wsm.row_dimensions[2].height))
        wb.close()

        # 任务记录
        rid = st.start_run("测试")
        st.finish_run(rid, 1, 1, 0, 0, 7, "完成")
        st.add_run_item(rid, "FHTTC28CB8B9", "fail", "x")
        s = st.stats()
        check("统计正确", s["devices"] == 1 and s["events"] == 7, str(s))

        st.delete_device("FHTTC28CB8B9")
        s = st.stats()
        check("删除设备连带流程", s["devices"] == 0 and s["events"] == 0)

        # 跳过已抓过（断点续跑用）
        st.save_result(RES_OK)
        st.save_result(dict(RES_OK, sn="AAA111222333",
                            device=dict(DEVICE, terminalNo="AAA111222333")))
        have = st.existing_sns(["FHTTC28CB8B9", "aaa111222333",
                                "NOTEXIST999"])
        check("existing_sns 只认已有记录的（大小写/去空格归一）",
              have == {"FHTTC28CB8B9", "AAA111222333"}, str(have))
        check("existing_sns 空输入不炸", st.existing_sns([]) == set())

        # 清空全部记录
        rid2 = st.start_run("清空前")
        st.add_run_item(rid2, "FHTTC28CB8B9", "ok", "")
        st.clear_all()
        s = st.stats()
        check("clear_all 清掉设备与流程", s["devices"] == 0
              and s["events"] == 0, str(s))
        with st._con() as con:
            nr = con.execute("SELECT COUNT(*) FROM runs").fetchone()[0]
            ni = con.execute("SELECT COUNT(*) FROM run_items").fetchone()[0]
        check("clear_all 也清掉批次记录", nr == 0 and ni == 0,
              f"runs={nr} items={ni}")
        n5, t5 = st.save_result(RES_OK)
        check("清空后还能正常写入", n5 == 6 and t5 == 6, f"{n5},{t5}")

        # 导出数据库快照 + 只读打开（查询版用）
        snap = os.path.join(tmp, "导出快照.db")
        st.save_result(dict(RES_OK, sn="AAA111222333",
                            device=dict(DEVICE, terminalNo="AAA111222333")))
        st.backup_to(snap)
        check("导出快照文件存在", os.path.isfile(snap))
        ro = orbit_store.OrbitStore(snap, readonly=True)
        s2 = ro.stats()
        check("只读打开快照：设备/流程齐全",
              s2["devices"] == 2 and s2["events"] == 12, str(s2))
        check("只读打开可查询/取流程",
              len(ro.list_devices("AAA111")) == 1
              and len(ro.get_events("FHTTC28CB8B9")) == 6)
        try:
            st.backup_to(db)
            check("导出到原库路径应报错", False)
        except ValueError:
            check("导出到原库路径应报错", True)
        ro2 = orbit_store.OrbitStore(snap, readonly=True)
        check("快照是单文件模式（不依赖 -wal）",
              not os.path.exists(snap + "-wal")
              or os.path.getsize(snap + "-wal") == 0)
        del ro, ro2
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def test_viewer_ui():
    print("2b) 查询版（绿色纯查询）界面")
    tmp = tempfile.mkdtemp()
    import app_paths as ap
    old_find = ap.find_main_app_dir
    ap.find_main_app_dir = lambda *a, **k: ""
    app = None
    win = None
    try:
        import viewer
        old_base = viewer._base_dir
        viewer._base_dir = lambda: tmp
        from PyQt6.QtWidgets import QApplication
        app = QApplication.instance() or QApplication(sys.argv)
        # 造一个快照库
        src_db = os.path.join(tmp, "src.db")
        st = orbit_store.OrbitStore(src_db)
        st.save_result(RES_OK)
        snap = os.path.join(tmp, "终端流程库.db")
        st.backup_to(snap)
        win = viewer.ViewerWindow()
        check("查询版标题带查询版", "查询版" in win.windowTitle())
        check("未打开库时导出按钮不可点",
              not win.btn_export_all.isEnabled())
        ok = win.open_db(snap)
        check("查询版能打开导出的数据库", ok is True)
        check("打开后显示 1 台设备", win.tbl_dev.rowCount() == 1)
        check("打开后流程表 6 行", win.tbl_flow.rowCount() == 6,
              str(win.tbl_flow.rowCount()))
        check("设备信息含仓库", "红岛" in win.lbl_dev.text())
        win.ed_query.setText("dw3_zc_chenglu")
        win.refresh_devices()
        check("按操作人筛选 1 台", win.tbl_dev.rowCount() == 1)
        check("筛选后导出筛选按钮可点", win.btn_export_filter.isEnabled())
        win.ed_query.setText("不存在的关键字")
        win.refresh_devices()
        check("搜不到 0 行", win.tbl_dev.rowCount() == 0)
        win.ed_query.setText("")
        win.refresh_devices()
        out = os.path.join(tmp, "查询版导出.xlsx")
        r = orbit_store.export_excel(win.store, out, None)
        check("查询版导出 Excel 三个 sheet",
              r["devices"] == 1 and r["events"] == 6, str(r))
        from openpyxl import load_workbook
        wb = load_workbook(out)
        check("导出含流程汇总 sheet",
              wb.sheetnames == ["设备清单", "流程汇总", "流程明细"])
        wb.close()
        viewer._base_dir = old_base
    finally:
        if win is not None:
            win.close()
        ap.find_main_app_dir = old_find
        shutil.rmtree(tmp, ignore_errors=True)


def test_import():
    print("3) 导入串号表格")
    import orbit_import
    tmp = tempfile.mkdtemp()
    try:
        from openpyxl import Workbook
        p = os.path.join(tmp, "串号.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(["序号", "设备串号", "备注"])
        ws.append([1, "FHTTC28CB8B9", "a"])
        ws.append([2, "fhttc28cb8b9", "重复"])
        ws.append([3, "X12345678", "b"])
        ws.append([4, None, "空"])
        ws.append([5, "坏串号（中文）", "c"])
        ws.append([6, 861234567890123, "数字串号"])
        wb.create_sheet("空表")
        wb.save(p)

        check("列出 sheet", orbit_import.list_sheets(p) == ["Sheet1", "空表"])
        rows = orbit_import.read_rows(p, "Sheet1")
        check("读出 7 行", len(rows) == 7, str(len(rows)))
        check("数字串号不变成科学计数",
              rows[6][1] == "861234567890123", rows[6][1])
        check("识别首行是表头", orbit_import.guess_has_header(rows) is True)
        col = orbit_import.guess_sn_column(rows, True)
        check("自动选中表头带「串号」的 B 列", col == 1, str(col))
        sns = orbit_import.extract_sns(rows, col, True)
        check("提取串号：去重 + 转大写 + 过滤中文",
              sns == ["FHTTC28CB8B9", "X12345678", "861234567890123"], str(sns))

        # 无表头
        rows2 = [["FHTTC28CB8B9", "1"], ["X12345678", "2"]]
        check("首行全是串号 → 无表头", orbit_import.guess_has_header(rows2) is False)
        check("无表头自动选第 0 列",
              orbit_import.guess_sn_column(rows2, False) == 0)
        check("无表头提取 2 个",
              orbit_import.extract_sns(rows2, 0, False) == ["FHTTC28CB8B9",
                                                             "X12345678"])

        # CSV（GBK）
        pc = os.path.join(tmp, "串号.csv")
        with open(pc, "w", encoding="gbk", newline="") as f:
            f.write("编号,串码,备注\n1,Y12345678,测试\n2,y12345678,重复\n")
        check("CSV 只有一个虚拟 sheet",
              orbit_import.list_sheets(pc) == ["(CSV)"])
        rows3 = orbit_import.read_rows(pc)
        check("GBK CSV 读得出中文表头",
              rows3[0][1] == "串码" and rows3[1][1] == "Y12345678")
        check("CSV 猜列 = 1", orbit_import.guess_sn_column(rows3, True) == 1)
        check("CSV 提取去重",
              orbit_import.extract_sns(rows3, 1, True) == ["Y12345678"])

        # .xls 明确拒绝 + col_letter
        try:
            orbit_import.list_sheets(os.path.join(tmp, "x.xls"))
            check(".xls 明确拒绝", False)
        except ValueError as e:
            check(".xls 明确拒绝", "xlsx" in str(e))
        check("列字母换算", orbit_import.col_letter(0) == "A"
              and orbit_import.col_letter(25) == "Z"
              and orbit_import.col_letter(26) == "AA")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def test_session_share():
    print("4) 共享主软件登录会话")
    import app_paths
    tmp = tempfile.mkdtemp()
    old_base = app_paths.base_dir
    old_reg = app_paths._main_dir_from_registry
    old_lp = os.environ.get("LOCALAPPDATA")
    old_home = os.environ.get("AUTOSEND_HOME")
    try:
        lp = os.path.join(tmp, "lp")
        main_dir = os.path.join(lp, "Programs", "AutoSend")
        os.makedirs(main_dir)
        with open(os.path.join(main_dir, "site_sessions.json"), "w",
                  encoding="utf-8") as f:
            json.dump({"sites": {}}, f)
        app_paths.base_dir = lambda: tmp
        app_paths._main_dir_from_registry = lambda: ""
        os.environ["LOCALAPPDATA"] = lp
        os.environ.pop("AUTOSEND_HOME", None)
        found = app_paths.find_main_app_dir({"session_file": ""})
        check("找到主软件目录（%LOCALAPPDATA%\\Programs\\AutoSend）",
              os.path.normcase(found) == os.path.normcase(main_dir), found)
        sf = app_paths.sessions_file({"session_file": ""})
        check("会话文件指向主软件那份",
              os.path.normcase(sf) ==
              os.path.normcase(os.path.join(main_dir, "site_sessions.json")), sf)
        # 显式指定优先
        custom = os.path.join(tmp, "我的会话.json")
        check("settings.session_file 显式指定优先",
              app_paths.sessions_file({"session_file": custom}) == custom)
        # 找不到主软件 → 退回自己目录
        os.environ["LOCALAPPDATA"] = os.path.join(tmp, "nowhere")
        shutil.rmtree(main_dir)
        sf2 = app_paths.sessions_file({"session_file": ""})
        check("找不到主软件 → 自己目录的 site_sessions.json",
              os.path.normcase(sf2) ==
              os.path.normcase(os.path.join(tmp, "site_sessions.json")), sf2)
        # _looks_like_main_dir 认 exe
        d2 = os.path.join(tmp, "自动推送")
        os.makedirs(d2)
        open(os.path.join(d2, "自动推送.exe"), "wb").close()
        check("只有 自动推送.exe 也认作主软件目录",
              app_paths._looks_like_main_dir(d2))
    finally:
        app_paths.base_dir = old_base
        app_paths._main_dir_from_registry = old_reg
        if old_lp is None:
            os.environ.pop("LOCALAPPDATA", None)
        else:
            os.environ["LOCALAPPDATA"] = old_lp
        if old_home is None:
            os.environ.pop("AUTOSEND_HOME", None)
        else:
            os.environ["AUTOSEND_HOME"] = old_home
        shutil.rmtree(tmp, ignore_errors=True)


def test_ui():
    print("5) 界面（offscreen）")
    tmp = tempfile.mkdtemp()
    import app_paths
    import orbit_store
    old_base, old_find = app_paths.base_dir, app_paths.find_main_app_dir
    app_paths.base_dir = lambda: tmp
    app_paths.find_main_app_dir = lambda *a, **k: ""
    app = None
    win = None
    try:
        from PyQt6.QtWidgets import QApplication
        app = QApplication.instance() or QApplication(sys.argv)
        import main as orbit_main
        win = orbit_main.MainWindow()
        check("窗口标题带程序名", app_paths.APP_NAME in win.windowTitle())
        check("启动为空库", win.store.stats()["devices"] == 0)
        win.store.save_result(RES_OK)
        win.refresh_devices()
        check("设备列表显示 1 台", win.tbl_dev.rowCount() == 1)
        check("选中后流程表 6 行", win.tbl_flow.rowCount() == 6,
              str(win.tbl_flow.rowCount()))
        check("设备信息带串号/仓库", "FHTTC28CB8B9" in win.lbl_dev.text()
              and "高新区红岛红岛装维网格" in win.lbl_dev.text())
        check("流程表首行是最新时间",
              win.tbl_flow.item(0, 0).text() == "2026-11-30 20:12:49",
              win.tbl_flow.item(0, 0).text())
        check("流程表首行节点=在用",
              win.tbl_flow.item(0, 1).text() == "在用")

        # 关键搜索（按操作人）
        win.ed_query.setText("dw3_zc_chenglu")
        win.refresh_devices()
        check("按操作人筛选仍 1 台", win.tbl_dev.rowCount() == 1)
        win.ed_query.setText("没有这台")
        win.refresh_devices()
        check("搜不到 → 0 行且清空详情", win.tbl_dev.rowCount() == 0
              and "FHTTC28CB8B9" not in win.lbl_dev.text())
        win.ed_query.setText("")

        # 导入数据填入
        win._apply_import(os.path.join(tmp, "串号.xlsx"),
                          {"sheet": "Sheet1", "col": 0, "has_header": True,
                           "sns": ["FHTTC28CB8B9", "X12345678"]})
        check("导入后显示 2 个串号", win._batch_sns == ["FHTTC28CB8B9",
                                                       "X12345678"])
        check("导入后开始按钮可点", win.btn_start.isEnabled())
        check("导入预览文本含串号",
              "FHTTC28CB8B9" in win.txt_batch_sns.toPlainText())

        # 复制流程文本
        win.refresh_devices(select_sn="FHTTC28CB8B9")
        win._on_copy_flow()
        clip = QApplication.clipboard().text()
        check("复制文本带节点和内容",
              "[装维领用]" in clip and "装维FTTR装机归档" in clip
              and "FHTTC28CB8B9" in clip, clip[:80])

        # 导出此设备
        r = orbit_store.export_excel(win.store, os.path.join(tmp, "单个.xlsx"),
                                     ["FHTTC28CB8B9"])
        check("单设备导出", r["devices"] == 1 and r["events"] == 6, str(r))

        # 筛选导出按钮：无筛选时不可点，有筛选且命中时可点
        win.ed_query.setText("")
        win.refresh_devices()
        check("无筛选时「导出筛选结果」不可点",
              not win.btn_export_filter.isEnabled())
        win.ed_query.setText("dw3_zc_chenglu")
        win.refresh_devices()
        check("有筛选命中时「导出筛选结果」可点",
              win.btn_export_filter.isEnabled())
        win.ed_query.setText("")
        win.refresh_devices()

        # 清空全部记录按钮存在 + store 清空后界面刷新
        check("查询页有「清空全部记录」按钮",
              hasattr(win, "btn_clear_all")
              and "清空" in win.btn_clear_all.text())
        win.store.clear_all()
        win.refresh_devices()
        win._refresh_stats()
        check("清空后设备列表 0 行、详情清空",
              win.tbl_dev.rowCount() == 0
              and "FHTTC28CB8B9" not in win.lbl_dev.text())
        win.store.save_result(RES_OK)
        win.refresh_devices()
        check("清空后可重新写入并显示", win.tbl_dev.rowCount() == 1)

        # 批量页：默认勾选「跳过已抓过的」
        check("批量页默认勾选跳过已抓过", hasattr(win, "ck_skip")
              and win.ck_skip.isChecked())

        # 站点登录状态 label：没有登录记录 → 显示未登录
        win.cmb_site.setCurrentText("http://127.0.0.1:1")
        win._refresh_login_label()
        check("没登录时状态显示未登录", "未登录" in win.lbl_login.text(),
              win.lbl_login.text())
    finally:
        if win is not None:
            win.close()
        app_paths.base_dir, app_paths.find_main_app_dir = old_base, old_find
        shutil.rmtree(tmp, ignore_errors=True)


def test_batch_worker():
    print("6) 批量抓取线程（假接口）")
    from PyQt6.QtCore import QEventLoop, QTimer
    from PyQt6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication(sys.argv)
    import main as orbit_main
    import orbit_api
    import site_login

    tmp = tempfile.mkdtemp()
    db = os.path.join(tmp, "orbit.db")
    old_get = orbit_api.get_cookie
    old_one = orbit_api.fetch_one
    calls = {"cookie": 0}

    def fake_get_cookie(base, force=False, sn="", **kw):
        calls["cookie"] += 1
        return "JSESSIONID=GOODCOOKIE"

    def fake_fetch_one(base, sn, cookie, **kw):
        if sn == "FHTTC28CB8B9":
            return RES_OK
        if sn == "NOPE12345":
            return {"sn": sn, "found": False, "device": {}, "events": [],
                    "note": "没搜到这个串号"}
        if sn == "BOOM12345":
            raise orbit_api.OrbitApiError("模拟接口报错")
        raise AssertionError(sn)

    orbit_api.get_cookie = fake_get_cookie
    orbit_api.fetch_one = fake_fetch_one
    try:
        # 6a 正常批次：1 成功 + 1 未找到 + 1 失败
        items = []
        w = orbit_main.BatchWorker("http://x", ["FHTTC28CB8B9", "NOPE12345",
                                                "BOOM12345"], 0, 0, db)
        w.sig_item.connect(lambda *a: items.append(a))
        loop = QEventLoop()
        w.finished.connect(loop.quit)
        w.start()
        QTimer.singleShot(8000, loop.quit)
        loop.exec()
        w.wait(2000)
        kinds = {x[1]: x[2] for x in items}
        check("三项结果：ok / not_found / fail",
              kinds == {"FHTTC28CB8B9": "ok", "NOPE12345": "not_found",
                        "BOOM12345": "fail"}, str(kinds))
        ok_item = [x for x in items if x[1] == "FHTTC28CB8B9"][0]
        check("成功项带新增 6 条 / 总 6 条", ok_item[3] == 6 and ok_item[4] == 6,
              str(ok_item))
        st = orbit_store.OrbitStore(db)
        check("批次写进库了", st.stats()["events"] == 6)

        # 6b 登录失效：第二项开始抛 OrbitLoginError → login_msg 记下并停
        def fake_fetch_login(base, sn, cookie, **kw):
            if sn == "FHTTC28CB8B9":
                return RES_OK
            raise orbit_api.OrbitLoginError("站点 x 的登录会话已失效（大票根过期）")

        orbit_api.fetch_one = fake_fetch_login
        login_msgs = []
        items2 = []
        w2 = orbit_main.BatchWorker("http://x", ["FHTTC28CB8B9", "Y12345678",
                                                 "Z12345678"], 0, 0, db)
        w2.sig_item.connect(lambda *a: items2.append(a))
        w2.sig_login.connect(lambda m: login_msgs.append(m))
        loop2 = QEventLoop()
        w2.finished.connect(loop2.quit)
        w2.start()
        QTimer.singleShot(8000, loop2.quit)
        loop2.exec()
        w2.wait(2000)
        check("登录失效：第一项已完成、后两项没动",
              [x[1] for x in items2] == ["FHTTC28CB8B9"], str(items2))
        check("登录失效：login_msg 记下了原因",
              w2.login_msg and "大票根" in w2.login_msg, str(w2.login_msg))
        check("登录失效：判据认得出要弹登录框",
              site_login.looks_login_expired(w2.login_msg or ""))
        check("登录失效：sig_login 发了",
              len(login_msgs) == 1 and "大票根" in login_msgs[0])

        # 6c 手动停止：start 后立刻 stop，不能崩
        w3 = orbit_main.BatchWorker("http://x", ["Y12345678", "Z12345678"],
                                    0.5, 0, db)
        w3.stop()
        loop3 = QEventLoop()
        w3.finished.connect(loop3.quit)
        w3.start()
        QTimer.singleShot(3000, loop3.quit)
        loop3.exec()
        w3.wait(2000)
        check("停止后任务很快结束（stopped=True）", w3.stopped is True)
    finally:
        orbit_api.get_cookie = old_get
        orbit_api.fetch_one = old_one
        shutil.rmtree(tmp, ignore_errors=True)


def test_batch_flow_ui():
    print("7) 界面批量抓取全链路：登录失效 → 弹登录框 → 自动接着抓剩下的")
    from PyQt6.QtWidgets import QApplication
    tmp = tempfile.mkdtemp()
    old_base, old_find = app_paths.base_dir, app_paths.find_main_app_dir
    app_paths.base_dir = lambda: tmp
    app_paths.find_main_app_dir = lambda *a, **k: ""
    old_get = orbit_api.get_cookie
    old_one = orbit_api.fetch_one
    app = QApplication.instance() or QApplication(sys.argv)
    import main as orbit_main
    win = None
    state = {"need_login": True}

    def fake_get_cookie(base, force=False, sn="", **kw):
        return "JSESSIONID=GOODCOOKIE"

    def fake_fetch(base, sn, cookie, **kw):
        if sn == "FHTTC28CB8B9":
            return RES_OK
        if state["need_login"]:
            raise orbit_api.OrbitLoginError(
                "站点 127.0.0.1 的登录会话已失效（大票根过期）。请打开软件"
                "「站点登录」重新登录一次")
        r = dict(RES_OK)
        r["sn"] = sn
        r["queried_sn"] = sn
        r["device"] = dict(DEVICE, terminalNo=sn)
        r["events"] = [EVENTS[1]]
        return r

    def wait_until(cond, timeout=10.0):
        t0 = time.time()
        while time.time() - t0 < timeout:
            app.processEvents()
            if cond():
                return True
            time.sleep(0.03)
        return cond()

    orbit_api.get_cookie = fake_get_cookie
    orbit_api.fetch_one = fake_fetch
    try:
        win = orbit_main.MainWindow()
        win.cmb_site.setCurrentText("http://127.0.0.1:9")
        win._apply_import(os.path.join(tmp, "串号.xlsx"),
                          {"sheet": "Sheet1", "col": 0, "has_header": True,
                           "sns": ["FHTTC28CB8B9", "Y12345678", "Z12345678"]})
        asked = []

        def fake_login(reason=""):
            asked.append(reason)
            state["need_login"] = False       # 假装登录成功，会话恢复
            return True

        win._prompt_login = fake_login
        win._on_start_batch()
        ok = wait_until(lambda: win._batch_worker is None
                        and win._batch_state is None)
        check("批次在 10 秒内跑完", ok)
        check("登录失效只弹了 1 次登录框", len(asked) == 1, str(len(asked)))
        check("弹框说明会接着抓剩下的 2 个",
              "剩下的 2 个" in (asked[0] if asked else ""),
              asked[0] if asked else "")
        check("3 个串号都成功", "成功 3" in win.lbl_batch_result.text(),
              win.lbl_batch_result.text())
        st = win.store.stats()
        check("库里 3 台设备", st["devices"] == 3, str(st))
        check("第一台 6 条 + 后两台各 1 条 = 8 条流程", st["events"] == 8,
              str(st))

        # 联网查询单个串号（成功路径）
        win.ed_query.setText("FHTTC28CB8B9")
        win._on_online_query()
        done = wait_until(lambda: (not win._online_busy)
                          and win._cur_sn == "FHTTC28CB8B9")
        check("联网查询单个串号并显示", done and "FHTTC28CB8B9" in win.lbl_dev.text())
        check("联网查询后流程表 6 行", win.tbl_flow.rowCount() == 6,
              str(win.tbl_flow.rowCount()))
    finally:
        if win is not None:
            win.close()
        orbit_api.get_cookie = old_get
        orbit_api.fetch_one = old_one
        app_paths.base_dir, app_paths.find_main_app_dir = old_base, old_find
        shutil.rmtree(tmp, ignore_errors=True)


def main():
    print(f"Python {sys.version.split()[0]} | offscreen={os.environ.get('QT_QPA_PLATFORM')}")
    srv, base = start_fake()
    try:
        test_api(base)
        test_store()
        test_viewer_ui()
        test_import()
        test_session_share()
        test_ui()
        test_batch_worker()
        test_batch_flow_ui()
    finally:
        srv.shutdown()
        srv.server_close()
    print("=" * 52)
    print(f"通过 {PASS} 项，失败 {FAIL} 项")
    return 0 if FAIL == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
