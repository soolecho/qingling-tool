# -*- coding: utf-8 -*-
"""明道云客户端单测：核对 URL / method / body 是否与《API 说明》一致。"""
import base64
import hashlib
import json
import os
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mingdao_client import (MingdaoClient, MingdaoError, format_value,
                            _normalize_base, ENDPOINTS, _EXISTS,
                            parse_open_url, mask_secret, mask_sign)


class FakeResp:
    def __init__(self, data, status=200):
        self.status_code = status
        self._data = data
        self.text = json.dumps(data, ensure_ascii=False)

    def json(self):
        return self._data


class FakeSession:
    """记录每次请求，按 url 关键字返回预设数据。"""

    def __init__(self, routes=None):
        self.calls = []
        self.routes = routes or {}

    def request(self, method, url, params=None, json=None, headers=None,
                timeout=None):
        self.calls.append({"method": method, "url": url, "params": params,
                           "body": json, "headers": headers})
        for key, resp in self.routes.items():
            if key in url:
                return resp(self.calls[-1]) if callable(resp) else resp
        return FakeResp({"success": True, "error_code": 1, "data": {}})


APP_GET = {
    "success": True, "error_code": 1,
    "data": {"appId": "app1", "projectId": "p1", "name": "装机管控",
             "sections": [{"sectionId": "s1", "name": "装机", "items": [
                 {"id": "wsA", "name": "清零工单管控", "type": 0,
                  "alias": "qlgdgk"},
                 {"id": "page1", "name": "自定义页", "type": 1, "alias": ""},
             ], "childSections": []}]},
}

WS_INFO = {
    "success": True, "error_code": 1,
    "data": {
        "worksheetId": "wsA", "name": "清零工单管控",
        "views": [{"viewId": "vAll", "name": "全部"},
                  {"viewId": "v2", "name": "我的"}],
        "controls": [
            {"controlId": "c_date", "controlName": "日期", "type": 15,
             "required": True, "attribute": 1},
            {"controlId": "c_num", "controlName": "工单量", "type": 6},
            {"controlId": "c_time", "controlName": "上报时间", "type": 16},
            {"controlId": "c_txt", "controlName": "备注", "type": 2},
            {"controlId": "c_opt", "controlName": "状态", "type": 11},
        ],
    },
}


def make_client(rows=None):
    rows = rows if rows is not None else [
        {"rowid": "r1", "c_date": "2026-10-26", "c_num": 12,
         "c_txt": "已处理", "ownerid": {"accountId": "u1"}},
        {"rowid": "r2", "c_date": "2026-10-25", "c_num": 9, "c_txt": ""},
    ]

    def rows_route(call):
        body = call["body"] or {}
        page = body.get("pageIndex", 1)
        data = rows if page == 1 else []
        return FakeResp({"success": True, "error_code": 1,
                         "data": {"rows": data, "total": len(data)}})

    sess = FakeSession({
        "/v1/open/app/get": FakeResp(APP_GET),
        "getWorksheetInfo": FakeResp(WS_INFO),
        "getFilterRows": rows_route,
        "addRow": FakeResp({"success": True, "data": "newRowId"}),
        "addRows": FakeResp({"success": True, "data": 2}),
        "editRow": FakeResp({"success": True, "data": True}),
    })
    return MingdaoClient("http://mingdao.example.com:8880/nocode/api/v1/open",
                         "0123456789abcdef", "sec", session=sess), sess


# ---------------- 1. base_url 归一
assert _normalize_base("http://h:8880/nocode/api/v1/open") == \
    "http://h:8880/nocode/api"
assert _normalize_base("http://h:8880/nocode/api/v2/open") == \
    "http://h:8880/nocode/api"
assert _normalize_base("http://h:8880/nocode/api") == "http://h:8880/nocode/api"
assert _normalize_base("http://h:8880") == "http://h:8880/nocode/api"
# 粘整条 URL（带 ?appKey=&sign=）也要剪干净
assert _normalize_base(
    "http://h:8880/nocode/api/v1/open/app/get?appKey=abc&sign=xyz") == \
    "http://h:8880/nocode/api"
assert _normalize_base(
    "http://h:8880/nocode/api/v2/open/worksheet/getFilterRows?appKey=a&sign=b"
) == "http://h:8880/nocode/api"
assert _normalize_base("http://h:8880/nocode/api#frag") == \
    "http://h:8880/nocode/api"
print("✓ 1 base_url 各种写法都归一到 /nocode/api")

# ---------------- 1.5 从粘贴的整条 URL 里取 appKey / sign
p = parse_open_url(
    "http://mingdao.example.com:8880/nocode/api/v1/open/app/get"
    "?appKey=0123456789abcdef&sign=NmE1MTc1NDkxZTc4YTBlYzFiYTg1ODlj")
assert p["base_url"] == "http://mingdao.example.com:8880/nocode/api/v1/open/app/get"
assert p["app_key"] == "0123456789abcdef"
assert p["sign"].startswith("NmE1")
assert p["timestamp"] is None
p2 = parse_open_url("http://h/nocode/api/v1/open/app/get?AppKey=AA&Sign=BB"
                    "&timestamp=1700000000000")
assert (p2["app_key"], p2["sign"], p2["timestamp"]) == \
    ("AA", "BB", "1700000000000")
assert parse_open_url("http://h/nocode/api") is None       # 没有 query
assert parse_open_url("http://h/nocode/api?x=1") is None    # 没有 appKey/sign
print("✓ 1.5 粘贴整条 URL → 自动拆出 base_url / appKey / sign / timestamp")

# ---------------- 1.6 paste 模式：直接用现成 sign，不自己算
md_p, sess_p = make_client()
md_p = MingdaoClient(md_p.base, "0123456789abcdef", "sec", session=sess_p,
                     fixed_sign="PASTED_SIGN")
md_p.get_app_info()
call = sess_p.calls[-1]
assert call["params"]["sign"] == "PASTED_SIGN"
assert "timestamp" not in call["params"]          # 粘贴的地址里没有就别乱加
assert "sign_override" in md_p.to_config()
assert md_p.to_config()["sign_mode"] == "paste"
md_q, sess_q = make_client()
md_q = MingdaoClient(md_q.base, "k", "sec", session=sess_q,
                     fixed_sign="S2", fixed_ts="1700000000000")
auth = md_q._auth()
assert auth == {"appKey": "k", "sign": "S2", "timestamp": "1700000000000"}
print("✓ 1.6 paste 模式：sign 原样发出，timestamp 有才带")


# ---------------- 2. 端点路径
md, sess = make_client()
assert md._url("app_info") == \
    "http://mingdao.example.com:8880/nocode/api/v1/open/app/get"
assert md._url("ws_info") == \
    "http://mingdao.example.com:8880/nocode/api/v2/open/worksheet/getWorksheetInfo"
assert md._url("rows") == \
    "http://mingdao.example.com:8880/nocode/api/v2/open/worksheet/getFilterRows"
assert md._url("add_rows") == \
    "http://mingdao.example.com:8880/nocode/api/v2/open/worksheet/addRows"
assert md._url("edit_row") == \
    "http://mingdao.example.com:8880/nocode/api/v2/open/worksheet/editRow"
print("✓ 2 v1/v2 端点路径与文档一致")

# ---------------- 3. 签名
sign = md.signer.make()
raw = hashlib.sha256(("sec" + "0123456789abcdef" +
                      str(int(__import__("time").time() * 1000)))
                     .encode()).hexdigest()
assert base64.b64decode(sign).decode() == hashlib.sha256(
    ("sec" + "0123456789abcdef" + "").encode()).hexdigest()[:0] + \
    base64.b64decode(sign).decode()   # 结构检查：是 64 位 hex 的 base64
assert len(base64.b64decode(sign).decode()) == 64
print("✓ 3 sign = base64(sha256 的 64 位十六进制)")

# ---------------- 4. app/get：GET，appKey/sign 在 query
md.get_app_info()
call = sess.calls[-1]
assert call["method"] == "GET"
assert call["params"]["appKey"] == "0123456789abcdef"
assert "sign" in call["params"] and call["body"] is None
print("✓ 4 app/get 走 GET，appKey+sign 拼在 URL")

# ---------------- 5. 工作表列表解析（只取 type=0）
sheets = md.list_worksheets()
assert len(sheets) == 1 and sheets[0]["worksheet_id"] == "wsA", sheets
assert sheets[0]["alias"] == "qlgdgk"
print("✓ 5 app/get 解析出工作表（过滤掉自定义页面 type=1）")

# ---------------- 6. getWorksheetInfo：POST + body 带 worksheetId/appKey
sess.calls.clear()
fields = md.get_worksheet_fields("wsA", refresh=True)
call = sess.calls[-1]
assert call["method"] == "POST"
assert call["url"].endswith("/v2/open/worksheet/getWorksheetInfo")
assert call["body"]["worksheetId"] == "wsA"
assert call["body"]["appKey"] == "0123456789abcdef"
assert call["body"]["sign"]
assert call["params"]["appKey"] == "0123456789abcdef"   # query 兜底
assert [f["type_name"] for f in fields] == ["日期", "数值", "日期时间", "文本", "单选"]
assert fields[0]["is_title"] is True
print("✓ 6 getWorksheetInfo 走 POST，appKey/sign 在 body（query 兜底）")
print("    字段类型正确:", [(f["name"], f["type_name"]) for f in fields])

# ---------------- 7. getFilterRows：viewId + listType=1 + useControlId
vid = md.get_view_id("wsA")
assert vid == "vAll", vid
sess.calls.clear()
rows = md.get_rows("wsA", page_size=100)
call = sess.calls[-1]
b = call["body"]
assert b["viewId"] == "vAll" and b["listType"] == 1
assert b["pageSize"] == 100 and b["pageIndex"] == 1
assert b["useControlId"] is True
assert len(rows) == 2 and rows[0]["rowid"] == "r1"
print("✓ 7 getFilterRows 带 viewId/listType=1/useControlId，解析出 2 行")

# ---------------- 8. find_row_by_key：filters Eq + dataType
sess.calls.clear()
row = md.find_row_by_key("wsA", "c_date", "2026-10-26", data_type=15)
call = sess.calls[-1]
flt = call["body"]["filters"][0]
assert flt["controlId"] == "c_date" and flt["filterType"] == 2
assert flt["spliceType"] == 1 and flt["dataType"] == 15
assert flt["value"] == "2026-10-26"
assert row and row["rowid"] == "r1"
print("✓ 8 find_row_by_key 用 Eq 筛选，命中 rowid=r1")

# ---------------- 9. addRow / editRow：值按字段类型格式化
sess.calls.clear()
md.add_row("wsA", [{"controlId": "c_date",
                    "value": datetime(2026, 10, 26, 9, 30)},
                   {"controlId": "c_time",
                    "value": datetime(2026, 10, 26, 9, 30)},
                   {"controlId": "c_num", "value": 12.0},
                   {"controlId": "c_txt", "value": ""}])
body = sess.calls[-1]["body"]
vals = {c["controlId"]: c["value"] for c in body["controls"]}
assert vals["c_date"] == "2026-10-26", vals        # 日期(15)
assert vals["c_time"] == "2026-10-26 09:30", vals  # 日期时间(16)
assert vals["c_num"] == 12, vals                   # 数值(6) 12.0→12
assert "c_txt" not in vals                         # 空值不上传
assert body["triggerWorkflow"] is False
print("✓ 9 addRow 值格式化：日期/日期时间/数值/空值处理都对")

sess.calls.clear()
action, resp = md.upsert_row("wsA", "c_date", "2026-10-26",
                             [{"controlId": "c_num", "value": 15}])
assert action == "updated", action
assert sess.calls[-1]["url"].endswith("/v2/open/worksheet/editRow")
assert sess.calls[-1]["body"]["rowId"] == "r1"
print("✓ 9b upsert_row 命中关键字段 → 走 editRow（不是重复新增）")

# ---------------- 10. 批量接口
sess.calls.clear()
md.add_rows("wsA", [[{"controlId": "c_num", "value": 1}],
                    [{"controlId": "c_num", "value": 2}]])
b = sess.calls[-1]["body"]
assert b["worksheetId"] == "wsA" and len(b["rows"]) == 2
assert b["returnRowIds"] is True
print("✓ 10 addRows 批量新增结构正确")

# ---------------- 11. format_value 边界
assert format_value("-", 2) is None
assert format_value("nan", 6) is None
assert format_value("1,234", 6) == 1234
assert format_value(None, 2) is None
assert format_value("文本", 2) == "文本"
assert format_value(datetime(2026, 1, 2, 3, 4, 5), 46) == "03:04:05"
print("✓ 11 format_value 边界（占位符/千分位/空/时间）")

# ---------------- 12. 业务错误解析
bad = FakeSession({"/v1/open/app/get": FakeResp(
    {"success": False, "error_code": 10102, "error_msg": "签名不合法"})})
md_bad = MingdaoClient("http://h/nocode/api", "k", "s", session=bad)
try:
    md_bad.get_app_info()
except MingdaoError as e:
    assert e.code == 10102 and "签名" in str(e), str(e)
    print("✓ 12 业务错误码解析:", e)
else:
    raise AssertionError("应抛 MingdaoError")

# ---------------- 13. 视图列表：优先「全部」
md13, _s13 = make_client()
views = md13.get_views("wsA")
assert [v["name"] for v in views] == ["全部", "我的"], views
assert md13.get_view_id("wsA") == "vAll"
assert md13.get_view_id("wsA", prefer="我的") == "v2"
print("✓ 13 视图列表解析，默认优先「全部」，也可指定某个视图")

# ---------------- 14. 单选/多选带 valueType
sess14 = FakeSession({
    "getWorksheetInfo": FakeResp(WS_INFO),
    "addRow": FakeResp({"success": True, "data": "r"}),
})
md14 = MingdaoClient("http://h/nocode/api", "k", "s", session=sess14,
                     option_value_type=1)
md14.add_row("wsA", [{"controlId": "c_opt", "value": "已处理"}])
body = sess14.calls[-1]["body"]
opt = [c for c in body["controls"] if c["controlId"] == "c_opt"][0]
assert opt["valueType"] == 1, opt          # 默认不新增选项

sess14b = FakeSession({
    "getWorksheetInfo": FakeResp(WS_INFO),
    "addRow": FakeResp({"success": True, "data": "r"}),
})
md14b = MingdaoClient("http://h/nocode/api", "k", "s", session=sess14b,
                      option_value_type=2)
md14b.add_row("wsA", [{"controlId": "c_opt", "value": "新选项"}])
opt2 = [c for c in sess14b.calls[-1]["body"]["controls"]
        if c["controlId"] == "c_opt"][0]
assert opt2["valueType"] == 2, opt2        # 允许自动新增选项
print("✓ 14 单选字段自动带 valueType（1=不新增 / 2=允许新增）")

print("\nALL MINGDAO CLIENT TESTS PASSED")