# -*- coding: utf-8 -*-
"""
「缺少的字段自动新建」回归
==========================
用户诉求：我只在乎选 Excel 的哪几列，明道云上没有这个字段就自动建。

这里钉死四件事：
1. 类型推断：全数字→数值（带小数位）、全是日期→日期、混了文本→文本；
2. 建字段请求：V3 路径、请求头鉴权、类型名不认时自动换数字代码；
3. 已有同名字段不重复建（含别名 / 全角空格差异）；
4. 明细上传整条链路：未匹配的列先建字段再写行。

跑法： python test_field_create.py
"""
import json
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import md_field_match as mfm
import mingdao_push
from mingdao_client import MingdaoClient, MingdaoError

_ok = 0
_fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


# ---------------------------------------------------------------- 1. 类型推断
print("1) 按真实数据推断字段类型")
check("整数列 → 数值(0位)", mfm.infer_type([1, 2, 3]) ==
      {"type": "Number", "precision": 0}, str(mfm.infer_type([1, 2, 3])))
check("带小数列 → 数值(2位)",
      mfm.infer_type(["12.50", 3.25]) == {"type": "Number", "precision": 2},
      str(mfm.infer_type(["12.50", 3.25])))
check("千分位字符串也算数值",
      mfm.infer_type(["1,234", "56"])["type"] == "Number",
      str(mfm.infer_type(["1,234", "56"])))
check("日期字符串 → 日期", mfm.infer_type(["2026-10-27", "2026/1/5"]) ==
      {"type": "Date"}, str(mfm.infer_type(["2026-10-27", "2026/1/5"])))
check("中文日期 → 日期", mfm.infer_type(["2026年10月27日"])["type"] == "Date",
      str(mfm.infer_type(["2026年10月27日"])))
check("带时分 → 日期时间",
      mfm.infer_type(["2026-10-27 13:05", "2026-10-28 08:00"]) ==
      {"type": "DateTime"}, str(mfm.infer_type(["2026-10-27 13:05"])))
check("混了文本 → 文本（宁可不建错的类型）",
      mfm.infer_type([1, "无", 3]) == {"type": "Text"},
      str(mfm.infer_type([1, "无", 3])))
check("全是空/横杠 → 文本（没有依据就按文本）",
      mfm.infer_type(["", None, "-"]) == {"type": "Text"},
      str(mfm.infer_type(["", None, "-"])))
check("工单编号这类纯数字串…按数值（Excel 里本来也是数字格式）",
      mfm.infer_type(["2026102602350993"])["type"] == "Number",
      str(mfm.infer_type(["2026102602350993"])))
check("带前导 0 的编号 → 文本（建成数值会把 0 吃掉）",
      mfm.infer_type(["00123", "00456"]) == {"type": "Text"},
      str(mfm.infer_type(["00123", "00456"])))
check("0.5 不算前导 0，仍是数值",
      mfm.infer_type(["0.5", "1.25"])["type"] == "Number",
      str(mfm.infer_type(["0.5", "1.25"])))

print("2) 建字段的参数")
spec = mfm.guess_field_spec("区县", ["昌乐", "奎文"])
check("名字原样", spec["name"] == "区县", str(spec))
check("默认文本类型", spec["type"] == "Text", str(spec))
check("不是必填（必填会让存量数据没法写）", spec["required"] is False, str(spec))
long_name = "超过五十个字符的字段名" * 6
check("超长名字截到 50 字（明道云上限）",
      len(mfm.guess_field_spec(long_name)["name"]) == 50,
      str(len(mfm.guess_field_spec(long_name)["name"])))
check("数值带精度", mfm.guess_field_spec("金额", [1.25])["precision"] == 2,
      str(mfm.guess_field_spec("金额", [1.25])))
check("日志描述可读", mfm.describe_spec(
    {"type": "Number", "precision": 2}) == "数值（2 位小数）",
    mfm.describe_spec({"type": "Number", "precision": 2}))


# ---------------------------------------------------------------- 3. 客户端
class FakeResp:
    def __init__(self, payload, status=200):
        self.status_code = status
        self._payload = payload
        self.text = json.dumps(payload, ensure_ascii=False)

    def json(self):
        return self._payload


class FakeSession:
    """记录请求；按预设的应答序列返回。"""

    def __init__(self, replies):
        self.replies = list(replies)
        self.calls = []

    def request(self, method, url, params=None, json=None, headers=None,
                timeout=None):
        self.calls.append({"method": method, "url": url, "params": params,
                           "json": json, "headers": headers or {}})
        return self.replies.pop(0) if len(self.replies) > 1 else self.replies[0]


ok_resp = FakeResp({"success": True, "error_code": 1, "data": {"ok": 1}})
r404 = FakeResp({"success": False, "error_code": 430022,
                 "error_msg": "not found"}, status=404)

print("3) 新增字段请求：V3 路径 + 请求头鉴权")
sess = FakeSession([ok_resp])
md = MingdaoClient("http://h:8880/nocode/api", "ak123456", "sk654321",
                   session=sess, sign_mode="hap")
md.add_fields("ws1", [{"name": "区县", "type": "Text"}])
call = sess.calls[0]
check("打到 /v3/app/worksheets/ws1/structure",
      call["url"] == "http://h:8880/nocode/api/v3/app/worksheets/ws1/structure",
      call["url"])
check("用 POST", call["method"] == "POST", call["method"])
check("HAP-Appkey 请求头", call["headers"].get("HAP-Appkey") == "ak123456",
      str(call["headers"]))
check("HAP-Sign 请求头有值", bool(call["headers"].get("HAP-Sign")),
      str(call["headers"]))
check("HAP-Time 与 sign 一起发（服务端要复算）",
      "HAP-Time" in call["headers"], str(call["headers"]))
check("body 里是 addFields 数组",
      isinstance(call["json"].get("addFields"), list)
      and call["json"]["addFields"][0]["name"] == "区县", str(call["json"]))
check("字段带了 type", call["json"]["addFields"][0]["type"] == "Text",
      str(call["json"]))

print("4) 路径不通时换旧写法")
sess = FakeSession([r404, ok_resp])
md = MingdaoClient("http://h:8880/nocode/api", "ak", "sk", session=sess,
                   sign_mode="hap", retries=0)
md.add_fields("ws1", [{"name": "区县"}])
urls = [c["url"] for c in sess.calls]
check("先试 /structure 再试 /worksheets/{id}",
      urls[0].endswith("/structure") and urls[1].endswith("/worksheets/ws1"),
      str(urls))

print("5) 类型名不认时自动换数字代码")
err_type = FakeResp({"success": False, "error_code": 10002,
                     "error_msg": "param value error"})
sess = FakeSession([err_type, r404, err_type, ok_resp])
md = MingdaoClient("http://h:8880/nocode/api", "ak", "sk", session=sess,
                   sign_mode="hap", retries=0)
md.add_fields("ws1", [{"name": "金额", "type": "Number", "precision": 2}])
types = [c["json"]["addFields"][0]["type"] for c in sess.calls]
check("文本方式失败后改发数字代码 6", types[-1] == 6, str(types))

print("6) 鉴权不通：V3 不换路径瞎试，但会用 v2 兜底再试一轮")
err_auth = FakeResp({"success": False, "error_code": 10102,
                     "error_msg": "sign invalid"})
sess = FakeSession([err_auth])
md = MingdaoClient("http://h:8880/nocode/api", "ak", "sk", session=sess,
                   sign_mode="hap", retries=0)
try:
    md.add_fields("ws1", [{"name": "区县"}])
    check("鉴权失败应抛异常", False, "没抛")
except MingdaoError as e:
    check("抛 MingdaoError", True)
    # 最终抛的是「所有路径都失败」的复合错误，服务端返回码写在正文里
    check("报错里带上了服务端返回码 10102", "10102" in str(e), str(e))
    # 头鉴权被判 10102 后：① 用 body 参数再试一次 V3（有些私有部署 V3
    # 只认 v2 那套 body 鉴权）② 仍不通就不再换 V3 路径，转 v2 兜底路径
    # （这套部署的 v2 鉴权是通的，个别版本只在 v2 下开放建字段）。
    urls = [c["url"] for c in sess.calls]
    check("V3 只发了「头」和「body」两次",
          urls[0].endswith("/structure") and urls[1].endswith("/structure")
          and len([u for u in urls if "/v3/" in u]) == 2, urls)
    check("然后转 v2 兜底路径各试一轮",
          urls[2].endswith("/v2/open/worksheet/addFields")
          and urls[4].endswith("/v2/open/worksheet/addField"), urls)
    check("第二次带了 appKey/sign 在 body",
          sess.calls[1]["json"].get("appKey") == "ak"
          and bool(sess.calls[1]["json"].get("sign")),
          str(sess.calls[1]["json"]))
    check("v2 兜底也把 worksheetId 放在 body",
          sess.calls[2]["json"].get("worksheetId") == "ws1",
          str(sess.calls[2]["json"]))

print("6b) V3 鉴权不通但 v2 兜底成功 → 建字段成功")
sess2 = FakeSession([err_auth, err_auth, ok_resp])
md2 = MingdaoClient("http://h:8880/nocode/api", "ak", "sk", session=sess2,
                    sign_mode="hap", retries=0)
got = md2.add_fields("ws1", [{"name": "区县"}])
check("v2 兜底成功后返回 data", isinstance(got, dict) and got.get("ok") == 1,
      str(got))
check("没有抛出异常（说明兜底链路生效）", True)


# ---------------------------------------------------------------- 7. ensure_fields
class FakeMd:
    def __init__(self, fields):
        self.fields = [dict(f) for f in fields]
        self.created_specs = []
        self._n = 0

    def get_worksheet_fields(self, worksheet_id, refresh=False):
        return [dict(f) for f in self.fields]

    def add_fields(self, worksheet_id, specs, log=None):
        self.created_specs.extend(specs)
        for s in specs:
            self._n += 1
            t = {"Text": 2, "Number": 6, "Date": 15, "DateTime": 16}[
                s.get("type", "Text")]
            self.fields.append({"control_id": f"new{self._n}",
                                "name": s["name"], "alias": "", "type": t,
                                "type_name": "", "required": False})

    def upsert_rows(self, worksheet_id, key_cid, rows, log=print, **kw):
        self.rows = rows
        return {"created": len(rows), "updated": 0, "skipped": 0, "exists": 0}


print("7) 只建缺的字段（同名的、别名对上的都不建）")
fake = FakeMd([
    {"control_id": "c_no", "name": "工单编号", "alias": "", "type": 2},
    {"control_id": "c_area", "name": "所属区县", "alias": "区县", "type": 2},
])
records = [{"工单编号": "A1", "区　县": "昌乐", "金额": "12.50"},
           {"工单编号": "A2", "区　县": "奎文", "金额": "8"}]
mapping, created = mingdao_push.ensure_fields(
    fake, "ws1", ["工单编号", "区　县", "金额"], records, log=lambda *_: None)
check("已有字段直接用（含别名/全角空格）",
      mapping.get("工单编号") == "c_no" and mapping.get("区　县") == "c_area",
      str(mapping))
check("只新建了「金额」", [s["name"] for s in fake.created_specs] == ["金额"],
      str(fake.created_specs))
check("金额按数值建、2 位小数",
      fake.created_specs[0]["type"] == "Number"
      and fake.created_specs[0]["precision"] == 2, str(fake.created_specs))
check("新建后拿到 controlId", mapping.get("金额", "").startswith("new"),
      str(mapping))
check("created 报告可读", created == [("金额", "数值（2 位小数）")], str(created))

print("8) 全都有就不建（不该白调接口）")
fake2 = FakeMd([{"control_id": "c1", "name": "区县", "alias": "", "type": 2}])
mingdao_push.ensure_fields(fake2, "ws1", ["区县"], [], log=lambda *_: None)
check("没建任何字段", fake2.created_specs == [], str(fake2.created_specs))


# ---------------------------------------------------------------- 9. 端到端
print("9) 明细上传：未匹配的列先建字段再写行")
tmp = tempfile.mkdtemp(prefix="qlfc_")
xlsx = os.path.join(tmp, "成品.xlsx")
import openpyxl
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "明细"
for i, h in enumerate(["工单编号", "区县", "金额"], 1):
    ws.cell(row=1, column=i, value=h)
for r, row in enumerate([("A1", "昌乐", 12.5), ("A2", "奎文", 8)], 2):
    for c, v in enumerate(row, 1):
        ws.cell(row=r, column=c, value=v)
wb.save(xlsx)
wb.close()

fake3 = FakeMd([{"control_id": "c_no", "name": "工单编号", "alias": "",
                 "type": 2}])
mingdao_push.make_client = lambda cfg: fake3
cfg = {
    "worksheet_id": "ws1", "key_control_id": "c_no", "mode": "detail",
    "detail": {"sheet": "明细", "start_row": 2,
               "col_map": {"工单编号": "c_no"},
               "auto_create": True, "auto_cols": ["区县", "金额"]},
}
logs = []
msg = mingdao_push.push(cfg, xlsx, log=logs.append)
check("上传成功", "明细上传完成" in msg, msg)
check("新建了 区县/金额 两个字段",
      sorted(s["name"] for s in fake3.created_specs) == ["区县", "金额"],
      str(fake3.created_specs))
check("区县按文本、金额按数值",
      {s["name"]: s["type"] for s in fake3.created_specs}
      == {"区县": "Text", "金额": "Number"},
      str([(s["name"], s["type"]) for s in fake3.created_specs]))
cids = {c["controlId"] for c in fake3.rows[0]["controls"]}
check("写入时用的是新建出来的 controlId", "c_no" in cids and len(cids) == 3,
      str(cids))
check("日志里说明了新建了什么",
      any("将新建" in s for s in logs) and any("已新建字段" in s for s in logs),
      str(logs[-6:]))

print("10) 没勾自动新建就只提示、不建")
fake4 = FakeMd([{"control_id": "c_no", "name": "工单编号", "alias": "",
                 "type": 2}])
mingdao_push.make_client = lambda cfg: fake4
cfg2 = dict(cfg, detail=dict(cfg["detail"], auto_create=False))
logs2 = []
mingdao_push.push(cfg2, xlsx, log=logs2.append)
check("没有建字段", fake4.created_specs == [], str(fake4.created_specs))
check("提示了跳过哪些列",
      any("未勾选" in s for s in logs2), str(logs2[-4:]))

print()
print(f"通过 {_ok} 项，失败 {_fail} 项")
sys.exit(1 if _fail else 0)
