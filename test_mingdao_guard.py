"""明道云写入的两道安全闸 + 数值小数位。

对应现场问题：
1. 明道云那列「工单编号」是空的 → 判重全部落空 → 每跑一次多 2845 行重复数据；
2. 数值列传上去是一长串 4.364687499997。

不发任何网络请求：把 fetch_rowid_index / _request 换成假的。
"""
import sys

sys.path.insert(0, ".")
import mingdao_client as mc

PASS, FAIL = [], []


def chk(name, cond, got=""):
    (PASS if cond else FAIL).append(name)
    print(("  OK   " if cond else "  FAIL ") + name + ("" if cond else f"  → {got}"))


print("1) 数值列保留 2 位小数，整数仍是整数")
chk("4.364687499997 → 4.36", mc.format_value(4.364687499997, 6, 2) == 4.36,
    mc.format_value(4.364687499997, 6, 2))
chk("5.539490740702 → 5.54", mc.format_value(5.539490740702, 8, 2) == 5.54,
    mc.format_value(5.539490740702, 8, 2))
chk("100.0 → 100（不带 .00）", mc.format_value(100.0, 6, 2) == 100,
    mc.format_value(100.0, 6, 2))
chk("真整数 100 → 100", mc.format_value(100, 6, 2) == 100,
    mc.format_value(100, 6, 2))
chk("digits=0 / None → 原样", mc.format_value(4.3646, 6, None) == 4.3646,
    mc.format_value(4.3646, 6, None))
chk("文本形式的数字也照办", mc.format_value("4.5678", 6, 2) == 4.57,
    mc.format_value("4.5678", 6, 2))
chk("文本字段不动（不是数值类型）", mc.format_value("4.5678", 2, 2) == "4.5678",
    mc.format_value("4.5678", 2, 2))
chk("日期字段不受影响", mc.format_value("2026-10-30", 15, 2) == "2026-10-30",
    mc.format_value("2026-10-30", 15, 2))
chk("空值仍是 None", mc.format_value("", 6, 2) is None,
    mc.format_value("", 6, 2))


class FakeMd(mc.MingdaoClient):
    """把网络两处换掉：读现有行、发写请求。"""

    def __init__(self, rows=0, with_key=0):
        super().__init__("http://127.0.0.1:1/nocode/api", "k" * 8, "s" * 8)
        self._rows = rows
        self._with_key = with_key
        self.writes = []

    def get_worksheet_fields(self, ws):
        return [{"control_id": "c_key", "name": "工单编号", "type": 2}]

    def field_type(self, ws, cid):
        return 2

    def fetch_rowid_index(self, ws, cid, log=None, stats=None):
        if stats is not None:
            stats["rows"] = self._rows
            stats["with_key"] = self._with_key
        return {f"K{i}": f"rid{i}" for i in range(self._with_key)}

    def _request(self, action, payload=None, **kw):
        self.writes.append((action, payload))
        return {"data": [{"rowId": "new1"}]}


ROWS = [{"key": f"K{i}", "controls": [{"controlId": "c_key", "value": f"K{i}"}]}
        for i in range(40)]

print("2) 表里有行、判重字段却全空 → 一行都不写，直接报错")
md = FakeMd(rows=2845, with_key=0)
try:
    md.upsert_rows("ws1", "c_key", ROWS, log=lambda *a: None)
    chk("要拦住（不能又新增 2845 行）", False, "没抛异常")
except mc.MingdaoError as e:
    msg = str(e)
    chk("报错里说清「表里有 2845 行」", "2845" in msg, msg[:80])
    chk("报错里带字段名", "工单编号" in msg, msg[:80])
    chk("报错里给了下一步怎么办", "自动匹配" in msg and "单行文本" in msg, msg[-60:])
chk("被拦住时一条写请求都没发", md.writes == [], md.writes)

print("3) 明确允许（从零灌空表）时才照写")
md = FakeMd(rows=2845, with_key=0)
stat = md.upsert_rows("ws1", "c_key", ROWS, log=lambda *a: None,
                      allow_keyless=True)
chk("allow_keyless=True 时正常写", stat["created"] > 0, stat)

print("4) 正常情况（键值读得到）不拦")
md = FakeMd(rows=2845, with_key=2845)
stat = md.upsert_rows("ws1", "c_key", ROWS, log=lambda *a: None)
chk("40 行都对上了 → 全部更新", stat["updated"] == 40 and not stat["created"],
    stat)

print("5) 一致性检查：读不到键值时说明白，别假装已经对齐")
md = FakeMd(rows=5690, with_key=0)
logs = []
res = md.delete_missing_rows("ws1", "c_key", ["K0"], log=logs.append)
chk("一行都没删", res["deleted"] == 0, res)
chk("日志里说「没法做」而不是「不需要删除」",
    any("没法做" in s for s in logs) and not any("不需要删除" in s for s in logs),
    logs)
chk("日志里带上行数和字段名",
    any("5690" in s and "工单编号" in s for s in logs), logs)

print("6) 正常一致性检查的话术不变")
md = FakeMd(rows=3, with_key=3)
logs = []
md.delete_missing_rows("ws1", "c_key", ["K0", "K1", "K2"], log=logs.append)
chk("全部对得上 → 不需要删除", any("不需要删除" in s for s in logs), logs)

print("7) 真整数/小数混在一列时各按各的")
vals = [mc.format_value(v, 6, 2) for v in (1.0, 1.23456, 0.0, 2)]
chk("1.0→1、1.23456→1.23、0.0→0、2→2", vals == [1, 1.23, 0, 2], vals)


class FakeProbe(mc.MingdaoClient):
    """写第一行 → 立刻读回来：echo 决定「服务端收下了哪些字段」。"""

    def __init__(self, echo):
        super().__init__("http://127.0.0.1:1/nocode/api", "k" * 8, "s" * 8)
        self.echo = echo
        self.sent = []
        self.batches = []

    def get_worksheet_fields(self, ws):
        return [{"control_id": "c_key", "name": "工单编号", "type": 2},
                {"control_id": "c_num", "name": "收费总额", "type": 6}]

    def field_type(self, ws, cid):
        return 2

    def fetch_rowid_index(self, ws, cid, log=None, stats=None):
        if stats is not None:
            stats["rows"] = 0
            stats["with_key"] = 0
        return {}

    def add_row(self, ws, controls, trigger_workflow=False):
        self.sent = self._fill_controls(ws, controls)
        return {"success": True, "data": {"rowId": "ridNEW"}}

    def get_row_by_id(self, ws, rid):
        return dict(self.echo)

    def add_rows(self, ws, rows, trigger_workflow=False, **kw):
        self.batches.append(len(rows))
        return [{"success": True, "data": []}]


ROWS2 = [{"key": f"K{i}",
          "controls": [{"controlId": "c_key", "value": f"K{i}"},
                       {"controlId": "c_num", "value": 12.34}]}
         for i in range(40)]

print("8) 写完立刻读回来核对：判重字段没落地就停手，别灌一整批空行")
md = FakeProbe(echo={"c_key": "K0", "c_num": 12.34})
stat = md.upsert_rows("ws1", "c_key", ROWS2, log=lambda *a: None)
chk("字段都落地 → 正常写，第一行已单独写过就不再重复发",
    md.batches == [39], md.batches)
chk("统计不变（40 行都算新增）", stat["created"] == 40, stat)

md = FakeProbe(echo={"c_key": "", "c_num": 12.34})
logs = []
try:
    md.upsert_rows("ws1", "c_key", ROWS2, log=logs.append)
    chk("判重字段空 → 必须报错停下", False, "没抛异常")
except mc.MingdaoError as e:
    msg = str(e)
    chk("报错里有 rowId", "ridNEW" in msg, msg[:120])
    chk("报错里有字段名", "工单编号" in msg, msg[:120])
    chk("报错里点出「公式/自动编号」这类不可写字段",
        "自动编号" in msg and "公式" in msg, msg[:200])
    chk("报错里说清剩下多少行没写", "39" in msg, msg[:200])
chk("停下时剩下的 39 行一条都没发", md.batches == [], md.batches)

print("9) 非判重字段没落地：只提示，不拦写入")
md = FakeProbe(echo={"c_key": "K0", "c_num": ""})
logs = []
stat = md.upsert_rows("ws1", "c_key", ROWS2, log=logs.append)
chk("照常写完 40 行", stat["created"] == 40 and md.batches == [39],
    (stat, md.batches))
chk("日志里点名是「收费总额」没写进去",
    any("收费总额" in s for s in logs), logs)


print("10) 关键字段在映射里找不到 → 报错，绝不悄悄拿第一列顶上")
import mingdao_push as mp

md = FakeMd()
try:
    mp._resolve_key_src(md, {"key_control_id": "c_nope"}, "ws1",
                        {"工单编号": "c_key", "金额": "c_num"},
                        log=lambda *a: None)
    chk("对不上必须报错（以前是静默取第一列）", False, "没抛异常")
except mc.MingdaoError as e:
    msg = str(e)
    chk("报错里带上那个对不上的 controlId", "c_nope" in msg, msg[:120])
    chk("报错里说清下一步（重新选关键字段）", "关键字段" in msg, msg[:200])
    chk("报错里提醒会重复新增", "重复" in msg, msg[-80:])


class FakeRenamed(FakeMd):
    """明道云那边字段重建过：controlId 变了，名字没变。"""

    def get_worksheet_fields(self, ws):
        return [{"control_id": "c_old", "name": "工单编号", "type": 2}]


got = mp._resolve_key_src(FakeRenamed(), {"key_control_id": "c_old"}, "ws1",
                          {"工单编号": "c_key"}, log=lambda *a: None)
chk("controlId 变了但名字对得上 → 按名字兜住", got == "工单编号", got)

print()
print(f"通过 {len(PASS)} 项，失败 {len(FAIL)} 项")
if FAIL:
    print("失败项：" + "；".join(FAIL))
    sys.exit(1)
