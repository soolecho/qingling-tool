# -*- coding: utf-8 -*-
"""
明细上传「已存在的行怎么处理」+ 判重提速（离线，不联网）

验证：
1. 默认 update：关键字段对上已有行 → 改那一行；对不上 → 新增；
2. skip：已存在的行一个字都不改，只新增新行（不覆盖同事手填的内容）；
3. 行数多时先预读一遍全表建索引，不再逐行问服务端（请求数从 N 降到 1）；
4. 判重键归一：Excel 的 "123" 能对上服务端返回的 "123.0"；
5. 统计口径：created / updated / exists / skipped 各归各的。

跑法：python test_upsert_mode.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from mingdao_client import MingdaoClient, norm_key

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


class FakeMD(MingdaoClient):
    """只替换网络那一层，upsert_rows / fetch_rowid_index 用真实现。"""

    KEY = "c_key"

    def __init__(self, existing):
        self.existing = list(existing)      # [{"rowid": .., "key": ..}]
        self.queries = 0                    # find_row_by_key 被调次数
        self.edits = []
        self.adds = []
        self.fetched = 0
        self._fields_cache = {}

    def field_type(self, ws, cid):
        return 2

    def find_row_by_key(self, ws, cid, value, data_type=None):
        self.queries += 1
        for r in self.existing:
            if norm_key(r["key"]) == norm_key(value):
                return {"rowid": r["rowid"], self.KEY: r["key"]}
        return None

    def fetch_rows(self, ws, page_size=500, max_pages=1000, log=None):
        self.fetched += 1
        return [{"rowid": r["rowid"], self.KEY: r["key"]} for r in self.existing]

    def edit_row(self, ws, row_id, controls, tw=False):
        self.edits.append((row_id, controls))
        return {"success": True}

    def add_rows(self, ws, rows, tw=False):
        self.adds.extend(rows)
        return {"success": True}


def mk_rows(keys):
    return [{"key": k, "controls": [{"controlId": "c_a", "value": f"v-{k}"}]}
            for k in keys]


print("1) 默认 update：有则改、无则增")
md = FakeMD([{"rowid": "r1", "key": "A"}, {"rowid": "r2", "key": "B"}])
st = md.upsert_rows("ws", FakeMD.KEY, mk_rows(["A", "B", "C"]),
                    log=lambda *_: None)
check("新增 1 行（C）", st["created"] == 1, str(st))
check("更新 2 行（A、B）", st["updated"] == 2, str(st))
check("两条 edit 打在正确 rowId 上",
      [r for r, _c in md.edits] == ["r1", "r2"], str(md.edits))
check("新增的是 C", len(md.adds) == 1 and md.adds[0][0]["value"] == "v-C",
      str(md.adds))
check("统计里有 exists 且为 0", st.get("exists") == 0, str(st))

print("2) skip：已存在的行原样不动")
md2 = FakeMD([{"rowid": "r1", "key": "A"}, {"rowid": "r2", "key": "B"}])
st2 = md2.upsert_rows("ws", FakeMD.KEY, mk_rows(["A", "B", "C"]),
                      log=lambda *_: None, on_existing="skip")
check("一次 edit 都没发", md2.edits == [], str(md2.edits))
check("只新增 C 这 1 行", st2["created"] == 1 and len(md2.adds) == 1, str(st2))
check("已存在跳过 2 行", st2["exists"] == 2, str(st2))
check("更新数为 0", st2["updated"] == 0, str(st2))

print("3) 行数多时预读全表建索引")
existing = [{"rowid": f"r{i}", "key": f"K{i}"} for i in range(10)]
md3 = FakeMD(existing)
keys = [f"K{i}" for i in range(10)] + [f"N{i}" for i in range(40)]
st3 = md3.upsert_rows("ws", FakeMD.KEY, mk_rows(keys), log=lambda *_: None)
check("全表只拉了一次", md3.fetched == 1, str(md3.fetched))
check("没有逐行去问服务端", md3.queries == 0, f"查询了 {md3.queries} 次")
check("更新 10 行", st3["updated"] == 10, str(st3))
check("新增 40 行", st3["created"] == 40, str(st3))
check("新增批次一次性提交", len(md3.adds) == 40, str(len(md3.adds)))

print("4) 行数少时仍然逐行查（不值得为几行拉全表）")
md4 = FakeMD([{"rowid": "r1", "key": "A"}])
md4.upsert_rows("ws", FakeMD.KEY, mk_rows(["A", "B"]), log=lambda *_: None)
check("没拉全表", md4.fetched == 0, str(md4.fetched))
check("是按行问的（2 次）", md4.queries == 2, str(md4.queries))

print("5) 判重键归一：123 vs 123.0")
check("norm_key 去掉 .0", norm_key("123.0") == "123", norm_key("123.0"))
check("norm_key 保留小数", norm_key("123.50") == "123.50", norm_key("123.50"))
check("norm_key 去空白", norm_key("  GD-01 ") == "GD-01", repr(norm_key(" GD-01 ")))
check("norm_key 负数也认", norm_key("-5.0") == "-5", norm_key("-5.0"))
md5 = FakeMD([{"rowid": "r9", "key": "123.0"}])
st5 = md5.upsert_rows("ws", FakeMD.KEY, mk_rows(["123"]), log=lambda *_: None,
                      on_existing="skip")
check("Excel 的 123 认成已存在（不会被重复新增）",
      st5["exists"] == 1 and st5["created"] == 0, str(st5))

print("6) 空关键值跳过，不写入")
md6 = FakeMD([])
st6 = md6.upsert_rows("ws", FakeMD.KEY, mk_rows(["A", "", None]),
                      log=lambda *_: None)
check("1 行新增", st6["created"] == 1, str(st6))
check("2 行因关键值为空跳过", st6["skipped"] == 2, str(st6))

print("7) 预读失败回落逐行查（不能因为拉不动就整批不写）")
md7 = FakeMD([{"rowid": "r1", "key": "A"}])
md7.fetched = 0


def boom(*a, **k):
    raise RuntimeError("网络抖了")


md7.fetch_rows = boom
try:
    st7 = md7.upsert_rows("ws", FakeMD.KEY, mk_rows([f"X{i}" for i in range(40)]),
                          log=lambda *_: None)
    check("拉全表失败也照常写", st7["created"] == 40, str(st7))
except Exception as e:
    check("拉全表失败也照常写", False, repr(e))

print()
if _fail:
    print(f"UPSERT MODE TESTS FAIL（通过 {_ok}，失败 {_fail}）")
    sys.exit(1)
print(f"UPSERT MODE TESTS PASS（{_ok} 项全过）")
