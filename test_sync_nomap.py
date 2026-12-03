# -*- coding: utf-8 -*-
"""一致模式 + 「下拉留空按列名新建」（col_map 为 0 列）的测试。

现场问题（2026-11-03）：
    mingdao_client.MingdaoError: 明道云上传全部失败：数据段1：勾了「让明道云
    与生成表保持一致」，但没有配任何列映射 …
用户回复「我实际是配上了」。他的「配上了」是：明细上传里列名都填了、
「明道云字段」下拉全部留空（= 按列名自动新建字段），只选了关键字段。
这种情况 col_map 天然是 0 列，以前直接报「没配映射」——是错的：
字段会在 ensure_fields 之后建出来，判重列按字段名就能认。

跑法：python test_sync_nomap.py
"""
import os
import sys

sys.path.insert(0, os.getcwd())

import mingdao_client
import mingdao_push as mp

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def no_log(*a, **k):
    pass


class FakeMd(mingdao_client.MingdaoClient):
    def __init__(self, index=None, fields=None):
        self.index = dict(index or {})
        self.fields = list(fields or [])
        self.events = []

    def get_worksheet_fields(self, worksheet_id):
        return [dict(f) for f in self.fields]

    def fetch_rowid_index(self, worksheet_id, key_control_id, log=None,
                          stats=None):
        self.events.append(("index", len(self.index)))
        out = {}
        keyless = []
        for k, v in self.index.items():
            nk = mingdao_client.norm_key(k)
            if nk:
                out.setdefault(nk, v)
            else:
                keyless.append(v)
        if stats is not None:
            stats["rows"] = len(self.index)
            stats["with_key"] = len(out)
            stats["keyless_ids"] = keyless
        return out

    def delete_row(self, worksheet_id, row_ids, thorough=False):
        if isinstance(row_ids, str):
            row_ids = [row_ids]
        self.events.append(("delete", tuple(row_ids)))
        for rid in row_ids:
            for k, v in list(self.index.items()):
                if v == rid:
                    self.index.pop(k)
        return {}

    def upsert_rows(self, worksheet_id, key_control_id, rows,
                    trigger_workflow=False, log=print, on_existing="update",
                    preindex_above=30, allow_keyless=False):
        self.events.append(("upsert", len(rows), on_existing,
                            [r.get("key") for r in rows]))
        return {"created": 0, "updated": 0, "skipped": 0, "exists": 0}


RECORDS = [{"工单编号": "A", "主题": "x"},
           {"工单编号": "B", "主题": "y"}]

FIELDS = [{"name": "工单编号", "control_id": "c1"},
          {"name": "主题", "control_id": "c2"}]


def run(md_cfg, records=None, client=None, created_map=None):
    client = client or FakeMd({"A": "r1", "Z": "r9"}, FIELDS)
    old_client = mp.make_client
    old_read = mp.read_detail_rows
    old_ensure = mp.ensure_fields
    mp.make_client = lambda cfg: client
    mp.read_detail_rows = lambda *a, **k: [
        dict(r) for r in (RECORDS if records is None else records)]
    calls = []

    def fake_ensure(md_, wid, cols, recs, log=print):
        calls.append(list(cols))
        return (created_map if created_map is not None
                else {c: FIELDS[i]["control_id"] for i, c in enumerate(cols)}), []

    mp.ensure_fields = fake_ensure
    try:
        msg = mp.push_detail(md_cfg, "成品.xlsx", log=no_log,
                             cached="副本.xlsx")
    finally:
        mp.make_client, mp.read_detail_rows, mp.ensure_fields = (
            old_client, old_read, old_ensure)
    return msg, client, calls


def cfg(sync=True, col_map=None, auto_cols=("工单编号", "主题"),
        auto_create=True, key="c1"):
    return {"worksheet_id": "ws", "key_control_id": key,
            "mode": "detail",
            "detail": {"sheet": "全量工单", "start_row": 2,
                       "col_map": dict(col_map or {}),
                       "auto_cols": list(auto_cols),
                       "auto_create": auto_create,
                       "on_existing": "skip",
                       "sync_delete": bool(sync)}}


print("1) 下拉全留空（col_map={}）+ 勾了自动新建：不该再报「没配列映射」")
msg, md, calls = run(cfg())
chk("没抛异常，说明走通了", True)
chk("调了 ensure_fields 建字段", len(calls) == 1, calls)
chk("先 upsert 再删多余行",
    [e[0] for e in md.events if e[0] != "index"] == ["upsert", "delete"],
    md.events)
chk("删的是生成表里没有的 Z",
    [x for e in md.events if e[0] == "delete" for x in e[1]] == ["r9"],
    md.events)
chk("A 那行没删", "r1" not in str(md.events), md.events)

print("2) 判重列靠字段名认出来（col_map 是空的，只能按名字对）")
up = [e for e in md.events if e[0] == "upsert"][0]
chk("写进去的 key 是工单编号 A/B（不是主题 x/y）",
    up[3] == ["A", "B"], up)

print("3) 只填了列名、没勾自动新建 → 直接报「配至少一列映射」")
try:
    run(cfg(auto_create=False))
    chk("应该报错", False)
except mp.MingdaoError as e:
    chk("提示去明细上传配列映射", "明细上传" in str(e), str(e))

print("4) 真的一列都没配 → 报错，且教清楚去哪个标签配")
try:
    run(cfg(auto_cols=()))
    chk("应该报错", False)
except mp.MingdaoError as e:
    s = str(e)
    chk("提到「明细上传」", "明细上传" in s, s)
    chk("提到关键字段", "关键字段" in s, s)
    chk("提到从 Excel 选列", "从 Excel 选列" in s, s)

print("5) 关键字段对应的列不在要传的列里 → 报错并列出要传的列")
try:
    run(cfg(key="c_unknown"))
    chk("应该报错", False)
except mp.MingdaoError as e:
    s = str(e)
    chk("列出了要传的列", "要传的列" in s and "工单编号" in s, s)
    chk("说清了怎么修（重选下拉）", "重新选一次" in s, s)

print("6) 老配法（col_map 有映射）行为一个字不变")
msg, md, calls = run(cfg(col_map={"工单编号": "c1"}, auto_cols=("主题",)))
chk("只对留空那一列建字段（映射好的不动）", calls == [["主题"]], calls)
chk("仍然 upsert + delete",
    [e[0] for e in md.events if e[0] != "index"] == ["upsert", "delete"],
    md.events)

print("7) 没勾一致模式：col_map 空也照旧只写不删")
msg, md, calls = run(cfg(sync=False))
chk("没有 delete", not [e for e in md.events if e[0] == "delete"], md.events)

print(f"\n{'全部通过' if not FAILED else '失败: ' + '、'.join(FAILED)}")
sys.exit(1 if FAILED else 0)
