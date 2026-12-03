# -*- coding: utf-8 -*-
"""一致模式（比对生成表 → 明道云里多余的行删掉）测试。

需求原话：
  「明道云比对上传增加新模式，就是比对生成表，对生成表没有的行数据在明道云
   删除，让明道云里数据跟生成的表数据保持一致，当然对反馈的对应行里的多余
   字段跟原来的逻辑保持一致」

要点：
  1. 生成表里**没有**的行 → 删；
  2. 生成表里**有**的行 → 按原来的「已存在的行」设置处理（更新/跳过），
     同一行里别的字段（手填反馈等）不动；
  3. 删除只发生在「写完且没抛异常」之后；
  4. 有安全阀：一次要删太多就整个中止，一行不删；
  5. 配了「写入筛选」不会误删 —— 判断依据是成品表全量，不是筛选后的子集。

跑法：python test_sync_delete.py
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


# ------------------------------------------------------------ 假客户端
class FakeMd(mingdao_client.MingdaoClient):
    """只实现「读索引 / 删行 / 写行」，把每一步记进 EVENTS。"""

    def __init__(self, index=None, events=None):
        self.index = dict(index or {})
        self.events = events if events is not None else []

    def fetch_rowid_index(self, worksheet_id, key_control_id, log=None,
                          stats=None):
        self.events.append(("index", len(self.index)))
        # 和真实实现一致：key 归一化、空 key 跳过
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
        self.events.append(("delete", tuple(row_ids), bool(thorough)))
        for rid in row_ids:
            for k, v in list(self.index.items()):
                if v == rid:
                    self.index.pop(k)
        return {}

    def upsert_rows(self, worksheet_id, key_control_id, rows,
                    trigger_workflow=False, log=print, on_existing="update",
                    preindex_above=30, allow_keyless=False):
        self.events.append(("upsert", len(rows), on_existing))
        return {"created": 0, "updated": 0, "skipped": 0, "exists": 0}


def no_log(*a, **k):
    pass


# ------------------------------------------------------------ 1) 纯删除逻辑
print("1) delete_missing_rows：只删生成表里没有的")
md = FakeMd({"A": "r1", "B": "r2", "C": "r3", "D": "r4"})
st = md.delete_missing_rows("ws", "k", ["A", "C"], log=no_log)
chk("现有 4 行，保留 A/C → 删 2 行", st["deleted"] == 2, st)
chk("删的是 B 和 D",
    sorted(x for e in md.events if e[0] == "delete" for x in e[1])
    == ["r2", "r4"], md.events)
chk("统计里 existing=4 to_delete=2", (st["existing"], st["to_delete"]) == (4, 2), st)
chk("默认进回收站（thorough=False）",
    all(e[2] is False for e in md.events if e[0] == "delete"), md.events)

print("2) 关键值归一化：123 / 123.0 / ' 123 ' 算同一个")
md = FakeMd({"123.0": "r1", " 456 ": "r2"})
st = md.delete_missing_rows("ws", "k", ["123", "456"], log=no_log)
chk("一行都不删", st["deleted"] == 0, st)

print("3) 空关键值的明道云行也跟着删（否则永远比生成表多一批）")
md = FakeMd({"": "r0", "A": "r1"})
st = md.delete_missing_rows("ws", "k", ["A"], log=no_log)
chk("删掉了空关键值那行", st["deleted"] == 1, st)
chk("统计里单独记了 keyless=1", st.get("keyless") == 1, st)

md = FakeMd({"": "r0", "A": "r1"})
st = md.delete_missing_rows("ws", "k", ["A"], log=no_log,
                            delete_keyless=False)
chk("关掉这个开关就只按正常判重删（空行留着）", st["deleted"] == 0, st)

print("3b) 整张表一行键值都读不到 → 一行都不删（多半是字段类型/映射错了）")
md = FakeMd({"": "r0"})
st = md.delete_missing_rows("ws", "k", ["A"], log=no_log)
chk("没敢删", st["deleted"] == 0 and st.get("keyless") == 1, st)

print("4) 安全阀：一次删太多就整个中止")
big = {f"k{i}": f"r{i}" for i in range(100)}
md = FakeMd(big)
st = md.delete_missing_rows("ws", "k", ["k0"], log=no_log, max_ratio=0.5)
chk("标记为中止", st["aborted"] is True, st)
chk("一行都没删", st["deleted"] == 0 and not [e for e in md.events
                                              if e[0] == "delete"], md.events)
chk("说明里写了比例", "超过安全上限" in st["reason"], st["reason"])

print("5) 小数据量不套比例保护（3 行删 2 行是正常业务）")
md = FakeMd({"A": "r1", "B": "r2", "C": "r3"})
st = md.delete_missing_rows("ws", "k", ["A"], log=no_log, max_ratio=0.1)
chk("照常删 2 行", st["deleted"] == 2 and not st["aborted"], st)

print("6) max_ratio=0 表示不限制")
md = FakeMd(big)
st = md.delete_missing_rows("ws", "k", ["k0"], log=no_log, max_ratio=0)
chk("删了 99 行", st["deleted"] == 99, st)

print("7) thorough / dry_run")
md = FakeMd({"A": "r1", "B": "r2"})
st = md.delete_missing_rows("ws", "k", ["A"], log=no_log, thorough=True)
chk("彻底删除时透传 True",
    all(e[2] is True for e in md.events if e[0] == "delete"), md.events)
md = FakeMd({"A": "r1", "B": "r2"})
st = md.delete_missing_rows("ws", "k", ["A"], log=no_log, dry_run=True)
chk("试运行只统计不删", st["to_delete"] == 1 and st["deleted"] == 0, st)

print("8) 分批删除（每批不超过 batch 个 rowId）")
md = FakeMd({f"k{i}": f"r{i}" for i in range(45)})
st = md.delete_missing_rows("ws", "k", [], log=no_log, max_ratio=0, batch=20)
sizes = [len(e[1]) for e in md.events if e[0] == "delete"]
chk("分 3 批、每批 <=20", sizes == [20, 20, 5], sizes)
chk("一共删了 45 行", st["deleted"] == 45, st)


# ------------------------------------------------------------ 9) push_detail 集成
RECORDS = [{"工单号": "A", "姓名": "张三"},
           {"工单号": "B", "姓名": "李四"},
           {"工单号": "C", "姓名": "王五"}]

CALLS = []


def make_md_cfg(**det_extra):
    det = {"sheet": "全量工单", "start_row": 2,
           "col_map": {"工单号": "c1", "姓名": "c2"},
           "on_existing": "skip"}
    det.update(det_extra)
    return {"worksheet_id": "ws", "key_control_id": "c1",
            "mode": "detail", "detail": det}


def run_detail(md_cfg, records=None, md=None):
    """把 push_detail 的外部依赖全部换掉，只跑我们关心的逻辑。"""
    md = md or FakeMd({"A": "r1", "B": "r2", "Z": "r9"})
    CALLS.clear()
    old_client, old_read = mp.make_client, mp.read_detail_rows
    mp.make_client = lambda cfg: md
    mp.read_detail_rows = lambda *a, **k: [
        dict(r) for r in (RECORDS if records is None else records)]
    try:
        msg = mp.push_detail(md_cfg, "成品.xlsx", log=no_log, cached="副本.xlsx")
    finally:
        mp.make_client, mp.read_detail_rows = old_client, old_read
    return msg, md


print("9) 勾了「保持一致」：写完再删掉明道云里多出来的行")
msg, md = run_detail(make_md_cfg(sync_delete=True))
kinds = [e[0] for e in md.events if e[0] != "index"]
chk("先 upsert 再删除", kinds == ["upsert", "delete"], kinds)
chk("删的是 Z（生成表里没有）",
    [x for e in md.events if e[0] == "delete" for x in e[1]] == ["r9"], md.events)
chk("A/B 那两行没删", "r1" not in str(md.events) and "r2" not in str(md.events),
    md.events)
chk("结果里写了删除行数", "已删除明道云上多出来的 1 行" in msg, msg)
chk("on_existing 仍是 skip（反馈行不动）",
    [e for e in md.events if e[0] == "upsert"][0][2] == "skip", md.events)

print("10) 没勾就不删（默认行为一个字都不变）")
msg, md = run_detail(make_md_cfg())
kinds = [e[0] for e in md.events]
chk("只 upsert，没有 delete", kinds == ["upsert"], kinds)
chk("结果里没有删除字样", "已删除" not in msg, msg)

print("11) 配了写入筛选：判断依据是生成表全量，不会误删")
pf = {"enabled": True, "logic": "and",
      "conditions": [{"column": "姓名", "op": "eq", "value": "张三"}]}
msg, md = run_detail(make_md_cfg(sync_delete=True, push_filter=None),
                     md=None)
# 上面没用到 push_filter（它在 md_cfg 顶层），单独再来一次
md_cfg = make_md_cfg(sync_delete=True)
md_cfg["push_filter"] = pf
msg, md = run_detail(md_cfg)
dels = [x for e in md.events if e[0] == "delete" for x in e[1]]
chk("筛选只写 1 行，但删除参照是全量 → 只删 Z", dels == ["r9"], (dels, msg))
chk("删的不是被筛掉的那两行", "r1" not in dels and "r2" not in dels, dels)

print("12) 预过滤把已上报的行剔掉后，也不会误删它们")
md_cfg = make_md_cfg(sync_delete=True)
md_cfg["prefilter"] = {"pull": True, "enabled": True, "apply_at": "push",
                       "match_field": "工单号"}
_old = mp.skip_already_reported
mp.skip_already_reported = lambda md_, cfg_, recs, key, log=print: (recs[:1], 2)
try:
    msg, md = run_detail(md_cfg)
finally:
    mp.skip_already_reported = _old
dels = [x for e in md.events if e[0] == "delete" for x in e[1]]
chk("只删 Z，不删那 2 行「已上报」", dels == ["r9"], (dels, msg))

print("13) 明道云里本来就干净：不产生删除动作")
msg, md = run_detail(make_md_cfg(sync_delete=True),
                     md=FakeMd({"A": "r1", "B": "r2", "C": "r3"}))
chk("没有 delete 事件", not [e for e in md.events if e[0] == "delete"], md.events)
chk("结果里说没有多余的行", "没有多余的行" in msg, msg)

print("14) 生成表读不到数据：不上传也不删")
msg, md = run_detail(make_md_cfg(sync_delete=True), records=[])
chk("没有 upsert / delete",
    not [e for e in md.events if e[0] in ("upsert", "delete")], md.events)
chk("结果里说明了没删", "也没删任何行" in msg, msg)

print("15) 关键列读出来全是空的 → 直接报错，绝不乱删")
bad = [{"工单号": "", "姓名": "张三"}]
try:
    run_detail(make_md_cfg(sync_delete=True), records=bad)
    chk("应该报错", False)
except mp.MingdaoError as e:
    chk("报错说清是哪一列", "关键列" in str(e), str(e))

print("16) 超比例时：写入照常，删除中止，结果里有说明")
md = FakeMd({f"k{i}": f"r{i}" for i in range(100)})
md.index["A"] = "rA"
msg, md = run_detail(make_md_cfg(sync_delete=True), md=md)
chk("upsert 发生了", [e for e in md.events if e[0] == "upsert"], md.events)
chk("一行都没删", not [e for e in md.events if e[0] == "delete"], md.events)
chk("结果里写了中止原因", "多余行未删" in msg, msg)

print("17) 存盘回显：detail 里的三个键能原样读写")
import stages
st = stages.normalize_uploads({
    "mingdao": {"uploads": [{
        "name": "目标1", "stage": 0, "sheet": "全量工单",
        "mingdao": {"worksheet_id": "ws", "mode": "detail",
                    "detail": {"sheet": "全量工单",
                               "col_map": {"工单号": "c1"},
                               "sync_delete": True,
                               "sync_delete_max_ratio": 0.8,
                               "sync_delete_thorough": True}}}]},
    "stages": [{"name": "段1", "sheets": [{"sheet": "全量工单"}]}],
})
det = st[0]["mingdao"]["detail"]
chk("sync_delete 读回来是 True", det.get("sync_delete") is True, det)
chk("比例 0.8 保留", det.get("sync_delete_max_ratio") == 0.8, det)
chk("彻底删除 True", det.get("sync_delete_thorough") is True, det)

print(f"\n{'全部通过' if not FAILED else '失败: ' + '、'.join(FAILED)}")
sys.exit(1 if FAILED else 0)
