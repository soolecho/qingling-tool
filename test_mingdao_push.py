# -*- coding: utf-8 -*-
"""测明道云上传：汇总模式 + 明细模式（用真实成品表 + 假客户端）。"""
import glob
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl

import mingdao_push
import xlsx_recalc
from mingdao_client import MingdaoError

# 上传前会调 prepare_cached 用 Excel 补公式缓存值。测试里换成空实现：
# 一是不能因为测试去启动 Excel（慢、且依赖装了 Excel），
# 二是下面 3b 要验的正是「没算过的时候公式列会被跳过」这条兜底逻辑。
_ensure_calls = []
_orig_ensure = xlsx_recalc.prepare_cached


def _fake_ensure(path, log=print, timeout=600, rounds=3):
    _ensure_calls.append(path)
    # 第三个返回值是「该读哪份文件」：没重算成功就还是原文件
    return True, "", path


xlsx_recalc.prepare_cached = _fake_ensure

SHEET = "全量工单"

# 自给自足：现造一份和真实成品同构的表（sheet 名/表头在第 1 行/数据从第 2 行
# /M2、N2 放汇总值）。不要再去 glob 桌面上的真实文件——测试依赖个人目录既
# 不可移植，也会被沙箱的个人文件保护直接掐掉。
OUT = os.path.join(tempfile.mkdtemp(prefix="qlpush_"),
                   "样例-20260101-000000.xlsx")
_wb = openpyxl.Workbook()
_ws = _wb.active
_ws.title = SHEET
# 第 1 列特意做成公式列（真实成品就是这样），用来验证上传时会被自动跳过
for _i, _name in enumerate(
        ["序号", "工单编号", "区县", "业务受理时间", "派单部门", "工单量"], 1):
    _ws.cell(row=1, column=_i, value=_name)
for _r, _row in enumerate(
        [["GD-001", "昌乐", "2026-01-01 08:00", "装维一班", 5],
         ["GD-002", "奎文", "2026-01-01 09:30", "装维二班", 3]], 2):
    _ws.cell(row=_r, column=1, value="=ROW()-1")      # 公式列
    for _c, _v in enumerate(_row, 2):
        _ws.cell(row=_r, column=_c, value=_v)
_ws["M2"] = "昌乐"
_ws["N2"] = 8
_wb.save(OUT)

print("成品:", os.path.basename(OUT))

wb = openpyxl.load_workbook(OUT, read_only=True)
ws = wb[SHEET]
hdr = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1)) if c.value]
wb.close()
print("表头前 8 个:", hdr[:8])


class FakeMd:
    def __init__(self):
        self.calls = []
        self.rows = []

    def fetch_rows(self, *a, **k):
        return []

    def upsert_row(self, ws, key_cid, key_val, controls, tw=False,
                   data_type=None):
        self.calls.append(("upsert", ws, key_cid, key_val, controls))
        return "updated", {"success": True}

    def upsert_rows(self, ws, key_cid, rows, tw=False, log=print,
                    on_existing="update", **kw):
        # 模拟真实客户端 _fill_controls：丢掉值为 None 的字段
        self.on_existing = on_existing
        self.rows = [
            {"key": r["key"],
             "controls": [c for c in r["controls"] if c.get("value") is not None]}
            for r in rows]
        return {"created": len(rows), "updated": 0, "skipped": 0, "exists": 0}

    def get_worksheet_fields(self, *a, **k):
        return []


def patch(client):
    orig = mingdao_push.make_client
    mingdao_push.make_client = lambda cfg: client
    return orig


# ---------------- 1. 汇总模式
fake = FakeMd()
orig = patch(fake)
try:
    cfg = {
        "worksheet_id": "wsA", "key_control_id": "c_date",
        "field_map": {"区县": "c_qx", "工单量": "c_num"},
        "summary_cells": {"区县": f"{SHEET}!M2", "工单量": f"{SHEET}!N2"},
        "base_url": "http://x/nocode/api", "app_key": "k",
    }
    msg = mingdao_push.push_summary(cfg, OUT, log=lambda *a: None)
    assert fake.calls, "未调用 upsert_row"
    kind, ws_, key_cid, key_val, controls = fake.calls[0]
    assert ws_ == "wsA" and key_cid == "c_date", fake.calls[0]
    assert key_val is not None, "关键值取不到"
    assert len(controls) == 2, controls
    print(f"✓ 1 汇总模式：关键值={key_val!r}，{len(controls)} 个字段 → {msg}")
finally:
    mingdao_push.make_client = orig

# ---------------- 2. 汇总模式：关键字段能从 field_map 反查
fake2 = FakeMd()
orig = patch(fake2)
try:
    cfg2 = {
        "worksheet_id": "wsA", "key_control_id": "c_qx",
        "field_map": {"区县": "c_qx", "工单量": "c_num"},
        "summary_cells": {"工单量": f"{SHEET}!N2", "区县": f"{SHEET}!M2"},
    }
    mingdao_push.push_summary(cfg2, OUT, log=lambda *a: None)
    assert fake2.calls[0][3] is not None
    print("✓ 2 关键字段按 controlId 反查源列，不依赖字段顺序")
finally:
    mingdao_push.make_client = orig

# ---------------- 3. 明细模式：真实读表 + 批量 upsert
# 用真实数据列（跳过公式列，公式没有缓存值）
data_cols = [c for c in ("工单编号", "区县", "业务受理时间", "派单部门")
             if c in hdr]
assert len(data_cols) >= 3, f"表头里没找到数据列，实际表头: {hdr[:20]}"
col_map = {c: f"c_{i}" for i, c in enumerate(data_cols[:3])}
fake3 = FakeMd()
orig = patch(fake3)
try:
    cfg3 = {
        "worksheet_id": "wsA", "key_control_id": "c_0",
        "mode": "detail",
        "detail": {"sheet": SHEET, "start_row": 2, "col_map": col_map},
    }
    msg = mingdao_push.push(cfg3, OUT, log=lambda *a: None)
    n = len(fake3.rows)
    # fixture 里有 2 行数据；真实成品是 1 万多行，这里只校验"读全了"
    assert n == 2, f"应读到 2 行数据，实际 {n}"
    first = fake3.rows[0]
    assert first["key"] is not None
    cids = [c["controlId"] for c in first["controls"]]
    assert cids == list(col_map.values()), cids
    print(f"✓ 3 明细模式：读到 {n} 行，首行 key={first['key']!r}，"
          f"字段={cids}")
    print("    ", msg, "| 映射:", col_map)
finally:
    mingdao_push.make_client = orig

# ---------------- 3b. 公式列要跳过（不能当空行，也不能传公式串）
fake3b = FakeMd()
orig = patch(fake3b)
try:
    cfg3b = {
        "worksheet_id": "wsA", "key_control_id": "c_0",
        "mode": "detail",
        "detail": {"sheet": SHEET, "start_row": 2,
                   "col_map": {hdr[0]: "c_formula", data_cols[0]: "c_0"}},
    }
    logs = []
    mingdao_push.push(cfg3b, OUT, log=logs.append)
    assert fake3b.rows and len(fake3b.rows) == 2, len(fake3b.rows)
    cids = [c["controlId"] for c in fake3b.rows[0]["controls"]]
    assert cids == ["c_0"], cids          # 公式列被剔除
    # 公式列一个字都没读到 → 必须明确提示（用户才知道为什么那几个字段是空的）
    assert any("一行值都没读到" in m for m in logs), logs
    print(f"✓ 3b 公式列自动跳过，仍读到 {len(fake3b.rows)} 行数据，且提示了原因")
    assert _ensure_calls, "上传前应先调 ensure_cached_values 补公式缓存值"
    print(f"✓ 3c 上传前会尝试补公式计算结果（ensure 调用 {len(_ensure_calls)} 次）")
finally:
    mingdao_push.make_client = orig

# ---------------- 4. 缺列要报清楚
orig = patch(FakeMd())
try:
    try:
        mingdao_push.read_detail_rows(OUT, SHEET, 2, {"不存在的列名": "x"},
                                      log=lambda *a: None)
    except MingdaoError as e:
        assert "找不到这些列" in str(e)
        print("✓ 4 列名不存在时报错清晰:", str(e)[:60])
    else:
        raise AssertionError("应报错")
finally:
    mingdao_push.make_client = orig

# ---------------- 5. 没配字段直接拦
try:
    mingdao_push.push_summary({"worksheet_id": "wsA"}, OUT,
                              log=lambda *a: None)
except MingdaoError as e:
    print("✓ 5 未配字段被拦下:", str(e)[:50])
else:
    raise AssertionError("应报错")

print("\nALL MINGDAO PUSH TESTS PASSED")
