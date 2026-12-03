# -*- coding: utf-8 -*-
"""发群文件里「用静态表替代带公式的原表」+ 静态化只做一次。

需求原话：
  「是不是可以在发送微信的时候直接选择静态表 sheet 就行，有公式的是不是
    可以不要，因为本身数据是等于重复的，在微信发送里选择发送 sheet 那里，
    增加开关，保留静态表」

要验证：
  1. 开关开着：成品表里同时有「X / X_静态」时，发出去的那份只留 X_静态；
  2. 开关关掉：仍是老行为（整本原表照发）；
  3. 精选表模式：勾了 X 也自动换成 X_静态（勾错了也不怕）；
  4. 没有静态表时：一点不影响，照旧发原表；
  5. 静态化在流水线里做一次，上传时 ensure() 命中缓存，不会重算第二遍。

跑法：python test_send_static.py
"""
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.getcwd())

import openpyxl

import send_book
import sheet_static
import xlsx_recalc

FAILED = []
TMP = tempfile.mkdtemp(prefix="qlss_")

GOOD_VALUES = [[24, 3], ["区县", "维护站"],
               ["长安区", "站1"], ["未央区", "站2"], ["碑林区", "站3"]]


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def make_book(path, with_static=True):
    """成品表：普通表 + 动态表（一格 LET 公式）+ 它的静态副本。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "全量工单"
    ws["A1"], ws["B1"] = "工单编号", "区县"
    for i in range(3):
        ws.cell(row=i + 2, column=1, value=f"WO{i}")
        ws.cell(row=i + 2, column=2, value="长安区")
    dyn = wb.create_sheet("超五天")
    dyn["A1"], dyn["B1"] = 24, 3
    dyn["A2"], dyn["B2"] = "区县", "维护站"
    dyn["A3"] = "=_xlfn.LET(x,1,x)"          # 真实文件里只有这一格有值
    if with_static:
        st = wb.create_sheet("超五天_静态")
        st["A1"], st["B1"] = 24, 3
        st["A2"], st["B2"] = "区县", "维护站"
        for i, (a, b) in enumerate([("长安区", "站1"), ("未央区", "站2")]):
            st.cell(row=3 + i, column=1, value=a)
            st.cell(row=3 + i, column=2, value=b)
    tb = wb.create_sheet("通报")
    tb["A1"] = "通报"
    out = os.path.join(TMP, path)
    wb.save(out)
    wb.close()
    return out


print("1) 开关开着：发送版只留静态表，去掉带公式的原表")
src = make_book("成品1.xlsx")
dst, tmps = send_book.prepare(
    src, {"mode": "original", "static_only": True}, log=lambda s: None)
names = send_book.list_sheets(dst)
chk("生成了发送版（不是原文件）", dst != src, dst)
chk("静态表在", "超五天_静态" in names, names)
chk("带公式的原表被去掉", "超五天" not in names, names)
chk("别的 sheet 一张没少", set(names) == {"全量工单", "超五天_静态", "通报"}, names)
chk("原文件没被动", set(send_book.list_sheets(src))
    == {"全量工单", "超五天", "超五天_静态", "通报"}, send_book.list_sheets(src))
send_book.cleanup(tmps)

print("2) 开关关掉：老行为，整本原表照发")
dst2, tmps2 = send_book.prepare(
    src, {"mode": "original", "static_only": False}, log=lambda s: None)
chk("就是原文件本身", dst2 == src, dst2)
chk("什么都没生成", tmps2 == [], tmps2)

print("3) 精选表模式：勾了原表也自动换成静态表")
dst3, tmps3 = send_book.prepare(
    src, {"mode": "picked", "sheets": ["超五天", "通报"],
          "static_only": True}, log=lambda s: None)
n3 = send_book.list_sheets(dst3)
chk("只留两张", len(n3) == 2, n3)
chk("原表换成了静态表", n3 == ["超五天_静态", "通报"], n3)
send_book.cleanup(tmps3)

print("4) 精选表里两张都勾了 → 只剩一份（不重复）")
dst4, tmps4 = send_book.prepare(
    src, {"mode": "picked", "sheets": ["超五天", "超五天_静态", "通报"],
          "static_only": True}, log=lambda s: None)
n4 = send_book.list_sheets(dst4)
chk("静态表只出现一次", n4 == ["超五天_静态", "通报"], n4)
send_book.cleanup(tmps4)

print("5) 精选表模式 + 开关关掉：勾谁发谁（值化）")
dst5, tmps5 = send_book.prepare(
    src, {"mode": "picked", "sheets": ["超五天", "通报"],
          "static_only": False}, log=lambda s: None)
chk("按勾选给（不替换）", send_book.list_sheets(dst5) == ["超五天", "通报"],
    send_book.list_sheets(dst5))
send_book.cleanup(tmps5)

print("6) 没有静态表的表：开关开着也照旧")
plain = make_book("成品2.xlsx", with_static=False)
dst6, tmps6 = send_book.prepare(
    plain, {"mode": "original", "static_only": True}, log=lambda s: None)
chk("一张静态表都没有 → 原样发", dst6 == plain, dst6)
chk("没白生成文件", tmps6 == [], tmps6)

print("7) 静态化只做一次（流水线做过，上传再调命中缓存）")
path = make_book("成品3.xlsx", with_static=False)
cfg = {"mingdao": {"push_enabled": True, "uploads": [
        {"name": "装机", "enabled": True, "sheet": "超五天",
         "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                     "detail": {"sheet": "超五天", "col_map": {"区县": "c1"}}}}]},
       "template": {"sheets": [{"sheet": "超五天"}], "freeze_values": False}}
calls = []


def fake_prep(p, log=print, read_sheets=None, values_out=None, **kw):
    calls.append({"sheets": list(read_sheets or []),
                  "force": kw.get("force")})
    if values_out is not None:
        for s in (read_sheets or []):
            values_out[s] = [list(r) for r in GOOD_VALUES]
    return True, "", p          # 就地重算，不产生副本


_real_prep = xlsx_recalc.prepare_cached
xlsx_recalc.prepare_cached = fake_prep
try:
    done, failed = sheet_static.ensure(cfg, path, log=lambda s: None)
    chk("第一次：生成了静态表", done.get("超五天") == "超五天_静态", done)
    chk("第一次：没失败", failed == {}, failed)
    chk("真的重算了一次", len(calls) == 1, calls)
    chk("第一次要求 force（动态表不能吃旧值）",
          calls and calls[0]["force"] is True, calls)
    chk("成品文件里带上了静态表",
          "超五天_静态" in send_book.list_sheets(path),
          send_book.list_sheets(path))

    done2, failed2 = sheet_static.ensure(cfg, path, log=lambda s: None)
    chk("第二次：还是同一份结果", done2 == done, done2)
    chk("第二次：没有再重算（走缓存）", len(calls) == 1, calls)

    # 上传那边真的会拿到静态表
    import mingdao_push as mp
    seen = []
    mp.push = lambda md, f, log=print, cached=None: (
        seen.append((md.get("detail") or {}).get("sheet")) or "ok")
    mp.push_uploads(cfg, path, log=lambda s: None)
    chk("上传读的是静态表", seen == ["超五天_静态"], seen)

    dst7, tmps7 = send_book.prepare(
        path, {"mode": "original", "static_only": True}, log=lambda s: None)
    n7 = send_book.list_sheets(dst7)
    chk("同一份文件发群：只发静态表",
          "超五天_静态" in n7 and "超五天" not in n7, n7)
    send_book.cleanup(tmps7)
finally:
    xlsx_recalc.prepare_cached = _real_prep

print("8) 只发群、不上传的表：精选表勾了动态表也会补一张静态表")
path8 = make_book("成品4.xlsx", with_static=False)
calls.clear()
cfg8 = {"mingdao": {"push_enabled": True, "uploads": []},
        "send_book": {"mode": "picked", "sheets": ["超五天"], "static_only": True},
        "template": {"sheets": [{"sheet": "超五天"}], "freeze_values": False}}
xlsx_recalc.prepare_cached = fake_prep
try:
    done8, failed8 = sheet_static.ensure(cfg8, path8, log=lambda s: None)
    chk("发送配置带动了静态化", done8.get("超五天") == "超五天_静态", done8)
    chk("重算了一次", len(calls) == 1, calls)
    n8 = send_book.list_sheets(path8)
    chk("成品文件里带上了", "超五天_静态" in n8, n8)
    dst8, tmps8 = send_book.prepare(
        path8, cfg8["send_book"], log=lambda s: None)
    chk("发群的那份就是静态表", send_book.list_sheets(dst8) == ["超五天_静态"],
        send_book.list_sheets(dst8))
    send_book.cleanup(tmps8)

    # 开关关掉 / 发原表模式：不该白算一遍
    path9 = make_book("成品5.xlsx", with_static=False)
    calls.clear()
    done9, _ = sheet_static.ensure(
        {"mingdao": {"push_enabled": True, "uploads": []},
         "send_book": {"mode": "original", "static_only": True}},
        path9, log=lambda s: None)
    chk("发原表模式：不生成", done9 == {} and not calls, (done9, calls))
    path10 = make_book("成品6.xlsx", with_static=False)
    calls.clear()
    done10, _ = sheet_static.ensure(
        {"mingdao": {"push_enabled": True, "uploads": []},
         "send_book": {"mode": "picked", "sheets": ["超五天"],
                       "static_only": False}},
        path10, log=lambda s: None)
    chk("开关关掉：不生成", done10 == {} and not calls, (done10, calls))
finally:
    xlsx_recalc.prepare_cached = _real_prep

print()
if FAILED:
    print(f"❌ {len(FAILED)} 项没通过：" + "、".join(FAILED))
    sys.exit(1)
print("✅ 全部通过")
