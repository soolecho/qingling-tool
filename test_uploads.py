# -*- coding: utf-8 -*-
"""上传目标（upload targets）测试。

核心诉求：同一份本地 sheet 要传到两张不同的明道云表、各用各的比对，
不应该为此把整个数据段（源文件/筛选/映射）复制一遍。

跑法：python test_uploads.py
"""
import os
import sys

sys.path.insert(0, os.getcwd())

import stages
import mingdao_push as mp
import xlsx_recalc

FAILED = []
CALLS = []
PREPARED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def fake_push(md_cfg, output_xlsx, log=print, cached=None):
    CALLS.append({
        "ws": md_cfg.get("worksheet_id"),
        "mode": md_cfg.get("mode"),
        "sheet": (md_cfg.get("detail") or {}).get("sheet"),
        "key": md_cfg.get("key_control_id"),
        "cached": cached,
    })
    return f"ok-{md_cfg.get('worksheet_id')}"


def fake_prepare(path, log=print, **kw):
    PREPARED.append(path)
    return True, "", os.path.join(os.path.dirname(path), "副本.xlsx")


SHEETS = ["全量工单", "通报"]


def fake_load(path, **kw):
    class W:
        sheetnames = list(SHEETS)
        def close(self):
            pass
    return W()


mp.push = fake_push
xlsx_recalc.prepare_cached = fake_prepare
import openpyxl
openpyxl.load_workbook = fake_load

OUT = os.path.join(os.getcwd(), "tmp_out.xlsx")
open(OUT, "w").close()

print("1) 老配置（没有 uploads）：一段一个目标，行为和以前一样")
old = {
    "mingdao": {"push_enabled": True, "app_key": "AK", "base_url": "http://x"},
    "stages": [
        {"name": "第一段", "sheets": [{"sheet": "全量工单"}],
         "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                     "detail": {"sheet": "全量工单"}}},
        {"name": "第二段", "sheets": [{"sheet": "通报"}],
         "mingdao": {"worksheet_id": "ws2", "mode": "detail",
                     "detail": {"sheet": ""}}},
    ],
}
ups = stages.normalize_uploads(old)
chk("还原成 2 个目标", len(ups) == 2, len(ups))
chk("名字沿用段名", [u["name"] for u in ups] == ["第一段", "第二段"],
    ups)
chk("第二段 sheet 空 → 用段写入的第一张", ups[1]["sheet"] == "通报",
    ups[1]["sheet"])
chk("stage 指向对应段", [u["stage"] for u in ups] == [0, 1], ups)

print("2) 一个段挂两个目标（同一张 sheet 传两张明道云表）")
cfg = {
    "mingdao": {
        "push_enabled": True, "app_key": "AK", "secret_key": "SK",
        "base_url": "http://x",
        "uploads": [
            {"name": "装机反馈", "enabled": True, "stage": 0,
             "sheet": "全量工单",
             "mingdao": {"worksheet_id": "wsA", "mode": "detail",
                         "key_control_id": "工单编号",
                         "detail": {"sheet": "全量工单"}}},
            {"name": "超时台账", "enabled": True, "stage": 0,
             "sheet": "全量工单",
             "mingdao": {"worksheet_id": "wsB", "mode": "detail",
                         "key_control_id": "宽带账号",
                         "detail": {"sheet": "全量工单"}}},
        ],
    },
    "stages": [{"name": "全量工单", "sheets": [{"sheet": "全量工单"}],
                "mingdao": {"worksheet_id": "wsA", "mode": "detail"}}],
}
CALLS.clear(); PREPARED.clear()
msg = mp.push_uploads(cfg, OUT, stage_reports=[{"skipped": False}],
                      log=lambda *a: None)
chk("两个目标都传了", len(CALLS) == 2, CALLS)
chk("传的是两张不同的表", [c["ws"] for c in CALLS] == ["wsA", "wsB"], CALLS)
chk("各用各的比对字段",
    [c["key"] for c in CALLS] == ["工单编号", "宽带账号"], CALLS)
chk("读的是同一张本地 sheet",
    all(c["sheet"] == "全量工单" for c in CALLS), CALLS)
chk("公式重算只做了一次", len(PREPARED) == 1, PREPARED)
chk("结果里有每个目标的名字",
    "装机反馈" in str(msg) and "超时台账" in str(msg), msg)

print("3) 关闭某个目标：只传另一个")
cfg["mingdao"]["uploads"][1]["enabled"] = False
CALLS.clear()
mp.push_uploads(cfg, OUT, stage_reports=[{"skipped": False}],
                log=lambda *a: None)
chk("只传了启用的那个", [c["ws"] for c in CALLS] == ["wsA"], CALLS)

print("4) 数据段没生成 → 成品里没这张 sheet → 目标跳过（不算失败）")
CALLS.clear()
SHEETS[:] = ["通报"]          # 模拟「全量工单」那段本次没产出
msg = mp.push_uploads(cfg, OUT, stage_reports=[{"skipped": True,
                                               "reason": "文件没找到"},
                                              {"skipped": False}],
                      log=lambda *a: None)
chk("没有上传任何东西", CALLS == [], CALLS)
chk("说明里点了 sheet 和数据段",
    "全量工单" in str(msg) and "没生成" in str(msg), msg)

print("4b) 一个目标读的 sheet 还在 → 照传（两个段只用一个目标）")
CALLS.clear()
SHEETS[:] = ["全量工单", "通报"]
LOGS = []
mp.push_uploads(cfg, OUT, stage_reports=[{"skipped": True},
                                        {"skipped": False}],
                log=lambda m: LOGS.append(str(m)))
chk("还是传了", [c["ws"] for c in CALLS] == ["wsA"], CALLS)

print("5) sheet 名写错要立刻报错（否则会传一版空数据上去）")
bad = {
    "mingdao": {"push_enabled": True, "uploads": [
        {"name": "写错表", "enabled": True, "stage": 0, "sheet": "不存在的表",
         "mingdao": {"worksheet_id": "wsA", "mode": "detail"}}]},
    "stages": [{"name": "s", "sheets": [{"sheet": "全量工单"}],
                "mingdao": {"worksheet_id": "wsA"}}],
}
try:
    mp.push_uploads(bad, OUT, stage_reports=[{"skipped": False}],
                    log=lambda *a: None)
    chk("应该报错", False, "没抛异常")
except mp.MingdaoError as e:
    chk("报错里点出了 sheet 名和可用的表",
        "不存在的表" in str(e) and "全量工单" in str(e), e)

print("6) 传了但一个目标都没配工作表 → 要说清楚，不能装作传过")
empty = {
    "mingdao": {"push_enabled": True, "uploads": [
        {"name": "没配表", "enabled": True, "stage": 0, "sheet": "全量工单",
         "mingdao": {"worksheet_id": ""}}]},
    "stages": [{"name": "s", "sheets": [{"sheet": "全量工单"}],
                "mingdao": {"worksheet_id": ""}}],
}
try:
    mp.push_uploads(empty, OUT, stage_reports=[{"skipped": False}],
                    log=lambda *a: None)
    chk("应该报错", False, "没抛异常")
except mp.MingdaoError as e:
    chk("提示里带目标名", "没配表" in str(e), e)

print("7) 总开关关掉 → 直接不上传")
off = dict(cfg)
off["mingdao"] = dict(cfg["mingdao"], push_enabled=False)
CALLS.clear()
msg = mp.push_uploads(off, OUT, stage_reports=[{"skipped": False}],
                      log=lambda *a: None)
chk("一条都没传", CALLS == [], CALLS)
chk("说明了原因", "关闭" in str(msg), msg)

try:
    os.remove(OUT)
except OSError:
    pass

print(f"\n{'全部通过' if not FAILED else '失败 ' + str(len(FAILED)) + ' 项'}")
sys.exit(1 if FAILED else 0)
