# -*- coding: utf-8 -*-
"""多段上传测试：只重算一次、按段上传、跳过段不传、部分失败要能看见。

不连明道云：push 换成假的，只记录「哪段传到哪个工作表、读的哪份文件」。
跑法：python test_push_stages.py
"""
import os
import sys

sys.path.insert(0, os.getcwd())

import mingdao_push as mp
import xlsx_recalc

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


CALLS = []
PREPARED = []


def fake_push(md_cfg, output_xlsx, log=print, cached=None):
    CALLS.append({
        "ws": md_cfg.get("worksheet_id"),
        "mode": md_cfg.get("mode"),
        "sheet": (md_cfg.get("detail") or {}).get("sheet"),
        "cached": cached,
    })
    if md_cfg.get("worksheet_id") == "boom":
        raise RuntimeError("模拟接口报错")
    return f"ok-{md_cfg.get('worksheet_id')}"


def fake_prepare(path, log=print, **kw):
    PREPARED.append(path)
    return True, "", os.path.join(os.path.dirname(path), "副本.xlsx")


def main():
    cfg = {
        "mingdao": {
            "push_enabled": True, "app_key": "AK", "secret_key": "SK",
            "base_url": "http://x",
            # 新格式：上传目标显式列出来（段只管本地生成）
            "uploads": [
                {"name": "第一段", "enabled": True, "stage": 0, "sheet": "段A",
                 "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                             "detail": {"sheet": "段A"}}},
                {"name": "第二段", "enabled": True, "stage": 1, "sheet": "段B",
                 "mingdao": {"worksheet_id": "ws2", "mode": "detail",
                             "detail": {"sheet": ""}}},
                {"name": "没数据段", "enabled": True, "stage": 2, "sheet": "段C",
                 "mingdao": {"worksheet_id": "ws3", "mode": "detail",
                             "detail": {"sheet": "段C"}}},
                {"name": "没配段", "enabled": True, "stage": 3, "sheet": "段D",
                 "mingdao": {"worksheet_id": "", "mode": "detail"}},
            ],
        },
        "stages": [
            {"name": "第一段", "sheets": [{"sheet": "段A"}],
             "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                         "detail": {"sheet": "段A"}}},
            {"name": "第二段", "sheets": [{"sheet": "段B"}],
             "mingdao": {"worksheet_id": "ws2", "mode": "detail",
                         "detail": {"sheet": ""}}},
            {"name": "没数据段", "sheets": [{"sheet": "段C"}],
             "mingdao": {"worksheet_id": "ws3", "mode": "detail",
                         "detail": {"sheet": "段C"}}},
            {"name": "没配段", "sheets": [{"sheet": "段D"}],
             "mingdao": {"worksheet_id": "", "mode": "detail"}},
        ],
    }
    reps = [
        {"name": "第一段", "skipped": False, "rows": 2},
        {"name": "第二段", "skipped": False, "rows": 3},
        {"name": "没数据段", "skipped": True, "reason": "文件不存在"},
        {"name": "没配段", "skipped": False, "rows": 1},
    ]

    mp.push = fake_push
    xlsx_recalc.prepare_cached = fake_prepare

    lines = []
    txt = mp.push_stages(cfg, "C:/tmp/成品.xlsx", reps, log=lines.append)
    chk("只上传了有数据且有目标的 2 段", len(CALLS) == 2, CALLS)
    chk("第一段传到 ws1", CALLS and CALLS[0]["ws"] == "ws1", CALLS)
    chk("第二段传到 ws2", len(CALLS) > 1 and CALLS[1]["ws"] == "ws2", CALLS)
    chk("公式重算只做了一次", len(PREPARED) == 1, PREPARED)
    chk("各段共用同一份副本",
        len(CALLS) == 2
        and os.path.normpath(CALLS[0]["cached"]) == os.path.normpath(
            CALLS[1]["cached"] or ""), CALLS)
    chk("明细 sheet 空时用该段第一个 sheet",
        len(CALLS) > 1 and CALLS[1]["sheet"] == "段B", CALLS)
    chk("跳过的段有日志说明",
        any("文件不存在" in x for x in lines),
        [x for x in lines if "不上传" in x])
    chk("没配目标的段有日志说明",
        any("没有配明道云目标工作表" in x for x in lines), lines)
    chk("返回文本里带上两段的结果",
        "第一段" in txt and "第二段" in txt and "ok-ws1" in txt, txt)

    print("2) 某段接口报错：其他段照常，失败要写在结果里")
    CALLS.clear()
    PREPARED.clear()
    cfg2 = {
        "mingdao": {"push_enabled": True, "app_key": "AK", "secret_key": "SK"},
        "stages": [
            {"name": "好段", "sheets": [{"sheet": "段A"}],
             "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                         "detail": {"sheet": "段A"}}},
            {"name": "坏段", "sheets": [{"sheet": "段B"}],
             "mingdao": {"worksheet_id": "boom", "mode": "detail",
                         "detail": {"sheet": "段B"}}},
        ],
    }
    txt2 = mp.push_stages(cfg2, "C:/tmp/成品.xlsx",
                          [{"skipped": False}, {"skipped": False}],
                          log=lambda *_: None)
    chk("好段的结果还在", "ok-ws1" in txt2, txt2)
    chk("坏段的失败被标出来", "失败" in txt2 and "坏段" in txt2, txt2)

    print("3) 全部失败 → 抛异常")
    cfg3 = {
        "mingdao": {"push_enabled": True, "app_key": "AK", "secret_key": "SK"},
        "stages": [{"name": "坏段", "sheets": [{"sheet": "段A"}],
                    "mingdao": {"worksheet_id": "boom", "mode": "detail",
                                "detail": {"sheet": "段A"}}}],
    }
    try:
        mp.push_stages(cfg3, "C:/tmp/成品.xlsx", [{"skipped": False}],
                       log=lambda *_: None)
        chk("应当抛异常", False, "没抛")
    except Exception as e:
        chk("抛出了 MingdaoError", isinstance(e, mp.MingdaoError), type(e))

    print("4) 总开关关掉 → 一个都不传")
    CALLS.clear()
    cfg4 = {"mingdao": {"push_enabled": False}, "stages": cfg["stages"]}
    txt4 = mp.push_stages(cfg4, "C:/tmp/成品.xlsx", reps, log=lambda *_: None)
    chk("没有调用上传", CALLS == [], CALLS)
    chk("提示是关闭状态", "关闭" in txt4, txt4)

    print("5) 老配置（没有 stages）走单段")
    CALLS.clear()
    PREPARED.clear()
    cfg5 = {"mingdao": {"push_enabled": True, "app_key": "AK",
                        "secret_key": "SK", "worksheet_id": "ws_old",
                        "mode": "detail",
                        "detail": {"sheet": "测试表", "col_map": {}}},
            "zip": {"path": "x.csv"}, "template": {"sheets": [{"sheet": "测试表"}]}}
    mp.push_stages(cfg5, "C:/tmp/成品.xlsx", None, log=lambda *_: None)
    chk("单段也能传", len(CALLS) == 1 and CALLS[0]["ws"] == "ws_old", CALLS)

    print()
    if FAILED:
        print(f"FAILED {len(FAILED)}: " + "、".join(FAILED))
        return 1
    print("PUSH STAGES TESTS PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
