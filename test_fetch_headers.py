# -*- coding: utf-8 -*-
"""请求头自检：EOMS 网关要的 app_key / app_secret / method / v。

真实踩过的坑：把 app_key 的**值**当成「参数名」填进表格，请求头变成

    {"00000000-0000-0000-0000-000000000000": "test-secret-not-real"}

接口照样 HTTP 200，body 是 {"code":..,"message":"请求失败"}，从前一律报
「没找到数据行」，用户只能去猜。这里测三件事：

  1. 「app_key: 7b2e…」整行粘进参数名列 → 自动拆开（请求头专用）
  2. 参数名其实是值 → 发之前就说清楚，并给出四行正确的样子
  3. 报错文本里带上这段自检（否则还是白说）

    python test_fetch_headers.py
"""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_json

PASS, FAIL = 0, 0
URL = "http://eoms.example.com:11081/ServiceOpenFrame/gate"
GUID = "11111111-2222-3333-4444-555555555555"
SECRET = "test-secret-not-real"

BODY = {"start": "0", "limit": "20", "reportId": "20140910021531970",
        "city_name,=": "青岛", "form_state,in": "运行中",
        "ywsl_time": "2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/"}


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


def mk(headers, body=None):
    return {"name": "测试表", "url": URL, "method": "POST",
            "body_mode": "json", "headers": headers,
            "body": json.dumps(body or BODY, ensure_ascii=False)}


def t_split():
    print("1) 「参数名: 值」整行粘错 → 就地拆开")
    k, v = fetch_json._split_kv("app_key: " + GUID, "")
    check("冒号拆开", (k, v) == ("app_key", GUID), (k, v))
    k, v = fetch_json._split_kv("app_secret=" + SECRET, "")
    check("等号拆开", (k, v) == ("app_secret", SECRET), (k, v))
    k, v = fetch_json._split_kv("app_key：" + GUID, "")     # 全角冒号
    check("全角冒号也认", (k, v) == ("app_key", GUID), (k, v))
    k, v = fetch_json._split_kv("app_key", "已经有值")
    check("值那列有东西时不覆盖", (k, v) == ("app_key", "已经有值"), (k, v))
    k, v = fetch_json._split_kv("city_name,=", "")
    check("EOMS 那种带逗号等号的键不动", (k, v) == ("city_name,=", ""), (k, v))
    k, v = fetch_json._split_kv("v", "")
    check("普通键不动", (k, v) == ("v", ""), (k, v))

    it = fetch_json.norm_item(mk([
        {"key": "app_key: " + GUID, "value": ""},
        {"key": "v", "value": "2"},
    ]))
    check("norm_item 对请求头拆了",
          [h["key"] for h in it["headers"]] == ["app_key", "v"],
          it["headers"])
    check("值也带上了", it["headers"][0]["value"] == GUID)

    it2 = fetch_json.norm_item({
        "url": URL, "params": [{"key": "city_name,=", "value": "青岛"}],
        "body": ""})
    check("params 不拆（表单模式的键可能真带等号）",
          it2["params"][0]["key"] == "city_name,=", it2["params"])


def t_check():
    print("2) 发请求前的自检")
    heads, notes = fetch_json.check_headers(mk([
        {"key": GUID, "value": SECRET}]))
    check("认得出「参数名填成了值」",
          any("参数名」填成了值" in s for s in notes), notes)
    check("顺带说四行该长什么样",
          any("app_key / app_secret / method / v" in s for s in notes), notes)

    good = [{"key": "app_key", "value": GUID},
            {"key": "app_secret", "value": SECRET},
            {"key": "method", "value": "eoms.report.platformkpi"},
            {"key": "v", "value": "2"}]
    heads, notes = fetch_json.check_headers(mk(good))
    check("四个都齐了不啰嗦", notes == [], notes)
    check("请求头原样带出来",
          heads.get("method") == "eoms.report.platformkpi", heads)

    heads, notes = fetch_json.check_headers(mk(good[:1]))
    check("缺三个要说缺哪几个",
          any("缺了" in s and "method" in s for s in notes), notes)

    heads, notes = fetch_json.check_headers(mk(
        [{"key": "Content-Type", "value": "application/json"}]))
    check("只有一个 Content-Type 也算缺公共头",
          any("缺了" in s for s in notes), notes)

    it = mk(good)
    it["url"] = "http://127.0.0.1:18101/normal"
    heads, notes = fetch_json.check_headers(it)
    check("不是网关地址就不套网关规则", notes == [], notes)

    heads, notes = fetch_json.check_headers(mk([
        {"key": "app_key", "value": GUID}, {"key": "v", "value": "2"}]))
    check("缺两个就提醒（不要求四行都齐）",
          any("缺了" in s for s in notes), notes)

    heads, notes = fetch_json.check_headers(mk([
        {"key": "app_key", "value": GUID},
        {"key": "app_secret", "value": SECRET},
        {"key": "method", "value": "m"}, {"key": "v", "value": "2"},
        {"key": "Authorization", "value": "Bearer abc123def456"}]))
    check("Authorization 这种正常头不误报", notes == [], notes)


def t_preview():
    print("3) 预览请求里就带警告")
    txt = fetch_json.preview(mk([{"key": GUID, "value": SECRET}]))
    check("预览里有 ⚠ 行", "⚠ 请求头的「参数名」填成了值" in txt, txt)
    check("预览照样打印请求头", "请求头: {" in txt, txt[:200])


def t_error():
    print("4) 失败时把自检塞进报错")
    payload = {"code": 1, "message": "请求失败",
               "ResultInfo": "", "Result": None, "status": 0}
    txt = fetch_json.no_rows_text(mk([{"key": GUID, "value": SECRET}]),
                                  payload)
    check("还是先说没找到数据行", "没找到数据行" in txt)
    check("接口那句原话还在", "message = 请求失败" in txt, txt)
    check("带上了请求头自检", "请求头的「参数名」填成了值" in txt, txt)
    check("结论改成先改请求头",
          "先把上面说的请求头补齐" in txt, txt)
    check("不会误导去改数据行路径",
          "改「数据行路径」" not in txt, txt)

    txt2 = fetch_json.no_rows_text(mk([
        {"key": "app_key", "value": GUID},
        {"key": "app_secret", "value": SECRET},
        {"key": "method", "value": "eoms.report.platformkpi"},
        {"key": "v", "value": "2"}]), payload)
    check("请求头没问题时还是给结构建议",
          "先把上面说的请求头补齐" not in txt2, txt2)
    check("接口只丢一句「请求失败」→ 指到鉴权/参数",
          "核对请求头" in txt2, txt2)

    # 接口明确说参数不对时，别扯鉴权
    txt3 = fetch_json.no_rows_text(mk([
        {"key": "app_key", "value": GUID},
        {"key": "app_secret", "value": SECRET},
        {"key": "method", "value": "m"}, {"key": "v", "value": "2"}]),
        {"code": 0, "msg": "参数 ywsl_time 格式不正确"})
    check("参数错误时不甩锅给鉴权",
          "核对请求头" not in txt3 and "先把请求体改对" in txt3, txt3)
    check("响应原文能看到那句话", "ywsl_time 格式不正确" in txt3, txt3)


def t_merge_notes():
    print("5) 批量跑也会先喊一声")
    logs = []
    got = fetch_json.run_item(mk([{"key": GUID, "value": SECRET}]),
                             save_dir=os.path.abspath("_tmp_fh"),
                             log=logs.append)
    check("run_item 不抛异常", isinstance(got, dict), got)
    check("日志里有 ⚠ 自检", any("⚠ " in s for s in logs), logs[:3])


def t_diag():
    print("6) 失败现场存档（内网发不出来时，靠这个 txt 讲清楚）")
    import shutil
    import tempfile

    d = os.path.join(tempfile.gettempdir(), "_diag_test")
    shutil.rmtree(d, ignore_errors=True)
    os.environ["AUTOSEND_DIAG_DIR"] = d
    try:
        it = mk([{"key": GUID, "value": SECRET}])
        payload = {"code": 1, "message": "请求失败", "ResultInfo": "",
                   "Result": None, "status": 0}
        path = fetch_json.save_diag(it, payload=payload, error="没找到数据行")
        check("文件写出来了", bool(path) and os.path.exists(path), path)
        body = open(path, encoding="utf-8-sig").read()
        check("有请求行", "POST http://eoms.example.com:11081/ServiceOpenFrame/gate" in body)
        check("请求头打码", SECRET not in body and "…" in body, body[:400])
        check("参数名（=诊断重点）整条留着", GUID in body)
        check("有展开后的请求体", '"ywsl_time"' in body, body[:600])
        check("有响应原文", "请求失败" in body)
        check("有解析设置", "数据行路径：data.root" in body, body[-300:])
        check("有自检结论", "参数名」填成了值" in body, body[-600:])

        e = fetch_json.FetchError("接口返回 500：xxx", text="raw-500",
                                  status=500)
        check("FetchError 带得住原文", e.text == "raw-500" and e.status == 500)
        path2 = fetch_json.save_diag(it, text=e.text, status=e.status,
                                    error=str(e), kind="试抓失败")
        body2 = open(path2, encoding="utf-8-sig").read()
        check("非 200 也存得下来",
              "状态码：500" in body2 and "raw-500" in body2, body2[-300:])
        check("文件名标了类型", os.path.basename(path2).startswith("试抓失败_"))
        check("diag_line 是给人看的一句",
              "诊断文件" in fetch_json.diag_line(path2))
    finally:
        os.environ.pop("AUTOSEND_DIAG_DIR", None)
        shutil.rmtree(d, ignore_errors=True)


def t_eoms_codes():
    """网关错误码得翻成人话：api_not_exist = 请求头 method 没给。"""
    print("\n网关错误码 → 人话")
    bad = {"code": "-1", "message": "请求失败", "ResultInfo": "api_not_exist",
           "Result": "-1102", "status": -1}
    hint, fix = fetch_json.eoms_hint(bad)
    check("api_not_exist 说得清是 method 的事",
          "method" in hint and "api_not_exist" in hint, hint)
    check("给出了下一步", "method" in fix, fix)

    txt = fetch_json.no_rows_text(mk([]), bad)
    check("报错文本里带这句话", "网关的判断" in txt, txt)
    check("结论仍然指向请求头", "请求头" in txt.split("→")[-1], txt.split("→")[-1])

    ok = {"code": "0", "message": "成功", "ResultInfo": "", "Result": "",
          "status": 0}
    check("正常响应不乱报", fetch_json.eoms_hint(ok) == ("", ""))
    weird = {"message": "请求失败", "ResultInfo": "unknown_thing"}
    check("不认识的码不乱猜", fetch_json.eoms_hint(weird) == ("", ""))
    check("不算 dict 也不炸", fetch_json.eoms_hint("xxx") == ("", ""))


def t_repair():
    """一键修请求头：把填错位置的那行拆成四行，缺的用上次的补。"""
    print("\n一键修请求头")
    pairs = [{"key": GUID, "value": SECRET, "checked": True}]
    new, notes = fetch_json.repair_headers(pairs)
    got = {p["key"]: p["value"] for p in new}
    check("值那行拆成 app_key", got.get("app_key") == GUID, got)
    check("配套密钥给了 app_secret", got.get("app_secret") == SECRET, got)
    check("四行都在（空也占位）",
          [p["key"] for p in new] == ["app_key", "app_secret", "method", "v"],
          [p["key"] for p in new])
    joined = "\n".join(notes)
    check("说明里点出「参数名列填的是值」", "参数名列填的是值" in joined, joined)
    check("说明里提醒 method 还空着", "method 还空着" in joined, joined)
    check("说明里提醒 v 还空着", "v 还空着" in joined, joined)
    check("密钥打了码", SECRET not in joined, joined)

    common = [{"key": "app_key", "value": GUID},
              {"key": "app_secret", "value": SECRET},
              {"key": "method", "value": "eoms.report.platformkpi"},
              {"key": "v", "value": "2"}]
    new2, notes2 = fetch_json.repair_headers(pairs, common)
    got2 = {p["key"]: p["value"] for p in new2}
    check("method 从上次那套补齐",
          got2.get("method") == "eoms.report.platformkpi", got2)
    check("v 从上次那套补齐", got2.get("v") == "2", got2)
    check("补齐时说明会写出来", "补了 method" in "\n".join(notes2),
          "\n".join(notes2))

    good = [{"key": "app_key", "value": GUID},
            {"key": "app_secret", "value": SECRET},
            {"key": "method", "value": "eoms.report.platformkpi"},
            {"key": "v", "value": "2"},
            {"key": "Content-Type", "value": "application/json"}]
    same, notes3 = fetch_json.repair_headers(good)
    check("已经对了就一点不动",
          [(p["key"], p["value"]) for p in same]
          == [(p["key"], p["value"]) for p in good], same)
    check("已经对了不出说明", notes3 == [], notes3)

    mixed = [{"key": "app_key", "value": GUID},
             {"key": "Content-Type", "value": "application/json"},
             {"key": GUID, "value": SECRET}]
    new3, _ = fetch_json.repair_headers(mixed)
    got3 = {p["key"]: p["value"] for p in new3}
    check("别的头留在后面不丢",
          got3.get("Content-Type") == "application/json"
          and new3[-1]["key"] == "Content-Type", [p["key"] for p in new3])
    check("重复的 app_key 不重复加", [p["key"] for p in new3].count("app_key") == 1,
          [p["key"] for p in new3])

    kv = [{"key": "app_key: " + GUID, "value": ""}]
    new4, _ = fetch_json.repair_headers(kv)
    check("整行粘进参数名列也能修",
          {p["key"]: p["value"] for p in new4}.get("app_key") == GUID, new4)


def t_remember():
    """程序设置里记住那套网关参数（新加抓取项时直接带上）。"""
    print("\n记住网关参数")
    import shutil
    import tempfile
    import app_settings

    d = tempfile.mkdtemp(prefix="gate_")
    old = app_settings.SETTINGS_PATH
    app_settings.SETTINGS_PATH = os.path.join(d, "app_settings.json")
    try:
        check("一开始是空的", app_settings.gate_headers() == [])
        ok = app_settings.set_gate_headers([
            {"key": "app_key", "value": GUID},
            {"key": "method", "value": "eoms.report.platformkpi"},
            {"key": GUID, "value": SECRET},          # 填错位置的，别存
            {"key": "v", "value": ""},                # 空值，别存
        ])
        check("存得下去", ok)
        got = {p["key"]: p["value"] for p in app_settings.gate_headers()}
        check("只留填了值的网关参数",
              got == {"app_key": GUID, "method": "eoms.report.platformkpi"}, got)
        check("重新读一遍还在",
              {p["key"]: p["value"] for p in app_settings.gate_headers()} == got)
        check("全空不存", app_settings.set_gate_headers([]) is False)
    finally:
        app_settings.SETTINGS_PATH = old
        shutil.rmtree(d, ignore_errors=True)


def t_typo():
    """拼错的公共参数：methodc / appkey —— 从响应里完全看不出来。"""
    print("\n拼错的公共参数（methodc）")
    it = mk([{"key": "app_key", "value": GUID},
             {"key": "app_secret", "value": SECRET},
             {"key": "methodc", "value": "eoms.report.platformkpi"},
             {"key": "v", "value": "2"}])
    _, notes = fetch_json.check_headers(it)
    txt = "\n".join(notes)
    check("指出 methodc 拼错", "methodc" in txt and "method" in txt, txt)
    check("顺便说缺 method", "缺了：method" in txt, txt)

    only_three = mk([{"key": "app_key", "value": GUID},
                     {"key": "app_secret", "value": SECRET},
                     {"key": "v", "value": "2"}])
    _, n2 = fetch_json.check_headers(only_three)
    check("只少一个 method 也会提醒", "缺了：method" in "\n".join(n2), n2)

    new, rn = fetch_json.repair_headers(it["headers"])
    got = {p["key"]: p["value"] for p in new}
    check("修的时候把值挪到 method",
          got.get("method") == "eoms.report.platformkpi", got)
    check("说明里讲了拼错", "拼错了" in "\n".join(rn), rn)
    check("修完再自检就干净了",
          fetch_json.check_headers(dict(it, headers=new))[1] == [])

    ok_head = {"key": "Content-Type", "value": "application/json"}
    _, n3 = fetch_json.check_headers(mk([ok_head]))
    check("Content-Type 不会被当成拼错",
          "拼错" not in "\n".join(n3), n3)


def main():
    t_split()
    t_check()
    t_preview()
    t_error()
    t_merge_notes()
    t_diag()
    t_eoms_codes()
    t_repair()
    t_remember()
    t_typo()
    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    sys.exit(main())
