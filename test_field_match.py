# -*- coding: utf-8 -*-
"""
表头自动匹配回归：Excel 表头 → 明道云字段。

现场诉求：不想一列一列去下拉里挑明道云字段，Excel 里把表头写成和明道云
一样的名字，点一下就该自动对上。这里钉死匹配规则和边界。

跑法： python test_field_match.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from md_field_match import auto_match, normalize, summarize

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


def F(cid, name, alias=""):
    return {"control_id": cid, "name": name, "alias": alias}


# 模拟一个真实的装机清零工作表
FIELDS = [
    F("c_date", "日期"),
    F("c_area", "区县"),
    F("c_no", "工单编号"),
    F("c_title", "工单标题"),
    F("c_cnt", "工单量"),
    F("c_rate", "超时占比"),
    F("c_owner", "责任人"),
    F("c_uptime", "上报时间"),
]

# ---------------------------------------------------------------- 1. 规范化
print("1) 字段名规范化")
check("全角括号当半角", normalize("工单编号（唯一）") == normalize("工单编号(唯一)"))
check("空格不影响", normalize(" 工 单 编 号 ") == normalize("工单编号"))
check("下划线/连字符忽略", normalize("工单_编号-1") == normalize("工单编号1"))
check("大小写忽略", normalize("WorkOrderNo") == normalize("workorderno"))
check("末尾括号注释被去掉", normalize("工单编号(必填)") == "工单编号")
check("必填星号被去掉", normalize("工单编号*") == "工单编号")

# ---------------------------------------------------------------- 2. 正常匹配
print("2) 同名/含空格/全角 都能直接对上")
res = auto_match(["日期", "区县", "工单编号", "工单量"], FIELDS)
check("四列全匹配上", len(res["matched"]) == 4, str(res["unmatched"]))
check("map 里是 controlId", res["map"]["区县"] == "c_area", str(res["map"]))
check("没有漏网的", res["unmatched"] == [], str(res["unmatched"]))

res2 = auto_match([" 日期 ", "区　县", "工单编号（唯一）"], FIELDS)
# 键用的是 strip 后的原文（col_map 的键必须和成品表表头一模一样，
# read_detail_rows 是按 header[src] 取的）
check("带空格/全角空格/括号注释仍然匹配",
      set(res2["map"]) == {"日期", "区　县", "工单编号（唯一）"},
      str(res2["map"]))
check("首尾空格被去掉，中间全角空格保留",
      " 日期 " not in res2["map"] and "日期" in res2["map"], str(res2["map"]))
check("括号注释按包含关系命中（唯一候选）",
      res2["map"]["工单编号（唯一）"] == "c_no", str(res2["map"]))

# ---------------------------------------------------------------- 3. 别名
print("3) 字段别名也能对上")
res3 = auto_match(["所属区县"], [F("c_area", "区县", alias="所属区县")])
check("别名命中", res3["map"].get("所属区县") == "c_area", str(res3["map"]))

# ---------------------------------------------------------------- 4. 不乱配
print("4) 有歧义时宁可不配，也不瞎配")
res4 = auto_match(["日期"], [F("a", "上报日期"), F("b", "归档日期")])
check("两个候选都含「日期」→ 不自动配", res4["map"] == {}, str(res4["map"]))
check("进了未匹配列表", res4["unmatched"] == ["日期"], str(res4["unmatched"]))

# ---------------------------------------------------------------- 5. 一对一
print("5) 一个字段只被分配一次")
res5 = auto_match(["工单编号", "工单编号2"],
                  [F("c_no", "工单编号")])
check("第一列拿到字段", res5["map"].get("工单编号") == "c_no", str(res5["map"]))
check("第二列不重复占用同一个字段",
      "工单编号2" not in res5["map"], str(res5["map"]))

# ---------------------------------------------------------------- 6. 未匹配/未使用
print("6) 未匹配列和没用到的字段都要报出来")
res6 = auto_match(["区县", "不存在的列"], FIELDS)
check("匹配上的有一列", res6["map"] == {"区县": "c_area"}, str(res6["map"]))
check("未匹配列被列出", res6["unmatched"] == ["不存在的列"], str(res6["unmatched"]))
check("没用到的字段也列出来", len(res6["unused"]) == 7, str(res6["unused"]))

# ---------------------------------------------------------------- 7. 真实场景
print("7) 真实表头一大批")
headers = ["日期", "排名", "区县", "工单编号", "流程分类", "工单标题",
           "归档时间", "超时占比", "工单量", "责任人"]
res7 = auto_match(headers, FIELDS + [F("c_rank", "排名"),
                                    F("c_flow", "流程分类"),
                                    F("c_arch", "归档时间")])
check("全部对上", len(res7["unmatched"]) == 0, str(res7["unmatched"]))
check("对上 10 列", len(res7["map"]) == 10, str(len(res7["map"])))
check("summary 文案可读", "自动匹配" in summarize(res7), summarize(res7))

# ---------------------------------------------------------------- 8. 边界
print("8) 边界输入不炸")
check("空表头", auto_match([], FIELDS)["map"] == {})
check("空字段", auto_match(["日期"], [])["map"] == {})
check("字段没 controlId 会被跳过",
      auto_match(["日期"], [{"name": "日期"}])["map"] == {})
check("表头里有 None/空串不崩",
      auto_match(["", None, "区县"], FIELDS)["map"] == {"区县": "c_area"},
      str(auto_match(["", None, "区县"], FIELDS)["map"]))

print()
if _fail:
    print(f"FIELD MATCH TESTS FAILED（{_fail} 项失败 / {_ok} 项通过）")
    sys.exit(1)
print(f"FIELD MATCH TESTS PASS（{_ok} 项全过）")
