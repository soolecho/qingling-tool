# -*- coding: utf-8 -*-
"""配置差异对比（task_store.diff_cfg / format_diff）—— 排查「配置自己变了」。

跑法：python test_cfg_diff.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import task_store as T

_fail = []


def check(name, ok, got=None):
    print(("  ✔ " if ok else "  ✘ ") + name + ("" if ok else f"  → {got!r}"))
    if not ok:
        _fail.append(name)


def paths(changes):
    return [c[0] for c in changes]


def test_basic():
    print("[基本]")
    check("完全一样 → 无差异",
          T.diff_cfg({"a": 1}, {"a": 1}) == [])
    c = T.diff_cfg({"a": 1}, {"a": 2})
    check("顶层值变了能报出来", paths(c) == ["a"], paths(c))
    check("带旧值新值", c[0][1] == 1 and c[0][2] == 2, c)

    c = T.diff_cfg({"a": {"b": {"c": 1}}}, {"a": {"b": {"c": 2}}})
    check("嵌套路径用点号连", paths(c) == ["a.b.c"], paths(c))

    c = T.diff_cfg({"a": 1}, {"a": 1, "b": 2})
    check("新增的键算差异", "b" in paths(c), paths(c))

    c = T.diff_cfg({"_meta": {"x": 1}}, {"_meta": {"x": 2}})
    check("下划线开头的内部键跳过", c == [], c)


def test_none_empty():
    print("[None 和空串同义]")
    check("None → \"\" 不算改动", T.diff_cfg({"a": None}, {"a": ""}) == [])
    check("\"\" → None 不算改动", T.diff_cfg({"a": ""}, {"a": None}) == [])
    c = T.diff_cfg({"a": False}, {"a": 0})
    check("False → 0 仍算改动（类型不同）", len(c) == 1, c)
    c = T.diff_cfg({"a": "false"}, {"a": False})
    check("字符串 false → 布尔 False 算改动", len(c) == 1, c)


def test_list():
    print("[列表]")
    c = T.diff_cfg({"t": ["08:30"]}, {"t": ["08:30", "17:30"]})
    check("时间点增加", paths(c) == ["t"], paths(c))

    # 同长度的对象列表：逐项递归，路径带名字
    old = {"items": [{"name": "运行工单", "url": "a"},
                     {"name": "当月全量", "url": "b"}]}
    new = {"items": [{"name": "运行工单", "url": "A"},
                     {"name": "当月全量", "url": "b"}]}
    c = T.diff_cfg(old, new)
    check("按名字定位到具体那一项",
          paths(c) == ["items[运行工单].url"], paths(c))
    check("旧值新值正确", (c[0][1], c[0][2]) == ("a", "A"), c)

    # 长度不同 → 整条列表报出来
    old = {"items": [{"name": "a"}]}
    new = {"items": [{"name": "a"}, {"name": "b"}]}
    c = T.diff_cfg(old, new)
    check("长度变了就整条列出", paths(c) == ["items"], paths(c))

    # 空列表 vs 有内容
    c = T.diff_cfg({"uploads": []}, {"uploads": [{"name": "x"}]})
    check("空列表 → 有内容", paths(c) == ["uploads"], paths(c))


def test_format():
    print("[输出成几行字]")
    lines = T.format_diff([("schedule.times", ["08:30"], ["08:30", "17:30"])])
    check("一行一条", len(lines) == 1, lines)
    check("有旧值 → 新值", "08:30" in lines[0] and "→" in lines[0], lines)

    many = [(f"k{i}", i, i + 1) for i in range(30)]
    lines = T.format_diff(many, limit=5)
    check("超出上限只显示 5 条 + 一句汇总", len(lines) == 6, len(lines))
    check("汇总写了还剩多少", "另有 25 处" in lines[-1], lines[-1])

    check("空差异 → 空列表", T.format_diff([]) == [])

    # 长值要截断，别把整段 JSON 糊进日志
    long = "x" * 300
    line = T.format_diff([("a", long, "y")])[0]
    check("长值被截断", len(line) < 150, len(line))


def main():
    test_basic()
    test_none_empty()
    test_list()
    test_format()
    print()
    if _fail:
        print(f"✘ {len(_fail)} 项失败：" + "、".join(_fail))
        return 1
    print("✔ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
