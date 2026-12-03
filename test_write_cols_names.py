# -*- coding: utf-8 -*-
"""「写入列」按列名取列的回归测试。

背景：写入列原来写的是列字母（``B,C,M,O,Q,AK,AM``），指的是**源表位置** ——
导出表首列多个「序号」就整体错位一格，而配置里看不出 M 是哪个字段。
改成列名（界面「选…」从模板表头勾）之后：

  · 源表挪列、多一列「序号」，写入结果不变；
  · 重名列（同一表头出现两次）用 ``列名#2`` 钉「第几个」，不会取到另一列；
  · 老配置里的列字母写法必须继续能用（不能把现有任务搞坏）。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pandas as pd

from pipeline import _norm_write_columns

FAILS = []


def check(name, cond, extra=""):
    print(("  OK   " if cond else "  FAIL ") + name + (f"  {extra}" if extra else ""))
    if not cond:
        FAILS.append(name)


def quiet(*_a, **_k):
    pass


def df_of(cols):
    return pd.DataFrame([[None] * len(cols)], columns=cols)


BASE = ["工单编号", "主题", "区县", "所属小区", "归属网格名称", "工单状态", "当前环节"]


def test_names_follow_order_not_position():
    """纯列名：源表打乱顺序也照样取到对应的列。"""
    df = df_of(["当前环节", "工单状态", "工单编号", "主题", "区县", "所属小区",
                "归属网格名称"])
    got = _norm_write_columns(df, ["工单编号", "主题", "区县"], log=quiet)
    check("列名：按名字取，不看位置", got == ["工单编号", "主题", "区县"], got)


def test_serial_column_does_not_shift():
    """源表最前面多一列「序号」——列字母会指错，列名不会。"""
    plain = df_of(BASE)
    with_serial = df_of(["序号"] + BASE)

    # 13 列（序号 + 12 个数据列）时 M 才存在：
    wide = df_of(["序号"] + BASE + ["a", "b", "c", "d", "e"])
    as_letters = _norm_write_columns(wide, ["B", "C", "M"], log=quiet)
    check("列字母：有序号时 M 指到了第 13 列（不是想要的区县）",
          as_letters == ["工单编号", "主题", "e"], as_letters)

    as_names = _norm_write_columns(with_serial, BASE[:3], log=quiet)
    check("列名：有序号也只取该字段", as_names == BASE[:3], as_names)

    check("列名：有没有序号，结果完全一样",
          as_names == _norm_write_columns(plain, BASE[:3], log=quiet))


def test_dup_column_by_nth():
    """重名列：``#2`` = 第 2 个同名列（挑对是哪一列，不是写两遍）。"""
    df = df_of(["工单编号", "装维人员姓名", "主题", "装维人员姓名"])
    got = _norm_write_columns(df, ["装维人员姓名#2"], log=quiet)
    check("重名 #2 能取到", got == ["装维人员姓名"], got)
    both = _norm_write_columns(df, ["装维人员姓名#1", "装维人员姓名#2"],
                               log=quiet)
    check("同名列写两遍会并成一列（下游按名字取值，不能有重名）",
          both == ["装维人员姓名"], both)
    one = _norm_write_columns(df, ["装维人员姓名"], log=quiet)
    check("单个重名列仍然只出一个", len(one) == 1, one)


def test_dup_single_token_keeps_leftmost_then_dedup():
    """只写一个重名列 → 取最左那个，重复项被去掉（老行为不能变）。"""
    df = df_of(["工单编号", "工单状态", "主题", "工单状态"])
    got = _norm_write_columns(df, ["工单状态", "工单状态"], log=quiet)
    check("纯重名列只取最左、并去重", got == ["工单状态"], got)


def test_hash_variants():
    """全角 ＃、带空格、#1 都要认。"""
    df = df_of(["工单编号", "工单状态", "主题", "工单状态"])
    for tok in ("工单状态#2", "工单状态＃2", "工单状态 # 2", "工单状态 #2"):
        got = _norm_write_columns(df, [tok], log=quiet)
        check(f"{tok!r} → 第 2 个", got == ["工单状态"], got)


def test_missing_dup_number_returns_none():
    """``#3`` 但只有两个 → 原样留下，交给后面的校验报错。"""
    df = df_of(["工单状态", "工单状态"])
    got = _norm_write_columns(df, ["工单状态#3"], log=quiet)
    check("超出位次不硬凑", got == ["工单状态#3"], got)


def test_real_column_named_with_hash_wins():
    """源表里真有叫「A#2」的列时，按列名优先，别当成位次语法。"""
    df = df_of(["A#2", "A"])
    got = _norm_write_columns(df, ["A#2"], log=quiet)
    check("字面列名优先", got == ["A#2"], got)


def test_exclude_still_works():
    """排除写法（-序号）不受影响。"""
    df = df_of(["序号", "工单编号", "主题"])
    got = _norm_write_columns(df, ["-序号"], log=quiet)
    check("-序号 排除", got == ["工单编号", "主题"], got)

    got2 = _norm_write_columns(df, ["-工单编号#1"], log=quiet)
    check("-列名#N 也能排除", got2 == ["序号", "主题"], got2)


def test_letters_and_names_mixed():
    """混写：列名 + 列字母 + 排除，老配置照旧能跑。"""
    df = df_of(["序号", "工单编号", "主题", "所属工单池"])
    got = _norm_write_columns(df, ["序号", "工单编号", "-序号"], log=quiet)
    check("点了列名再排除其中一个", got == ["工单编号"], got)

    got2 = _norm_write_columns(df, ["工单编号", "C"], log=quiet)
    check("列名 + 列字母混写", got2 == ["工单编号", "主题"], got2)


def test_picker_tokens_roundtrip():
    """界面产出的 token 串（逗号连接）能被解析回同样的列。"""
    df = df_of(["工单编号", "装维人员姓名", "主题", "装维人员姓名"])
    text = "工单编号,装维人员姓名#2,主题"
    toks = [t.strip() for t in text.split(",") if t.strip()]
    got = _norm_write_columns(df, toks, log=quiet)
    check("界面存的串能直接用", got == ["工单编号", "装维人员姓名", "主题"], got)


if __name__ == "__main__":
    for fn in (test_names_follow_order_not_position,
               test_serial_column_does_not_shift,
               test_dup_column_by_nth,
               test_dup_single_token_keeps_leftmost_then_dedup,
               test_hash_variants,
               test_missing_dup_number_returns_none,
               test_real_column_named_with_hash_wins,
               test_exclude_still_works,
               test_letters_and_names_mixed,
               test_picker_tokens_roundtrip):
        print(fn.__name__)
        fn()
    print()
    if FAILS:
        print(f"失败 {len(FAILS)} 项: {FAILS}")
        sys.exit(1)
    print("全部通过")
