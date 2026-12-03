# -*- coding: utf-8 -*-
"""预过滤 + 明道云多出字段并入 的离线单测（用假客户端，不连内网）。"""
import sys

import pandas as pd

import pipeline
from pipeline import _merge_extra_fields, prefilter_by_remote, PipelineError


class FakeMd:
    """假明道云客户端：字段结构 + 行数据都在内存里。"""

    def __init__(self, fields, rows):
        self._fields = fields      # [{control_id, name, type}]
        self._rows = rows          # [{control_id: value, ...}]

    def get_worksheet_fields(self, ws):
        return self._fields

    def _row_field(self, row, cid):
        return row.get(cid)

    def fetch_rows_with_index(self, ws, key_cid, value_cid=None,
                              max_pages=200, page_size=1000, log=print):
        index = {}
        for row in self._rows:
            k = row.get(key_cid)
            if k in (None, ""):
                continue
            if value_cid:
                v = row.get(value_cid)
                index[str(k).strip()] = None if v in (None, "") else str(v)
            else:
                from mingdao_client import _EXISTS
                index[str(k).strip()] = _EXISTS
        return index, self._rows


def test_merge_extra():
    df = pd.DataFrame({
        "工单编号": ["A-1", "A-2", "A-3"],
        "业务受理时间": pd.to_datetime(["2026-10-01", "2026-10-02", "2026-10-03"]),
    })
    md = FakeMd(
        fields=[{"control_id": "c-key", "name": "工单编号"},
                {"control_id": "c-result", "name": "清理结果"},
                {"control_id": "c-owner", "name": "处理人"},
                {"control_id": "c-note", "name": "备注(全空)"}],
        rows=[{"c-key": "A-2", "c-result": "已清理", "c-owner": "张三",
               "c-note": None},
              {"c-key": "A-3", "c-result": None, "c-owner": None,
               "c-note": None}])
    out = _merge_extra_fields(df.copy(), md._rows, md, "ws1", "c-key",
                              "工单编号", log=lambda *a: None)
    assert list(out.columns) == ["工单编号", "业务受理时间", "清理结果", "处理人"], \
        list(out.columns)
    # map 缺失值是 NaN，写入引擎会统一转成空单元格，这里按 isna 断言
    assert out["清理结果"].tolist()[1] == "已清理"
    assert out["清理结果"].isna().tolist() == [True, False, True]
    assert out["处理人"].tolist()[1] == "张三"
    assert "备注(全空)" not in out.columns
    print("test_merge_extra ✓  多出字段按名并入，全空列跳过")


def test_prefilter_two_level():
    """模式二：没有→保留；已建未填→保留；已填→剔除；其他多出字段并入。"""
    df = pd.DataFrame({
        "工单编号": ["A-1", "A-2", "A-3"],
        "业务受理时间": pd.to_datetime(["2026-10-01", "2026-10-02", "2026-10-03"]),
    })
    md = FakeMd(
        fields=[{"control_id": "c-key", "name": "工单编号"},
                {"control_id": "c-result", "name": "清理结果"},
                {"control_id": "c-owner", "name": "处理人"}],
        # A-2 已建但清理结果还空 → 保留；处理人已被别人填 → 应并入
        # A-3 清理结果已填 → 剔除
        rows=[{"c-key": "A-2", "c-result": None, "c-owner": "张三"},
              {"c-key": "A-3", "c-result": "已完成", "c-owner": "李四"}])
    logs = []
    pre_cfg = {"enabled": True, "config_path": "x", "worksheet_id": "ws1",
               "apply_at": "generate",          # 老行为：生成前就剔除
               "remote_control_id": "c-key", "match_field": "工单编号",
               "manual_control_id": "c-result", "extra_fields": True,
               "on_error": "keep_all"}
    import mingdao_push
    orig = mingdao_push.make_client
    mingdao_push.make_client = lambda cfg: md
    try:
        out = prefilter_by_remote(df.copy(), pre_cfg, log=logs.append)
    finally:
        mingdao_push.make_client = orig
    assert list(out["工单编号"]) == ["A-1", "A-2"], list(out["工单编号"])
    # 清理结果（手填字段）对保留行全空 → 不加列；处理人（其他多出字段）并入
    assert "清理结果" not in out.columns
    assert "处理人" in out.columns
    assert out["处理人"].isna().tolist() == [True, False]
    assert out["处理人"].tolist()[1] == "张三"
    assert any("并入明道云多出字段" in m for m in logs), logs
    print("test_prefilter_two_level ✓  两级过滤正确，别人填的处理人并入了生成表")


def test_prefilter_disabled():
    """只关比对剔除、也没要求并入 → 原样返回，且不去连明道云。"""
    df = pd.DataFrame({"工单编号": ["A-1"]})
    logs = []
    out = prefilter_by_remote(df.copy(), {"enabled": False}, log=logs.append)
    assert out.equals(df)
    assert any("跳过拉取" in m for m in logs), logs
    print("test_prefilter_disabled ✓  未启用时原样返回，且没连明道云")


def _md_and_rows():
    md = FakeMd(
        fields=[{"control_id": "c-key", "name": "工单编号"},
                {"control_id": "c-result", "name": "清理结果"},
                {"control_id": "c-owner", "name": "处理人"}],
        rows=[{"c-key": "A-2", "c-result": "已清理", "c-owner": "张三"},
              {"c-key": "A-3", "c-result": "", "c-owner": "李四"}])
    df = pd.DataFrame({
        "工单编号": ["A-1", "A-2", "A-3"],
        "业务受理时间": pd.to_datetime(["2026-10-01", "2026-10-02", "2026-10-03"]),
    })
    return df, md


def _run(df, md, pre_cfg, calls):
    import mingdao_push
    orig = mingdao_push.make_client

    def fake(cfg):
        calls.append(1)
        return md
    mingdao_push.make_client = fake
    try:
        return prefilter_by_remote(df.copy(), pre_cfg, log=lambda *a: None)
    finally:
        mingdao_push.make_client = orig


def test_pull_off():
    """关掉「回拉比对」→ 完全不访问明道云，数据原样返回。"""
    df, md = _md_and_rows()
    calls = []
    cfg = {"pull": False, "enabled": True, "extra_fields": True,
           "worksheet_id": "ws1", "remote_control_id": "c-key",
           "match_field": "工单编号"}
    out = _run(df, md, cfg, calls)
    assert calls == [], "关了回拉还去连明道云了"
    assert out.equals(df), "关了回拉不该改动任何行/列"
    print("test_pull_off ✓  不勾回拉时完全不拉明道云，数据原样")


def test_pull_only_merge():
    """回拉但「不剔除」→ 行数不变，只把明道云多出的字段并进来。"""
    df, md = _md_and_rows()
    calls = []
    cfg = {"pull": True, "enabled": False, "extra_fields": True,
           "worksheet_id": "ws1", "remote_control_id": "c-key",
           "manual_control_id": "c-result", "match_field": "工单编号"}
    out = _run(df, md, cfg, calls)
    assert len(calls) == 1, "应该只拉一次"
    assert list(out["工单编号"]) == ["A-1", "A-2", "A-3"], list(out["工单编号"])
    assert "处理人" in out.columns, "多出字段应并入"
    assert out["处理人"].tolist()[1] == "张三"
    print("test_pull_only_merge ✓  回拉但不剔除：3 行全保留，处理人已并入")


def test_pull_but_nothing_requested():
    """回拉开着，但既不剔除也不并入 → 不必拉，省时间。"""
    df, md = _md_and_rows()
    calls = []
    cfg = {"pull": True, "enabled": False, "extra_fields": False,
           "worksheet_id": "ws1", "remote_control_id": "c-key",
           "match_field": "工单编号"}
    out = _run(df, md, cfg, calls)
    assert calls == [], "没要求比对/并入还去拉了"
    assert out.equals(df)
    print("test_pull_but_nothing_requested ✓  没需求就不拉，零网络请求")


def test_old_config_without_pull():
    """老任务没有 pull 字段 → 默认仍回拉；但没有 apply_at 时默认
    「只在写入明道云时生效」，本地成品表保持全量（不再生成期剔除）。"""
    df, md = _md_and_rows()
    calls = []
    cfg = {"enabled": True, "extra_fields": True,      # 注意：没有 pull
           "worksheet_id": "ws1", "remote_control_id": "c-key",
           "manual_control_id": "c-result", "match_field": "工单编号"}
    logs = []
    import mingdao_push
    orig = mingdao_push.make_client
    mingdao_push.make_client = lambda c: md
    try:
        out = prefilter_by_remote(df.copy(), cfg, log=logs.append)
    finally:
        mingdao_push.make_client = orig
    assert list(out["工单编号"]) == ["A-1", "A-2", "A-3"], list(out["工单编号"])
    assert "处理人" in out.columns, "多出字段仍应并入"
    assert any("只在写入明道云时生效" in m for m in logs), logs
    print("test_old_config_without_pull ✓  老配置仍回拉，但本地成品表全量")


if __name__ == "__main__":
    test_merge_extra()
    test_prefilter_two_level()
    test_prefilter_disabled()
    test_pull_off()
    test_pull_only_merge()
    test_pull_but_nothing_requested()
    test_old_config_without_pull()
    print("ALL PREFILTER TESTS PASS")
