# -*- coding: utf-8 -*-
"""「月初按上月算」开关 + 翻页加固（重试/跳页/自动抬上限）的测试。"""

import sys
import unittest
from datetime import datetime

import fetch_json
import fetch_vars


def D(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M:%S")


class TMonthPrev(unittest.TestCase):
    # ---- 占位符本体 ------------------------------------------------
    def test_1st_prev_start(self):
        self.assertEqual(fetch_vars.resolve("本月首日", D("2026-11-01 06:00:00"),
                                            month_prev=True), "2026-10-01")

    def test_1st_prev_end(self):
        self.assertEqual(fetch_vars.resolve("本月末日", D("2026-11-01 06:00:00"),
                                            month_prev=True), "2026-10-31")

    def test_1st_prev_month(self):
        self.assertEqual(fetch_vars.resolve("本月", D("2026-11-01 06:00:00"),
                                            month_prev=True), "2026-10")

    def test_not_1st_no_change(self):
        self.assertEqual(fetch_vars.resolve("本月首日", D("2026-11-15 06:00:00"),
                                            month_prev=True), "2026-11-01")

    def test_switch_off_no_change(self):
        self.assertEqual(fetch_vars.resolve("本月首日", D("2026-11-01 06:00:00"),
                                            month_prev=False), "2026-11-01")

    def test_other_names_untouched(self):
        self.assertEqual(fetch_vars.resolve("上月首日", D("2026-11-01 06:00:00"),
                                            month_prev=True), "2026-10-01")
        self.assertEqual(fetch_vars.resolve("今日", D("2026-11-01 06:00:00"),
                                            month_prev=True), "2026-11-01")
        self.assertEqual(fetch_vars.resolve("现在", D("2026-11-01 06:00:00"),
                                            month_prev=True), "2026-11-01 06:00:00")

    def test_expand(self):
        got = fetch_vars.expand("{{本月首日}} 00:00~~{{现在:%Y-%m-%d %H:%M}}",
                                D("2026-11-01 06:30:00"), month_prev=True)
        self.assertEqual(got, "2026-10-01 00:00~~2026-11-01 06:30")

    def test_render_nested(self):
        got = fetch_vars.render({"a": ["{{本月末日}}"]}, D("2026-11-01 06:00:00"),
                                month_prev=True)
        self.assertEqual(got, {"a": ["2026-10-31"]})

    # ---- 抓取项一路穿透 ---------------------------------------------
    def item(self, body=None, mp=True, vars_=None):
        return {"name": "t", "url": "http://x/gate", "method": "POST",
                "body_mode": "json", "timeout": 5,
                "month_rollover": mp,
                "headers": [{"key": "v", "value": "2"}],
                "params": [],
                "body": body or json_body, "vars": vars_ or [],
                "paging": {"enabled": "auto", "size": 20, "max_pages": 200},
                "table": {"rows_path": "data.root",
                          "total_path": "data.totalCount"}}

    def test_apply_vars_placeholder(self):
        got = fetch_json._with_vars("{{本月首日}}", D("2026-11-01 06:00:00"),
                                    month_prev=True)
        self.assertEqual(got, "2026-10-01")

    def test_body_obj_1st_uses_prev_month(self):
        it = self.item(vars_=[{"key": "ywsl_time", "mode": "time",
                               "value": "{{本月首日}} 00:00~~{{现在:%Y-%m-%d %H:%M}}@@@MINUTE"}])
        b = fetch_json.body_obj(it, D("2026-11-01 06:30:00"))
        self.assertEqual(b["ywsl_time"],
                         "2026-10-01 00:00~~2026-11-01 06:30@@@MINUTE")

    def test_body_obj_mid_month_normal(self):
        it = self.item(vars_=[{"key": "ywsl_time", "mode": "time",
                               "value": "{{本月首日}} 00:00~~{{现在:%Y-%m-%d %H:%M}}@@@MINUTE"}])
        b = fetch_json.body_obj(it, D("2026-11-15 06:30:00"))
        self.assertTrue(b["ywsl_time"].startswith("2026-11-01 00:00~~"))

    def test_switch_off_1st_stays_this_month(self):
        it = self.item(mp=False,
                       vars_=[{"key": "ywsl_time", "mode": "time",
                               "value": "{{本月首日}} 00:00~~{{现在:%Y-%m-%d %H:%M}}@@@MINUTE"}])
        b = fetch_json.body_obj(it, D("2026-11-01 06:30:00"))
        self.assertTrue(b["ywsl_time"].startswith("2026-11-01 00:00~~"))

    # ---- 「今日」开关（1 号 → 上月最后一天）------------------------
    def test_today_1st_prev(self):
        self.assertEqual(fetch_vars.resolve("今日", D("2026-11-01 06:00:00"),
                                            today_prev=True), "2026-10-31")
        self.assertEqual(fetch_vars.resolve("今天", D("2026-11-01 06:00:00"),
                                            today_prev=True), "2026-10-31")

    def test_today_not_1st_no_change(self):
        self.assertEqual(fetch_vars.resolve("今日", D("2026-11-16 06:00:00"),
                                            today_prev=True), "2026-11-16")

    def test_today_switch_off_no_change(self):
        self.assertEqual(fetch_vars.resolve("今日", D("2026-11-01 06:00:00"),
                                            today_prev=False), "2026-11-01")

    def test_two_switches_independent(self):
        # 只开今日：本月首日不动
        self.assertEqual(fetch_vars.resolve("本月首日", D("2026-11-01 06:00:00"),
                                            today_prev=True), "2026-11-01")
        # 只开本月：今日不动
        self.assertEqual(fetch_vars.resolve("今日", D("2026-11-01 06:00:00"),
                                            month_prev=True), "2026-11-01")
        # 都开：各按各的
        self.assertEqual(fetch_vars.resolve("今日", D("2026-11-01 06:00:00"),
                                            month_prev=True, today_prev=True),
                         "2026-10-31")
        self.assertEqual(fetch_vars.resolve("本月首日", D("2026-11-01 06:00:00"),
                                            month_prev=True, today_prev=True),
                         "2026-10-01")

    def test_today_1st_expand(self):
        got = fetch_vars.expand("{{今日}} 00:00~~{{现在:%Y-%m-%d %H:%M}}",
                                D("2026-11-01 06:30:00"), today_prev=True)
        self.assertEqual(got, "2026-10-31 00:00~~2026-11-01 06:30")

    def test_today_body_obj(self):
        it = self.item(body='{"d": "{{今日}} 08:00:00"}')
        it["today_rollover"] = True
        it["month_rollover"] = False
        b = fetch_json.body_obj(it, D("2026-11-01 06:30:00"))
        self.assertEqual(b["d"], "2026-10-31 08:00:00")

    def test_norm_item_keeps_today_flag(self):
        it = fetch_json.norm_item({"name": "t", "today_rollover": True})
        self.assertTrue(it["today_rollover"])
        self.assertFalse(fetch_json.norm_item({"name": "t"})["today_rollover"])

    def test_fixed_dates_not_touched(self):
        it = self.item(body='{"ywsl_time": "2026-10-01 00:00~~2026-10-29 00:00@@@MINUTE"}')
        b = fetch_json.body_obj(it, D("2026-11-01 06:30:00"))
        self.assertEqual(b["ywsl_time"], "2026-10-01 00:00~~2026-10-29 00:00@@@MINUTE")

    def test_norm_item_keeps_flag(self):
        it = fetch_json.norm_item({"name": "t", "month_rollover": True})
        self.assertTrue(it["month_rollover"])
        it = fetch_json.norm_item({"name": "t"})
        self.assertFalse(it["month_rollover"])


json_body = ('{"start": "0", "limit": "20", "reportId": "R1", '
             '"ywsl_time": "{{本月首日}} 00:00~~{{现在:%Y-%m-%d %H:%M}}@@@MINUTE"}')


# ---------------------------------------------------------------- 翻页加固

def make_payload(start, n_rows, total):
    return {"code": 0, "data": {"totalCount": total, "root": [
        {"id": start + i} for i in range(n_rows)]}}


class TFetchAll(unittest.TestCase):
    def setUp(self):
        self._orig = fetch_json.request_once
        self.calls = []
        # 重试/补抓里的等待在测试里没必要真等（2026-11-01 补抓改成会 sleep）
        self._orig_sleep = fetch_json._sleep
        fetch_json._sleep = lambda s: None

    def tearDown(self):
        fetch_json.request_once = self._orig
        fetch_json._sleep = self._orig_sleep

    def item(self, total, max_pages=200, size=20, n_pages_rows=None):
        it = {"name": "t", "url": "http://x/gate", "method": "POST",
              "body_mode": "json", "timeout": 5, "headers": [], "params": [],
              "body": '{"start":"0","limit":"20"}', "vars": [],
              "paging": {"enabled": "auto", "size": size,
                         "max_pages": max_pages},
              "table": {"rows_path": "data.root", "total_path": "data.totalCount"}}
        return it

    def patch(self, behavior):
        def fake(item, now=None, timeout=None, body=None, headers=None):
            start = int(body["start"])
            self.calls.append(start)
            return behavior(start)
        fetch_json.request_once = fake

    def test_retry_then_success(self):
        """第 3 页前两次失败、第三次成功 → 照常取全，不丢行。"""
        counts = {}

        def beh(start):
            counts[start] = counts.get(start, 0) + 1
            if start == 40 and counts[start] < 3:   # 第 3 页：先挂两次
                raise fetch_json.FetchError("超时", status=None)
            n = 20 if start < 80 else 5             # 第 5 页只有 5 条
            return {"payload": make_payload(start, n, 85), "text": "",
                    "status": 200}
        self.patch(beh)
        it = self.item(85)
        payload, pages, note = fetch_json.fetch_all(it, D("2026-11-01 06:00:00"))
        self.assertEqual(len(payload["data"]["root"]), 85)
        self.assertEqual(pages, 5)
        self.assertEqual(note, "")
        self.assertEqual(counts.get(40), 3)          # 失败的那页试了 3 次

    def test_skip_failed_pages(self):
        """某页一直不行 → 先把别的页取完，再回过头补抓，最后说清少了多少。"""
        def beh(start):
            if start == 20:                          # 第 2 页永远失败
                raise fetch_json.FetchError("500", status=500)
            n = 20 if start < 100 else 5
            return {"payload": make_payload(start, n, 105), "text": "",
                    "status": 200}
        self.patch(beh)
        it = self.item(105)
        payload, pages, note = fetch_json.fetch_all(it, D("2026-11-01 06:00:00"))
        rows = payload["data"]["root"]
        self.assertEqual(len(rows), 85)              # 105 - 跳过的 20
        self.assertIn("没取到", note)
        self.assertIn("只取到 85 条", note)           # 明确说少了多少
        self.assertIn("数据不完整", note)             # 再也不是静默跳过
        # 主循环试 3 次 + 补抓第 1 轮 3 次；整轮没救回来就直接放弃（不再等第 2 轮）
        self.assertEqual(self.calls.count(20), 3 + 3)
        self.assertEqual(max(self.calls), 100)       # 照样推到了最后一页

    def test_stop_after_3_consecutive_failures(self):
        """连着 3 页都失败 → 停，别把剩下的几百页全试一遍。"""
        def beh(start):
            if start >= 40:
                raise fetch_json.FetchError("500", status=500)
            return {"payload": make_payload(start, 20, 500), "text": "",
                    "status": 200}
        self.patch(beh)
        it = self.item(500)
        payload, pages, note = fetch_json.fetch_all(it, D("2026-11-01 06:00:00"))
        self.assertEqual(len(payload["data"]["root"]), 40)
        # 前 2 页成功；之后 3 页每页各试 3 次才判定「接口挂了」；
        # 再补抓一轮（3 页 × 3 次），整轮一页都没救回来就不再等
        self.assertEqual(len(self.calls), 2 + 3 * 3 + 3 * 3)
        self.assertIn("只取到 40 条", note)

    def test_auto_raise_cap(self):
        """total 超出 页数上限×每页 → 自动抬高上限，全取到。"""
        def beh(start):
            n = 20 if start < 100 else 5             # 共 105 条
            return {"payload": make_payload(start, n, 105), "text": "",
                    "status": 200}
        self.patch(beh)
        it = self.item(105, max_pages=2)             # 上限 2 页只够 40 条
        payload, pages, note = fetch_json.fetch_all(it, D("2026-11-01 06:00:00"))
        self.assertEqual(len(payload["data"]["root"]), 105)
        self.assertEqual(note, "")

    def test_no_auto_raise_for_probe(self):
        """试抓（auto_max=False）：到上限就停，别为预览翻两千页。"""
        def beh(start):
            return {"payload": make_payload(start, 20, 500), "text": "",
                    "status": 200}
        self.patch(beh)
        it = self.item(500, max_pages=3)
        payload, pages, note = fetch_json.fetch_all(
            it, D("2026-11-01 06:00:00"), auto_max=False)
        self.assertEqual(len(payload["data"]["root"]), 60)
        self.assertIn("到上限 3 页", note)

    def test_hint_when_too_many_pages(self):
        """5 万条 ÷ 每页 20 = 2502 页 → note 里提示把「每页」调大。"""
        def beh(start):
            return {"payload": make_payload(start, 20, 50035), "text": "",
                    "status": 200}
        self.patch(beh)
        it = self.item(50035, max_pages=3)
        payload, pages, note = fetch_json.fetch_all(
            it, D("2026-11-01 06:00:00"), auto_max=False)
        self.assertIn("每页 20 条要翻 2502 页", note)
        self.assertIn("「每页」改到 500", note)

    def test_progress_log(self):
        """每 20 页打一行进度，能看出程序没挂。"""
        lines = []

        def beh(start):
            return {"payload": make_payload(start, 20, 50035), "text": "",
                    "status": 200}
        self.patch(beh)
        it = self.item(50035, max_pages=45)
        fetch_json.fetch_all(it, D("2026-11-01 06:00:00"),
                             log=lambda s: lines.append(s))
        prog = [s for s in lines if "进度" in s]
        self.assertTrue(prog, lines)
        self.assertIn("400", prog[0])                # 第 20 页 = 400 条
        self.assertIn("50035", prog[0])

    def test_first_page_fail_still_raises(self):
        """第一页就失败 → 照样抛（没有「先用已有的」可言）。"""
        def beh(start):
            raise fetch_json.FetchError("500", status=500)
        self.patch(beh)
        it = self.item(100)
        with self.assertRaises(fetch_json.FetchError):
            fetch_json.fetch_all(it, D("2026-11-01 06:00:00"))




class TSerialCol(unittest.TestCase):
    """补「序号」列：系统导出表都有这列，缺了按列字母定位的配置会整体错位。"""

    def payload(self):
        return {"title": {"A": "工单编号", "B": "主题"},
                "data": {"root": [{"A": "SD-1", "B": "x"},
                                  {"A": "SD-2", "B": "y"}],
                         "totalCount": 2}}

    def test_serial_on(self):
        import tempfile, os, openpyxl, json_report
        p = os.path.join(tempfile.gettempdir(), "_serial_on.xlsx")
        info = json_report.write_table(self.payload(), p, serial=True)
        self.assertEqual(info["cols"], 2)          # 业务列还是 2 列
        wb = openpyxl.load_workbook(p, read_only=True)
        ws = wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        self.assertEqual(rows[0][0], "序号")
        self.assertEqual(rows[0][1], "工单编号")
        self.assertEqual(rows[1][0], 1)
        self.assertEqual(rows[2][0], 2)
        os.remove(p)

    def test_serial_off(self):
        import tempfile, os, openpyxl, json_report
        p = os.path.join(tempfile.gettempdir(), "_serial_off.xlsx")
        json_report.write_table(self.payload(), p)
        wb = openpyxl.load_workbook(p, read_only=True)
        ws = wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        self.assertEqual(rows[0][0], "工单编号")
        self.assertEqual(rows[1][0], "SD-1")
        os.remove(p)

    def test_flag_default_off_and_persist(self):
        it = fetch_json.norm_item({"name": "t"})
        self.assertFalse(it["serial_col"])
        it = fetch_json.norm_item({"name": "t", "serial_col": True})
        self.assertTrue(it["serial_col"])


class TRolloverDay(unittest.TestCase):
    """「上月口径截止」= 每月几号前（含）都按上月算（用户 2026-11-02 要的：
    月头几天补上月报表，1 号显然不够用）。"""

    def test_day3_with_cutoff5_uses_prev_month(self):
        # 3 号 + 截止 5 号 → 本月按上月算（老行为下 3 号已经不翻了）
        self.assertEqual(
            fetch_vars.resolve("本月首日", D("2026-11-03 06:00:00"),
                               month_prev=True, rollover_day=5),
            "2026-10-01")
        self.assertEqual(
            fetch_vars.resolve("本月末日", D("2026-11-03 06:00:00"),
                               month_prev=True, rollover_day=5),
            "2026-10-31")
        self.assertEqual(
            fetch_vars.resolve("今日", D("2026-11-03 06:00:00"),
                               today_prev=True, rollover_day=5),
            "2026-10-31")

    def test_after_cutoff_back_to_normal(self):
        # 6 号（过了截止 5 号）→ 恢复正常，本月就是本月
        self.assertEqual(
            fetch_vars.resolve("本月首日", D("2026-11-06 06:00:00"),
                               month_prev=True, rollover_day=5),
            "2026-11-01")
        self.assertEqual(
            fetch_vars.resolve("今日", D("2026-11-06 06:00:00"),
                               today_prev=True, rollover_day=5),
            "2026-11-06")

    def test_cutoff_on_day_itself_counts(self):
        # 「截止 5 号」含 5 号当天
        self.assertEqual(
            fetch_vars.resolve("本月", D("2026-11-05 23:59:00"),
                               month_prev=True, rollover_day=5),
            "2026-10")

    def test_switch_off_still_off(self):
        # 截止日只是放大开关的作用范围，开关本身不勾就不管
        self.assertEqual(
            fetch_vars.resolve("本月首日", D("2026-11-03 06:00:00"),
                               month_prev=False, rollover_day=5),
            "2026-11-01")

    def test_default1_is_old_behavior(self):
        # 默认 1 = 老行为：只有 1 号翻，2 号不翻
        self.assertEqual(
            fetch_vars.resolve("本月首日", D("2026-11-01 06:00:00"),
                               month_prev=True, rollover_day=1),
            "2026-10-01")
        self.assertEqual(
            fetch_vars.resolve("本月首日", D("2026-11-02 06:00:00"),
                               month_prev=True, rollover_day=1),
            "2026-11-01")

    def test_dirty_value_falls_back_to_1(self):
        # 脏值（空/非数字/0/负数）一律回落到 1，不会把整个月都翻成上月
        for bad in (None, "", "abc", 0, -3):
            self.assertEqual(
                fetch_vars.resolve("本月首日", D("2026-11-02 06:00:00"),
                                   month_prev=True, rollover_day=bad),
                "2026-11-01", bad)
        self.assertEqual(fetch_json._rollover_day({"rollover_day": "5"}), 5)
        self.assertEqual(fetch_json._rollover_day({}), 1)
        self.assertEqual(fetch_json._rollover_day({"rollover_day": "x"}), 1)
        self.assertEqual(
            fetch_json.norm_item({"rollover_day": 5})["rollover_day"], 5)

    def test_auto_range(self):
        """{{区间起}}/{{区间止}}：一对占位符包办「月头补上月 / 平时跑当月」。

        用户原话：月初 5 号前都是上月 1 号到月末最后一天的 23:59，
        6 号开始是从这月的 1 号到今天的 0:00。
        """
        # 截止期内（3 号、截止 5）
        self.assertEqual(
            fetch_vars.resolve("区间起", D("2026-11-03 08:15:00"),
                               rollover_day=5), "2026-10-01 00:00:00")
        self.assertEqual(
            fetch_vars.resolve("区间止", D("2026-11-03 08:15:00"),
                               rollover_day=5), "2026-10-31 23:59:59")
        # 截止刚过（6 号）
        self.assertEqual(
            fetch_vars.resolve("区间起", D("2026-11-06 08:15:00"),
                               rollover_day=5), "2026-11-01 00:00:00")
        self.assertEqual(
            fetch_vars.resolve("区间止", D("2026-11-06 08:15:00"),
                               rollover_day=5), "2026-11-06 00:00:00")
        # 截止当天（5 号）还算上月；默认截止 1 时 1 号当天也翻
        self.assertEqual(
            fetch_vars.resolve("区间止", D("2026-11-05 23:00:00"),
                               rollover_day=5), "2026-10-31 23:59:59")
        self.assertEqual(
            fetch_vars.resolve("区间起", D("2026-11-01 00:00:01")),
            "2026-10-01 00:00:00")
        # 2 号 + 默认截止 1 = 恢复当月（跟老行为一致）
        self.assertEqual(
            fetch_vars.resolve("区间起", D("2026-11-02 00:00:01")),
            "2026-11-01 00:00:00")
        self.assertEqual(
            fetch_vars.resolve("区间止", D("2026-11-02 00:00:01")),
            "2026-11-02 00:00:00")
        # 不受两个勾选框影响（开关不勾也照翻——这对占位符只看截止号数）
        self.assertEqual(
            fetch_vars.resolve("区间起", D("2026-11-03 08:15:00"),
                               month_prev=False, today_prev=False,
                               rollover_day=5), "2026-10-01 00:00:00")
        # 精度跟 fmt 走（EOMS 串只到分）
        self.assertEqual(
            fetch_vars.resolve("区间止", D("2026-11-03 08:15:00"),
                               fmt="%Y-%m-%d %H:%M", rollover_day=5),
            "2026-10-31 23:59")
        # expand 全链路
        self.assertEqual(
            fetch_vars.expand("{{区间起}}~~{{区间止}}",
                              D("2026-11-03 08:15:00"), rollover_day=5),
            "2026-10-01 00:00:00~~2026-10-31 23:59:59")
        # 下拉预设里有这两条
        self.assertIn("{{区间起}}", [v for _, v in fetch_vars.PRESETS])
        self.assertIn("{{区间止}}", [v for _, v in fetch_vars.PRESETS])

    def test_month_end_alias(self):
        # {{月底}} / {{月末}} = {{本月末日}} 的别名，截止期内同样是上月最后一天
        for name in ("月底", "月末", "本月末日", "本月末"):
            self.assertEqual(
                fetch_vars.resolve(name, D("2026-11-03 06:00:00"),
                                   month_prev=True, rollover_day=5),
                "2026-10-31", name)
            self.assertEqual(
                fetch_vars.expand("{{%s}} 23:59:59" % name,
                                  D("2026-11-03 06:00:00"),
                                  month_prev=True, rollover_day=5),
                "2026-10-31 23:59:59", name)

    def test_body_raw_uses_cutoff(self):
        # 走一遍 body_raw：3 号 + 截止 5 号 + 勾了开关 → 发出去的就是上月的区间
        it = fetch_json.norm_item({
            "name": "t", "url": "http://x", "method": "POST",
            "params": [{"key": "beginTime", "value": "{{本月首日}} 00:00:00"},
                       {"key": "endTime", "value": "{{本月末日}} 23:59:59"}],
            "month_rollover": True, "rollover_day": 5})
        body = fetch_json.body_raw(it, D("2026-11-03 06:00:00"))
        self.assertEqual(body["beginTime"], "2026-10-01 00:00:00")
        self.assertEqual(body["endTime"], "2026-10-31 23:59:59")
        # 同一项、默认截止 1 号：3 号不该翻
        it2 = dict(it, rollover_day=1)
        body2 = fetch_json.body_raw(it2, D("2026-11-03 06:00:00"))
        self.assertEqual(body2["beginTime"], "2026-11-01 00:00:00")


if __name__ == "__main__":
    unittest.main(verbosity=2)
