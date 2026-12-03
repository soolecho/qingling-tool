# -*- coding: utf-8 -*-
"""任务失败自动重试（retry_policy + 定时执行器的重试循环）。

跑法：python test_retry_policy.py
"""
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import retry_policy as R

_fail = []


def check(name, ok, got=None):
    print(("  ✔ " if ok else "  ✘ ") + name + ("" if ok else f"  → {got!r}"))
    if not ok:
        _fail.append(name)


def test_norm():
    print("[默认值与规范化]")
    p = R.norm_retry(None)
    check("没配过 → 3 次 / 60 秒", p == {"times": 3, "gap_sec": 60}, p)

    p = R.norm_retry({"times": 0})
    check("times=0 能关掉", p["times"] == 0, p)

    p = R.norm_retry({"times": "5", "gap_sec": "120"})
    check("字符串数字也认", p == {"times": 5, "gap_sec": 120}, p)

    p = R.norm_retry({"times": 999})
    check(f"上限夹到 {R.MAX_TIMES}", p["times"] == R.MAX_TIMES, p)

    p = R.norm_retry({"times": -3})
    check("负数夹到 0", p["times"] == 0, p)

    p = R.norm_retry({"minutes": 2})
    check("写成 minutes 也认", p["gap_sec"] == 120, p)

    p = R.norm_retry(2)
    check("整段写成数字 2（= 重试 2 次）", p["times"] == 2, p)

    p = R.norm_retry({"times": "abc", "gap_sec": ""})
    check("乱填回默认", p == {"times": 3, "gap_sec": 60}, p)


def test_plan():
    print("[从任务配置取策略]")
    check("cfg 里没有 schedule", R.plan({})["times"] == 3)
    check("schedule.retry 生效",
          R.plan({"schedule": {"retry": {"times": 1}}})["times"] == 1)
    check("schedule 不是 dict 也不炸",
          R.plan({"schedule": "x"})["times"] == 3)


def test_retryable():
    print("[哪些错误值得重试]")
    cases = [
        ("抓取失败：抓取失败 1 个表", True),
        ("接口返回 500：java.lang.ArrayIndexOutOfBounds", True),
        ("请求超时（180s）", True),
        ("模板文件不存在: D:\\tpl.xlsx", False),
        ("配置文件不存在", False),
        ("源文件夹不存在: D:\\in", False),
        ("配置缺少 ['写入设置(Sheet/起始列/公式列)']", False),
        ("[WinError 32] 另一个程序正在使用此文件", True),
        ("Permission denied: out.xlsx", True),
        ("完全没见过的一句话", True),
    ]
    for msg, want in cases:
        got = R.is_retryable(msg)
        check(f"{msg[:24]} → {'重试' if want else '不重试'}", got == want, got)

    check("异常对象也能判",
          R.is_retryable(ValueError("模板文件不存在")) is False)

    check("多行只取首行判断",
          R.is_retryable("抓取失败\n详细信息") is True)
    check("空错误默认重试", R.is_retryable("") is True)


def test_text_describe():
    print("[文案]")
    check("err_text 取首行", R.err_text("第一行\n第二行") == "第一行")
    check("err_text 处理异常", R.err_text(ValueError("坏了")) == "坏了")
    check("describe 关掉", R.describe({"times": 0}) == "失败不自动重试")
    check("describe 1 分钟", "1 分钟" in R.describe({"times": 3, "gap_sec": 60}))
    check("describe 90 秒", "90 秒" in R.describe({"times": 1, "gap_sec": 90}))


def test_wait():
    print("[可中断的等待]")
    import time
    t0 = time.time()
    got = R.wait(0.3)
    check("等满返回 True", got is True)
    check("确实等了 ~0.3 秒", 0.2 <= time.time() - t0 < 2)

    t0 = time.time()
    got = R.wait(5, should_stop=lambda: True)
    check("被要求停止立刻返回 False", got is False)
    check("没有真的睡 5 秒", time.time() - t0 < 1)

    ticks = []
    R.wait(0.4, on_tick=lambda d, t: ticks.append((d, t)))
    check("on_tick 会被回调", bool(ticks), ticks)


def test_runner_loop():
    """定时执行器：失败按次数重试；成功/不可重试时停。"""
    print("[定时执行器重试循环]")
    from PyQt6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import main as M

    # 等待是假的：立刻返回 True，别让测试真睡
    orig_wait = R.wait
    R.wait = lambda sec, should_stop=None, on_tick=None: True
    import tempfile, json as _json

    tmp = tempfile.mkdtemp(prefix="retry_")
    cfg_path = os.path.join(tmp, "t.task.json")
    try:
        def build(retry=None):
            cfg = {"schedule": {"retry": retry or {"times": 3, "gap_sec": 60}}}
            with open(cfg_path, "w", encoding="utf-8") as f:
                _json.dump(cfg, f)

        def run_with(results):
            """results = [(status, err), ...]，返回 (最终status, 调用次数, 日志)"""
            build()
            M.ScheduleRunner.__dict__  # noqa
            r = M.ScheduleRunner(1800)
            logs = []
            r.task_log.connect(logs.append)
            it = iter(results)
            calls = {"n": 0}

            def fake(_task):
                calls["n"] += 1
                return next(it, results[-1])

            r._run_once = fake
            st, err = r._run_one({"config_path": cfg_path})
            return st, err, calls["n"], logs

        build({"times": 3, "gap_sec": 60})
        st, err, n, logs = run_with([("failed", "抓取失败：接口 500")] * 5)
        check("一直失败 → 1 + 3 = 4 次", n == 4, n)
        check("最终状态 failed", st == "failed", st)
        check("错误里写明重试过", "已自动重试 3 次" in err, err)
        check("日志里有重试提示",
              any("自动重试（第 1/3 次）" in x for x in logs), logs)

        st, err, n, _ = run_with([("failed", "模板文件不存在: D:\\x")])
        check("路径类错误不重试（只 1 次）", n == 1, n)
        check("并说明不重试", "重试也没用" in err, err)

        st, err, n, _ = run_with([("failed", "抓取失败"), ("failed", "抓取失败"),
                                  ("ok", "")])
        check("第 3 次成功就停（共 3 次）", n == 3, n)
        check("成功状态", st == "ok", st)

        build({"times": 0, "gap_sec": 60})
        r = M.ScheduleRunner(1800)
        calls = {"n": 0}

        def fake0(_task):
            calls["n"] += 1
            return "failed", "抓取失败"

        r._run_once = fake0
        st, err = r._run_one({"config_path": cfg_path})
        check("times=0 → 只跑 1 次", calls["n"] == 1, calls["n"])
        check("times=0 不加多余后缀", err == "抓取失败", err)

        st, err, n, _ = run_with([("skipped", "压缩包没更新")])
        check("跳过不算失败，不重试", n == 1 and st == "skipped", (n, st))

        st, err, n, _ = run_with([("timeout", "超过最大运行时长 1800s")])
        check("超时也会重试（可能只是临时卡住）", n == 4, n)
    finally:
        R.wait = orig_wait
        try:
            import shutil
            shutil.rmtree(tmp, ignore_errors=True)
        except Exception:
            pass


def main():
    test_norm()
    test_plan()
    test_retryable()
    test_text_describe()
    test_wait()
    test_runner_loop()
    print()
    if _fail:
        print(f"✘ {len(_fail)} 项失败：" + "、".join(_fail))
        return 1
    print("✔ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
