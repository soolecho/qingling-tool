# -*- coding: utf-8 -*-
"""定时任务的子进程启动（2026-10-31 [WinError 6] 句柄无效 的回归测试）。

现场故障：
    [08:09:02] 已阻止系统休眠（任务结束后自动恢复）
    [08:09:02] 任务结束，已恢复系统休眠策略
    [08:09:02] 【定时任务failed】…: 子进程启动失败: [WinError 6] 句柄无效。

原因：`subprocess.Popen` 不给 stdin 时会继承父进程的标准句柄。GUI 程序被
安装器 / 开机自启 / 任务计划拉起来时，那个句柄可能是「无效值」而不是「空」，
CreateProcess 直接返回 ERROR_INVALID_HANDLE。

这个测试用 SetStdHandle 把 stdin 毒化成无效值来复现，验证：
  1. 直接 Popen 会失败（说明机制没变，别以为系统升级就不会再犯）；
  2. proc_spawn.popen_capture 在这种环境下照样能起来（核心回归）；
  3. ensure_std_handles 能把坏句柄修回「正常」，且不动正常的那几个；
  4. spawn_diag 报得准（下次再失败能一眼看出是哪一环）；
  5. 主程序里的调度器确实走 proc_spawn，失败文案带「程序:」「诊断:」。

跑法：python test_sched_spawn.py
"""
import ctypes
import io
import json
import os
import subprocess
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import proc_spawn

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


PY = sys.executable
STD_INPUT = (-10) & 0xFFFFFFFF


def _k32():
    return ctypes.windll.kernel32


def _poison_stdin():
    """把 stdin 标准句柄设成一个不存在的句柄值（不是空）。"""
    k = _k32()
    old = k.GetStdHandle(ctypes.c_ulong(STD_INPUT).value)
    k.SetStdHandle(ctypes.c_ulong(STD_INPUT).value, ctypes.c_void_p(0x1234))
    return old


def _restore_stdin(old):
    _k32().SetStdHandle(ctypes.c_ulong(STD_INPUT).value, ctypes.c_void_p(old))


print("1) 正常环境：能起来、能读到日志、能拿到退出码")
p = proc_spawn.popen_capture([PY, "-c",
                              "print('第一行'); print('第二行')"])
out = p.stdout.read()
p.wait()
check("读到子进程的两行输出", "第一行" in out and "第二行" in out, repr(out))
check("退出码是 0", p.returncode == 0, p.returncode)
p2 = proc_spawn.popen_capture([PY, "-c", "raise SystemExit(3)"])
p2.wait()
check("非零退出码照常拿到（不吞异常）", p2.returncode == 3, p2.returncode)

print("2) 毒化 stdin 句柄（复现 [WinError 6]）")
old_handle = _poison_stdin()
try:
    check("诊断能看出 stdin 不正常", "stdin=无效" in proc_spawn.spawn_diag(),
          proc_spawn.spawn_diag())
    plain_err = None
    try:
        pp = subprocess.Popen([PY, "-c", "print(1)"],
                              stdout=subprocess.PIPE,
                              stderr=subprocess.STDOUT)
        pp.communicate()
    except OSError as e:
        plain_err = e
    check("直接 Popen（继承 stdin）确实会失败",
          plain_err is not None, "没有失败——这台机器的行为变了，需要重新确认")
    if plain_err is not None:
        check("失败原因就是 WinError 6",
              getattr(plain_err, "winerror", None) == 6, plain_err)
    # ★ 核心回归：同样的环境下，proc_spawn 必须还能起来
    p3 = proc_spawn.popen_capture([PY, "-c", "print('survived')"])
    out3 = p3.stdout.read()
    p3.wait()
    check("proc_spawn 在坏句柄下照样能起子进程",
          "survived" in out3 and p3.returncode == 0, (out3, p3.returncode))
finally:
    _restore_stdin(old_handle)

print("3) ensure_std_handles：只补坏的，不动正常的")
fixed_normal = proc_spawn.ensure_std_handles()
check("正常环境下什么都不改", fixed_normal == [], fixed_normal)
old_handle = _poison_stdin()
try:
    fixed = proc_spawn.ensure_std_handles()
    check("坏掉时把 stdin 修好", fixed == ["stdin"], fixed)
    check("修完之后诊断变成正常", "stdin=正常" in proc_spawn.spawn_diag(),
          proc_spawn.spawn_diag())
    p4 = proc_spawn.popen_capture([PY, "-c", "print('fixed')"])
    out4 = p4.stdout.read()
    p4.wait()
    check("修好之后普通 Popen 环境也正常了", "fixed" in out4, out4)
finally:
    _restore_stdin(old_handle)

print("4) 诊断行带齐关键信息")
diag = proc_spawn.spawn_diag()
check("提到 stdin / stdout / stderr", all(k in diag for k in
                                        ("stdin=", "stdout=", "stderr=")), diag)
check("提到 exe 路径", "exe=" in diag and PY.split(os.sep)[-1] in diag, diag)

print("5) 主程序调度器确实走 proc_spawn")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from PyQt6.QtWidgets import QApplication      # noqa: E402
import main as app_main                        # noqa: E402

app = QApplication.instance() or QApplication([])
check("_child_exe() 指向一个存在的文件",
      os.path.isfile(app_main._child_exe()), app_main._child_exe())

tmp = tempfile.mkdtemp(prefix="qlspawn_")
work = os.path.join(tmp, "work")
os.makedirs(work, exist_ok=True)
tpl = os.path.join(tmp, "模板.xlsx")
with open(tpl, "wb") as f:
    f.write(b"")
cfg_path = os.path.join(tmp, "t.task.json")
with open(cfg_path, "w", encoding="utf-8") as f:
    json.dump({"zip": {"mode": "folder", "dir": work},
               "template": {"path": tpl, "sheets": [{"sheet": "S1"}]}},
              f, ensure_ascii=False)

runner = app_main.ScheduleRunner(max_runtime_sec=10)
logs = []
runner.task_log.connect(lambda s: logs.append(s))

calls = []


class FakeProc:
    def __init__(self):
        self.stdout = io.StringIO("第一行日志\n第二行日志\n")
        self.returncode = 0

    def poll(self):
        return 0

    def kill(self):
        pass

    def wait(self, timeout=None):
        return 0


def fake_ok(cmd, cwd=None, env=None, **kw):
    calls.append(list(cmd))
    return FakeProc()


orig_popen = proc_spawn.popen_capture
proc_spawn.popen_capture = fake_ok
try:
    status, err = runner._run_one({"config_path": cfg_path})
finally:
    proc_spawn.popen_capture = orig_popen
check("成功时返回 ok", (status, err) == ("ok", ""), (status, err))
# 打包后是 exe 自己带 --run-once；源码运行时是 python run_once.py
_need = "--run-once" if app_main.IS_FROZEN else "run_once.py"
_used = bool(calls) and any(str(a).endswith(_need) or a == _need
                            for a in calls[0])
check(f"子进程命令行用的是 {_need}（跟是否打包一致）", _used, calls)
check("子进程命令行带 --scheduled 和 --no-result-notify",
      bool(calls) and "--scheduled" in calls[0]
      and "--no-result-notify" in calls[0], calls)
check("子进程的命令行第一项是 exe 路径",
      calls and os.path.isfile(calls[0][0]), calls[:1])
check("子进程日志被转成界面日志", "第一行日志" in logs and "第二行日志" in logs, logs)


def fake_boom(cmd, cwd=None, env=None, **kw):
    raise OSError(6, "句柄无效。")


proc_spawn.popen_capture = fake_boom
try:
    status2, err2 = runner._run_one({"config_path": cfg_path})
finally:
    proc_spawn.popen_capture = orig_popen
check("起不来时返回 failed", status2 == "failed", status2)
check("文案里有「子进程启动失败」", "子进程启动失败" in err2, err2)
check("文案里写出要启动的程序（下次一眼看出路径对不对）",
      "程序:" in err2 and PY.split(os.sep)[-1] in err2, err2)
check("文案里带标准句柄诊断", "诊断:" in err2 and "stdin=" in err2, err2)

print()
print(f"通过 {_ok} 项，失败 {_fail} 项")
sys.exit(1 if _fail else 0)
