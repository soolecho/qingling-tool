# -*- coding: utf-8 -*-
"""启动子进程：GUI 程序里唯一稳妥的写法（纯标准库，不依赖 PyQt）。

## 为什么不能直接 subprocess.Popen

Windows 上 Popen 的默认行为是「标准输入输出靠继承」：不给 stdin 时它会
`GetStdHandle(STD_INPUT_HANDLE)` 拿父进程的句柄再交给子进程。父进程是 GUI
程序（没有控制台）时，这个句柄可能是**无效值**而不是空值，CreateProcess
立刻返回 ERROR_INVALID_HANDLE —— 中文系统就是：

    [WinError 6] 句柄无效。

现场症状（2026-10-31 08:09 用户那边）：

    [08:09:02] 已阻止系统休眠（任务结束后自动恢复）
    [08:09:02] 任务结束，已恢复系统休眠策略
    [08:09:02] 【定时任务failed】…: 子进程启动失败: [WinError 6] 句柄无效。

同一秒里「阻止休眠 → 恢复休眠 → 失败」三连，说明子进程一秒都没跑。

程序如果是被**安装器（postinstall nowait）/ 开机自启 / 任务计划程序**拉起来的，
父进程的句柄最容易是坏的；手动双击启动往往碰不到 —— 所以这类故障会「时好时坏」，
只靠复现很难抓。

## 解决办法

写子进程时三样标准输入输出**全部显式给**：stdin = NUL、stdout = 管道、
stderr 并入 stdout，一个都不靠继承。这样 CreateProcess 拿到的都是我们自己
创建的合法句柄，父进程句柄坏不坏都无所谓。

另外提供 ensure_std_handles()：程序启动时把「已经坏掉」的那几个自身句柄换成
NUL，只补坏的、正常的绝不动（从 cmd 里跑时要保留输出）。
"""

import os
import subprocess
import sys

# 不弹黑框：GUI 程序里跑子进程，闪一下控制台窗口会被当成「卡住了」
CREATE_NO_WINDOW = 0x08000000


def _startupinfo():
    """隐藏子进程窗口的 STARTUPINFO（非 Windows 返回 None）。"""
    if os.name != "nt":
        return None
    try:
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = subprocess.SW_HIDE
        return si
    except Exception:
        return None


def popen_capture(cmd, cwd=None, env=None, hide_window=True):
    """跑一个子进程，并把它的输出接成文本管道（utf-8）。

    返回和 subprocess.Popen 一样的对象，用法不变：
        p = popen_capture(cmd, cwd=BASE_DIR)
        for line in iter(p.stdout.readline, ""): ...

    两轮尝试：先带 CREATE_NO_WINDOW + 隐藏窗口（正常路径），
    再退化到最朴素的写法（万一某个系统上 creationflags 反而出问题）。
    两次都失败才把最后一个异常抛出去 —— Popen 在创建进程前就失败，
    重试不会重复执行命令。
    """
    base = dict(
        cwd=cwd,
        stdin=subprocess.DEVNULL,       # ★ 关键：绝不继承父进程的 stdin
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True, encoding="utf-8", errors="replace",
        bufsize=1,                      # 行缓冲：日志能一条条读出来
        close_fds=True,
    )
    if env is not None:
        base["env"] = env

    attempts = []
    if os.name == "nt":
        first = dict(base)
        first["creationflags"] = CREATE_NO_WINDOW
        if hide_window:
            si = _startupinfo()
            if si is not None:
                first["startupinfo"] = si
        attempts.append(first)
    attempts.append(dict(base))

    last = None
    for kw in attempts:
        try:
            return subprocess.Popen(cmd, **kw)
        except OSError as e:      # WinError 6 / 5 / 2 都在这里
            last = e
            continue
    raise last


def _std_state(std_id):
    """Windows 进程「标准句柄」的状态：正常 / 无效 / 空 / 未知。

    注意：这里必须查 GetStdHandle，不能查 os.fstat。
    Windows 上有两套东西 —— C 运行时自己的 fd 表（os.fstat 看的是它）和
    进程的标准句柄注册值（GetStdHandle 看的是它）。子进程继承用的是后者，
    所以「fstat 正常、GetStdHandle 却是坏值」这种情况是真实存在的，
    也正是 2026-10-31 那次 WinError 6 的现场。
    """
    if os.name != "nt":
        return "未知"
    try:
        import ctypes
        k = ctypes.windll.kernel32
        h = k.GetStdHandle(ctypes.c_ulong(std_id & 0xFFFFFFFF).value)
        if not h:
            return "空"
        flags = ctypes.c_ulong(0)
        ok = k.GetHandleInformation(ctypes.c_void_p(h), ctypes.byref(flags))
        return "正常" if ok else "无效"
    except Exception:
        return "未知"


def ensure_std_handles():
    """把「无效」的标准句柄换成 NUL，返回修好了哪几个。

    只补无效的；「空」和「正常」都不动 —— GUI 程序本来就没控制台，
    空句柄 Python 自己会兜住，硬塞 NUL 反而可能遮住真实输出。
    """
    if os.name != "nt":
        return []
    fixed = []
    for name, std, flag in (("stdin", -10, os.O_RDONLY),
                            ("stdout", -11, os.O_WRONLY),
                            ("stderr", -12, os.O_WRONLY)):
        if _std_state(std) != "无效":
            continue
        try:
            import ctypes
            import msvcrt
            h = os.open("NUL", flag)          # 一直开着，进程活多久它就在多久
            ctypes.windll.kernel32.SetStdHandle(
                ctypes.c_ulong(std & 0xFFFFFFFF).value,
                ctypes.c_void_p(msvcrt.get_osfhandle(h)))
            fixed.append(name)
        except Exception:
            continue
    return fixed


def spawn_diag():
    """一行诊断，塞进错误信息里 —— 下次再失败能直接看出是哪一环坏的。"""
    bits = [f"{name}={_std_state(std)}"
            for name, std in (("stdin", -10), ("stdout", -11), ("stderr", -12))]
    bits.append(f"exe={sys.executable or '(空)'}")
    return "诊断: " + "，".join(bits)
