# -*- coding: utf-8 -*-
"""给 Nuitka 的 ccache 集成打一个小补丁：关掉 ccache 的日志文件。

为什么需要
----------
Nuitka 在 nuitka/build/SconsCaching.py 的 enableCcache() 里这么干：

    ccache_logfile = ... "ccache-%d.txt" % os.getpid() ...
    setEnvironmentVariable(env, "CCACHE_LOGFILE", ccache_logfile)

os.getpid() 拿到的是 **Nuitka 主进程**的 pid，而 --jobs=N 会同时起 N 个
ccache 子进程（每个编一个 .o）。N 个进程往同一个日志文件里写，在 Windows
上第二个写的人就吃 "Permission denied"，ccache 直接退出非 0，于是整次编译
随机挂在某个 .o 上（实测挂在 __helpers.o / __constants.o）。

之前的对策是把 ccache 整个关掉（build_run.bat 里 CCACHE_DISABLE=1），代价是
每次打包都要把 1086 个 C 文件全部真编一遍 —— 1.5 小时。

这个补丁改成把 CCACHE_LOGFILE 置空（ccache 认空值 = 不写日志），只丢掉
Nuitka 编译完打印的那一行 "Compiled N C files using ccache"，换来 ccache 真正
可用。Nuitka 会因为读不到日志多打一句 "You are not using ccache" 的 warning，
无影响。

用法
----
    python tools/patch_nuitka_ccache.py          # 打补丁（幂等）
    python tools/patch_nuitka_ccache.py --check  # 只看状态
    python tools/patch_nuitka_ccache.py --revert # 还原
"""
import os
import sys

MARK = "[qingling patch]"

OLD = '''        ccache_logfile = getExternalUsePath(
            os.path.abspath(
                getNormalizedPathJoin(source_dir, "ccache-%d.txt" % os.getpid())
            ),
            only_dirname=True,
        )

        setEnvironmentVariable(env, "CCACHE_LOGFILE", ccache_logfile)
        env["CCACHE_LOGFILE"] = ccache_logfile'''

NEW = '''        # [qingling patch] Nuitka 用主进程 pid 给所有 ccache 子进程指同一个
        # 日志文件，--jobs=N 时并发写同一个文件在 Windows 上直接
        # Permission denied，整个编译随机挂掉。这里把日志关掉（ccache 认空值
        # = 不写日志），只牺牲编译末尾那一行统计，换来 ccache 可用。
        ccache_logfile = ""

        setEnvironmentVariable(env, "CCACHE_LOGFILE", "")
        env["CCACHE_LOGFILE"] = ""'''


def target():
    import nuitka
    p = os.path.join(os.path.dirname(nuitka.__file__), "build", "SconsCaching.py")
    return os.path.abspath(p)


def read(path):
    with open(path, "r", encoding="utf-8", newline="") as f:
        return f.read()


def write(path, text):
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(text)


def state(text):
    if MARK in text:
        return "patched"
    if OLD in text:
        return "clean"
    return "unknown"


def main(argv):
    path = target()
    if not os.path.isfile(path):
        print("找不到 Nuitka 源码：%s" % path)
        return 2

    text = read(path)
    st = state(text)
    mode = argv[1] if len(argv) > 1 else ""

    if mode == "--check":
        print("%s  [%s]" % (path, st))
        return 0

    if mode == "--revert":
        if st != "patched":
            print("当前不是补丁状态（%s），无需还原" % st)
            return 0
        if NEW not in text:
            print("补丁块被改过，无法自动还原；请用备份 %s.orig" % path)
            return 2
        write(path, text.replace(NEW, OLD))
        print("已还原：%s" % path)
        return 0

    if st == "patched":
        print("补丁已在（跳过）：%s" % path)
        return 0
    if st != "clean":
        print("Nuitka 源码结构和预期不一样，没有自动改。请手动检查：\n%s" % path)
        return 3

    bak = path + ".orig"
    if not os.path.isfile(bak):
        write(bak, text)
        print("已备份 -> %s" % bak)

    write(path, text.replace(OLD, NEW))
    print("补丁已应用：%s" % path)
    print("  CCACHE_LOGFILE 现在是空值（ccache 不写日志，并发不再打架）")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
