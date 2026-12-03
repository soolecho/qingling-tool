# -*- coding: utf-8 -*-
"""防止系统休眠（定时任务跑的时候不能睡过去）。

用 Windows 的 SetThreadExecutionState：
  ES_CONTINUOUS        一直生效，直到再调用一次清掉
  ES_SYSTEM_REQUIRED   系统不休眠
  ES_DISPLAY_REQUIRED  连显示器都不关（可选）
必须在 **界面主线程** 里调用（这个状态是按线程记的），
任务结束、队列空闲时再清掉，恢复正常休眠策略。
"""

import ctypes
import sys

ES_CONTINUOUS = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001
ES_DISPLAY_REQUIRED = 0x00000002

_IS_WIN = sys.platform == "win32"


def _set(flags):
    if not _IS_WIN:
        return False
    try:
        return bool(ctypes.windll.kernel32.SetThreadExecutionState(flags))
    except Exception:
        return False


def keep_awake(keep_display=False):
    """阻止休眠；返回是否设置成功。"""
    flags = ES_CONTINUOUS | ES_SYSTEM_REQUIRED
    if keep_display:
        flags |= ES_DISPLAY_REQUIRED
    return _set(flags)


def allow_sleep():
    """恢复正常休眠策略。"""
    return _set(ES_CONTINUOUS)


def available():
    return _IS_WIN
