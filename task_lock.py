# -*- coding: utf-8 -*-
"""任务配置锁 —— 给**单个任务文件**加密码，防止界面上误点改坏已经调好的配置。

为什么需要：一个任务调好之后要挂在后台定时跑，用户接着去配另一个任务；
切换任务时界面会「顺手保存当前任务」，一不小心就把正在跑的那份改变形了。
上锁之后那份就只能看不能改。

三条边界（想清楚再改，这是整个设计的地基）：

  1. **只管写，不管读。** 锁上以后 `task_store.write_task` 直接拒绝，
     但 `read_task` / 定时 / run_once / 双击 .cmd 全都照常 —— 后台照跑。
  2. **运行状态照常写。** 上次运行时间、结果、错误码这些是程序自己记的
     （`update_schedule`），不属于「配置」，锁着也照写，否则界面上看不到跑没跑。
  3. **跟着文件走。** 密码存在配置文件的 `_meta.lock` 里，复制、改名、
     换目录、换电脑，锁都还在。只存 PBKDF2-HMAC-SHA256 哈希 + 随机盐
     （和程序锁 app_settings 同一套），文件被看到也拿不到密码原文。

会话解锁（`unlock_session`）**只记在内存**：关掉程序重新打开，锁定任务
依然是只读，得再输一次密码。这正是「锁好就不用管了」该有的行为。

最后一句实话：这是**防误操作**，不是防人。任务文件本身就是明文 JSON，
用记事本把 `_meta.lock` 删掉就能解开 —— 界面上也照实说明了这点，
别让人误以为它是加密。
"""

import hashlib
import hmac
import json
import os
import time

ITERATIONS = 120_000
KEY = "lock"


class TaskLocked(RuntimeError):
    """想在锁定任务上写配置时抛出（带上任务名、动作和密码提示）。"""

    def __init__(self, name="", hint="", action="保存配置"):
        self.name = name or "任务"
        self.hint = hint or ""
        self.action = action
        msg = f"任务 [{self.name}] 已加锁（只读），不能{action}。"
        if self.hint:
            msg += f"\n密码提示：{self.hint}"
        msg += ("\n先在顶部点「🔓 解锁…」输入密码，改完再点"
                "「🔒 回到只读」把锁合上。")
        super().__init__(msg)


# ------------------------------------------------------------------ 读锁信息

def lock_of(cfg):
    """config dict → _meta.lock（没有就返回 {}）。"""
    meta = cfg.get("_meta") if isinstance(cfg, dict) else None
    lk = meta.get(KEY) if isinstance(meta, dict) else None
    return dict(lk) if isinstance(lk, dict) else {}


def is_locked(cfg):
    """这份配置是不是锁着的（enabled + 有盐 + 有哈希 才算）。"""
    lk = lock_of(cfg)
    return bool(lk.get("enabled") and lk.get("salt") and lk.get("hash"))


def hint_of(cfg):
    return str(lock_of(cfg).get("hint") or "")


def set_at_of(cfg):
    return str(lock_of(cfg).get("set_at") or "")


def describe(cfg):
    """一句话状态（⑧ 页面和日志用）。"""
    if not is_locked(cfg):
        return "未上锁（界面可以随便改）"
    s = "已上锁（只读）"
    t = set_at_of(cfg)
    if t:
        s += f"，{t} 设置"
    h = hint_of(cfg)
    if h:
        s += f"，密码提示：{h}"
    return s


# ------------------------------------------------------------------ 口令

def _hash(password, salt_hex):
    return hashlib.pbkdf2_hmac(
        "sha256", str(password).encode("utf-8"),
        bytes.fromhex(salt_hex), ITERATIONS).hex()


def verify(cfg, password):
    """校验密码（常数时间比较，防计时侧信道）。"""
    lk = lock_of(cfg)
    salt, expected = lk.get("salt") or "", lk.get("hash") or ""
    if not salt or not expected:
        return False
    try:
        return hmac.compare_digest(_hash(password, salt), expected)
    except Exception:
        return False


def set_lock(cfg, password, hint=""):
    """给配置加上/改密码锁（就地改 cfg["_meta"]，需要调用方自己落盘）。

    返回新的 lock 段。**密码明文不落任何地方。**
    """
    salt = os.urandom(16).hex()
    lk = {"enabled": True, "salt": salt, "hash": _hash(password, salt),
          "hint": str(hint or "").strip(),
          "set_at": time.strftime("%Y-%m-%d %H:%M:%S")}
    if not isinstance(cfg, dict):
        return lk
    meta = cfg.get("_meta")
    if not isinstance(meta, dict):
        meta = {}
        cfg["_meta"] = meta
    meta[KEY] = lk
    return lk


def clear_lock(cfg):
    """去掉锁（就地改 cfg）。返回原来是锁着的吗。"""
    was = is_locked(cfg)
    if not isinstance(cfg, dict):
        return was
    meta = cfg.get("_meta")
    if isinstance(meta, dict):
        meta.pop(KEY, None)
    return was


# ------------------------------------------------------------------ 读盘判断

def is_locked_file(path):
    """磁盘上的任务文件锁着吗（文件不存在 / 坏掉 / 不是对象 → 当作没锁）。"""
    if not path or not os.path.isfile(path):
        return False
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        return False
    return is_locked(data)


# ------------------------------------------------------- 本次运行内的解锁状态

_UNLOCKED = set()


def norm_path(path):
    return os.path.normcase(os.path.abspath(str(path or "")))


def unlock_session(path):
    """本次运行内允许写这个任务（= 用户输对了密码）。"""
    if path:
        _UNLOCKED.add(norm_path(path))


def lock_session(path):
    """收回本次运行的解锁（改完再锁回去）。"""
    if path:
        _UNLOCKED.discard(norm_path(path))


def is_unlocked(path):
    return bool(path) and norm_path(path) in _UNLOCKED


def unlocked_paths():
    return sorted(_UNLOCKED)


def reset_session():
    """把解锁状态全部清掉（测试用；界面上不需要）。"""
    _UNLOCKED.clear()
