# -*- coding: utf-8 -*-
"""程序级设置（和具体任务无关）：程序锁 / 执行时防休眠。

存在 exe 旁边的 app_settings.json —— 程序锁、防休眠是整台机器的行为，
跟「跑哪个任务」无关，所以不放进 tasks/*.task.json。
密码只存 PBKDF2-SHA256 的哈希 + 随机盐，不存明文。
"""

import hashlib
import hmac
import json
import os

import app_paths

BASE_DIR = app_paths.base_dir()
SETTINGS_PATH = os.path.join(BASE_DIR, "app_settings.json")
ITERATIONS = 120_000

DEFAULT = {
    "lock": {"enabled": False, "salt": "", "hash": "", "hint": ""},
    "prevent_sleep": {"enabled": True, "keep_display": False},
    # 界面偏好：哪些分组被收起（键 = 分组标题，值 = True 表示收起）。
    # 跟「跑哪个任务」无关，所以放程序设置而不是任务文件。
    "ui": {"folded": {}},
    # 网关公共参数（app_key / app_secret / method / v）上一次填对的那套。
    # 同一个网关、所有任务都一样，所以按程序存一份：新增抓取项 / 「修好请求头」
    # 时直接拿来补，用户不用每个表都抄一遍。
    "fetch": {"gate_headers": []},
}


def _merge(default, value):
    out = dict(default)
    if isinstance(value, dict):
        for k, v in value.items():
            if isinstance(default.get(k), dict) and isinstance(v, dict):
                out[k] = _merge(default[k], v)
            else:
                out[k] = v
    return out


def load():
    """读程序设置（文件不存在/损坏都返回默认值，不抛异常）。"""
    data = {}
    try:
        with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        data = {}
    if not isinstance(data, dict):
        data = {}
    return _merge(DEFAULT, data)


def save(data):
    """原子写入（写失败不抛，返回是否成功）。"""
    try:
        tmp = SETTINGS_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, SETTINGS_PATH)
        return True
    except Exception:
        return False


# ------------------------------------------------------------------ 程序锁

def _hash(password, salt_hex):
    return hashlib.pbkdf2_hmac(
        "sha256", str(password).encode("utf-8"),
        bytes.fromhex(salt_hex), ITERATIONS).hex()


def set_password(password, hint=""):
    """设置/修改密码并自动启用程序锁。"""
    data = load()
    salt = os.urandom(16).hex()
    data["lock"] = {"enabled": True, "salt": salt,
                    "hash": _hash(password, salt), "hint": hint or ""}
    return save(data)


def clear_password():
    """清除密码（同时关闭程序锁）。"""
    data = load()
    data["lock"] = {"enabled": False, "salt": "", "hash": "", "hint": ""}
    return save(data)


def has_password():
    lock = load().get("lock") or {}
    return bool(lock.get("hash") and lock.get("salt"))


def lock_enabled():
    lock = load().get("lock") or {}
    return bool(lock.get("enabled") and has_password())


def set_lock_enabled(enabled):
    data = load()
    if enabled and not has_password():
        return False
    data.setdefault("lock", {})["enabled"] = bool(enabled)
    return save(data)


def lock_hint():
    return str((load().get("lock") or {}).get("hint") or "")


def verify(password):
    """校验密码（常数时间比较，防止计时侧信道）。"""
    lock = load().get("lock") or {}
    salt, expected = lock.get("salt") or "", lock.get("hash") or ""
    if not salt or not expected:
        return False
    try:
        return hmac.compare_digest(_hash(password, salt), expected)
    except Exception:
        return False


# ------------------------------------------------------------------ 防休眠

def prevent_sleep():
    """返回 {"enabled": bool, "keep_display": bool}。"""
    sub = load().get("prevent_sleep") or {}
    return {"enabled": bool(sub.get("enabled", True)),
            "keep_display": bool(sub.get("keep_display", False))}


def set_prevent_sleep(enabled, keep_display=False):
    data = load()
    data["prevent_sleep"] = {"enabled": bool(enabled),
                             "keep_display": bool(keep_display)}
    return save(data)


# ------------------------------------------------------------------ 折叠面板

def folded_map():
    """{分组标题: True/False} —— True = 收起。没记录过的分组不在里面。"""
    sub = load().get("ui") or {}
    raw = sub.get("folded")
    return {str(k): bool(v) for k, v in (raw or {}).items()} \
        if isinstance(raw, dict) else {}


def set_folded(key, folded):
    """记住某个分组是收起还是展开（写失败不影响使用）。"""
    data = load()
    ui = data.get("ui") if isinstance(data.get("ui"), dict) else {}
    cur = ui.get("folded") if isinstance(ui.get("folded"), dict) else {}
    cur[str(key)] = bool(folded)
    ui["folded"] = cur
    data["ui"] = ui
    return save(data)


# ------------------------------------------------------ 网关公共参数（抓取）

_GATE_ORDER = ("app_key", "app_secret", "method", "v")


def gate_headers():
    """上次填对的那套网关公共参数 → [{key,value}]（空 = 还没记住）。"""
    sub = load().get("fetch") or {}
    raw = sub.get("gate_headers")
    out = []
    if isinstance(raw, list):
        for p in raw:
            if isinstance(p, dict):
                k = str(p.get("key") or "").strip()
                v = "" if p.get("value") is None else str(p.get("value"))
                if k in _GATE_ORDER and v.strip():
                    out.append({"key": k, "value": v})
    return out


def set_gate_headers(pairs):
    """记住这套网关公共参数（只留 app_key/app_secret/method/v 里填了值的）。"""
    got = {}
    for p in (pairs or []):
        if isinstance(p, dict):
            k = str(p.get("key") or "").strip()
            v = "" if p.get("value") is None else str(p.get("value"))
            if k in _GATE_ORDER and v.strip() and k not in got:
                got[k] = v
    if not got:
        return False
    data = load()
    sub = data.get("fetch") if isinstance(data.get("fetch"), dict) else {}
    sub["gate_headers"] = [{"key": k, "value": got[k]} for k in _GATE_ORDER
                           if k in got]
    data["fetch"] = sub
    return save(data)
