# -*- coding: utf-8 -*-
"""任务配置锁（task_lock.py + task_store 写入闸门）单元测试。

用户 2026-11-01 的需求：一个任务调好后挂后台跑，接着去配第二个任务；
切换/手滑都可能把正在跑的那份配置改掉。所以要能「给单个配置文件上把锁，
锁上之后界面只读，密码跟着文件走」。

这里盯的是**保护是否真的生效**，重点几条：
  · 锁上以后 write_task 必须拒绝，而且磁盘上的文件一个字节都没变；
  · 但读、定时、run_once 照常有 —— 锁的是配置，不是运行；
  · 运行状态（last_run 这些）锁着也照写；
  · 保存配置不能把密码弄丢（hash/salt 原样保留）；
  · 锁跟着文件走：复制、改名都还在；另存为出来的新任务**不带锁**
    （新文件是拿来改的，带着锁反而碍事）。

运行：python test_task_lock.py
"""
import json
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import task_lock
import task_store

PASS, FAIL = 0, 0


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  ✔ {name}")
    else:
        FAIL += 1
        print(f"  ✘ {name}   {extra}")


def raw(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def text(path):
    with open(path, "r", encoding="utf-8") as f:
        return f.read()


def main():
    tmp = tempfile.mkdtemp(prefix="qllock_")
    old_tasks, old_base = task_store.TASKS_DIR, task_store.BASE_DIR
    task_store.TASKS_DIR = os.path.join(tmp, "tasks")
    task_store.BASE_DIR = tmp
    task_lock.reset_session()
    try:
        # ---------- 1. 没锁的时候一切照旧 ----------
        print("1) 新任务默认不上锁")
        p1 = task_store.task_path("一号任务")
        c1 = task_store.new_task_data("一号任务")
        c1["zip"]["dir"] = r"D:\in1"
        task_store.write_task(p1, c1)
        check("is_locked False", not task_lock.is_locked(task_store.read_task(p1)))
        check("磁盘上没有 lock 段", "lock" not in (raw(p1).get("_meta") or {}))
        check("没锁时写入正常", task_store.read_task(p1)["zip"]["dir"] == r"D:\in1")

        # ---------- 2. 上锁 ----------
        print("2) 上锁：文件里只存哈希，不存明文")
        cfg = task_store.read_task(p1)
        task_lock.set_lock(cfg, "demo1234", "装机工单那个")
        task_store.write_task(p1, cfg, force=True)
        disk = raw(p1)
        lk = (disk.get("_meta") or {}).get("lock") or {}
        check("磁盘上有 lock 段", bool(lk), disk.get("_meta"))
        check("enabled True", lk.get("enabled") is True, lk)
        check("有盐有哈希", bool(lk.get("salt")) and bool(lk.get("hash")), lk)
        check("提示存下来了", lk.get("hint") == "装机工单那个", lk.get("hint"))
        check("有 set_at 时间", bool(lk.get("set_at")), lk.get("set_at"))
        t = text(p1)
        check("明文里没有密码", "demo1234" not in t)
        check("is_locked_file True", task_lock.is_locked_file(p1))
        check("read_task 认得出锁", task_lock.is_locked(task_store.read_task(p1)))

        # ---------- 3. 锁上以后写不进去 ----------
        print("3) 锁定后拒绝写，磁盘一个字节都不动")
        before = text(p1)
        bad = task_store.read_task(p1)
        bad["zip"]["dir"] = r"D:\被误改的"
        raised = None
        try:
            task_store.write_task(p1, bad)
        except task_lock.TaskLocked as e:
            raised = e
        check("抛 TaskLocked", raised is not None)
        check("磁盘内容没变", text(p1) == before)
        check("目录里没有留 .tmp", not [x for x in os.listdir(
            os.path.dirname(p1)) if x.endswith(".tmp")], os.listdir(
            os.path.dirname(p1)))
        msg = str(raised or "")
        check("错误信息带任务名", "一号任务" in msg, msg)
        check("错误信息带密码提示", "装机工单那个" in msg, msg)
        check("错误信息说怎么解锁", "解锁" in msg, msg)

        # ---------- 4. 读 / 运行状态照常 ----------
        print("4) 锁只管写：读、定时、运行状态都照常")
        got = task_store.read_task(p1)
        check("读得到完整配置", got["zip"]["dir"] == r"D:\in1", got["zip"]["dir"])
        ok = task_store.update_schedule(p1, {"last_run": "2026-11-01 08:30:00",
                                             "last_status": "ok",
                                             "last_error": ""})
        check("锁着也能记「上次运行」", ok is True, ok)
        after = raw(p1)
        check("last_run 落盘了",
              (after.get("schedule") or {}).get("last_run")
              == "2026-11-01 08:30:00", after.get("schedule"))
        check("update_schedule 没把锁弄丢",
              bool(((after.get("_meta") or {}).get("lock") or {}).get("hash")))

        print("4b) 定时页的「启用/停用」不能改锁定任务（那是配置不是状态）")
        # 先让它是启用的，才好验证「停用」有没有被拦下来
        task_store.update_schedule(p1, {})          # 只归一，不改业务键
        cfg_tmp = task_store.read_task(p1)
        check("（准备）默认没启用定时",
              not (cfg_tmp["schedule"] or {}).get("enabled"))
        inside = raw(p1)
        inside["schedule"]["enabled"] = True
        with open(p1, "w", encoding="utf-8") as f:
            json.dump(inside, f, ensure_ascii=False, indent=2)
        check("（准备）磁盘上改成启用", raw(p1)["schedule"]["enabled"] is True)
        got_it = task_store.update_schedule(p1, {"enabled": False})
        check("锁定任务：只想改 enabled → 直接拒绝", got_it is False, got_it)
        check("enabled 还是 True（没被停用）",
              raw(p1)["schedule"]["enabled"] is True,
              raw(p1)["schedule"].get("enabled"))
        got_it2 = task_store.update_schedule(
            p1, {"enabled": False, "last_status": "failed",
                 "last_error": "接口 500"})
        check("混着运行时状态一起给 → 也照写", got_it2 is True, got_it2)
        after2 = raw(p1)
        check("enabled 仍然没被改",
              after2["schedule"]["enabled"] is True,
              after2["schedule"].get("enabled"))
        check("last_status 写进去了",
              after2["schedule"].get("last_status") == "failed",
              after2["schedule"].get("last_status"))
        check("last_error 写进去了",
              after2["schedule"].get("last_error") == "接口 500",
              after2["schedule"].get("last_error"))

        # ---------- 5. 会话解锁 ----------
        print("5) 输对密码 → 本次运行可写；合上锁 → 又不能写")
        check("默认未解锁", not task_lock.is_unlocked(p1))
        task_lock.unlock_session(p1)
        check("解锁后 is_unlocked True", task_lock.is_unlocked(p1))
        c = task_store.read_task(p1)
        c["zip"]["dir"] = r"D:\改好了"
        task_store.write_task(p1, c)
        check("解锁后能写进磁盘",
              task_store.read_task(p1)["zip"]["dir"] == r"D:\改好了")
        d2 = raw(p1)
        check("保存后锁还在",
              bool(((d2.get("_meta") or {}).get("lock") or {}).get("hash")))
        task_lock.lock_session(p1)
        check("合上锁后 is_unlocked False", not task_lock.is_unlocked(p1))
        try:
            task_store.write_task(p1, c)
            check("合上锁后又拒绝写", False)
        except task_lock.TaskLocked:
            check("合上锁后又拒绝写", True)

        # ---------- 6. 密码校验 ----------
        print("6) 密码校验")
        cfg = task_store.read_task(p1)
        check("对的密码通过", task_lock.verify(cfg, "demo1234"))
        check("错的密码不通过", not task_lock.verify(cfg, "demo12345"))
        check("空密码不通过", not task_lock.verify(cfg, ""))
        check("大小写敏感", not task_lock.verify(cfg, "DEMO1234"))
        lk1 = task_lock.lock_of(cfg)
        cfg2 = task_store.read_task(p1)
        task_lock.set_lock(cfg2, "demo1234", "装机工单那个")
        lk2 = task_lock.lock_of(cfg2)
        check("同一密码两次设置盐不同", lk1["salt"] != lk2["salt"], lk1["salt"])
        check("同一密码两次设置哈希不同", lk1["hash"] != lk2["hash"])

        # ---------- 7. 锁跟着文件走 ----------
        print("7) 锁跟着文件走（复制 / 改名）")
        p_copy = task_store.task_path("一号任务-拷来的")
        shutil.copyfile(p1, p_copy)
        check("复制出来的文件仍然锁着", task_lock.is_locked_file(p_copy))
        try:
            task_store.write_task(p_copy, task_store.read_task(p_copy))
            check("复制件也拒绝写", False)
        except task_lock.TaskLocked:
            check("复制件也拒绝写", True)

        try:
            task_store.rename_task(p1, "一号任务-改名")
            check("锁定任务不许改名", False)
        except task_lock.TaskLocked as e:
            check("锁定任务不许改名", "重命名" in str(e), str(e))
        task_lock.unlock_session(p1)
        newp = task_store.rename_task(p1, "一号任务-改名")
        check("解锁后能改名", os.path.exists(newp), newp)
        check("改名后锁还在", task_lock.is_locked_file(newp))
        task_lock.lock_session(newp)

        # ---------- 8. 另存为不带锁 ----------
        print("8) 另存为出来的新任务不带锁（新文件是拿来改的）")
        base = task_store.read_task(newp)
        p_new, c_new = task_store.create_task("二号任务", base_cfg=base)
        check("新任务写成功了", os.path.exists(p_new))
        check("新任务没有锁", not task_lock.is_locked_file(p_new))
        check("新任务配置是从旧的抄的",
              task_store.read_task(p_new)["zip"]["dir"] == r"D:\改好了")
        check("老任务还锁着", task_lock.is_locked_file(newp))

        # ---------- 9. 删除 / 取消锁 ----------
        print("9) 删除与取消锁")
        try:
            task_store.delete_task(newp)
            check("锁定任务不许删", False)
        except task_lock.TaskLocked as e:
            check("锁定任务不许删", "删除" in str(e), str(e))
        check("文件还在", os.path.exists(newp))
        task_lock.unlock_session(newp)
        task_store.delete_task(newp)
        check("解锁后能删", not os.path.exists(newp))

        print("10) clear_lock 之后又能随便改")
        cfg = task_store.read_task(p_copy)
        was = task_lock.clear_lock(cfg)
        check("clear_lock 报告原来锁着", was is True)
        task_lock.unlock_session(p_copy)
        task_store.write_task(p_copy, cfg)
        check("去掉锁后重新读：没锁", not task_lock.is_locked_file(p_copy))
        check("lock 段已从文件里消失",
              "lock" not in (raw(p_copy).get("_meta") or {}))

        # ---------- 11. 老文件 / 坏文件 ----------
        print("11) 老文件与坏文件不会被误判成锁定")
        p_old = task_store.task_path("老年份任务")
        with open(p_old, "w", encoding="utf-8") as f:
            json.dump({"zip": {"dir": r"D:\old"}, "schedule": {"time": "08:30"}},
                      f, ensure_ascii=False)
        check("没有 _meta.lock 的老文件算没锁", not task_lock.is_locked_file(p_old))
        task_store.write_task(p_old, task_store.read_task(p_old))
        check("老文件能正常写", task_store.read_task(p_old)["zip"]["dir"] == r"D:\old")

        p_bad = os.path.join(os.path.dirname(p_old), "坏文件.task.json")
        with open(p_bad, "w", encoding="utf-8") as f:
            f.write("{这不是 json")
        check("坏文件不锁（不能因此把任务卡死）",
              not task_lock.is_locked_file(p_bad))
        check("不存在的文件不锁", not task_lock.is_locked_file(
            os.path.join(tmp, "没有这个.json")))

        # ---------- 12. 文案 ----------
        print("12) 状态文案")
        cfg = task_store.read_task(p_copy)
        check("没锁时文案说未上锁", "未上锁" in task_lock.describe(cfg),
              task_lock.describe(cfg))
        task_lock.set_lock(cfg, "abcd1234", "装机")
        task_lock.unlock_session(p_copy)
        task_store.write_task(p_copy, cfg)
        d = task_lock.describe(task_store.read_task(p_copy))
        check("锁上后文案说已上锁", "已上锁" in d, d)
        check("文案带提示", "装机" in d, d)

        # ---------- 13. 会话解锁不落盘 ----------
        print("13) 解锁状态只记在内存（关掉程序重新打开仍然只读）")
        check("unlocked_paths 非空", bool(task_lock.unlocked_paths()))
        task_lock.reset_session()
        check("reset 后未解锁", not task_lock.is_unlocked(p_copy))
        check("但文件还是锁着的", task_lock.is_locked_file(p_copy))
    finally:
        task_store.TASKS_DIR, task_store.BASE_DIR = old_tasks, old_base
        task_lock.reset_session()
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
