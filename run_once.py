# -*- coding: utf-8 -*-
"""一次性跑某个任务配置文件（定时任务 / 调试 / 打包后用）：
    python run_once.py tasks/青岛装机清零.task.json            # 只跑流水线
    python run_once.py tasks/青岛装机清零.task.json --push      # 跑完自动推送企业微信/明道云
    python run_once.py tasks/青岛装机清零.task.json --scheduled # 定时任务模式（包没更新则跳过）
    python run_once.py --task tasks/xx.task.json --push        # 等价写法

不带路径时自动取 tasks 目录里最新的一个任务文件。
推送开关也可以只写在任务文件里（schedule.push），此时不用加 --push。

结果通知（任务文件里的 notify 段）默认会发；界面已经统一通知时加
--no-result-notify，避免同一条消息发两次。

退出码：0 成功（含跳过）、1 失败、2 跳过
"""
import json
import os
import sys
import time
from datetime import datetime

import app_paths
import fetch_json
import notify
import site_login
from pipeline import run_pipeline, SkipRun, PipelineError

BASE_DIR = app_paths.base_dir()


def _arg_value(argv, names):
    for i, a in enumerate(argv):
        if a in names and i + 1 < len(argv):
            return argv[i + 1]
    return None


def resolve_cfg_path(argv):
    """确定要跑哪个任务文件：--task 优先，其次第一个非选项参数，最后取默认。"""
    p = _arg_value(argv, ("--task", "-t"))
    if not p:
        for a in argv:
            if not a.startswith("-") and os.path.exists(a):
                p = a
                break
    if p:
        return p if os.path.isabs(p) else os.path.join(BASE_DIR, p)
    import task_store
    files = task_store.list_task_files()
    if files:
        return max(files, key=os.path.getmtime)
    legacy = os.path.join(BASE_DIR, "config.json")
    return legacy if os.path.exists(legacy) else "config.json"


def push_result(cfg, result, log):
    """按配置把结果推送到企业微信 / 微信群 / 明道云（没启用或没配的就跳过）。

    启用开关都在任务文件里：wecom.enabled / wechat.enabled /
    mingdao.push_enabled，老任务文件没有这些键时按「启用」处理，
    保持原来的行为不变。
    """
    # --- 企业微信（发文件的那个机器人） ---
    wc = cfg.get("wecom") or {}
    if not wc.get("enabled", True):
        log("企业微信发送：任务里已关闭（wecom.enabled=false），跳过")
    elif wc.get("key"):
        try:
            from wecom_push import WecomRobot
            robot = WecomRobot(wc["key"], log=log)
            now = datetime.now()
            text = (wc.get("push_text") or "装机清零通报-{date}").format(
                date=now.strftime("%Y-%m-%d"), time=now.strftime("%H:%M"))
            # 发原表还是发「精选表」（只留几个 sheet + 值化）由 send_book 决定
            import send_book
            file_path = result.get("output_xlsx") if wc.get("send_file") else None
            with send_book.sending(file_path, cfg.get("send_book"),
                                   log=log) as send_path:
                robot.push(
                    text=text if wc.get("send_text", True) else "",
                    images=result.get("images")
                    if wc.get("send_images", True) else None,
                    file_path=send_path,
                )
            log("企业微信推送完成")
        except Exception as e:
            log(f"警告: 企业微信推送失败（{e}）")
            # 推送失败也要喊备用群（2026-11-04 现场反馈：推送挂了没任何提醒）
            send_fail_wx(cfg, "", "failed", log, error=f"企业微信推送失败：{e}")
    else:
        log("未配置企业微信 key，跳过企业微信推送")

    # --- 微信群（内部微信接口；token 从明道云字段现读，失败不影响主流程） ---
    wx = cfg.get("wechat") or {}
    if not wx.get("enabled"):
        log("微信群发送：任务里已关闭（wechat.enabled=false），跳过")
    else:
        try:
            import wxwork_push
            if not wxwork_push.split_groups(wx.get("groups")):
                log("微信群：没填要发到哪个群，跳过")
            else:
                log(wxwork_push.send_all(
                    wx, cfg.get("mingdao") or {},
                    {"task": (cfg.get("_meta") or {}).get("task_name") or "",
                     "rows": result.get("row_count"),
                     "images": result.get("images") or [],
                     "output": result.get("output_xlsx") or "",
                     "status": "ok"},
                    log=log, book_cfg=cfg.get("send_book")))
        except Exception as e:
            log(f"警告: 微信群发送失败（{e}）")
            send_fail_wx(cfg, "", "failed", log, error=f"微信群发送失败：{e}")

    # --- 明道云（按「上传内容」里选择的字段增量上传，不是全表） ---
    md = cfg.get("mingdao") or {}
    import stages as stages_mod
    on_stages = [s for s in stages_mod.normalize_stages(cfg) if s.get("enabled")]
    if not md.get("push_enabled", True):
        log("明道云上传：任务里已关闭（mingdao.push_enabled=false），跳过")
    elif len(on_stages) > 1:
        # 多段任务：每段各自传自己的工作表（公式重算只做一次）
        try:
            from mingdao_push import push_stages
            msg = push_stages(cfg, result["output_xlsx"],
                              result.get("stages"), log=log)
            log(msg)
        except Exception as e:
            log(f"警告: 明道云更新失败（{e}）")
            send_fail_wx(cfg, "", "failed", log, error=f"明道云更新失败：{e}")
    elif md.get("worksheet_id"):
        try:
            from mingdao_push import push as push_mingdao
            msg = push_mingdao(md, result["output_xlsx"], log=log)
            log(msg)
        except Exception as e:
            log(f"警告: 明道云更新失败（{e}）")
            send_fail_wx(cfg, "", "failed", log, error=f"明道云更新失败：{e}")
    else:
        log("明道云未选择目标工作表，跳过更新")


def send_result_notice(cfg, cfg_path, status, log, error="", result=None,
                       duration=0):
    """发「执行结果」通知（独立的企业微信机器人，任务文件 notify 段配置）。"""
    info = {
        "status": status,
        "task": _task_name(cfg, cfg_path),
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "duration": duration,
        "error": error or "",
    }
    if result:
        info.update({
            "rows": result.get("row_count"),
            "images": len(result.get("images") or []),
            "output": result.get("output_xlsx") or "",
        })
    state, detail = notify.send_result(cfg.get("notify"), info, log=log)
    if state == "sent":
        log("[结果通知] 已发送到企业微信")
    elif state == "error":
        log(f"警告: 结果通知发送失败（{detail}）")
    return state


def send_fail_wx(cfg, cfg_path, status, log, error="", duration=0,
                 lines=None):
    """任务挂了 → 把「错在哪 + 最近几行日志」发到单独的提醒群。

    任务文件 wechat.fail_alert 段配置（界面：「微信群 → 任务失败时…」）。
    和「发送清单」无关，清单只有成功跑完才发。
    """
    wx = cfg.get("wechat") or {}
    fa = wx.get("fail_alert") or {}
    if not fa.get("enabled"):
        return "skipped"
    if status == "timeout" and not fa.get("on_timeout", True):
        return "skipped"
    info = {
        "status": status,
        "task": _task_name(cfg, cfg_path),
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "duration": duration,
        "error": error or "",
    }
    import wxwork_push  # 局部导入：push_result 里也是这么导的，send_fail_wx 单独被调时必须自己导
    state, detail = wxwork_push.send_fail_alert(
        wx, cfg.get("mingdao") or {}, info, lines or [], log=log)
    if state == "sent":
        log(f"[失败提醒] 已发到：{detail}")
    elif state == "error":
        log(f"警告: 失败提醒没发出去（{detail}）")
    return state


def _task_name(cfg, cfg_path):
    nm = ((cfg.get("_meta") or {}).get("task_name") or "").strip()
    if nm:
        return nm
    base = os.path.basename(cfg_path or "")
    return base[: -len(".task.json")] if base.endswith(".task.json") else base


def main(argv=None):
    if sys.stdout is None:      # 打包成 GUI exe 时可能没有控制台
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = sys.stdout
    argv = list(sys.argv[1:] if argv is None else argv)
    scheduled = "--scheduled" in argv
    want_notify = "--no-result-notify" not in argv
    cfg_path = resolve_cfg_path(argv)
    if not os.path.exists(cfg_path):
        print(f"ERROR: 找不到任务配置文件 {cfg_path}", flush=True)
        return 1
    with open(cfg_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    # 定时任务模式：允许「压缩包没更新就跳过」
    cfg["_scheduled"] = scheduled
    sched = cfg.get("schedule") or {}
    # --push 显式指定，或在任务文件里勾了「跑完自动推送」
    push = ("--push" in argv) or (scheduled and bool(sched.get("push")))

    recent = []          # 最近若干行日志，任务失败时要发给提醒群

    def log(msg):
        line = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
        for s in str(msg).splitlines() or [""]:
            recent.append(f"[{datetime.now().strftime('%H:%M:%S')}] {s}")
        del recent[:-400]
        print(line, flush=True)

    log(f"任务: {os.path.basename(cfg_path)}")
    t0 = time.time()

    # ---- ⑨ 抓取：先把源表下下来（一个任务可以有多个表）
    fetch_items = fetch_json.active_items(cfg)
    if "--fetch-only" in argv:
        b = fetch_json.run_batch(cfg, log=log)
        print("FETCH:", json.dumps(b, ensure_ascii=False, default=str),
              flush=True)
        return 0 if b.get("ok") else 1
    if fetch_items:
        log(f"抓取已启用：先下载 {len(fetch_items)} 个源表")
    try:
        if fetch_items:
            b = fetch_json.run_batch(cfg, log=log)
            if not b["ok"]:
                if (cfg.get("fetch") or {}).get("fail_task", True):
                    # 定时任务弹不出登录框，只列前 6 条够了；真的要动手时
                    # 去软件里点一次「站点登录」。完整清单在各表诊断文件里。
                    raise PipelineError(
                        "抓取失败：" + fetch_json.fail_text(b))
                log("⚠ 有表没抓到，但没勾「失败算任务失败」→ 用已有文件继续")
            # 刚下下来的文件 mtime 就是现在，别被「太新先跳过」挡在门外
            cfg["zip"] = dict(cfg.get("zip") or {})
            cfg["zip"]["min_age_sec"] = 0
            for st in (cfg.get("stages") or []):
                if isinstance(st, dict):
                    z = dict(st.get("zip") or {})
                    z["min_age_sec"] = 0
                    st["zip"] = z
        result = run_pipeline(cfg, log=log)
    except SkipRun as e:
        log(f"SKIP: {e}")
        if want_notify:
            send_result_notice(cfg, cfg_path, "skipped", log,
                               error=str(e), duration=time.time() - t0)
        print("SKIPPED:", str(e), flush=True)
        return 2
    except Exception as e:
        import traceback
        tb = traceback.format_exc()
        log("【出错】\n" + tb)
        # 定时任务是隔离子进程，弹不出登录框：得在日志和提醒里明说「去登一次」，
        # 否则用户看到的就是一句「登录已失效」，不知道下一步做什么。
        if site_login.looks_login_expired(tb):
            log("⚠ 这次是站点登录态过期。定时任务没法自己弹登录框："
                "请在软件里点一下「站点登录」重新登录（账号密码都存着），"
                "下一轮定时就自动恢复正常。")
        dur = time.time() - t0
        if want_notify:
            send_result_notice(cfg, cfg_path, "failed", log,
                               error=tb, duration=dur)
            # 失败提醒是另一条线（报错给盯程序的人），跟着 want_notify 一起开关：
            # 界面统一通知时会传 --no-result-notify，那时界面自己会发，别重复发
            send_fail_wx(cfg, cfg_path, "failed", log, error=tb,
                         duration=dur, lines=recent)
        print("FAILED:", str(e), flush=True)
        return 1
    print("RESULT:", json.dumps(result, ensure_ascii=False), flush=True)
    if push:
        push_result(cfg, result, log)
    if want_notify:
        send_result_notice(cfg, cfg_path, "ok", log, result=result,
                           duration=time.time() - t0)
    return 0


if __name__ == "__main__":
    sys.exit(main())
