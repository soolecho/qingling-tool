# -*- coding: utf-8 -*-
"""
明道云接口内网自检（在能访问 mingdao.example.com 的机器上运行）
=========================================================
目的：一次跑完，把「真实返回结构 + 可用签名算法」抓成报告发回来，
      外面的人就能照着把字段映射、上传逻辑一次调对，不用来回猜。

用法：
    python md_selftest.py --appkey 你的AppKey --secret 你的SecretKey
    python md_selftest.py --appkey XXX --secret YYY ^
        --base http://mingdao.example.com:8880/nocode/api ^
        --worksheet 工作表ID --rows 5 --out md_report.txt

它会做 5 件事：
  1. 自动试 8 种签名组合，找出服务端认的那一种（返回 10102 就是没对上）
  2. 拉应用信息 → 列出所有工作表
  3. 打一个工作表的字段结构（controlId / 名称 / 类型编号 / 是否必填）
  4. 拉几行真实数据，看清字段返回格式（日期/成员/选项长什么样）
  5. 把全过程写进报告文件，并生成可用的 mingdao_config.json

⚠️ 报告里 AppKey/SecretKey 会脱敏；数据样本是真实业务数据，注意内部传递范围。
"""

import argparse
import base64
import hashlib
import json
import sys
import time
import traceback

try:
    import requests
except ImportError:
    print("缺少 requests：请先执行  pip install requests")
    sys.exit(1)

# 签名实现复用主程序，避免自检脚本和实际客户端各写一套、试的组合对不上
from mingdao_client import SIGN_CANDIDATES, SignMaker  # noqa: E402

CANDIDATES = list(SIGN_CANDIDATES)


class Recorder:
    """把打印同时写进报告文件。"""

    def __init__(self, path):
        self.path = path
        self.lines = []

    def __call__(self, *args):
        text = " ".join(str(a) for a in args)
        print(text)
        self.lines.append(text)

    def save(self):
        with open(self.path, "w", encoding="utf-8") as f:
            f.write("\n".join(self.lines))
        print(f"\n报告已保存: {self.path}")


def mask(s, keep=4):
    s = s or ""
    if len(s) <= keep * 2:
        return "*" * len(s)
    return s[:keep] + "*" * (len(s) - keep * 2) + s[-keep:]


def make_sign(secret, app_key, cand):
    """按候选算法算 (sign, timestamp)（复用 mingdao_client，逻辑只有一份）。

    注意返回的是**一对**：服务端要用请求里的 timestamp 复算 sign，
    两个值必须是同一次取的。
    """
    s = SignMaker(
        secret, app_key, mode=cand["mode"],
        order=cand["order"] or ("secret_key", "app_key", "timestamp"),
        use_timestamp=cand["use_ts"], ts_unit=cand["unit"],
        use_hmac=cand["hmac"])
    return s.sign_and_ts()


def auth_params(appkey, sign, ts):
    """appKey + sign (+ timestamp)，与客户端 _auth() 完全一致。"""
    p = {"appKey": appkey, "sign": sign}
    if ts is not None:
        p["timestamp"] = ts
    return p


def call(session, method, url, params=None, payload=None, timeout=20):
    """原样返回 (status, body_text, json_or_None)。"""
    try:
        if method == "GET":
            r = session.request(method, url, params=params, timeout=timeout)
        else:
            r = session.request(method, url, params=params, json=payload,
                                headers={"Content-Type": "application/json"},
                                timeout=timeout)
        try:
            return r.status_code, r.text, r.json()
        except ValueError:
            return r.status_code, r.text, None
    except requests.exceptions.RequestException as e:
        return None, f"网络异常: {e}", None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default="http://mingdao.example.com:8880/nocode/api")
    ap.add_argument("--appkey", required=True)
    ap.add_argument("--secret", default="")
    ap.add_argument("--worksheet", default="", help="指定工作表ID，默认取第一个")
    ap.add_argument("--rows", type=int, default=5, help="采样行数")
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    out = args.out or ("md_report_%s.txt" % time.strftime("%Y%m%d-%H%M%S"))
    say = Recorder(out)
    base = args.base.rstrip("/")
    for suffix in ("/v1/open", "/v2/open"):
        if base.endswith(suffix):
            base = base[: -len(suffix)]
            say(f"（地址已归一，去掉 {suffix}）")
    session = requests.Session()

    say("=" * 70)
    say("明道云接口内网自检")
    say("时间:", time.strftime("%Y-%m-%d %H:%M:%S"))
    say("服务地址:", base)
    say("AppKey:", mask(args.appkey))
    say("SecretKey:", mask(args.secret) if args.secret else "(空)")
    say("=" * 70)

    # ---------- 1. 试签名
    say("\n【1】试签名组合（app/get）")
    url_v1 = f"{base}/v1/open/app/get"
    good = None
    for cand in CANDIDATES:
        desc = cand["desc"]
        sign, ts = make_sign(args.secret, args.appkey, cand)
        status, text, js = call(session, "GET", url_v1,
                                params=auth_params(args.appkey, sign, ts))
        code = (js or {}).get("error_code")
        ok = bool(js) and js.get("success") is True
        say(f"  [{desc}]  HTTP={status} error_code={code} "
            f"{'✔ 打通' if ok else ('签名不对' if code == 10102 else
                                   ('AppKey不对' if code == 10101 else '未知'))}")
        if not ok:
            body = (text or "")[:300].replace("\n", " ")
            say(f"      返回: {body}")
        if ok:
            good = (cand, js)
            break
        time.sleep(0.2)

    if not good:
        say("\n❌ 所有组合都没通。请检查：")
        say("   · AppKey 是否复制完整（文档页「应用授权」里那串）")
        say("   · SecretKey 是否正确、有没有多余空格")
        say("   · 这台机器能否访问该地址（先用浏览器打开 base 看有没有响应）")
        say("   · 若返回 10105/10106，是令牌失效，需管理员重新生成")
        say("\n把这份报告发回来，我看返回码判断下一步。")
        say.save()
        return 1

    cand_ok, app_json = good
    name = cand_ok["mode"]
    say(f"\n✅ 可用签名: {cand_ok['desc']}")
    say(f"   mode={name}, 带时间戳={cand_ok['use_ts']}, "
        f"单位={cand_ok['unit']}, HMAC={cand_ok['hmac']}, "
        f"order={list(cand_ok['order'] or [])}")
    say("   程序会按这些字段自动复现；也可以写进 mingdao_config.json")

    # ---------- 2. 应用信息
    say("\n【2】应用信息")
    data = app_json.get("data") or {}
    say("  appId:", data.get("appId"), "| projectId:", data.get("projectId"))
    say("  应用名:", data.get("name"))

    sheets = []

    def walk(sections, depth=0):
        for sec in sections or []:
            for item in sec.get("items") or []:
                if item.get("type") == 0:
                    sheets.append(item)
                    say(f"  {'  ' * depth}· {item.get('name')}  "
                        f"id={item.get('id')}  alias={item.get('alias')}  "
                        f"(分组: {sec.get('name')})")
            walk(sec.get("childSections"), depth + 1)

    say("\n  工作表列表：")
    walk(data.get("sections"))
    say(f"  共 {len(sheets)} 个工作表")

    if not sheets:
        say("  没有解析到工作表（type=0）。下面是原始返回，供排查：")
        say(json.dumps(app_json, ensure_ascii=False, indent=2)[:4000])
        say.save()
        return 0

    # ---------- 3&4. 选一个工作表看结构 + 数据
    ws_id = args.worksheet or sheets[0].get("id")
    ws_name = next((s["name"] for s in sheets if s.get("id") == ws_id),
                   sheets[0].get("name"))
    say(f"\n【3】工作表结构: {ws_name}  id={ws_id}")

    url_info = f"{base}/v2/open/worksheet/getWorksheetInfo"

    def fresh_auth():
        """每次都现算：sign 与 timestamp 必须成对，复用旧的会过期。"""
        s, t = make_sign(args.secret, args.appkey, cand_ok)
        return auth_params(args.appkey, s, t)

    auth = fresh_auth()
    status, text, js = call(session, "POST", url_info,
                            params=dict(auth),
                            payload={**auth, "worksheetId": ws_id})
    say("  HTTP:", status, "error_code:", (js or {}).get("error_code"))
    if not (js and js.get("success")):
        say("  返回:", (text or "")[:1500])
    else:
        info = js.get("data") or {}
        views = info.get("views") or []
        say(f"  视图: {[(v.get('viewId'), v.get('name')) for v in views]}")
        ctrls = info.get("controls") or []
        say(f"  字段 {len(ctrls)} 个：")
        say(f"    {'type':>5}  {'controlId':<26} {'名称':<14} 必填 标题 别名")
        for c in ctrls:
            say(f"    {str(c.get('type')):>5}  {str(c.get('controlId')):<26} "
                f"{str(c.get('controlName'))[:12]:<14} "
                f"{str(c.get('required')):<4} {str(c.get('attribute')):<4} "
                f"{c.get('alias') or ''}")

        # ---------- 4. 采样数据
        view_id = views[0].get("viewId") if views else ""
        say(f"\n【4】数据样本（viewId={view_id}，取 {args.rows} 行）")
        url_rows = f"{base}/v2/open/worksheet/getFilterRows"
        auth = fresh_auth()
        payload = {**auth, "worksheetId": ws_id, "viewId": view_id,
                   "pageSize": max(1, args.rows), "pageIndex": 1,
                   "listType": 1, "useControlId": True}
        status, text, rjs = call(session, "POST", url_rows,
                                 params=dict(auth), payload=payload)
        say("  HTTP:", status, "error_code:", (rjs or {}).get("error_code"))
        if not (rjs and rjs.get("success")):
            say("  返回:", (text or "")[:1500])
            say("  尝试不带 viewId 再查一次…")
            payload.pop("viewId", None)
            status, text, rjs = call(session, "POST", url_rows,
                                     params=dict(auth), payload=payload)
            say("  HTTP:", status, "error_code:", (rjs or {}).get("error_code"))
        if rjs and rjs.get("success"):
            d = rjs.get("data") or {}
            rows = d.get("rows") or []
            say(f"  返回 total={d.get('total')}，本页 {len(rows)} 行")
            say("  首行原样 JSON（重点看日期/成员/选项是怎么返回的）：")
            say(json.dumps(rows[0], ensure_ascii=False, indent=2)[:3000]
                if rows else "  (空表)")
        else:
            say("  返回:", (text or "")[:1500])

    # ---------- 5. 生成可用配置
    cfg = {
        "base_url": base,
        "app_key": args.appkey,
        "secret_key": args.secret,
        "sign_mode": name,          # hap / legacy / hap_lower
        "sign_algo": "sha256",
        "sign_order": list(cand_ok["order"] or
                           ["secret_key", "app_key", "timestamp"]),
        "sign_use_timestamp": cand_ok["use_ts"],
        "sign_hmac": cand_ok["hmac"],
        "sign_ts_unit": cand_ok["unit"],
        "use_control_id": True,
        "timeout": 30,
        "retries": 2,
    }
    with open("mingdao_config.json", "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    say(f"\n【5】已写出 mingdao_config.json（签名组合用的是打通的这组）")
    say("      把它放到 qingling-tool 目录即可，界面「接口配置文件」指向它，"
        "或直接在界面填 AppKey/密钥。")

    say("\n" + "=" * 70)
    say("完成。请把本报告文件发回来（含上面的字段表和样本 JSON），")
    say("我据此把字段映射、日期/成员格式、上传逻辑一次定死。")
    say("=" * 70)
    say.save()
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc()
        sys.exit(2)
