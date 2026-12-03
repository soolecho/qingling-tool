# -*- coding: utf-8 -*-
"""抓取项 × 站点会话（site_session）集成测试。全部离线。

覆盖：
  1. site_session 填了站点 → 请求头自动带登录 Cookie
  2. site_session 空 → 原样发，不带 Cookie
  3. 返回登录页 HTML（会话被踢）→ 自动续票重试一次，重试成功
  4. 大票根也过期（续票抛错）→ FetchError 里带「重新登录」提示
  5. 会话续不上时不会无限重试（只试一次）
运行：python test_fetch_site_session.py
"""
import os
import sys
import types

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_json

PASS, FAIL = 0, 0


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


LOGIN_HTML = ('<html><head><title>CAS</title></head><body>'
              '<form id="fm1" action="/cas/login"><input name="lt" '
              'value="LT-1"><input name="execution" value="e1s1">'
              '</form></body></html>')

ITEM = {
    "name": "滞留表",
    "url": "http://report.example.com:8999/hbtm-report/hbtm/report/getTTRetentionInfo",
    "method": "GET",
    "site_session": "report.example.com:8999",
    "paging": {"enabled": "off"},
}


def install_fake_requests(responses, captured):
    """把 fetch_json.requests 换成假模块，按顺序吐响应。"""
    fake = types.ModuleType("fake_requests")
    fake.exceptions = types.SimpleNamespace()

    class FakeResp:
        def __init__(self, r):
            self.status_code = 200
            self.text = r

    def get(url, params=None, headers=None, timeout=None):
        captured.append({"url": url, "headers": dict(headers or {})})
        return FakeResp(responses.pop(0))

    fake.get = get
    fake.post = lambda *a, **kw: (_ for _ in ()).throw(
        AssertionError("不该走 POST"))
    return fake


def main():
    import site_login
    old_requests = fetch_json.requests
    old_chf = site_login.cookie_header_for
    try:
        # ---- 1. 自动带 Cookie
        captured = []
        fetch_json.requests = install_fake_requests(
            ['{"code":"0","data":[{"a":1}]}'], captured)
        site_login.cookie_header_for = (
            lambda url, force_renew=False, **kw: "JSESSIONID=FRESH")
        out = fetch_json.request_once(dict(ITEM))
        check("返回解析成 payload", out["payload"].get("code") == "0")
        check("请求头带了会话 Cookie",
              captured[0]["headers"].get("Cookie") == "JSESSIONID=FRESH",
              str(captured[0]["headers"]))

        # ---- 2. site_session 空 → 不带 Cookie
        captured = []
        fetch_json.requests = install_fake_requests(
            ['{"code":"0","data":[{"a":1}]}'], captured)
        site_login.cookie_header_for = lambda url, force_renew=False, **kw: \
            (_ for _ in ()).throw(AssertionError("不该来取会话"))
        item2 = dict(ITEM)
        item2["site_session"] = ""
        fetch_json.request_once(item2)
        check("没配站点就原样发", "Cookie" not in captured[0]["headers"])

        # ---- 3. 会话被踢 → 续票重试一次成功
        calls = []

        def chf(url, force_renew=False, **kw):
            calls.append(force_renew)
            return "JSESSIONID=DEAD" if not force_renew else "JSESSIONID=NEW"

        site_login.cookie_header_for = chf
        captured = []
        fetch_json.requests = install_fake_requests(
            [LOGIN_HTML, '{"code":"0","data":[{"a":1}]}'], captured)
        out = fetch_json.request_once(dict(ITEM))
        check("被踢后重试拿到数据", out["payload"].get("code") == "0")
        check("第一次带旧票", captured[0]["headers"].get("Cookie")
              == "JSESSIONID=DEAD")
        check("重试带新票", captured[1]["headers"].get("Cookie")
              == "JSESSIONID=NEW")
        check("重试时走强制续票", calls == [False, True], str(calls))

        # ---- 4. 大票根也过期 → 报错带「重新登录」
        def chf2(url, force_renew=False, **kw):
            if force_renew:
                raise site_login.SiteLoginError(
                    "站点 report.example.com:8999 的登录会话已失效（大票根过期）。"
                    "请打开软件「站点登录」重新登录一次")
            return "JSESSIONID=DEAD"

        site_login.cookie_header_for = chf2
        captured = []
        fetch_json.requests = install_fake_requests([LOGIN_HTML], captured)
        try:
            fetch_json.request_once(dict(ITEM))
            check("续不上要报错", False, "没抛")
        except fetch_json.FetchError as e:
            check("续不上要报错", "重新登录" in str(e), str(e)[:80])

        # ---- 5. 重试还是 HTML → 只试一次，把原错误抛出来
        def chf3(url, force_renew=False, **kw):
            return "JSESSIONID=ALSO-DEAD"

        site_login.cookie_header_for = chf3
        captured = []
        fetch_json.requests = install_fake_requests(
            [LOGIN_HTML, LOGIN_HTML], captured)
        try:
            fetch_json.request_once(dict(ITEM))
            check("重试失败最终报错", False, "没抛")
        except fetch_json.FetchError:
            check("重试失败最终报错", True)
        check("只重试一次（两笔请求）", len(captured) == 2, str(len(captured)))

        # ---- 6. JSON 明说登录失效 → 同样自动续票重试
        calls = []

        def chf_json(url, force_renew=False, **kw):
            calls.append(force_renew)
            return "JSESSIONID=DEAD" if not force_renew else "JSESSIONID=NEW"

        site_login.cookie_header_for = chf_json
        captured = []
        fetch_json.requests = install_fake_requests(
            ['{"code":"1","msg":"登录失效，请重新登录","data":null}',
             '{"code":"0","data":[{"a":1}]}'], captured)
        out = fetch_json.request_once(dict(ITEM))
        check("JSON 登录失效重试后拿到数据", out["payload"].get("code") == "0")
        check("JSON 登录失效只续票一次", calls == [False, True], str(calls))
        check("JSON 重试换了新票",
              captured[1]["headers"].get("Cookie") == "JSESSIONID=NEW")

        # ---- 7. 指定了站点但没有对应会话 → 明确报错，不裸奔请求
        site_login.cookie_header_for = lambda *a, **kw: None
        captured = []
        fetch_json.requests = install_fake_requests(
            ['{"code":"0","data":[]}'], captured)
        try:
            fetch_json.request_once(dict(ITEM))
            check("没有会话不能静默发请求", False, "没抛异常")
        except fetch_json.FetchError as e:
            check("没有会话不能静默发请求", "站点登录" in str(e), str(e))
        check("没有会话时一笔请求都不发", len(captured) == 0, str(len(captured)))

        # ---- 8. 翻页时每页都带 Cookie（paging 传 body 不传 headers 的路）
        captured = []
        site_login.cookie_header_for = (
            lambda url, force_renew=False, **kw: "JSESSIONID=PAGE")
        fetch_json.requests = install_fake_requests(
            ['{"code":"0","count":2,"data":[{"a":1}]}',
             '{"code":"0","count":2,"data":[{"a":2}]}'], captured)
        item3 = dict(ITEM)
        item3["paging"] = {"enabled": "on", "start_key": "start",
                           "limit_key": "limit", "size": 1,
                           "max_pages": 5, "page_retry": 1,
                           "missing_retry": 0, "on_incomplete": "abort"}
        payload, pages, note = fetch_json.fetch_all(item3, None, None)
        check("翻页两页都带会话 Cookie",
              all(c["headers"].get("Cookie") == "JSESSIONID=PAGE"
                  for c in captured),
              str([c["headers"].get("Cookie") for c in captured]))
    finally:
        fetch_json.requests = old_requests
        site_login.cookie_header_for = old_chf

    print()
    print(f"通过 {PASS} / 失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
