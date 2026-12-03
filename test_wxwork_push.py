# -*- coding: utf-8 -*-
"""wxwork_push 单元测试：时间格式化 / 清单展开 / token 读取 / 发送顺序。

不发真请求：requests.get / post 全部换成假的，只检查「按什么顺序、带了什么参数」。
运行：python test_wxwork_push.py
"""

import json
import os
import sys
import tempfile
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import wxwork_push as wp

FAILS = []


def chk(name, cond, detail=""):
    print(("  OK  " if cond else "  FAIL") + " " + name
          + ("" if cond else f"  →  {detail}"))
    if not cond:
        FAILS.append(name)


# ---------------------------------------------------------------- 1. 时间格式化

print("1) 文字里的时间格式化")
now = datetime(2026, 10, 29, 14, 5, 37)
chk("{date}", wp.format_text("日期:{date}", now=now) == "日期:2026-10-29",
    wp.format_text("日期:{date}", now=now))
chk("{time}", wp.format_text("时间:{time}", now=now) == "时间:14:05",
    wp.format_text("时间:{time}", now=now))
chk("{datetime}",
    wp.format_text("{datetime}", now=now) == "2026-10-29 14:05:37",
    wp.format_text("{datetime}", now=now))
chk("{week}", wp.format_text("{week}", now=now) == "星期四",
    wp.format_text("{week}", now=now))
chk("{now:自定义格式}",
    wp.format_text("{now:%Y年%m月%d日 %H时%M分}", now=now)
    == "2026年10月29日 14时05分",
    wp.format_text("{now:%Y年%m月%d日 %H时%M分}", now=now))
chk("{now} 不带格式 = 完整时间",
    wp.format_text("{now}", now=now) == "2026-10-29 14:05:37",
    wp.format_text("{now}", now=now))
chk("写错的格式原样保留，不炸",
    wp.format_text("x{now:%Q}y", now=now) == "x{now:%Q}y",
    wp.format_text("x{now:%Q}y", now=now))
chk("未知占位符原样保留",
    wp.format_text("{foo}", now=now) == "{foo}",
    wp.format_text("{foo}", now=now))
chk("正文里的普通花括号不炸",
    wp.format_text("a{ b }c", now=now) == "a{ b }c",
    wp.format_text("a{ b }c", now=now))
chk("运行信息占位符",
    wp.format_text("{task}/{rows}行/{images}张",
                   {"task": "每日通报", "rows": 10918, "images": ["a", "b"]},
                   now=now) == "每日通报/10918行/2张",
    wp.format_text("{task}/{rows}行/{images}张",
                   {"task": "每日通报", "rows": 10918, "images": ["a", "b"]},
                   now=now))
chk("多行模板保留换行",
    wp.format_text("第一行\n第二行 {date}", now=now).count("\n") == 1,
    repr(wp.format_text("第一行\n第二行 {date}", now=now)))
chk("空模板 = 空串", wp.format_text("", now=now) == "")

# ---------------------------------------------------------------- 2. 群名拆分

print("2) 群名拆分")
chk("中文逗号", wp.split_groups("A群，B群") == ["A群", "B群"],
    wp.split_groups("A群，B群"))
chk("英文逗号 + 空格",
    wp.split_groups(" A群 , B群 ") == ["A群", "B群"],
    wp.split_groups(" A群 , B群 "))
chk("换行 + 分号 + 顿号",
    wp.split_groups("A群\nB群;c群、d群") == ["A群", "B群", "c群", "d群"],
    wp.split_groups("A群\nB群;c群、d群"))
chk("重复去掉且保序", wp.split_groups("A群,B群,A群") == ["A群", "B群"],
    wp.split_groups("A群,B群,A群"))
chk("空的 → []", wp.split_groups("   ") == [], wp.split_groups("   "))

# ---------------------------------------------------------------- 3. 清单展开

print("3) 发送清单展开")


def mk_img(dirname, name):
    p = os.path.join(dirname, name)
    with open(p, "wb") as f:
        f.write(b"x")
    return p


tmp = tempfile.mkdtemp(prefix="wxplan_")
img1 = mk_img(tmp, "通报.png")
img2 = mk_img(tmp, "社服站.png")
xlsx = os.path.join(tmp, "在途装机工单-20261029.xlsx")
with open(xlsx, "wb") as f:
    f.write(b"x")

info = {"images": [img1, img2], "output": xlsx, "task": "T", "rows": 3}
plan = wp.build_plan({"items": [
    {"type": "text", "content": "hi {date}"},
    {"type": "image", "content": ""},
    {"type": "file", "content": ""},
]}, info)
chk("3 条 → 文字1 + 图片2 + 文件1 = 4 步", len(plan) == 4, plan)
chk("顺序：先文字再图片再文件",
    [p[0] for p in plan] == ["text", "image", "image", "file"],
    [p[0] for p in plan])
chk("文字已替换时间", plan[0][1].startswith("hi 20"), plan[0][1])
chk("文件默认是成品表", plan[-1][1] == xlsx, plan[-1][1])

plan2 = wp.build_plan({"items": [
    {"type": "image", "content": "通报.png"},
    {"type": "image", "content": "社服"},
]}, info)
chk("按文件名精确挑图", plan2[0] == ("image", img1), plan2[0])
chk("按关键字模糊挑图", plan2[1] == ("image", img2), plan2[1])

plan3 = wp.build_plan({"items": [
    {"type": "text", "content": "a", "enabled": False},
    {"type": "text", "content": "b", "enabled": True},
]}, info)
chk("未勾启用的条目跳过", plan3 == [("text", "b")], plan3)

plan4 = wp.build_plan({"items": [
    {"type": "text", "content": "先文件后文字式顺序"},
    {"type": "file", "content": xlsx},
    {"type": "text", "content": "收尾"},
]}, info)
chk("自定义顺序原样保留",
    [p[0] for p in plan4] == ["text", "file", "text"], plan4)

try:
    wp.build_plan({"items": [{"type": "image", "content": "不存在的.png"}]}, info)
    chk("图片找不到要报错", False, "没抛异常")
except wp.WechatError as e:
    chk("图片找不到要报错，且列出可用图", "通报.png" in str(e), str(e))

try:
    wp.build_plan({"items": [{"type": "file", "content": "D:/没有这个.xlsx"}]}, info)
    chk("文件不存在要报错", False, "没抛异常")
except wp.WechatError:
    chk("带目录的路径找不到要报错", True)

# ---- 文件条目里的名字模板（「在途…清理 {now:%m月%d日}」这类）
today_cn = datetime.now().strftime("%m月%d日")
p5 = wp.build_plan({"items": [
    {"type": "file", "content": "在途装机工单超时占比、延伸服务清理 {now:%m月%d日}"},
]}, info)
chk("名字里的 {now:…} 会展开成日期",
    p5[0][2] == f"在途装机工单超时占比、延伸服务清理 {today_cn}.xlsx", p5)
chk("名字模板 → 发的还是成品表", p5[0][1] == xlsx, p5)
chk("留空发成品表时不带改名", plan[-1] == ("file", xlsx), plan[-1])

p6 = wp.build_plan({"items": [{"type": "file", "content": xlsx}]}, info)
chk("指向已存在的文件 → 用那个文件、不改名", p6[0] == ("file", xlsx), p6)

p7 = wp.build_plan({"items": [
    {"type": "file", "content": "在途装机工单-20261029"},
]}, info)
chk("只写名字没写扩展名、但同名 .xlsx 在 → 直接用它",
    p7[0] == ("file", xlsx), p7)

# 固定时间也必须生效（跨零点那种情况不能靠「现在」）
chk("format_text 传了 now 就用它",
    wp.format_text("{now:%m月%d日}", {}, now=datetime(2026, 10, 30, 18, 45))
    == "10月30日",
    wp.format_text("{now:%m月%d日}", {}, now=datetime(2026, 10, 30, 18, 45)))

p8, tmps = wp._apply_send_book([("file", xlsx, "改过的名字.xlsx")],
                               {"mode": "off"}, info, log=lambda *_: None)
chk("发精选表时「改名」不会丢", p8 == [("file", xlsx, "改过的名字.xlsx")], p8)

p9, _ = None, None
import send_book
_real_prepare = send_book.prepare
send_book.prepare = lambda p, cfg, log=None: (p + ".发送版.xlsx", [])
try:
    p9, _ = wp._apply_send_book([("file", xlsx, "改过的名字.xlsx")],
                                {"mode": "picked", "sheets": ["Sheet1"]},
                                info, log=lambda *_: None)
finally:
    send_book.prepare = _real_prepare
chk("改名要跟着精选表一起走（换了路径也不丢）",
    p9 and p9[0] == ("file", xlsx + ".发送版.xlsx", "改过的名字.xlsx"), p9)

try:
    wp.build_plan({"items": [{"type": "file", "content": "D:/没有这个.xlsx"}]}, info)
except wp.WechatError as e:
    chk("带目录的路径不存在，错误信息里保留原名", "没有这个" in str(e), str(e))

try:
    wp.build_plan({"items": [{"type": "video"}]}, info)
    chk("未知类型要报错", False, "没抛异常")
except wp.WechatError as e:
    chk("未知类型要报错", "video" in str(e), str(e))

chk("清单为空 → 空计划", wp.build_plan({"items": []}, info) == [])

# ---------------------------------------------------------------- 4. token 读取

print("4) 从明道云读 token")
import mingdao_push


class FakeMd:
    def __init__(self, rows):
        self.rows = rows
        self.asked = []

    def fetch_rows(self, ws, log=None):
        self.asked.append(ws)
        return list(self.rows)

    def find_row_by_key(self, ws, cid, val):
        return None


class Row(dict):
    """明道云的行：controlId 直接当 key。"""


rows = [
    Row({"ctl_tok": "OLD-TOKEN-1111", "ctime": 1000}),
    Row({"ctl_tok": "NEW-TOKEN-9999", "ctime": 3000}),
    Row({"ctime": 4000}),                       # 没有 token 的行要跳过
]
fake = FakeMd(rows)
mingdao_push.make_client = lambda cfg: fake

tok = wp.read_token({"app_key": "x"}, {
    "token_mode": "mingdao", "token_ws": "ws_tok", "token_control_id": "ctl_tok",
}, log=lambda *a: None)
chk("多行时取最新那条", tok == "NEW-TOKEN-9999", tok)

tok2 = wp.read_token({"app_key": "x"}, {
    "token_mode": "mingdao", "token_ws": "ws_tok", "token_control_id": "ctl_tok",
    "token_latest": False,
}, log=lambda *a: None)
chk("关掉「取最新」就用第一条有值的", tok2 == "OLD-TOKEN-1111", tok2)

tok3 = wp.read_token({}, {"token_mode": "manual", "token_text": " MANUAL-TOK "},
                     log=lambda *a: None)
chk("手动模式直接用填的（去空格）", tok3 == "MANUAL-TOK", tok3)

for bad, why in (
        ({"token_mode": "manual", "token_text": ""}, "手填但空"),
        ({"token_mode": "mingdao", "token_ws": "", "token_control_id": "x"}, "没选表"),
        ({"token_mode": "mingdao", "token_ws": "ws_tok",
          "token_control_id": ""}, "没选字段"),
):
    try:
        wp.read_token({}, bad, log=lambda *a: None)
        chk(f"{why} 要报错", False, "没抛异常")
    except wp.WechatError:
        chk(f"{why} 要报错", True)

empty = FakeMd([Row({"ctime": 1})])
mingdao_push.make_client = lambda cfg: empty
try:
    wp.read_token({}, {"token_mode": "mingdao", "token_ws": "w",
                       "token_control_id": "c"}, log=lambda *a: None)
    chk("字段里没 token 要报错", False, "没抛异常")
except wp.WechatError as e:
    chk("字段里没 token 要报错", "没读到" in str(e), str(e))

# ---------------------------------------------------------------- 5. 发送顺序

print("5) 发送顺序与参数（不打真网络）")
mingdao_push.make_client = lambda cfg: FakeMd(
    [Row({"ctl_tok": "TK123456", "ctime": 1})])

CALLS = []


class FakeResp:
    def __init__(self, data, status=200):
        self._d = data
        self.status_code = status
        self.text = json.dumps(data, ensure_ascii=False)

    def json(self):
        return self._d


def fake_get(url, params=None, timeout=None):
    CALLS.append(("GET", url, dict(params or {})))
    return FakeResp({"ok": True, "seq": len(CALLS)})


def fake_post(url, files=None, timeout=None, params=None, data=None):
    name = files["file"][0] if files else "?"
    CALLS.append(("POST", url, {"file": name, "token": (params or {}).get("token")}))
    return FakeResp({"url": f"https://cdn.example.com/{name}"})


wp.requests.get = fake_get
wp.requests.post = fake_post

wx_cfg = {
    "enabled": True,
    "token_mode": "mingdao", "token_ws": "ws_tok", "token_control_id": "ctl_tok",
    "groups": "A群，B群",
    "group_interval_ms": 0,
    "items": [
        {"type": "text", "content": "标题 {date}"},
        {"type": "image", "content": "通报.png"},
        {"type": "file", "content": ""},
    ],
}
CALLS.clear()
msg = wp.send_all(wx_cfg, {"app_key": "x"}, info, log=lambda *a: None)
seq = [(c[0], c[1].rsplit("/", 1)[-1]) for c in CALLS]
chk("两个群各发一遍，共 10 次调用", len(CALLS) == 10, seq)
chk("顺序：文字→上传→图片→上传→文件，且按群分块",
    seq == [("GET", "900"), ("POST", "wxwork"), ("GET", "901"),
            ("POST", "wxwork"), ("GET", "902")] * 2, seq)
chk("结果摘要含群数与条数",
    "2 个群" in msg and "3 条" in msg and "共 6 条" in msg, msg)

text_call = CALLS[0][2]
chk("文字请求带 wxId", text_call.get("wxId") == "A群", text_call)
chk("文字请求带 token", text_call.get("token") == "TK123456", text_call)
chk("文字请求带 robotId", text_call.get("robotId") == "wxid_of26f4f23iqf22",
    text_call)
chk("文字正文已替换时间", text_call.get("message", "").startswith("标题 20"),
    text_call.get("message"))
chk("图片请求带上传后的 url",
    CALLS[2][2].get("imagePath") == "https://cdn.example.com/通报.png",
    CALLS[2][2])
chk("文件请求带 file_name",
    CALLS[4][2].get("file_name") == os.path.basename(xlsx), CALLS[4][2])
chk("第二个群用的是 B群",
    [c[2].get("wxId") for c in CALLS[5:] if c[2].get("wxId")] == ["B群"] * 3,
    [c[2].get("wxId") for c in CALLS[5:]])

# 失败要中断并说清是哪一步
def boom_get(url, params=None, timeout=None):
    CALLS.append(("GET", url, dict(params or {})))
    return FakeResp({"code": 500, "message": "token 失效"}, 200)


wp.requests.get = boom_get
CALLS.clear()
try:
    wp.send_all(wx_cfg, {"app_key": "x"}, info, log=lambda *a: None)
    chk("接口报错要抛出来", False, "没抛异常")
except wp.WechatError as e:
    chk("接口报错要抛，且指出群和序号",
        "A群" in str(e) and "第 1 条" in str(e) and "token 失效" in str(e), str(e))

# HTTP 500 也要报
wp.requests.get = lambda url, params=None, timeout=None: FakeResp(
    {"e": 1}, status=500)
try:
    wp.send_all(wx_cfg, {"app_key": "x"}, info, log=lambda *a: None)
    chk("HTTP 500 要抛", False, "没抛异常")
except wp.WechatError as e:
    chk("HTTP 500 要抛，带状态码", "500" in str(e), str(e))

# 发文件的超时：服务端要先下载再转进群，不能沿用发文字的 20 秒
TIMEOUTS = []


def timed_get(url, params=None, timeout=None):
    TIMEOUTS.append(timeout)
    if "902" in str(url):
        return FakeResp({"result": {"code": 200, "msg": "发送成功"}})
    return FakeResp({"result": {"code": 200, "msg": "发送成功"}})


wp.requests.get = timed_get
TIMEOUTS.clear()
wp.send_all(dict(wx_cfg, file_timeout=150), {"app_key": "x"}, info,
            log=lambda *a: None)
file_to = [t for t in TIMEOUTS if t == 150]
chk("发文件用配置的 file_timeout", bool(file_to), TIMEOUTS)
chk("发文字还是 20 秒（不受影响）", 20 in TIMEOUTS, TIMEOUTS)

chk("默认 file_timeout 是 180",
    wp.WechatApi("t" * 36, log=lambda *a: None).file_timeout == 180,
    wp.WechatApi("t" * 36, log=lambda *a: None).file_timeout)
chk("file_timeout 配成垃圾值也不会 0 秒超时",
    wp.WechatApi("t" * 36, log=lambda *a: None,
                 file_timeout="abc").file_timeout == 180, None)


def timeout_get(url, params=None, timeout=None):
    if "902" in str(url):
        raise wp.requests.Timeout("read timed out")
    return FakeResp({"result": {"code": 200, "msg": "发送成功"}})


wp.requests.get = timeout_get
try:
    wp.send_all(wx_cfg, {"app_key": "x"}, info, log=lambda *a: None)
    chk("发文件超时要报错", False, "没抛异常")
except wp.WechatError as e:
    msg = str(e)
    chk("发文件超时说的话能看懂（可能已经发出去了）",
        "超时" in msg and "群里" in msg and "别急着重发" in msg, msg)


# 未启用 / 没填群 / 清单空
chk("未启用直接返回提示",
    "未启用" in wp.send_all({"enabled": False}, {}, info, log=lambda *a: None))
for cfg, why in (
        ({"enabled": True, "groups": "", "items": [{"type": "text", "content": "x"}]},
         "没填群"),
        ({"enabled": True, "groups": "A群", "items": []}, "清单空"),
):
    try:
        wp.send_all(cfg, {}, info, log=lambda *a: None)
        chk(f"{why} 要报错", False, "没抛异常")
    except wp.WechatError:
        chk(f"{why} 要报错", True)

# ---------------------------------------------------------------- 6. 测试读取

print("6) 「测试读取 token」的脱敏显示")
mingdao_push.make_client = lambda cfg: FakeMd(
    [Row({"ctl_tok": "abcdefghijklmnop", "ctime": 1})])
shown = wp.test_token({"app_key": "x"}, {
    "token_mode": "mingdao", "token_ws": "w", "token_control_id": "ctl_tok"},
    log=lambda *a: None)
chk("长 token 只露头尾", "abcdef" not in shown and "…" in shown, shown)
mingdao_push.make_client = lambda cfg: FakeMd(
    [Row({"ctl_tok": "short", "ctime": 1})])
shown2 = wp.test_token({"app_key": "x"}, {
    "token_mode": "mingdao", "token_ws": "w", "token_control_id": "ctl_tok"},
    log=lambda *a: None)
chk("短 token 打星号", "*" in shown2 and "short" not in shown2, shown2)

print()
if FAILS:
    print(f"失败 {len(FAILS)} 项：" + "、".join(FAILS))
    sys.exit(1)
print("全部通过")
