# -*- coding: utf-8 -*-
"""微信群发送（内部 fryWechat 接口）—— 纯逻辑 + 网络，不依赖 PyQt。

为什么要单独一个模块：
  · 界面进程（main.py）用它按清单发；定时子进程（run_once.py）也发，
    子进程里不能 import PyQt。
  · token 每半小时换一次，所以**每次发送前现读**，不做进程内缓存：
    缓存住的话，半小时后定时任务必然报 token 失效。

接口（都在 api.iorai.com 上，见现场给的那套内部接口）：
  POST /File/Upload/wxwork        multipart file=...  → {"url": "..."}
  GET  /Interface/weifang/900     文字  message=...
  GET  /Interface/weifang/901     图片  imagePath=<上传返回的 url>
  GET  /Interface/weifang/902     文件  filePath=<url>&file_name=...

任务文件里的 wechat 段（默认值见 defaults.DEFAULT_WECHAT）：
  {
    "enabled": False,
    "token_mode": "mingdao",          # mingdao=从明道云字段读 / manual=手填
    "token_text": "",                 # manual 模式的 token
    "token_ws": "", "token_ws_name": "",
    "token_control_id": "", "token_field_name": "",
    "token_row_field": "", "token_row_value": "",  # 可选：先按字段定位到某一行
    "token_latest": True,             # 表里有多条时取最新那条
    "groups": "装机清零通报群",        # 群名，多个用逗号/换行分隔
    "base_url": "https://api.iorai.com",
    "robot_id": "wxid_of26f4f23iqf22",
    "items": [                        # 发送清单，**按数组顺序发**
      {"type": "text",  "enabled": True, "content": "..."},
      {"type": "image", "enabled": True, "content": ""},   # 空=本次全部截图
      {"type": "file",  "enabled": True, "content": ""},   # 空=成品表
    ],
  }

文字内容的时间占位符（发送那一刻取值，不是生成那一刻）：
  {date}            2026-10-29
  {time}            14:05
  {datetime}        2026-10-29 14:05:37
  {week}            星期四
  {now:%m月%d日}    2026 这种自定义格式，冒号后面直接写 strftime 格式
另有 {task} {rows} {images} {output} {file} {status} 等运行信息。

「文件」条目也认这些占位符，而且非空时有两种意思：
  已存在的路径      → 发那个文件；
  只是一个名字      → 发成品表，但发出去改叫这个名字
                     （例：在途装机工单超时占比、延伸服务清理 {now:%m月%d日}）
"""

import os
import re
import time
from datetime import datetime

import requests

import xlsx_slim
from defaults import DEFAULT_WECHAT

UPLOAD_PATH = "/File/Upload/wxwork"
PATH_TEXT = "/Interface/weifang/900"
PATH_IMAGE = "/Interface/weifang/901"
PATH_FILE = "/Interface/weifang/902"

TYPE_CN = {"text": "文字", "image": "图片", "file": "文件"}

# {now:格式} —— 格式里不允许再出现花括号，避免和正文的 {} 打架
_NOW_RE = re.compile(r"\{now(?::([^{}]*))?\}")


class WechatError(Exception):
    pass


# ------------------------------------------------------------------ 配置

def _truthy(value, default=True):
    """配置里的布尔值可能是 True / "false" / 0，统一解释。"""
    if value is None:
        return default
    if isinstance(value, str):
        return value.strip().lower() not in ("", "0", "false", "no", "off")
    return bool(value)


def norm_cfg(cfg):
    """补齐 wechat 段默认值（老任务文件没有这一段也不报错）。"""
    src = cfg if isinstance(cfg, dict) else {}
    out = {}
    for k, v in DEFAULT_WECHAT.items():
        if k == "items":
            # 空列表是合法的「一条也不发」，不能因为 falsy 就回退成默认清单
            raw = src["items"] if "items" in src else v
            out[k] = [dict(x) for x in (raw or []) if isinstance(x, dict)]
        elif k == "fail_alert":
            # 嵌套段要逐项补：老任务文件里可能只有 enabled/groups
            base = dict(v)
            if isinstance(src.get(k), dict):
                base.update({kk: vv for kk, vv in src[k].items() if vv is not None})
            out[k] = base
        else:
            out[k] = src.get(k, v)
    return out


def split_groups(text):
    """群名拆开：逗号/分号/顿号/换行/竖线都当分隔符，去空去重保序。"""
    raw = re.split(r"[,，;；、|\n\r]+", str(text or ""))
    out = []
    for g in raw:
        g = g.strip()
        if g and g not in out:
            out.append(g)
    return out


# ------------------------------------------------------------------ 文本

class _Safe(dict):
    """模板里的未知占位符原样保留，不抛 KeyError。"""

    def __missing__(self, key):
        return "{" + key + "}"


def _count(value):
    if isinstance(value, (list, tuple, set)):
        return len(value)
    return value


def format_text(tpl, info=None, now=None):
    """把文字模板里的时间/运行信息替换掉。

    ``now`` 可传入固定时间，测试用；不传就取当前时间。
    """
    info = info or {}
    now = now or datetime.now()
    out_path = str(info.get("output") or "")
    err_lines = str(info.get("error") or "").splitlines()
    data = _Safe({
        "date": now.strftime("%Y-%m-%d"),
        "time": now.strftime("%H:%M"),
        "datetime": now.strftime("%Y-%m-%d %H:%M:%S"),
        "week": "星期" + "一二三四五六日"[now.weekday()],
        "task": info.get("task") or "",
        "rows": "" if info.get("rows") is None else _count(info.get("rows")),
        "images": "" if info.get("images") is None else _count(info.get("images")),
        "output": out_path,
        "file": os.path.basename(out_path),
        "status": info.get("status") or "",
        "error": err_lines[-1] if err_lines else "",
    })
    s = str(tpl if tpl is not None else "")

    def _sub(m):
        fmt = m.group(1) or "%Y-%m-%d %H:%M:%S"
        try:
            return now.strftime(fmt)
        except Exception:
            # 写错格式（比如 %Q）不能把整条消息搞没，原样留着让人看见
            return m.group(0)

    s = _NOW_RE.sub(_sub, s)
    try:
        return s.format_map(data).strip()
    except Exception:
        return s.strip()


# ------------------------------------------------------------------ token

def _plain(value):
    """明道云字段值可能是 dict / list（人员、关联记录），拍平成字符串。"""
    if isinstance(value, dict):
        for k in ("value", "name", "text", "accountId"):
            if value.get(k) not in (None, ""):
                return _plain(value[k])
        return ""
    if isinstance(value, list):
        return "".join(_plain(x) for x in value)
    return "" if value is None else str(value)


def _row_time(row):
    """取行的创建时间用来判断「最新」，取不到给 0。"""
    for key in ("ctime", "createTime", "utime"):
        v = row.get(key) if isinstance(row, dict) else None
        if v in (None, ""):
            continue
        try:
            return float(v)
        except (TypeError, ValueError):
            return 0.0
    return 0.0


def read_token(md_cfg, wx_cfg, log=print):
    """从明道云某表某字段读 token。每次发送前现读，不缓存。

    表里有多行时默认取「最新创建且有值」的那一条 —— token 每半小时更新，
    现场常见做法是追加一行，取错行就会出现「刚发的还是上个小时的 token」。
    """
    w = norm_cfg(wx_cfg)
    if str(w.get("token_mode") or "").lower() == "manual":
        tok = str(w.get("token_text") or "").strip()
        if not tok:
            raise WechatError("token 来源选了「手动填写」，但文本框是空的")
        return tok

    ws = str(w.get("token_ws") or "").strip()
    cid = str(w.get("token_control_id") or "").strip()
    if not ws:
        raise WechatError(
            "没有选择 token 所在的明道云工作表"
            "（界面：「微信群」→ token 来源 → 加载工作表）")
    if not cid:
        raise WechatError(
            "没有选择 token 所在的字段"
            "（界面：「微信群」→ token 来源 → 加载字段后下拉选）")

    from mingdao_client import MingdaoClient
    from mingdao_push import make_client

    md = make_client(md_cfg)

    # 可选：先按某字段定位到一行（表里只有一条 token 记录时不用配）
    row_field = str(w.get("token_row_field") or "").strip()
    row_value = str(w.get("token_row_value") or "").strip()
    rows = []
    if row_field and row_value:
        try:
            hit = md.find_row_by_key(ws, row_field, row_value)
        except Exception as e:
            log(f"（按字段定位 token 行失败，改为全表查找：{e}）")
            hit = None
        if hit:
            rows = [hit]

    if not rows:
        rows = md.fetch_rows(ws, log=None) or []

    picked = []
    for row in rows:
        val = _plain(MingdaoClient._row_field(row, cid)).strip()
        if val:
            picked.append((_row_time(row), val))

    if not picked:
        raise WechatError(
            f"工作表 {ws} 的字段 {cid} 里没读到任何 token"
            f"（看了 {len(rows)} 行）")

    latest = len(picked) > 1 and _truthy(w.get("token_latest"), True)
    if latest:
        picked.sort(key=lambda x: x[0], reverse=True)
    tok = picked[0][1]
    which = "最新" if latest else ("唯一" if len(picked) == 1 else "第一条")
    log(f"[微信群] token 已读取（{len(picked)} 条有值 / 共 {len(rows)} 行，"
        f"取 {which}，长度 {len(tok)}，开头 {tok[:4]}…）")
    return tok


# ------------------------------------------------------------------ 接口

class WechatApi:
    """三个发送接口 + 一个上传接口。token 由外面传进来（每次现读）。"""

    def __init__(self, token, base_url=None, robot_id=None, log=print,
                 timeout=20, upload_timeout=300, max_upload_mb=None,
                 file_timeout=180, send_retries=2):
        self.token = str(token or "").strip()
        if not self.token:
            raise WechatError("token 是空的")
        base = str(base_url or DEFAULT_WECHAT["base_url"]).strip().rstrip("/")
        self.base_url = base
        self.robot_id = str(robot_id or DEFAULT_WECHAT["robot_id"]).strip()
        self.log = log
        self.timeout = timeout
        try:
            self.send_retries = max(0, int(send_retries or 0))
        except (TypeError, ValueError):
            self.send_retries = 0
        self.upload_timeout = upload_timeout
        # 发文件比发文字慢得多：服务端要先把文件下载下来再转进微信群，
        # 8~9 MB 的表经常要三四十秒，用 20 秒的通用超时会误报失败。
        try:
            self.file_timeout = float(file_timeout or 180)
        except (TypeError, ValueError):
            self.file_timeout = 180.0
        if self.file_timeout <= 0:
            self.file_timeout = 180.0
        try:
            mb = float(max_upload_mb or DEFAULT_WECHAT["max_upload_mb"])
        except (TypeError, ValueError):
            mb = float(DEFAULT_WECHAT["max_upload_mb"])
        self.max_bytes = int(mb * 1024 * 1024)

    # ---- 底层

    def _check(self, resp, what):
        text = (resp.text or "").strip()
        if resp.status_code >= 400:
            raise WechatError(
                f"{what}失败（HTTP {resp.status_code}）：{text[:200]}")
        try:
            data = resp.json()
        except Exception:
            raise WechatError(f"{what}返回的不是 JSON：{text[:200]}")
        if not isinstance(data, dict):
            return {"data": data}
        # 接口没有统一文档：只在「明确失败」时抛错，避免把正常返回误判成失败
        ok = data.get("success", data.get("ok"))
        code = data.get("code")
        msg = data.get("message") or data.get("msg")
        if ok is False:
            raise WechatError(f"{what}被接口拒绝：{str(data)[:300]}")
        if code not in (None, 0, 200, "0", "200", "success") and msg:
            raise WechatError(f"{what}被接口拒绝：{str(data)[:300]}")
        return data

    def _get(self, path, params, what, timeout=None, retries=None):
        # retries=None=按配置 send_retries 重试；传 0 = 一次都不重试
        # （发文件用它：超时后服务端可能已在往群里转，重试会发两遍）
        # 用 params 让 requests 负责编码：正文里带 & % 中文都不会把 URL 拼坏
        q = dict(params)
        q["token"] = self.token
        q["send_type"] = 0
        q["robotId"] = self.robot_id
        url = self.base_url + path
        self.log(f"[微信群] {what}…")
        # 超时/连不上自动重试：2026-11-04 早高峰 api.iorai.com 20 秒没回话，
        # 一次超时就把整个发送判死。重试只针对「没得到响应」——超时了服务端
        # 可能其实已把消息发出去，所以重发最多造成一条重复文字，比漏发强；
        # 文件发送不走这里（send_file 单独的 file_timeout + 明确不重试防重复）。
        # 接口明确拒绝（HTTP 4xx / JSON 拒绝）不算这类，不重试。
        to = timeout or self.timeout
        tries = (self.send_retries if retries is None
                 else max(0, int(retries or 0))) + 1
        resp = None
        last = None
        for attempt in range(1, tries + 1):
            try:
                resp = requests.get(url, params=q, timeout=to)
                break
            except requests.Timeout as e:
                last = e
                if attempt < tries:
                    wait = 3 * attempt
                    self.log(f"[微信群] {what}第 {attempt} 次超时"
                             f"（等了 {to} 秒没响应），{wait} 秒后重试…")
                    time.sleep(wait)
            except requests.ConnectionError as e:
                last = e
                if attempt < tries:
                    wait = 3 * attempt
                    self.log(f"[微信群] {what}第 {attempt} 次连不上接口，"
                             f"{wait} 秒后重试…")
                    time.sleep(wait)
            except requests.RequestException as e:
                raise WechatError(f"{what}请求失败：{e}")
        if resp is None:
            kind = "连不上" if isinstance(last, requests.ConnectionError) \
                else "超时"
            retried = (f"自动重试 {tries - 1} 次仍不行 —— "
                       if tries > 1 else "")
            raise WechatError(
                f"{what}失败：接口{kind}（等了 {to} 秒没响应），"
                f"{retried}"
                f"接口网关慢或临时故障，不是群号写错"
                f"（群号错接口会立刻回「群不存在」而不是拖着不回）；"
                f"稍等几分钟再发一次即可")
        data = self._check(resp, what)
        self.log(f"[微信群] {what}返回：{str(data)[:200]}")
        return data

    # ---- 四个动作

    def upload(self, file_path, name=None):
        """上传到文件服务器，拿回可访问的 url（图片、文件都走这里）。

        ``name`` 是发出去时显示的文件名（清单里写了「改名」时用），
        留空就用磁盘上的原名。
        """
        path = str(file_path or "").strip()
        if not path or not os.path.isfile(path):
            raise WechatError(f"要上传的文件不存在：{path or '（空）'}")
        name = str(name or "").strip() or os.path.basename(path)
        size = os.path.getsize(path)
        if size > self.max_bytes:
            raise WechatError(
                f"{name} 有 {size / 1024 / 1024:.2f} MB，超过服务器"
                f"{self.max_bytes / 1024 / 1024:.1f} MB 上限"
                f"（「文件」这一条会先自动值化瘦身，图片只能先压小）")
        self.log(f"[微信群] 上传 {name}（{size / 1024 / 1024:.2f} MB）…")
        try:
            with open(path, "rb") as f:
                # 2026-11-08 早高峰：上传接口开始校验身份，不带 token 直接
                # HTTP 401「缺少有效身份验证凭据(token)」，而发送接口都带
                # token 所以照常 200 —— 说明是接口加了校验，不是 token 失效。
                # 这里跟发送接口对齐：query 和表单字段各带一份 token，
                # 服务端按哪种方式取都能认到。
                resp = requests.post(
                    self.base_url + UPLOAD_PATH,
                    params={"token": self.token},
                    data={"token": self.token},
                    files={"file": (name, f)},
                    timeout=self.upload_timeout)
        except requests.RequestException as e:
            raise WechatError(f"上传 {name} 失败：{e}")
        # 服务器的 10MB 是它的配置，报错里会写准数，拿到就把上限校准
        guess = xlsx_slim.limit_from_error(getattr(resp, "text", ""))
        if guess and guess < self.max_bytes:
            self.max_bytes = guess
            self.log(f"[微信群] 按服务器报错校正上传上限："
                     f"{guess / 1024 / 1024:.2f} MB")
        data = self._check(resp, f"上传 {name}")
        # 接口可能把 url 放在顶层，也可能包一层 data
        url = data.get("url")
        if not url and isinstance(data.get("data"), dict):
            url = data["data"].get("url")
        if not url and isinstance(data.get("data"), str):
            url = data["data"]
        url = str(url or "").strip()
        if not url:
            raise WechatError(f"上传 {name} 没拿到 url：{str(data)[:300]}")
        self.log(f"[微信群] 上传完成：{url}")
        return url

    def send_text(self, group, text):
        return self._get(PATH_TEXT, {"wxId": group, "message": text}, "发文字")

    def send_image(self, group, image_url):
        return self._get(PATH_IMAGE, {"wxId": group, "imagePath": image_url},
                         "发图片")

    def send_file(self, group, file_url, filename):
        """发文件到群。等得久：服务端要先下载文件再转进群，所以单独给超时。"""
        try:
            return self._get(PATH_FILE,
                             {"wxId": group, "filePath": file_url,
                              "file_name": filename}, "发文件",
                             timeout=self.file_timeout, retries=0)
        except WechatError as e:
            if "超时" not in str(e):
                raise
            # 超时不等于没发出去：服务端可能还在转，已经在群里了。
            # 自动重试会造成同一个文件发两遍，所以这里只把话说清楚。
            raise WechatError(
                f"{e}（等了 {self.file_timeout:.0f} 秒）：服务端要先把这个"
                f"文件下载下来再转进微信群，大文件本来就慢。先到群里看一眼，"
                f"别急着重发，免得同一个文件发两遍")

    def send_file_auto(self, group, path, retry=True, as_name=None):
        """发文件：超上限先值化瘦身；还超就只记日志、跳过不发（不拆分）。

        ``as_name`` = 发出去时显示的名字（清单里写了名字模板时用）。

        返回实际发出去的条数，0 = 因为太大跳过了（不算失败）。
        """
        if not os.path.isfile(path):
            raise WechatError(f"要发的文件不存在：{path}")
        try:
            parts = xlsx_slim.prepare_for_upload(
                path, self.max_bytes, log=self.log)
        except xlsx_slim.TooLargeError as e:
            self.log(f"[微信群] {e}")
            self.log("[微信群] 这个文件跳过不发（不做拆分，避免多份文件不好查看）。"
                     "想发出去：让运维把 MinIO 单对象上限调大，"
                     "或者把这个任务的数据量/列数减下来")
            return 0
        except xlsx_slim.SlimError as e:
            self.log(f"[微信群] {e}")
            self.log("[微信群] 这个文件跳过不发")
            return 0
        try:
            for i, p in enumerate(parts, 1):
                # 清单里写了名字模板：发出去就叫这个名（瘦身拆成多份时才加序号）
                nm = None
                if as_name:
                    stem, ext = os.path.splitext(as_name)
                    nm = as_name if len(parts) == 1 else f"{stem}（{i}）{ext}"
                try:
                    url = self.upload(p, name=nm)
                except WechatError as e:
                    # 服务器报的真实上限比我们估计的还小：按它说的重来一次
                    if retry and xlsx_slim.limit_from_error(str(e)):
                        self.log("[微信群] 服务器认为还是太大，"
                                 "按它报的上限重新值化再发一次…")
                        xlsx_slim.cleanup(parts, keep=(path,))
                        return self.send_file_auto(group, path, retry=False,
                                                   as_name=as_name)
                    raise
                self.send_file(group, url, nm or os.path.basename(p))
                time.sleep(0.3)
        finally:
            # 值化副本用完就删；原成品表不动
            xlsx_slim.cleanup(parts, keep=(path,))
        return len(parts)


# ------------------------------------------------------------------ 清单

def _expand(content, info):
    """条目里的 content 也支持 {now:%m月%d日} 这类占位符。

    以前只有文字条目走 format_text，文件/图片条目是把 content 原样当路径用，
    于是「在途装机工单超时占比、延伸服务清理 {now:%m月%d日}」这种带日期的
    文件名永远找不到文件。这里统一先展开一次再找。
    """
    raw = str(content or "")
    if not raw.strip():
        return ""
    return format_text(raw, info)


def resolve_image(content, images, info=None):
    """图片条目 → 实际文件路径。

    content 空 = 本次全部截图；写文件名的（通报.png）= 按名字挑；
    写路径 = 直接用（先试相对/绝对路径，找不到再按文件名在截图里找）。
    """
    imgs = [str(p) for p in (images or []) if p]
    want = _expand(content, info).strip()
    if not want:
        return imgs
    # 1) 直接就是存在的路径
    if os.path.isfile(want):
        return [want]
    # 2) 按文件名在本次截图里找（界面上给人填的是「通报.png」）
    base = os.path.basename(want.replace("\\", "/"))
    hit = [p for p in imgs if os.path.basename(p) == base]
    if hit:
        return hit
    # 3) 模糊：截图名里含这个关键字（不写扩展名也能用）
    if base:
        hit = [p for p in imgs if base in os.path.basename(p)]
        if hit:
            return hit
    raise WechatError(
        f"图片「{want}」没找到。本次截图有："
        + ("、".join(os.path.basename(p) for p in imgs) or "（无）"))


def resolve_file(content, output_xlsx, info=None, log=None):
    """文件条目 → (要发的文件, 发送时显示的名字 或 None)。

    content 支持三种写法（都先展开 {now:%m月%d日} 这类占位符）：

    1. 留空                    → 发成品表；
    2. 指向一个已存在的文件    → 发那个文件；
    3. **只写一个名字**        → 发成品表，但发出去时改叫这个名字。
       例：「在途装机工单超时占比、延伸服务清理 {now:%m月%d日}」
       → 群里看到的名字就是「…清理 10月30日.xlsx」。

    以前第 3 种是被当成路径直接去磁盘上找，找不到就报「文件不存在」。
    """
    want = _expand(content, info).strip().strip('"').strip()
    if not want:
        if not output_xlsx:
            raise WechatError("没有成品表可发（文件条目留空时默认发成品表）")
        return str(output_xlsx), None
    if os.path.isfile(want):
        return want, None
    out = str(output_xlsx or "")
    ext = os.path.splitext(out)[1] or ".xlsx"
    out_dir = os.path.dirname(out)
    # 只写了名字没写扩展名（界面上很常见）→ 补上再试；相对名字还要到
    # 成品表所在目录里找一遍，不然会被当前工作目录带偏。
    cands = [want + ext, want + ".xlsx", want + ".xls"]
    if out_dir and not os.path.isabs(want):
        cands += [os.path.join(out_dir, c) for c in list(cands)]
    for cand in cands:
        if os.path.isfile(cand):
            return cand, None
    # 不带目录 = 不是「路径」，按「发成品表、改个名字」处理
    bare = not any(sep in want for sep in ("/", "\\"))
    if bare and out and os.path.isfile(out):
        name = want if os.path.splitext(want)[1] else want + ext
        if log:
            log(f"[微信群] 「{want}」不是已存在的文件，"
                f"按「发成品表、改叫 {name}」处理")
        return out, name
    raise WechatError(f"文件「{want}」不存在")


def build_plan(wx_cfg, info=None, log=None):
    """把清单展开成 [(类型, 参数...)]，纯函数，方便测。

    返回 [("text", 文本), ("image", 路径), ("file", 路径[, 发送名])]。
    """
    info = info or {}
    w = norm_cfg(wx_cfg)
    images = list(info.get("images") or [])
    output = info.get("output") or ""
    plan = []
    for i, item in enumerate(w.get("items") or []):
        if not isinstance(item, dict) or not item.get("enabled", True):
            continue
        t = str(item.get("type") or "text").lower()
        content = item.get("content") or ""
        if t == "text":
            text = format_text(content, info)
            if not text:
                continue
            plan.append(("text", text))
        elif t == "image":
            for p in resolve_image(content, images, info):
                plan.append(("image", p))
        elif t == "file":
            path, as_name = resolve_file(content, output, info, log=log)
            plan.append(("file", path, as_name) if as_name else ("file", path))
        else:
            raise WechatError(f"第 {i + 1} 条发送内容的类型不认识：{t}")
    return plan


# ------------------------------------------------------------------ 总入口

def _apply_send_book(plan, book_cfg, info, log=print):
    """把清单里「发成品表」的条目换成「发送专用表」（开了精选表时）。

    只换「指向成品表」的那些：用户在发送内容里写了别的文件路径，那是
    他自己指定的，不该被悄悄替换成精选表。

    返回 (新清单, 生成出来的临时文件列表)。
    """
    import send_book
    output = str((info or {}).get("output") or "")
    if not output:
        return plan, []
    cache = {}
    tmps = []
    out = []
    for item in plan:
        if item[0] != "file":
            out.append(item)
            continue
        p = str(item[1])
        # 「发出去改叫这个名字」要跟着文件一起传下去（换了精选表也一样）
        as_name = item[2] if len(item) > 2 else None
        if os.path.normcase(os.path.abspath(p)) != \
                os.path.normcase(os.path.abspath(output)):
            out.append(item)
            continue
        if p not in cache:
            try:
                new, made = send_book.prepare(p, book_cfg, log=log)
            except send_book.SendBookError as e:
                raise WechatError(str(e))
            cache[p] = new
            tmps.extend(made)
        out.append(("file", cache[p], as_name) if as_name
                   else ("file", cache[p]))
    return out, tmps


def send_all(wx_cfg, md_cfg=None, info=None, log=print, book_cfg=None):
    """按清单顺序发到所有群。返回一句结果摘要；有失败会抛 WechatError。

    md_cfg 是顶层 mingdao 授权（token 从这里读）；token_mode=manual 时可不传。
    book_cfg 是顶层的「发送用表格」设置（发原表 / 发精选表），可不传。
    """
    w = norm_cfg(wx_cfg)
    if not w.get("enabled"):
        return "微信群发送未启用"
    groups = split_groups(w.get("groups"))
    if not groups:
        raise WechatError("没有填要发到哪个群（客户端里的群名）")

    plan = build_plan(w, info, log=log)
    if not plan:
        raise WechatError("发送清单是空的（或全部没勾启用）")
    want_img = any(isinstance(i, dict) and str(i.get("type")).lower() == "image"
                   and i.get("enabled", True) for i in (w.get("items") or []))
    if want_img and not any(p[0] == "image" for p in plan):
        log("[微信群] 本次没有截图（流水线那边截图没成功），"
            "清单里的「图片」这一条自动跳过")

    plan, book_tmp = _apply_send_book(plan, book_cfg, info, log=log)

    token = read_token(md_cfg or {}, w, log=log)
    api = WechatApi(token, w.get("base_url"), w.get("robot_id"), log=log,
                    timeout=w.get("timeout"),
                    max_upload_mb=w.get("max_upload_mb"),
                    file_timeout=w.get("file_timeout"),
                    send_retries=w.get("send_retries"))

    total = 0
    skipped = 0
    try:
        gap = max(0, int(w.get("group_interval_ms") or 0)) / 1000.0
    except (TypeError, ValueError):
        gap = 0.8
    try:
        for gi, group in enumerate(groups):
            if gi and gap:
                time.sleep(gap)     # 发下一个群之前歇一下，别把接口打到限流
            log(f"[微信群] ===== 开始发到群：{group}（{len(plan)} 条）")
            for i, item in enumerate(plan, 1):
                kind = item[0]
                try:
                    if kind == "text":
                        api.send_text(group, item[1])
                    elif kind == "image":
                        path = item[1]
                        url = api.upload(path)
                        api.send_image(group, url)
                    else:
                        as_name = item[2] if len(item) > 2 else None
                        got = api.send_file_auto(group, item[1],
                                                 as_name=as_name)
                        if not got:
                            skipped += 1     # 太大跳过了，这一条不算发出去
                            continue
                        total += got - 1
                except WechatError as e:
                    raise WechatError(f"发往「{group}」第 {i} 条"
                                      f"（{TYPE_CN.get(kind, kind)}）失败：{e}")
                total += 1
        msg = f"微信群发送完成：{len(groups)} 个群 × {len(plan)} 条，共 {total} 条"
        if skipped:
            msg += f"，{skipped} 条因文件超上限未发（详见日志）"
    finally:
        # 发送专用表是这次临时生成的，发完就删（原成品表不动）
        if book_tmp:
            import send_book
            send_book.cleanup(book_tmp)
    log("[微信群] " + msg)
    return msg


# ---------------------------------------------------------------- 失败提醒

FAIL_ALERT_MAX = 3400       # 一条群消息的字符上限（含标题和日志）


def _fmt_duration(sec):
    """23 → 23 秒；83 → 1 分 23 秒；3723 → 1 小时 2 分。"""
    try:
        sec = int(float(sec))
    except (TypeError, ValueError):
        return ""
    if sec < 0:
        return ""
    if sec < 60:
        return f"{sec} 秒"
    m, s = divmod(sec, 60)
    if m < 60:
        return f"{m} 分 {s} 秒" if s else f"{m} 分"
    h, m = divmod(m, 60)
    return f"{h} 小时 {m} 分"


def build_fail_text(wx_cfg, info=None, lines=None):
    """拼「失败提醒」的正文。

    单独成函数是为了能先看再发、也方便测试。
    日志取**最后**几行（错误现场在末尾），放不下时从更早的行开始丢，
    保证最新的那几行一定在。
    """
    fa = (norm_cfg(wx_cfg).get("fail_alert") or {})
    info = dict(info or {})
    task = str(info.get("task") or "").strip() or "任务"
    info["task"] = task
    tpl = str(fa.get("title") or "❌ 任务失败 · {task}")
    bits = [format_text(tpl, info)]
    when = str(info.get("time") or "").strip() \
        or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    bits.append(f"时间：{when}")
    dur = _fmt_duration(info.get("duration"))
    if dur:
        bits.append(f"耗时：{dur}")

    err = str(info.get("error") or "").strip()
    if err:
        # traceback 前面全是栈，真正的原因在最后一行
        rows = [s.strip() for s in err.splitlines() if s.strip()]
        bits.append("原因：" + (rows[-1][:300] if rows else ""))

    try:
        tail = int(fa.get("tail_lines") or 0)
    except (TypeError, ValueError):
        tail = 40
    body = [str(s).rstrip() for s in (lines or []) if str(s).strip()]
    if tail > 0 and body:
        head = "\n".join(bits)
        room = max(600, FAIL_ALERT_MAX - len(head) - 40)
        picked, used = [], 0
        for s in reversed(body[-tail:]):
            if used + len(s) + 1 > room:
                break
            picked.append(s)
            used += len(s) + 1
        picked.reverse()
        if picked:
            bits.append(f"—— 最近 {len(picked)} 行日志 ——")
            bits.extend(picked)
    text = "\n".join(bits)
    return text if len(text) <= FAIL_ALERT_MAX else text[:FAIL_ALERT_MAX] + "…"


def send_fail_alert(wx_cfg, md_cfg=None, info=None, lines=None, log=print):
    """任务失败时把「错在哪 + 最近几行日志」发到单独的提醒群。

    故意做成**永不抛异常**：这是失败之后的补救动作，它自己再炸一次，
    会把真正的任务错误盖掉、也把界面上的失败提示搞乱。
    返回 (state, detail)：state = sent / skipped / error。
    """
    try:
        w = norm_cfg(wx_cfg)
        fa = w.get("fail_alert") or {}
        if not _truthy(fa.get("enabled"), False):
            return "skipped", "没开「失败时发到提醒群」"
        groups = split_groups(fa.get("groups"))
        if not groups:
            return "skipped", "没填提醒群名"
        text = build_fail_text(w, info, lines)
        token = read_token(md_cfg or {}, w, log=log)
        api = WechatApi(token, w.get("base_url"), w.get("robot_id"), log=log,
                        timeout=w.get("timeout"),
                        send_retries=w.get("send_retries"))
        done = []
        for g in groups:
            api.send_text(g, text)
            done.append(g)
            log(f"[失败提醒] 已发到「{g}」")
        return "sent", "、".join(done)
    except Exception as e:
        return "error", str(e)


def test_token(md_cfg, wx_cfg, log=print):
    """界面「测试读取 token」用：读一次并返回脱敏后的样子。"""
    tok = read_token(md_cfg, wx_cfg, log=log)
    if len(tok) <= 8:
        masked = tok[:2] + "*" * max(0, len(tok) - 2)
    else:
        masked = f"{tok[:4]}…{tok[-4:]}（长度 {len(tok)}）"
    return masked
