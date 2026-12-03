# -*- coding: utf-8 -*-
"""
企业微信机器人推送（webhook）
============================
从 15-zhuangJiQingLingTongBao 项目移植并精简：
- 文字消息
- 图片消息（base64 + md5）
- 文件消息（upload_media 换 media_id 再发送）

限制：机器人每分钟 20 条；文件上限 20MB；media 3 天有效。
"""

import base64
import hashlib
import time

import requests


class WecomError(Exception):
    pass


class WecomRobot:
    def __init__(self, key, log=print):
        if not key:
            raise WecomError("企业微信机器人 key 不能为空")
        self.key = key
        self.log = log
        self._send_url = f"https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key={key}"
        self._upload_url = (
            f"https://qyapi.weixin.qq.com/cgi-bin/webhook/upload_media?key={key}&type=file")

    # ---------------- 基础发送

    def _post(self, url, payload=None, files=None, timeout=120):
        if files:
            resp = requests.post(url, files=files, timeout=timeout)
        else:
            resp = requests.post(url, json=payload, timeout=timeout)
        data = resp.json()
        if data.get("errcode") not in (0, None):
            raise WecomError(f"企业微信返回错误: {data}")
        return data

    def send_text(self, text):
        self.log(f"[企业微信] 发送文字: {text[:40]}...")
        return self._post(self._send_url, {
            "msgtype": "text", "text": {"content": text}})

    def send_image(self, image_path):
        with open(image_path, "rb") as f:
            content = f.read()
        b64 = base64.b64encode(content).decode("utf-8")
        md5 = hashlib.md5(content).hexdigest()
        self.log(f"[企业微信] 发送图片: {image_path}")
        return self._post(self._send_url, {
            "msgtype": "image", "image": {"base64": b64, "md5": md5}})

    def send_file(self, file_path):
        self.log(f"[企业微信] 上传并发送文件: {file_path}")
        with open(file_path, "rb") as f:
            up = self._post(self._upload_url, files={"file": f}, timeout=300)
        media_id = up.get("media_id")
        if not media_id:
            raise WecomError(f"上传文件失败: {up}")
        time.sleep(1)
        return self._post(self._send_url, {
            "msgtype": "file", "file": {"media_id": media_id}})

    # ---------------- 组合推送

    def push(self, text="", images=None, file_path=None, interval=1.0):
        """
        按顺序推送：文字 → 图片(列表) → 文件。返回各类发送结果。
        interval: 每条之间的间隔秒数（防机器人限流）。
        """
        results = {}
        if text:
            results["text"] = self.send_text(text)
            time.sleep(interval)
        for img in images or []:
            results[f"image:{img}"] = self.send_image(img)
            time.sleep(interval)
        if file_path:
            results["file"] = self.send_file(file_path)
            time.sleep(interval)
        self.log("[企业微信] 推送完成")
        return results
