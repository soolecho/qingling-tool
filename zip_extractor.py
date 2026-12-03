# -*- coding: utf-8 -*-
"""
加密 ZIP 解压模块
=================
网页导出的原始表压缩包带密码，用 pyzipper 解压（支持 AES / ZipCrypto 加密），
pyzipper 不可用时回退标准库 zipfile（仅支持 ZipCrypto）。

用法:
    from zip_extractor import extract_zip
    files = extract_zip(r"D:\\download\\原始表.zip", password="你的密码", out_dir=None)
"""

import os
import zipfile

try:
    import pyzipper
except ImportError:  # pragma: no cover
    pyzipper = None


class ZipPasswordError(Exception):
    """密码错误或压缩包损坏。"""


def extract_zip(zip_path, password="", out_dir=None, log=print):
    """
    解压 zip，返回解压出的文件路径列表（扁平化，忽略包内目录结构）。

    :param zip_path: 压缩包路径
    :param password: 解压密码，空串按无密码处理
    :param out_dir: 输出目录，默认为压缩包同名目录 + _extracted
    :param log: 日志回调
    """
    zip_path = os.path.abspath(zip_path)
    if not os.path.exists(zip_path):
        raise FileNotFoundError(f"压缩包不存在: {zip_path}")
    if not zipfile.is_zipfile(zip_path):
        raise ZipPasswordError(f"不是有效的 zip 文件: {zip_path}")

    if out_dir is None:
        base = os.path.splitext(os.path.basename(zip_path))[0]
        out_dir = os.path.join(os.path.dirname(zip_path), base + "_extracted")
    os.makedirs(out_dir, exist_ok=True)

    pwd = password.encode("utf-8") if password else None
    extracted = []

    # 优先 pyzipper（支持 AES 加密zip），失败回退标准库
    zf = None
    if pyzipper is not None:
        try:
            zf = pyzipper.AESZipFile(zip_path)
            if pwd:
                zf.pwd = pwd
            _ = zf.infolist()  # 触发一次解析，验证能打开
        except Exception as e:
            log(f"pyzipper 打开失败，回退标准库: {e}")
            zf = None
    if zf is None:
        zf = zipfile.ZipFile(zip_path)
        if pwd:
            zf.setpassword(pwd)

    try:
        with zf as z:
            for info in z.infolist():
                if info.is_dir():
                    continue
                name = os.path.basename(info.filename)
                if not name:
                    continue
                target = os.path.join(out_dir, name)
                try:
                    with z.open(info) as src, open(target, "wb") as dst:
                        dst.write(src.read())
                except RuntimeError as e:
                    # 密码错误时两个库都抛 RuntimeError
                    raise ZipPasswordError(
                        f"解压失败：密码错误或文件损坏（{name}）：{e}")
                extracted.append(target)
                log(f"已解压: {name} ({os.path.getsize(target) / 1024:.0f} KB)")
    finally:
        try:
            zf.close()
        except Exception:
            pass

    if not extracted:
        raise ZipPasswordError("压缩包里没有文件")
    return extracted


def pick_table_file(files, log=print):
    """从解压结果里挑出表格文件（xls/xlsx/csv），优先 xlsx，其次 xls、csv。"""
    priority = {".xlsx": 0, ".xls": 1, ".csv": 2, ".tsv": 3}
    tables = [f for f in files
              if os.path.splitext(f)[1].lower() in priority]
    if not tables:
        raise ZipPasswordError(
            f"解压结果里没有表格文件: {[os.path.basename(f) for f in files]}")
    tables.sort(key=lambda f: priority[os.path.splitext(f)[1].lower()])
    log(f"选用表格文件: {os.path.basename(tables[0])}")
    return tables[0]
