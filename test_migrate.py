# -*- coding: utf-8 -*-
"""migrate.py 测试：打包 → 模拟换电脑 → 导入重映射。"""
import io
import json
import os
import shutil
import sys
import tempfile
import zipfile

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)

import migrate  # noqa: E402

PASS = FAIL = 0


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print("  ✓", name)
    else:
        FAIL += 1
        print("  ✗", name, extra)


def T():
    return tempfile.mkdtemp(prefix="mig_")


def make_task_json(path, tpl_path, src_dir, out_dir, fetch_dir):
    cfg = {
        "name": "装机反馈",
        "zip": {"mode": "folder", "source_type": "zip", "dir": src_dir,
                "min_age_sec": 60, "pattern": "*.xlsx"},
        "fetch": {"enabled": True, "save_dir": fetch_dir, "items": []},
        "template": {"path": tpl_path, "output_dir": out_dir,
                     "image_dir": "export_pics",
                     "base_url": "https://api.iorai.com/File/Upload/wxwork",
                     "sheets": []},
        "stages": [{"name": "段1", "zip": {"dir": src_dir},
                    "filter": {"enabled": True}}],
        "mingdao": {"base_url": "http://mingdao.example.com:8880/nocode/api",
                    "config_path": "", "uploads": []},
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    return cfg


print("== 1. scan_paths / path_roots")
tmp = T()
old_home = os.path.join(tmp, "old_C", "Users", "Xzz")
old_proj = os.path.join(old_home, "Desktop", "家客装机工单工单")
os.makedirs(os.path.join(old_proj, "download"))
os.makedirs(os.path.join(old_proj, "out_files"))
tpl_src = os.path.join(old_proj, "模板A.xlsx")
open(tpl_src, "wb").write(b"PK" + b"\x00" * 10)
cfg = make_task_json(os.path.join(tmp, "t.task.json"), tpl_src,
                     old_proj + "\\download", old_proj + "\\out_files",
                     old_proj + "\\download")
fs, ds, mf, md = migrate.scan_paths(cfg)
check("文件识别", tpl_src in fs, fs)
check("目录识别", os.path.join(old_proj, "download") in ds, ds)
check("输出目录识别", os.path.join(old_proj, "out_files") in ds, ds)
check("URL 不当路径", not any("http" in p for p in fs + ds + mf + md))
check("相对路径不当绝对", not any(p == "export_pics" for p in fs + ds + mf + md))
roots = migrate.path_roots(fs + ds)
check("根=项目目录（路径上一级）", os.path.normpath(old_proj) in
      [os.path.normpath(r) for r in roots], roots)

print("== 2. collect_backup")
tasks_dir = os.path.join(tmp, "tasks")
os.makedirs(tasks_dir)
task_file = os.path.join(tasks_dir, "装机反馈.task.json")
make_task_json(task_file, tpl_src, old_proj + "\\download",
               old_proj + "\\out_files", old_proj + "\\download")
bak = os.path.join(tmp, "自动推送备份-20261117.apbk")
mani = migrate.collect_backup(bak, task_paths=[task_file], log=lambda *a: None)
check("zip 生成", os.path.isfile(bak) and os.path.getsize(bak) > 100)
z = zipfile.ZipFile(bak)
names = z.namelist()
check("任务在包里", "tasks/装机反馈.task.json" in names, names)
check("模板在包里", any(n.startswith("files/") for n in names), names)
check("manifest 记账", mani["files"] and
      list(mani["files"].values()) == [os.path.normpath(tpl_src)])
check("manifest 目录", os.path.normpath(old_proj + "\\download")
      in [os.path.normpath(d) for d in mani["dirs"]])

print("== 3. 映射构造（项目根 → 新电脑项目根）")
new_home = os.path.join(tmp, "new_C", "Users", "Admin")
os.makedirs(os.path.join(new_home, "Desktop"))     # 父目录存在
new_proj = os.path.join(new_home, "Desktop", "家客装机工单工单")
roots = mani["roots"]
# 所有根都应该落在项目目录这一级；存在 → auto 原样，这里手动指定换电脑映射
old_root = os.path.normpath(old_proj)
check("根都在项目级", all(
    os.path.normpath(r).lower() == old_root.lower() for r in roots), roots)
manual = {r: os.path.normpath(new_proj) if
          os.path.normpath(r).lower() == old_root.lower() else r
          for r in roots}
check("映射非空", all(k != v for k, v in manual.items()))

print("== 4. remap_string / remap_json")
old_root = roots[0]
new_root = os.path.normpath(new_proj)
s = old_root + "\\download\\模板A.xlsx"
check("前缀替换", migrate.remap_string(s, manual) ==
      new_root + "\\download\\模板A.xlsx",
      migrate.remap_string(s, manual))
check("URL 不动", migrate.remap_string("https://a.b/c", manual) ==
      "https://a.b/c")
check("相对不动", migrate.remap_string("export_pics", manual) ==
      "export_pics")
check("长根优先", migrate.remap_string(
    old_root + "\\X\\Y", {old_root: new_root, old_root + "\\X": "D:\\Z"})
    == "D:\\Z\\Y", migrate.remap_string(old_root + "\\X\\Y",
                                        {old_root: new_root,
                                         old_root + "\\X": "D:\\Z"}))
js = migrate.remap_json({"a": [s, 1, {"b": s}]}, manual)
check("JSON 递归", js["a"][0] == new_root + "\\download\\模板A.xlsx" and
      js["a"][2]["b"] == js["a"][0])

print("== 5. restore_backup 到「新电脑」")
new_tasks = os.path.join(tmp, "new_tasks")
os.makedirs(new_tasks)
# 新电脑上已有同名旧任务（应备份成 .bak）
existing = os.path.join(new_tasks, "装机反馈.task.json")
open(existing, "w", encoding="utf-8").write('{"old": true}')
rep = migrate.restore_backup(bak, mapping=manual, tasks_dir=new_tasks,
                             log=lambda *a: None)
check("任务落盘", os.path.isfile(os.path.join(new_tasks,
                                              "装机反馈.task.json")))
check("旧任务备份", any(n.startswith("装机反馈.task.json.bak-")
                        for n in os.listdir(new_tasks)))
new_cfg = json.load(open(os.path.join(new_tasks, "装机反馈.task.json"),
                         encoding="utf-8"))
check("模板路径重映射", os.path.normpath(new_cfg["template"]["path"]) ==
      os.path.join(new_proj, "模板A.xlsx"),
      new_cfg["template"]["path"])
check("源目录重映射", os.path.normpath(new_cfg["zip"]["dir"]) ==
      os.path.join(new_proj, "download"))
check("段内目录重映射", os.path.normpath(new_cfg["stages"][0]["zip"]["dir"])
      == os.path.join(new_proj, "download"))
check("URL 重映射后不动", new_cfg["template"]["base_url"] ==
      "https://api.iorai.com/File/Upload/wxwork")
check("模板释放", os.path.isfile(os.path.join(new_proj, "模板A.xlsx")) and
      open(os.path.join(new_proj, "模板A.xlsx"), "rb").read(2) == b"PK")
check("目录创建", os.path.isdir(os.path.join(new_proj, "download")) and
      os.path.isdir(os.path.join(new_proj, "out_files")))
check("report 结构", len(rep["tasks"]) == 1 and
      len(rep["files"]) == 1 and rep["dry"] is False)

print("== 6. dry run 不写盘")
tmp2 = T()
ntasks = os.path.join(tmp2, "tasks")
os.makedirs(ntasks)
rep2 = migrate.restore_backup(bak, mapping=manual, tasks_dir=ntasks,
                              dry=True, log=lambda *a: None)
check("dry 标记", rep2["dry"] is True)
check("dry 不写任务", os.listdir(ntasks) == [])
check("dry 报告含文件", any(f.endswith("模板A.xlsx")
                            for f in rep2["files"]))

print("== 7. 真实换电脑场景（多任务/子目录模板/跨盘/未建目录/数据不打包）")
tmp3 = T()
# —— 老电脑结构 ——
oh = os.path.join(tmp3, "old_C", "Users", "Xzz")
op = os.path.join(oh, "Desktop", "家客装机工单工单")
os.makedirs(os.path.join(op, "download", "模板"))
os.makedirs(os.path.join(op, "out_files"))
os.makedirs(os.path.join(op, "export_pics"))
os.makedirs(os.path.join(op, "download", "抓取"))
os.makedirs(os.path.join(tmp3, "old_D", "通报数据"))   # D 盘在老电脑也没建“历史归档”
tpl2 = os.path.join(op, "download", "模板", "在途通报.xlsx")
open(tpl2, "wb").write(b"PK-TEMPLATE")
open(os.path.join(op, "download", "运行工单.xlsx"), "wb").write(
    b"PK-DATA" + b"\x00" * 5000)          # 抓下来的数据，不该被打包

def cfg2(tpl, src, out, fetch, extra_stage_dir):
    return {
        "name": "任务", "zip": {"mode": "folder", "source_type": "zip",
                                "dir": src, "min_age_sec": 60},
        "fetch": {"enabled": True, "save_dir": fetch, "items": []},
        "template": {"path": tpl, "output_dir": out,
                     "image_dir": op + "\\export_pics",
                     "base_url": "https://api.iorai.com/File/Upload/wxwork",
                     "sheets": []},
        "wechat": {"token_text": "838FABCDEF123456", "base_url":
                   "https://api.iorai.com", "groups": []},
        "mingdao": {"base_url": "http://mingdao.example.com:8880/nocode/api",
                    "config_path": "", "uploads": []},
        "stages": [
            {"name": "段1", "zip": {"dir": src}},
            {"name": "段D", "zip": {"dir": extra_stage_dir}},
        ],
    }

tdir = os.path.join(tmp3, "tasks")
os.makedirs(tdir)
tA = os.path.join(tdir, "装机反馈.task.json")
tB = os.path.join(tdir, "清零通报.task.json")
with open(tA, "w", encoding="utf-8") as f:
    json.dump(cfg2(tpl2, op + "\\download", op + "\\out_files",
                   op + "\\download\\抓取", "D:\\通报数据\\历史归档"),
              f, ensure_ascii=False, indent=2)
with open(tB, "w", encoding="utf-8") as f:
    json.dump(cfg2(tpl2, op + "\\download", op + "\\out_files",
                   op + "\\download\\抓取", "D:\\通报数据\\历史归档"),
              f, ensure_ascii=False, indent=2)

bak2 = os.path.join(tmp3, "换电脑备份.apbk")
mani2 = migrate.collect_backup(bak2, task_paths=[tA, tB],
                               log=lambda *a: None)
z2 = zipfile.ZipFile(bak2)
n2 = z2.namelist()
check("两个任务都打包",
      all("tasks/" + n in n2 for n in ("装机反馈.task.json",
                                       "清零通报.task.json")), n2)
check("子目录里的模板被打包", any(n.endswith(".xlsx")
                                for n in n2 if n.startswith("files/")))
check("抓取的数据文件不打包", not any(
    "运行工单" in n for n in n2))
check("未建的 D 盘目录进 missing_dirs",
      os.path.normpath("D:\\通报数据\\历史归档") in
      [os.path.normpath(d) for d in mani2["missing_dirs"]],
      mani2["missing_dirs"])
check("token 文本不进路径清单", not any(
    "838F" in p for p in mani2["roots"] + mani2["dirs"] +
    mani2["missing_dirs"] + list(mani2["files"].values())))

# —— 新电脑结构 ——
nh = os.path.join(tmp3, "new_C", "Users", "Admin")
os.makedirs(os.path.join(nh, "Desktop"))
os.makedirs(os.path.join(tmp3, "new_D", "通报数据"))
np_ = os.path.join(nh, "Desktop", "家客装机工单工单")
# 手动映射：老项目根 → 新项目根；D 盘根保持
m2 = {}
for r in mani2["roots"]:
    rn = os.path.normpath(r)
    if rn.lower() == os.path.normpath(op).lower():
        m2[r] = np_
    elif rn.lower().startswith("d:"):
        m2[r] = r          # D 盘保留原样
    else:
        m2[r] = r
rep = migrate.restore_backup(bak2, mapping=m2,
                             tasks_dir=os.path.join(tmp3, "new_tasks"),
                             log=lambda *a: None)
nc = json.load(open(os.path.join(tmp3, "new_tasks", "装机反馈.task.json"),
                    encoding="utf-8"))
check("模板路径 → 新机子目录",
      os.path.normpath(nc["template"]["path"]) ==
      os.path.join(np_, "download", "模板", "在途通报.xlsx"),
      nc["template"]["path"])
check("模板文件释放到新位置",
      os.path.isfile(os.path.join(np_, "download", "模板",
                                  "在途通报.xlsx")))
check("源目录重映射", os.path.normpath(nc["zip"]["dir"]) ==
      os.path.join(np_, "download"))
check("段1 目录重映射", os.path.normpath(nc["stages"][0]["zip"]["dir"]) ==
      os.path.join(np_, "download"))
check("D 盘目录保持原样", nc["stages"][1]["zip"]["dir"] ==
      "D:\\通报数据\\历史归档", nc["stages"][1]["zip"]["dir"])
check("D 盘目录在新机建成", os.path.isdir("D:\\通报数据\\历史归档"))
check("抓取保存目录建成", os.path.isdir(os.path.join(np_, "download", "抓取")))
check("图片目录重映射+建成",
      os.path.normpath(nc["template"]["image_dir"]) ==
      os.path.join(np_, "export_pics") and
      os.path.isdir(os.path.join(np_, "export_pics")))
check("token 文本原样保留", nc["wechat"]["token_text"] ==
      "838FABCDEF123456")
check("URL 原样保留", nc["wechat"]["base_url"] == "https://api.iorai.com")
check("output_dir 相对值不动", nc["template"]["output_dir"] ==
      os.path.join(np_, "out_files"))
shutil.rmtree("D:\\通报数据\\历史归档", ignore_errors=True)   # 清理测试残留

print("== 8. auto_mapping 换用户名（模拟新电脑 expanduser）")
import unittest.mock as um
fake_home = "C:\\Users\\Newbie仿真用户"
fake_root = os.path.join(fake_home, "Desktop", "家客装机工单工单")
# 形态必须是真·用户目录（X:\Users\<用户>\...），且老电脑这个根在新机不存在
old_user_root = "C:\\Users\\Xzz\\Desktop\\家客装机工单工单"
check("本机确实没有这个目录（换电脑前提）",
      not os.path.isdir(old_user_root))
with um.patch.object(os.path, "expanduser", lambda p="": fake_home), \
     um.patch.object(os.path, "isdir",
                     lambda p: str(p).replace("\\", "/").endswith("Desktop")):
    m3 = migrate.auto_mapping([old_user_root])
check("老用户根 → 新用户根",
      list(m3.values())[0] == fake_root, m3)
check("已存在的根保持原样", migrate.auto_mapping([op])[op] == op)

print("== 9. 收尾")
for d in (tmp, tmp2, tmp3):
    shutil.rmtree(d, ignore_errors=True)

print()
print("通过 %d 项，失败 %d 项" % (PASS, FAIL))
sys.exit(1 if FAIL else 0)
