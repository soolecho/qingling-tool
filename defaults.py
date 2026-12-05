# -*- coding: utf-8 -*-
"""默认配置：任务文件 / 流水线 共用的默认值。

只放数据，不放逻辑，避免 main.py 与 task_store.py 互相引用。
"""

import copy

# 结果通知正文模板（企业微信 / 托盘气泡共用，可在界面上改）
# 占位符：{title} {task} {status} {mark} {time} {duration}
#         {rows} {images} {output} {error} {detail}
DEFAULT_NOTIFY_TEXT = (
    "{mark}【{title}】{status}\n"
    "任务：{task}\n"
    "时间：{time}　耗时：{duration}\n"
    "{detail}"
)

# 微信群发送（内部 fryWechat 接口）段的默认值
# 说明见 wxwork_push.py：token 每次发送前从明道云字段现读，不缓存
DEFAULT_WECHAT = {
    "enabled": False,
    # mingdao=从明道云某表某字段读（每半小时更新）/ manual=直接在界面上填
    "token_mode": "mingdao",
    "token_text": "",
    "token_ws": "", "token_ws_name": "",
    "token_control_id": "", "token_field_name": "",
    # 可选：先按某字段定位到一行再取 token（表里只有一条 token 时不用配）
    "token_row_field": "", "token_row_value": "",
    "token_latest": True,       # 表里有多条时取最新创建的那条
    "groups": "",               # 群名，多个用逗号/换行分隔
    "base_url": "https://api.iorai.com",
    "robot_id": "wxid_of26f4f23iqf22",
    # 发送清单：**按数组顺序发**。type=text/image/file；
    # 图片 content 留空 = 本次全部截图，写「通报.png」= 只发那张；
    # 文件 content 留空 = 成品表。text 支持 {date} {time} {now:%m月%d日}
    "items": [
        {"type": "text", "enabled": True,
         "content": "装机清零通报-{date} {time}"},
        {"type": "image", "enabled": True, "content": ""},
        {"type": "file", "enabled": True, "content": ""},
    ],
    "group_interval_ms": 800,   # 多个群之间的间隔，防接口限流
    # 单次请求超时（秒）。接口网关慢（早高峰、对方服务抖动）时调大
    "timeout": 20,
    # 超时/连不上时自动重试次数。0=不重试。重试只针对「请求没得到响应」，
    # 接口明确拒绝（参数错、群不存在）不会重试 —— 那种重试也没用
    "send_retries": 2,
    # 上传服务器（MinIO）单文件上限，MB。超了先自动值化（去公式）再传；
    # 值化后还超就只记日志、这个文件不发（不拆分，避免多份不好看）。
    # 收到服务器的 501 时会按它报的字节数自动校正这个值。
    "max_upload_mb": 9.5,
    # 发文件等多久（秒）。服务端拿到 url 后要先把文件下载下来再转进微信群，
    # 8~9 MB 的表经常要三四十秒，所以不能沿用发文字的 20 秒。
    # 真超时了不自动重试（服务端可能已经发出去，重发会在群里出现两份）。
    "file_timeout": 180,
    # 任务失败时把「错在哪 + 最近几行日志」发到一个单独的群（值班/提醒群）。
    # 和上面的「发送清单」完全独立：清单发的是给业务看的成品，
    # 这个只发给盯程序的人，所以群也可以不是同一个。
    "fail_alert": {
        "enabled": False,
        "groups": "",           # 提醒群名，多个用逗号分隔
        "tail_lines": 40,       # 附最近多少行日志（0 = 只发原因）
        "on_timeout": True,     # 「超时强制结束」也算失败，一起发
        "title": "❌ 任务失败 · {task}",
    },
    "on_ok": True,
    "on_failed": False,
}

# 任务文件里的「发送用表格」段（微信 / 企业微信共用一份设置）
# 成品表常有 5~6 张 sheet，发到群里别人只关心其中一两张；整本发又大又乱。
# picked 模式下会另存一张 <原名>_发送版.xlsx：只留勾中的 sheet，并把公式
# 换成算好的结果（值化）—— 否则发出去别人打开只有公式没有数。
DEFAULT_SEND_BOOK = {
    # original = 直接发成品表（默认，行为不变）
    # picked   = 发「精选表」：只留下面勾的 sheet，并值化
    "mode": "original",
    # 要保留的 sheet 名（成品表里的名字，不是明道云字段）
    "sheets": [],
    # 另存的文件名后缀，群里看到的就是 原名+后缀.xlsx
    "suffix": "_发送版",
    # 成品表里同时有「X」和「X_静态」时，发出去的只留静态表、去掉 X
    # （LET/FILTER 那种一格公式溢出一片的表，两份内容重复，静态表才读得出行）
    "static_only": True,
}

# 任务文件里的「执行结果通知」段
DEFAULT_NOTIFY = {
    # 系统托盘（任务栏右下角）气泡通知
    "tray": {
        "enabled": True,
        "on_ok": True,
        "on_failed": True,
        "on_skipped": False,
        "close_to_tray": True,    # 右上角 ✕ = 收进托盘（定时任务继续跑）
        "duration_ms": 8000,
    },
    # 失败常驻通知：不自动消失，点 ✕ 才关，关的时候把本次日志落盘
    "failure_window": {"enabled": True, "write_log": True},
    # 结果通知：单独一个企业微信机器人（和发文件的机器人不是同一个）
    "wecom": {
        "enabled": False,
        "key": "",
        "on_ok": True,
        "on_failed": True,
        "on_skipped": False,
        "title": "装机清零通报",
        "text": DEFAULT_NOTIFY_TEXT,
    },
}

# 任务文件里的「运行方式」段（定时、自动推送、看门狗）
DEFAULT_TASK_SCHEDULE = {
    "enabled": False,        # 是否参与定时运行
    # 运行方式：daily=每天固定时间；interval=时间段内每隔 N 分钟
    "mode": "daily",
    "time": "08:30",         # 兼容字段：= times 的第一个（老配置/老脚本还在读）
    # daily 模式的执行时刻，可以有多个：["08:30", "17:30"]
    # 同一任务一天在几个固定时刻各跑一次，不用为了多一个时间点复制整个任务
    "times": ["08:30"],
    "interval": {"start": "08:00", "end": "18:00", "every_min": 30},
    "push": True,            # 跑完自动推送到企业微信 / 明道云
    "max_runtime_sec": 1800,  # 单任务最大运行时长，超时强杀（防卡死）
    # 失败自动重试：整跑失败后隔 gap_sec 再来一次，最多再跑 times 次。
    # times=0 关掉。路径/配置类错误不会重试（重试也是同样的错），见 retry_policy。
    "retry": {"times": 3, "gap_sec": 60},
    "last_run": "",          # 上次开始运行时间
    "last_status": "",       # ok / failed / timeout / skipped / running
    "last_error": "",
}

# 「⑨ 抓取」一条抓取项 = 一次请求 + 一个输出表格文件。
# 一个任务可以挂好几条：四个源表就配四条（同一个 method，改 reportid /
# 时间范围都行），按列表顺序依次下载，各自存成自己的文件名。
DEFAULT_FETCH_ITEM = {
    "name": "抓取项",          # 界面上显示的名字，也是默认输出文件名
    "enabled": True,
    "url": "",                 # 接口地址（不带 ? 参数也可以）
    "method": "POST",          # POST / GET
    "body_mode": "json",       # json=JSON body；form=表单(x-www-form-urlencoded)
    # 响应处理：这个地址回来的是「数据」还是「文件」
    #   json = 当接口数据：按 paging 翻页取全 → 写成 xlsx（现在这套）
    #   file = 当文件：一次请求拿整个 xlsx/zip（网页上点「导出」走的那条路），
    #          不翻页、不解析 JSON、也不自己写表；存盘时自动改名成
    #          下面的「输出文件名」，扩展名按回来的真实类型定
    # 18 万行的表按页取要 90~100 秒（每页 2 万条上限 × 10 页），
    # 走导出通常几十秒就回来了，而且拿到的就是网页上那份表。
    "resp_mode": "json",
    "timeout": 180,
    # 请求头 / 参数都是 [{key, value, checked}]，界面上是两列表格
    # 值里支持时间占位符：{{今日}} {{本月首日}} {{现在}} {{今日-7}} 见 fetch_vars
    "headers": [],
    "params": [],
    # 高级：直接写一段完整 JSON 当 body（写了就忽略参数表格）
    "body": "",
    # 可变字段：JSON 模板贴一次不动，运行前用这里配的值盖掉对应字段
    #   [{"key": "beginTime", "mode": "time",  "value": "{{本月首日}} 00:00:00"},
    #    {"key": "status",    "mode": "option", "value": "在途工单",
    #     "options": ["全部", "在途工单", "已归档"]},
    #    {"key": "reportid",  "mode": "text",   "value": "2"}]
    #   mode 只决定界面上给什么控件：text=输入框 / time=时间预设 / option=下拉选项
    "vars": [],
    # 月初跑上月报表：开了之后，**当天是 1 号**时「本月首日/本月末日/本月」
    # 都按上月算（上月首日~~上月末）。平时完全不影响。配合可变字段里的
    # {{本月首日}}… 使用；写死日期的模板它管不着。
    "month_rollover": False,
    # 1 号跑「今日数据」等于跑空表：开了之后当天是 1 号时 {{今日}}/{{今天}}
    # 按**上月最后一天**算。跟上面那个开关各管各的，可以只开一个。
    "today_rollover": False,
    # 上月口径用到每月几号（含）：1 = 只在 1 号用（老行为）；
    # 填 5 = 每月 1~5 号都按上月算（月头几天补上个月的报表用）。
    # 对上面两个开关同时生效，开不开还是各开关自己说了算。
    "rollover_day": 1,
    # 输出时最前面补一列「序号」（1、2、3…）。系统网页导出的表都带这列，
    # 而模板公式、按列字母写的「写入列」都是按「序号 + 数据列」的位置算的：
    # 少它整体左移一列 → 全量工单 A:L 公式、受理写入列、需清理 A:D 全错位。
    "serial_col": False,
    "save_name": "",           # 输出文件名；空 = 名字+.xlsx，支持 {today}
    "save_dir": "",            # 空 = 用抓取段统一的保存目录
    # 站点会话：填站点地址（如 report.example.com:8999 或带 http://），
    # 发请求前自动带上「站点登录」里登录好的 Cookie；掉线自动续票，
    # 续不上（大票根过期）就报错提醒重新登录。空 = 不用会话，原样发。
    "site_session": "",
    # 分页：报表接口常常一次只给 limit 条（模板里 "start":"0","limit":"20"），
    # 不翻页就只拿到第一页 —— 成品表直接少几万行，而且看不出来。
    #   enabled = "auto"（默认）模板里有 start_key / limit_key 才翻
    #             "on"  一定翻，模板没这两个键也照样加
    #             "off" 只请求一次
    #   size = 0 时用模板里 limit 的现有值（再没有就 20）
    #   page_retry    每页最多试几次（含第一次）。接口偶尔 500 很常见，
    #                 一次失败就放弃会平白丢一整页数据。
    #   missing_retry 整轮翻完之后，对「试满次数仍没取到」的页再补抓几轮。
    #                 补回来的页按原位置插回去，不是接在末尾。
    #   on_incomplete 补抓完还是缺页时怎么办：
    #                 abort  拒收：整张表当失败，一个文件都不生成（默认）
    #                 warn   照常生成，但日志/提醒里写明缺了多少
    #                 ignore 只记日志（老行为，不推荐）
    "paging": {"enabled": "auto", "start_key": "start", "limit_key": "limit",
               "size": 0, "max_pages": 200,
               "page_retry": 3, "missing_retry": 2,
               "on_incomplete": "abort",
               # 页号式接口（如 hbtm 报表 ?page=1&limit=100）：
               # start_key 填 "page"、start_from=1（第一页的页号）、
               # start_step=1（每翻一页页号 +1）。
               # 默认 0/0 = 老的「行偏移」式：start 从 0 开始、每页 += size。
               "start_from": 0, "start_step": 0},
    # JSON → 表格的解析设置（表头路径 / 数据路径 / 是否保留多余列）
    # 留空即用 json_report.DEFAULT_JSON_TABLE，避免两份默认值各写一遍
    "table": {},
}

DEFAULT_FETCH = {
    # 关掉 = 不下载，直接扫描 ① 里的文件夹（就是现在这套行为）
    "enabled": False,
    # 下载下来的表格存哪儿；一般和 ① 的「原始表文件夹」指同一个目录
    "save_dir": "",
    # 失败时：True = 整个任务算失败（配合微信失败提醒）
    "fail_task": True,
    "items": [copy.deepcopy(DEFAULT_FETCH_ITEM)],
}

DEFAULT_CONFIG = {
    # ⑨ 抓取：先按接口把源表下下来，再走下面的流程
    "fetch": DEFAULT_FETCH,
    # mode=folder：自动取 dir 里最新的文件（定时运行用这个）
    # mode=file  ：只用 path 指定的那个文件
    # source_type=zip  ：来源是压缩包（网页导出，带密码，解压后取表格）
    #             table：来源直接就是表格文件（xlsx/xls/csv/tsv，不解压）
    # pattern     文件名通配（*.zip / *.xlsx / 家客*.csv），多段用 | 分隔
    # name_contains 文件名模糊匹配：支持 * ? 通配，多个关键词用 | 分隔（任一命中）
    # recursive    True = 连子文件夹一起监控（下载工具常按日期建子目录）
    "zip": {"mode": "folder", "source_type": "zip", "dir": "",
            "pattern": "*.zip", "recursive": False,
            "name_contains": "", "min_age_sec": 10, "skip_same": True,
            "path": "", "password": "", "out_dir": ""},
    "filter": {
        "enabled": False,   # 默认不筛选：原始表整体参与明道云比对与生成
        # 通用条件（和「写入筛选」同一套引擎）：列名 + 条件 + 值，可多条
        #   [{"column": "区县", "op": "eq", "value": "长安区"},
        #    {"column": "归档时间", "op": "gte", "value": "2026-10-01"}]
        "logic": "and",     # and=全部满足 / or=任一满足
        "conditions": [],
        # 删除列：源表里这几列用不上，直接不进成品表（也不写进明道云）。
        # 跟上面的筛选是两个**独立开关**：那个筛行、这个删列，各勾各的。
        # 都是作用在源表、都在写模板之前。
        "drop_enabled": False,
        # 写法：列名 / 列名#2（同名两列只删第 2 个）/ 列字母（B = 第 2 列）
        "drop_cols": [],
        # ↓ 老版固定字段（只读兼容用）：新任务不再写这几个键，
        #   老任务里有的会被 row_filter.from_legacy() 自动转成 conditions
        "date_column": "", "start_date": "", "end_date": "",
        "county_column": "", "counties": "", "status_column": "",
        "statuses": "",
    },
    "template": {
        "path": "", "output_dir": "output", "image_dir": "export_pics",
        # 成品保留份数：生成后只留最近 N 份（同名前缀 + 时间戳），更旧的自动删；
        # 0 = 全部保留，不清理
        "keep_outputs": 10,
        # 生成后把整本成品表的公式固化成值（去掉公式只留算好的结果）。
        # 好处：谁打开都能看到数、明道云读到的就是文件里的值、文件更小。
        # 动态数组表（LET/FILTER，一格公式溢出一整片）也一起固化：
        # 先用 Excel/WPS 重算、读出溢出区的值，再把这表自己的数据区换成值
        # （表名不变、不新增 sheet）。只有在算不出来时才另存「_静态」表兜底。
        "freeze_values": True,
        "sheets": [
            {"sheet": "当日应装工单", "start_col": "A", "columns": [],
             "formula_cols": [], "formula_template_row": None,
             "text_cols": [], "full_replace": True,
             # 同一个 sheet 要放两张表时：第二条写 append=True，
             # 数据直接接在上一条最后一行下面（表头只写一次，公式列自动延长）
             "append": False,
             # 空值怎么写：
             #   dash（默认）= 写 "-"，和网页导出对齐 —— 老模板公式靠
             #       `AJ2="-"` 判「无首约」，写空白会把这些全算成超时。
             #   blank = 留空 —— 模板公式若用 `=""`/ISBLANK 判空，选这个。
             "blank_mode": "dash",
             "overwrite_template": False},
        ],
    },
    "column_map": {},
    # 数据段：一个任务里可以放多份源文件，各自写进模板的不同 sheet、
    # 各自传到明道云的不同工作表。
    #   []（空）= 按上面的 zip/filter/template.sheets/mingdao 当作「一段」，
    #   老任务文件原样可用；界面上「新增段」之后这里才会有一项以上。
    #   每段的字段见 stages.py（zip/filter/column_map/sheets/mingdao/on_missing）。
    "stages": [],
    "images": [
        {"name": "通报.png", "sheet": "通报", "range": "A1:AJ17",
         "checked": True},
        {"name": "社服站.png", "sheet": "社服站", "range": "A1:K17",
         "checked": False},
        {"name": "装维.png", "sheet": "装维", "range": "A1:M22",
         "checked": False},
    ],
    "wecom": {
        # 启用开关：不勾就完全不发（手动按钮灰掉、定时任务也不推）
        "enabled": True,
        "key": "", "send_text": True, "send_images": True,
        "send_file": True, "push_text": "装机清零通报-{date}",
    },
    # 微信群发送（内部接口，token 从明道云字段现读）
    "wechat": copy.deepcopy(DEFAULT_WECHAT),
    # 发送用表格：发原表，还是只发挑出来的几张 sheet（值化后另存一份）
    "send_book": copy.deepcopy(DEFAULT_SEND_BOOK),
    # 执行结果通知（托盘气泡 / 失败常驻窗口 / 独立企业微信机器人）
    "notify": {
        "tray": dict(DEFAULT_NOTIFY["tray"]),
        "failure_window": dict(DEFAULT_NOTIFY["failure_window"]),
        "wecom": dict(DEFAULT_NOTIFY["wecom"]),
    },
    "mingdao": {
        # 启用开关：不勾就不往明道云写数据（回拉比对照常）
        "push_enabled": True,
        # 数值列保留几位小数。**全局**：汇总上传和明细上传都吃这一个值。
        #    0 = 不处理，原样上传（Excel 算出来 4.364687499997 就传这么长）
        #    2 = 存成 4.36；本来整数的仍然是整数（100 不会变 100.00）
        # 老任务文件把这项写在 mingdao.detail.round_digits 里，仍然认。
        "round_digits": 2,
        # 上传目标列表（一份成品可以传多张明道云表）：
        #   [{"name": "装机反馈", "enabled": True, "stage": 0,
        #     "sheet": "全量工单", "mingdao": {目标工作表/字段对照/比对...}}]
        # 留空 = 按「每个数据段一个目标」自动还原（老配置行为不变）
        "uploads": [],
        # 接口授权（界面直接填，也会同步给 mingdao_config.json）
        "base_url": "http://mingdao.example.com:8880/nocode/api",
        "app_key": "", "secret_key": "",
        "sign_mode": "auto",        # hap=官方算法 / legacy=裸拼接 / auto=自动探测
        "sign_algo": "sha256",
        "sign_order": ["secret_key", "app_key", "timestamp"],
        "sign_use_timestamp": True,
        "sign_hmac": False,          # HMAC-SHA256（少数私有化版本用）
        "sign_ts_unit": "ms",        # 时间戳单位：ms / s
        # 从文档/调试台「复制」的整条 URL 里带过来的现成 sign（有就直接用）
        "sign_override": "", "sign_ts_override": "",
        "config_path": "mingdao_config.json", "worksheet_id": "",
        # 工作表的显示名（只用于界面回显，载入任务时显示「表名（ID）」）
        "worksheet_name": "",
        "view_id": "",
        "option_value_type": 1,
        # 写入（新增/更新行）时是否触发明道云工作流（接口 triggerWorkflow
        # 参数，默认 False=老行为）。明道云里「记录新增/更新时」的工作流
        # 只有开着这个才会被本程序写入触发。
        "trigger_workflow": False,
        "key_control_id": "", "field_map": {},
        "summary_cells": {"日期": "通报!A1"},
        # 上传模式：summary=汇总一行 / detail=按行增量
        "mode": "summary",
        "detail": {"sheet": "", "start_row": 2,
                   # 列名（表头）在第几行。有些导出表第 1 行是列序号（24/3/6…）
                   # 或标题，真正的列名在第 2 行 —— 这时要改成 2，否则
                   # 「按表头自动匹配」会把那一行的数字当成列名。
                   "header_row": 1,
                   "col_map": {},
                   # 下拉留空的列：True = 按列名在明道云上新建字段再写
                   "auto_create": False, "auto_cols": [],
                   # 关键字段对上已有行时：update=覆盖该行 / skip=跳过只新增
                   "on_existing": "update",
                   # 一致模式：生成表里没有的行，在明道云里删掉，让两边一致。
                   # 只在「写完之后、无异常」才删；删的是进回收站（可恢复）。
                   "sync_delete": False,
                   # 一次删除量占明道云现有行数的上限比例，超了整个中止不删
                   # （多半是 sheet / 起始行 / 关键列配错了，宁可不删）。
                   # 0 = 不限制
                   "sync_delete_max_ratio": 0.5,
                   # True = 彻底删除（不进回收站，删了找不回来）
                   "sync_delete_thorough": False,
                   # 没有关键字段值的历史行也删掉（判重看不见它们，
                   # 留着明道云就永远比生成表多一批，怎么都对不上）。
                   # 只有「表里至少有一行读得到键值」时才会动手。
                   "sync_delete_keyless": True,
                   # 数值列保留几位小数 —— 这项已经搬到 mingdao 顶层（全局），
                   # 这里**故意不再给默认值**：老任务文件里如果写了仍然读得到
                   # （pipeline 先看顶层、再看 detail），但补默认的话会变成
                   # 「读出来有、保存时被清掉、下次读又补回来」的循环，
                   # 每次保存都在日志里报一次「配置变了」，很误导人。
                   # 明道云上「有行、但判重字段整列是空的」时是否照写。
                   # 默认 False：那种情况判重必然全部落空，再写就是每跑一次
                   # 多一整批重复行（实测 2845 行变 5690 行）。从零灌空表才开。
                   "allow_keyless": False},
        # 写入筛选：只把成品表里**符合条件**的行写进明道云（成品表保持全量）。
        # 和上面 filter（② 原始表预筛）不是一回事：那个在生成前筛，成品表
        # 也会少行；这个在上传前筛，只影响写进明道云的行数。
        # conditions 里 column 用**成品表表头**原文，op 见 row_filter.OPS：
        #   eq/ne/contains/not_contains/in/not_in/empty/not_empty/
        #   starts_with/ends_with/gt/gte/lt/lte
        "push_filter": {"enabled": False, "logic": "and", "conditions": []},
        # 预过滤：只生成明道云里还没有的记录（按手填字段判断）
        "prefilter": {
            # pull：是否回拉明道云数据做比对（总开关，关掉就完全不拉）
            "pull": True,
            "enabled": False,
            # 比对结果作用在哪：push=写之前跳过（本地成品表保持全量，默认）
            #                  generate=老行为，生成前就剔除，成品表也少行
            "apply_at": "push",
            "worksheet_id": "",
            "remote_control_id": "",
            "match_field": "",
            "manual_control_id": "",
            # 多出字段并入：只有显式勾选（True）才算「要拉」，
            # 否则没配明道云的任务会被误判成「需要回拉」而拦下来
            "extra_fields": False,
            "on_error": "keep_all"
        },
    },
}
