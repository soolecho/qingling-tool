# 终端流程查询（orbit）

「自动推送」的姊妹小工具：导入一份串号清单，批量到内网终端管理平台
（`/usi-ntelligent-terminal/`）取每台设备的**完整流程记录**，存进本机
SQLite，之后按串号 / 操作人 / 仓库 / 流程内容随时查、导出 Excel。

## 用法

1. **登录**：右上角站点地址默认取自主软件登录过的站点；点「站点登录…」
   走主软件的 CAS 短信登录（获取验证码 → 填码 → 登录）。
   登录会话与主软件「自动推送」**共用**（`site_sessions.json`）：
   主软件登过这里直接用；这里登录也会写回同一份。
2. **批量抓取**：导入串号表格（xlsx / xlsm / csv）→ 确认工作表与串号列
   （带前 20 行预览，自动猜）→ 「开始抓取」。每个串号发两个请求：
   - `GET  .../usi-ntelligent-terminal//getTMQueryDataQuest?page=1&limit=10&paramName=terminalNO&paramCode=串号`
   - `POST .../usi-ntelligent-terminal//getOrbitListData`（`terminalNO` + `cityCode`，取自第一条搜索结果的 `cityCode`）
   抓取途中会话过期会弹登录框，登完**自动继续抓剩下的**，已抓好的不重做。
   默认勾选「跳过已抓过的串号」：只抓没查过 / 上次失败的，停了再点开始就是
   断点续跑；取消勾选则全部重抓一遍（旧记录保留，新流程补进去）。
3. **流程查询**：左边设备列表按关键字实时筛选；右边显示设备状态和流程
   明细（时间 / 流程节点 / 操作人 / 内容，最新在上）。
   搜索框填完整串号点「联网查询」= 单个串号查平台并入库。
4. **导出**：「导出全部…」「导出筛选结果…」「导出此设备…」生成一个 xlsx，
   三张表：`设备清单`（一台设备一行）、`流程汇总`（一台设备一行，完整流程
   合并成多行文本，行高自动调好）、`流程明细`（一条流程一行，适合筛选统计）；
   「复制流程文本」按 `[节点] 内容` 复制。
5. **管理**：「导出数据库…」把当前库导出成独立 `.db` 快照给查询版用；
   「删除此设备」「清空全部记录…」（二次确认）清理本地数据，不影响平台。
6. **查询版（绿色免安装）** `viewer.py` → `终端流程查询-查询版 by春风予Lu.exe`：
   只读打开导出的 `.db`，不联网、不需要登录、不改原库；同样的筛选/查看/
   复制/导出 Excel（三张表）。CI 打出 `terminal-orbit-viewer-<版本>-green.zip`。

## 保存与查找（为什么用 SQLite）

`orbit.db`（跟着 exe 走，拷走即备份）：

| 表 | 一行是什么 | 关键列 |
|---|---|---|
| `devices` | 一台设备 | `terminal_no`（主键）、`dev_code`、`status_usable`、`status_trip`、`history`、`godown_code`、`county_code`、`staff_id`、`order_id`、`last_query_at` |
| `orbit_events` | 一条流程 | `(terminal_no, event_key)` 主键、`ope_at`、`node`（接口的 `staus`）、`operator`、`content`（`opeContent`）、`event_id`、`first_seen_at`、`last_seen_at` |
| `runs` / `run_items` | 一次批量任务 / 它的失败项 | 用时、成功/未找到/失败数、新增流程数 |

- **幂等**：按接口事件 `id` 做 `event_key`，重复抓同一台不会堆重复记录，
  只更新 `last_seen_at`；新增的流程才插入。之前抓到、这次没返回的旧事件不删。
- **搜索**：设备字段 `LIKE` + 子查询命中流程表的 `content/operator/node/remarks`，
  所以能按操作人（`dw3_zc_chenglu`）、工单号、节点（`装维领用`）反查设备。

## 文件

| 文件 | 作用 |
|---|---|
| `main.py` | PyQt6 界面 + 批量线程 + 自检（`--check-env`） |
| `viewer.py` | 绿色查询版（只读打开导出的 `.db`，纯本地查询 + 导出） |
| `orbit_api.py` | 两个平台接口 + 会话（`site_login`）+ 时间/串号解析 |
| `orbit_store.py` | SQLite 读写、检索、导出 Excel |
| `orbit_import.py` | 读 xlsx/csv、猜串号列、去重归一 |
| `site_login.py` | 复制自 `../site_login.py`（唯一差异：`sessions_file()` 走共享会话路径） |
| `app_paths.py` | 程序目录 / 设置 / 查找主软件目录并共享 `site_sessions.json` |
| `test_orbit.py` | 离线测试（假 HTTP 服务端复刻 HAR，126 项） |
| `build_exe.py` / `build.bat` / `installer/orbit.iss` | Nuitka + Inno Setup 打包（`build_exe.py --viewer` 打绿色查询版） |
| `../.github/workflows/build-orbit.yml` | CI 出安装包，Release tag `orbit-ci-N` |

配置 `orbit_settings.json`（程序目录）：站点地址、数据库路径、导入/导出
目录、抓取间隔、重试次数。
