# 每日工作日报 · 手机网页版

手机浏览器直接用的版本。界面按手机宽度做的，数据全部存在本机（手机或电脑）的本地目录里，
台账仍然是 xlsx，导出后拷回电脑能被日报系统「直接导入」。

## 它和电脑版的关系

| | 电脑版（tkinter） | 手机版（本页程序） |
|---|---|---|
| 数据层 | core.py / ledger.py | **同一套 core.py / ledger.py** |
| 台账格式 | 总日报+人员统计+业务完成情况+计划外人天+周报 | 完全一致 |
| 界面 | tkinter 桌面窗 | 手机浏览器 / 将来的 APK |
| 数据位置 | data\projects\ | 手机本地目录（见 /about 页） |

两边不自动同步，靠 xlsx 接力：手机导出 → 电脑「直接导入」；电脑导出模板 → 手机「导入」。

## 电脑上先跑起来（开发/试用）

```bat
启动手机版.bat
```

浏览器打开 http://127.0.0.1:8801 。

想在手机浏览器里试（同一个 Wi-Fi）：

```bat
set MOBILE_HOST=0.0.0.0
启动手机版.bat
```

然后手机访问 `http://电脑IP:8801`（脚本会把 IP 打出来）。

## 数据目录

1. 环境变量 `DAILY_REPORT_PROJECTS`（电脑版同款变量，指到 `...\projects`）
2. Android：`PY2APK_DATA_DIR/日报数据`
3. 都没有时：本文件旁边的 `local_data/`

`local_data/` 为开发时的本地演示数据目录（不随仓库分发）。

## 页面

- `/` 项目列表（已填写天数 / 已用人天 / 合同人天 / 最近日期）
- `/p/<项目>` 项目详情 + 最近 10 条日报
- `/p/<项目>/form` 今日日报（阶段、汇报、明日计划、风险、完成状态、出勤人员点选）
- `/p/<项目>/members` 人员管理（增删、在职/不在）
- `/p/<项目>/export` 导出导入格式 xlsx / 下载台账 xlsx / 空白模板 / 上传导入
- `/sync` 与电脑双向同步（Wi-Fi 直连 + 同步包 zip 离线搬运）
- `/about` 数据位置与同步说明

## 同步接口（给别的设备用）

所有 `/api/*` 都要带请求头 `X-Sync-Token: <口令>`，口令在数据目录的 `sync_token.txt`，启动窗口会打印。

```text
GET  /api/ping                 探活（免口令）
GET  /api/projects             项目列表
GET  /api/project/<名称>        单个项目（meta + 全部日报）
POST /api/project/<名称>        推送记录：{"records":[...], "replace":bool, "meta":{...}}
```

「电脑端」= 用 `启动电脑端同步服务.bat` 把服务指向真实台账；手机在 `/sync` 页填地址+口令即可拉/推。

## 测试

```bat
python -m unittest discover -s tests -v
```

31 项：页面、保存/改/删/休息/白夜班、人员、导出导入、模板兜底、同步 API、同步包、异常路径。

## 打包成 APK（第二步，工具链已验证）

```powershell
# 1) 把 core.py、ledger.py 拷到本目录（与 app.py 同级）
# 2) 用 .apk_spike\venv 里的 py2apk，webview 模式，构建根必须是纯 ASCII 路径
```

构建时注意：构建根须为纯 ASCII 路径，aapt2 不认识中文路径。
