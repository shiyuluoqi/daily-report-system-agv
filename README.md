# 每日工作日报 · 项目日报台账系统（daily-report-system-agv）

面向现场实施/AGV 项目的**每日工作日报台账程序**：多项目管理、每日填写、日历补写、导入导出、Excel 台账自动生成，并附带手机端（Flask + WebView）源码，可在局域网内与电脑同步。

当前版本：**v5.0.5**（见 `version.py`）· [Release 下载 v5.0.5](https://github.com/shiyuluoqi/daily-report-system-agv/releases/tag/v5.0.5)

> 本仓库中的截图、手册与示例均使用虚构的演示数据，项目名如「界面演示项目」，人名统一为「张三」，不包含任何真实项目、客户或人员信息。

## 界面截图

以下截图来自 v5.0.5 的实际运行界面，全部使用演示数据。全部 19 张见 [`docs/screenshots/`](docs/screenshots/)。

| 主界面 | 项目列表 |
| --- | --- |
| ![主界面](docs/screenshots/01_main.png) | ![项目列表](docs/screenshots/02_projects.png) |

| 项目详情 | 今日日报填写 |
| --- | --- |
| ![项目详情](docs/screenshots/03_project_detail.png) | ![今日日报填写](docs/screenshots/04_form_today.png) |

| 补写日历（状态色） | 人员管理 |
| --- | --- |
| ![补写日历](docs/screenshots/06_calendar_status.png) | ![人员管理](docs/screenshots/07_members.png) |

其余 13 张：`05_form_attendance.png`（出勤排班）、`08_edit_project.png`（编辑项目）、`09_export_sync.png`（导出同步包）、`10_import_sync.png`（导入同步包）、`11_stage_summary.png`（阶段汇总）、`12_business.png`（业务完成情况）、`13_copy_panel.png`（复制日报面板）、`14_phone_sync.png`（同步手机）、`15_system_detail.png`（系统详情）、`16_tooltip.png`（悬停提示）、`17_extra_days.png`（计划外人天）、`18_import_daily.png`（导入其他项目日报）、`19_new_project.png`（新建项目）。台账各工作表（总日报 / 人员统计 / 业务完成情况 / 计划外人天 / 周报）由程序自动生成的 Excel 内容见「台账」说明，不在截图内。

## 使用手册与文档

- [使用手册 PDF（v5.0.5）](docs/使用手册_v5.0.5.pdf)
- [使用手册 Word（v5.0.5）](docs/使用手册_v5.0.5.docx)
- [使用说明（Markdown 脱敏版）](docs/使用说明.md)

## 功能概览

- **项目管理**：新建/编辑/删除项目；项目参数含负责人、合同人天、项目部对应使用人天、入场时间（有日报后自动取最早一条日报日期）。
- **每日日报填写**：阶段、今日工作内容、明日计划、风险/问题、是否完成、白夜班、出勤人员、自动统计出勤人数；未填写的栏目默认沿用前一天内容。
- **日报补写**：日历选择入场日期至今天的任意一天修改/补填；已填写的日期锁定出勤人员。
- **其他项目导入**：按表头识别列导入 `.xlsx`，同日期跳过；支持下载导入模板。
- **Excel 台账**：每个项目一个 `<项目名称>日报.xlsx`，含「总日报 / 人员统计 / 业务完成情况 / 计划外人天 / 周报 YYYY.MMDD-MMDD」工作表，自动生成周报、冻结表头。
- **阶段汇总 / 业务完成情况 / 人员统计**：在界面填写后写回台账。
- **同步与备份**：导出/导入同步包；电脑当同步主机（手机扫码连接，局域网）；与手机端双向同步（按时间取新 / 冲突规则可选 / 以电脑为准）；每日自动备份。
- **界面**：Tkinter 桌面程序，支持 DPI 感知、浅色/深色主题、底部保存状态栏（默认隐藏，可在「系统详情」打开）与按钮悬停提示。

## 运行环境

- Windows 10/11，Python 3.11+（含 tkinter）
- 第三方库：`openpyxl`、`Pillow`

```powershell
pip install openpyxl Pillow
python main.py          # 启动 PC 端
python main.py --smoke  # 无界面自检（校验资源、数据目录、Excel 读写）
```

- 数据默认存放在程序目录下的 `data/projects/<项目名称>/`（每项目含 `meta.json` 与台账 `.xlsx`）。
- 可用环境变量 `DAILY_REPORT_PROJECTS` 指定数据根（须在导入 `core` 之前设置）。
- 本机设置保存在 `settings.json`（不随仓库分发）。

## 手机端（mobile/）

`mobile/app.py` 为手机版 Flask + WebView 源码，数据层复用同一套 `core.py` / `ledger.py`，台账格式与电脑端完全一致。详见 [mobile/README.md](mobile/README.md)。

## 目录结构（本仓库发布内容）

```
daily-report-system-agv/
├─ main.py              入口（含 --smoke 自检）
├─ core.py              数据层：项目、Excel 读写、导入导出、同步
├─ ui.py                各页面
├─ widgets.py           界面控件 + DPI 缩放 + 悬停提示
├─ ledger.py            Excel 台账生成与读写
├─ settings.py          本机设置
├─ phone_sync.py        手机同步（拉取/合并/推送、同步包）
├─ pc_sync_server.py    电脑当同步主机（局域网扫码）
├─ qr_encode.py         二维码生成
├─ shadow_db.py         影子 SQLite 库（校验用，可选）
├─ normalize.py         字段归一化工具
├─ version.py           版本号
├─ release_main.py      发布入口
├─ CHANGELOG.md         版本更新记录（界面「系统详情」也会读取）
├─ assets/              图标与导入模板
├─ docs/                使用手册（docx / pdf）、使用说明（md）、界面截图
├─ LICENSE              MIT License
└─ mobile/              手机端源码（app.py、README.md）
```

## 仓库不包含的内容

为保护数据与保持仓库精简，以下内容**不在本仓库**：真实项目数据（`data/`）、备份（`备份/`）、本机设置与同步口令（`settings.json`、`sync_token.txt`）、内部进度台账、构建产物与安装包、虚拟环境、测试临时目录与真实数据界面截图。

## 说明

- 台账读写依赖 `openpyxl`，保存前请先关闭正在打开该文件的 Excel，否则会提示文件被占用。
- 手机同步通过 `X-Sync-Token` 请求头鉴权，口令由本机数据目录中的 `sync_token.txt` 生成/保存，不随仓库分发。

## 版本与发布

- 发布记录见 [Releases](https://github.com/shiyuluoqi/daily-report-system-agv/releases)，当前版本 [v5.0.5](https://github.com/shiyuluoqi/daily-report-system-agv/releases/tag/v5.0.5)。
- 完整更新记录见 `CHANGELOG.md`；v5.0.5 版本说明见 `RELEASE_v5.0.5.md`。

## License

本项目以 [MIT License](LICENSE) 开源，Copyright (c) 2026 shiyuluoqi。
