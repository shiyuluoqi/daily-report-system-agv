# 每日工作日报 v5.0.5

**Tag：** `v5.0.5`
**标题：** 每日工作日报 v5.0.5 — PC 体验更新（入场时间、同步入口、列对齐、状态栏与提示）+ Android 1.0.2
**日期：** 2026-12-17（PC 发布日）；2026-12-20 更新 Android APK 1.0.2

## 本次更新（PC v5.0.5，q30~q33）

- **入场时间按最早日报推导（q30）**：项目已有日报时，列表、详情、导出选择页、同步包和补写日历下限统一显示/使用「最早一条日报日期」；没有日报时才回退到编辑项目信息里保存的入场时间（输入框标注「无日报时使用」）。不改变 `meta.json` 中的入场时间存储，不改台账 Excel。
- **「同步手机」入口移到项目列表工具栏（q31）**：列表顶部工具栏新增「同步手机」，位于「导出同步包」左侧，默认同步全部项目；只同步当前项目仍从项目详情页右上角进入。
- **「已填写 N 天」列对齐（q32）**：项目列表右侧统计区拆为两列，位数不同的项目（如 85/120/306 天）「已填写」与「N 天」保持纵向对齐。
- **底部状态栏开关 + 按钮悬停提示（q33）**：系统详情新增「显示底部保存状态栏（默认隐藏）」开关，保存后立即生效；隐藏时若保存中、有未落盘改动或写入失败仍会临时显示，全部保存后自动收起。主要按钮和表单字段前新增 ⓘ 悬停提示（约 0.4 秒出现，含「作用 + 警告」）。

## Android 端（APK 1.0.2，本 Release 已替换为 1.0.2）

- **APK 1.0.2**（`每日工作日报_v1.0.2_arm64.apk`）：修复移动端日报表单无法填写「今日出勤 / 明日出勤」的问题。
  - 日报填写页拆为「今日出勤」与「明日出勤」两块：今日出勤人员（白班/夜班，沿用现有「有白夜班」开关）；明日出勤人员（独立「明日有白夜班」开关，与 PC 一致）。
  - 两块均支持人员点选 + 手填；改日期回显、补写、今天休息禁用、白夜班互斥行为与 PC 一致。
  - `tomorrow_shift / tomorrow_day / tomorrow_night` 落记录归档（record meta），与 PC 复制日报、同步包、数据合并完全兼容；不写 xlsx 台账、不改数据格式；同步包格式未变，PC 5.0.5 可直接导入。
- 仅 `mobile/app.py` 改动（152,104 B）；`core.py` / `ledger.py` / `settings.py` / `version.py` 与 1.0.1 逐字节一致；AndroidManifest 仅 versionName 1.0.1→1.0.2 变化。
- APK 1.0.1 已由 1.0.2 替换（旧 1.0.1 附件已移除）。

## 安装 / 升级

- **全新安装**：下载 `daily-report-v5.0.5.zip`（含自带运行环境的 PC 完整包），解压后运行 `每日工作日报.exe`；首次使用可双击 `第一次使用必点-创建快捷方式.bat` 创建桌面快捷方式。
- **旧版升级**：下载 `daily-report-v5.0.5-update.zip` 与 `update-manifest-v5.0.5.json`，在已安装目录中运行「更新程序」，按提示安装；升级前会自动备份旧文件，数据与 `settings.json` 保留。若更新程序要求本地中文原名，请将附件改名为 `每日工作日报_v5.0.5_更新包.zip` 与 `更新清单_v5.0.5.json`。
- **Android**：下载 `daily-report-v1.0.2-arm64.apk` 安装/覆盖安装（版本号 1.0.2）。

> 注：GitHub Release 附件名仅支持 ASCII，故附件显示为英文名（本地中文原名对应：daily-report-v5.0.5.zip=每日工作日报_v5.0.5.zip、daily-report-v5.0.5-update.zip=每日工作日报_v5.0.5_更新包.zip、update-manifest-v5.0.5.json=更新清单_v5.0.5.json、daily-report-v1.0.2-arm64.apk=每日工作日报_v1.0.2_arm64.apk）。

## 附件（4 个）

| 文件 | 大小（字节） | SHA-256 |
| --- | ---: | --- |
| `daily-report-v5.0.5.zip` | 110,217,710 | `DCAB7B89CAF6619CA734889F457A6AEE8758D7E374F4ACE89B57D111E44D709A` |
| `daily-report-v5.0.5-update.zip` | 2,682,523 | `660A1D897376AE8BBF08D9686ECAC0E85325F86C70361E906ABED53D6A8A560D` |
| `update-manifest-v5.0.5.json` | 2,498 | `2390D422E93C8D4A39BBC0B2F2F14EA3310A92AD3543C4C0873E81C1E58B232D` |
| `daily-report-v1.0.2-arm64.apk` | 22,111,814 | `EB2BBD42E2D56F599EBE71547E781AC8A4B101A533EF80FF2140E7D504B8D4A8` |

## 已知限制

- 仅支持 Windows 10/11 64 位；Android 端为 ARM64。
- 台账读写依赖 `openpyxl`，保存前请先关闭正在打开该文件的 Excel。
- 公开仓库与截图均使用演示数据（人名统一为「张三」「李四/王五/赵六」）；真实项目数据不在仓库内。

## 校验

```powershell
Get-FileHash .\每日工作日报_v5.0.5.zip -Algorithm SHA256
Get-FileHash .\每日工作日报_v5.0.5_更新包.zip -Algorithm SHA256
Get-FileHash .\更新清单_v5.0.5.json -Algorithm SHA256
Get-FileHash .\每日工作日报_v1.0.2_arm64.apk -Algorithm SHA256
```

详见 [使用手册 v5.0.5](docs/使用手册_v5.0.5.pdf) 与 [CHANGELOG](CHANGELOG.md)。
