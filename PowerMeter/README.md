# 笔记本用电记录器

每秒采集一次电源状态与功率，按天汇总笔记本的耗电量。

## 文件

| 文件 | 作用 |
|---|---|
| `PowerLog.ps1` | 采集器。每秒写一行 CSV 到 `data\power-YYYYMMDD.csv`，常驻运行 |
| `PowerReport.ps1` | 分析器。读取 CSV，按小时/按天汇总出耗电量和电费 |
| `data\` | 数据目录，按天分文件 |

## 快速开始

```powershell
# 1. 先确认这台机器能不能读到功率
.\PowerLog.ps1 -Probe

# 2. 采集（前台运行，Ctrl+C 停止）
.\PowerLog.ps1

# 3. 看汇总
.\PowerReport.ps1
```

如果提示"无法加载文件……未对文件进行数字签名"，是执行策略拦的，用这个方式跑：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\PowerLog.ps1
```

## 输出怎么读

```
=== 每日用电汇总 ===
日期              覆盖(h)     实测(Wh)     推算(Wh)    填补(Wh)     合计(Wh)       插座侧(度)     电费(元)
2026-10-26      24.00       62.3       148.9       18.0      229.2       0.2634     0.147
```

四个电量列**故意分开统计**，因为它们可信度完全不同：

| 列 | 含义 | 可信度 |
|---|---|---|
| **实测** | 电池放电时电量计给出的真实功率 | 高，这是唯一的真测量 |
| **推算** | 插电时按负载建模：`P = IdleW + (MaxW-IdleW)×max(CPU%,GPU%)` | 中，标定后满载段误差约 4% |
| **填补** | 采样中断（休眠/关机）期间按 `-StandbyW` 补的 | 低，但比留空更接近事实 |
| **插座侧** | `合计 ÷ 充电器效率`，这才是电表上计费的口径 | 随上面三项传递误差 |

**为什么需要"推算"**：Windows 读不到适配器输入功率。插电且电池满时，电量计既不在充也不在放，`DischargeRate` 和 `ChargeRate` 都是 0——这是硬件层面没有传感器，不是软件能绕过的。详见 `PowerLog.ps1 -Probe` 的输出。

**为什么负载要取 CPU 和 GPU 的较大者**：GPU 满载时 CPU 往往很低。实测这台机器 GPU 跑满（3D 引擎 99%）时功耗 49.9 W，而那一刻 CPU 只有 43%——只用 CPU 建模会把 49.9 W 估算成 18.9 W，差 2.6 倍。

想要"实测"那一列变成 100%，只能加硬件：带计量的智能插座（接在充电器前面），或 USB-C 功率计（串在充电线上）。

## 常用参数

```powershell
# 最近 7 天
.\PowerReport.ps1 -Days 7

# 改电价（元/度）
.\PowerReport.ps1 -Price 0.65

# 用实测数据重新标定，再把结果回填到默认参数
.\PowerReport.ps1 -Calibrate
.\PowerReport.ps1 -IdleW 8.13 -MaxW 49.91

# 改采样间隔（默认 1 秒）和 GPU 采样间隔（默认 15 秒）
.\PowerLog.ps1 -IntervalSeconds 5 -GpuIntervalSeconds 30
```

`-Calibrate` 用的是**两点中位数**，不是最小二乘：取负载 <10% 的样本中位数作 `IdleW`，取负载 ≥90% 的样本中位数作 `MaxW`。

之所以不用回归，是因为负载分布是双峰的（绝大多数是空载点，少数是满载点），最小二乘会被空载簇拉低斜率，导致满载端系统性低估——实测 49.9 W 只拟合出 42.6 W。两点中位数直接钉住两端，满载段 RMSE 从 5.8 W 降到 1.8 W。

标定时需要**电池供电**，因为插电时没有功率读数。最好在拔电状态下跑到一次满载（比如压 GPU），这样两端都有样本。

## 数据格式

```csv
ts,powerOnline,charging,discharging,discharge_mW,charge_mW,voltage_mV,remaining_mWh,cpu_pct,source,power_W,quality,gpu_pct
2026-10-26T10:34:48.3844114+08:00,1,0,0,0,0,12932,55440,27.00,ac-idle,,estimated,
2026-10-26T12:47:59.6767076+08:00,0,0,1,49375,0,12087,51097,34.00,battery,49.375,measured,100.0
```

`source` 取值：`battery`（电池放电，有实测值）/ `ac-charging`（插电充电中）/ `ac-idle`（插电满电，无功率读数）/ `unknown`（读取失败）。

`gpu_pct` 是 3D 引擎合计利用率（封顶 100），每 `-GpuIntervalSeconds` 采样一次后缓存复用——CIM 读一次约 0.4 秒，每秒调用会破坏 1 Hz 节奏。老数据这一列可能为空，模型会自动退回只用 CPU。

每天 1 秒间隔约 86,400 行、8 MB 左右，一个月 250 MB 上下。介意的话把间隔调到 5 秒。

## 开机自启

用的是**用户级启动文件夹**（不需要管理员权限）：

```
%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\NotebookPowerLog.vbs
```

这个 VBS 以隐藏窗口方式拉起 `PowerLog.ps1`，登录时自动运行。同目录下也留了一份 `start-hidden.vbs`，内容相同，方便查看或修改路径。

```powershell
# 立即启动（不重启也能开）
wscript.exe ".\start-hidden.vbs"

# 确认在跑
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
  Where-Object { $_.CommandLine -like '*-File*PowerLog.ps1*' } |
  Select-Object ProcessId, CreationDate

# 卸载自启
Remove-Item "$env:APPDATA\Microsoft\Windows\Start Menu\Programs\Startup\NotebookPowerLog.vbs"
```

> 曾尝试注册计划任务 `NotebookPowerLog`，但 `Register-ScheduledTask` 和 `schtasks /Create` 都返回「拒绝访问」，需要管理员权限。启动文件夹是等效且免提权的方案。如果你想要计划任务，用管理员身份执行 `schtasks /Create /TN NotebookPowerLog /TR "powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File \"<完整路径>\PowerLog.ps1\"" /SC ONLOGON /F`。

采集器有单实例保护（命名互斥体 `Local\NotebookPowerLog`），重复启动会自动退出，不会写出重复时间戳、不会重复计电。

## 已知限制

1. **插电功率是估算，不是测量。** 见上。这是 Windows + 这台硬件的能力边界。
2. **休眠期间没有采样。** 合盖休眠时进程停摆，那段用 `-StandbyW`（默认 4 W）填补。
3. **超过 8 小时的间隔视为关机**，不计耗电。所以出差关机两天的区间不会被虚计。
4. **建模只用了 CPU 和 GPU 占用。** 屏幕亮度、外接设备、内存/SSD 负载、快充协商都会让实际功耗偏离模型。重度游戏时段如果 GPU 利用率不高（比如被帧率限制），估算仍会偏低。
5. **采样中断后第一个点的功率不可信**，代码里已强制用 `StandbyW` 覆盖，不沿用醒来后的数值。
6. **电池电量计约 5 秒才刷新一次**，所以 1 Hz 采样会出现连续多行数值完全相同。这不影响能量积分（功率在这 5 秒内确实是那个值），但会低估秒级的瞬时尖峰。
7. **GPU 采样每 15 秒一次**，因为 CIM 读一次要 0.4 秒。毫秒级的 GPU 毛刺抓不到。

## 校验记录

用合成数据验证过汇总算法：

- 24 小时已知功耗曲线（6h×4W + 6h×12W + 6h×20W + 6h×8W）→ 理论 264.0 Wh，程序输出 **264.0 Wh**，每小时明细逐格吻合
- 中断填补：1h×10W + 4h 中断 + 1h×10W → 理论 36 Wh（20 实测 + 16 填补），程序输出 **36.0 Wh**
- 关机跳过：30 小时间隔被正确识别为关机，记 0 Wh
- 单实例：第二个进程被正确拒绝

标定方法对比（都用真实数据，2026-10-26）：

| 方法 | IdleW | MaxW | 满载段 RMSE |
|---|---:|---:|---:|
| 最小二乘（只看 CPU） | 9.02 | 22.55 | 严重低估 2.6 倍 |
| 最小二乘（max(CPU,GPU)） | 6.40 | 42.63 | 仍低估 14% |
| **两点中位数（max(CPU,GPU)）** | **8.13** | **49.91** | **1.79 W（3.6%）** |

## 两个容易踩的坑

**一、`$PSScriptRoot` 在 `-File` 启动时可能为空。** 最初把 `[string]$DataDir = (Join-Path $PSScriptRoot 'data')` 写在 `param()` 默认值里，直接交互运行没问题，但被 VBS 用 `powershell.exe -File` 拉起时 `$PSScriptRoot` 是空字符串，`Join-Path` 报错、进程秒退——表现是"启动项装了但没数据"。现在改成先取空值、进函数体再用 `$PSScriptRoot` → `$MyInvocation.MyCommand.Path` → 当前目录三级兜底。

**二、脚本必须存成 UTF-8 with BOM。** Windows PowerShell 5.1 对无 BOM 的 .ps1 按 ANSI（GBK）解析，中文注释和字符串会变乱码并引发语法错误。用 VSCode 保存时注意右下角编码要选 `UTF-8 with BOM`。
