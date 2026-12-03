<#
    PowerData.ps1 —— Windows 用电小部件「数据层」

    职责：
      读取采集器按天追加的 CSV（PowerMeter\data\power-YYYYMMDD.csv），
      计算当前整机功率、当天累计耗电（瓦时 / 度）、插座侧度数、电费，
      并给出 24 小时耗电分桶与采集器存活状态。

    对外唯一契约：
      Get-PowerSnapshot [-DataDir <目录>] [-Price <元/度>] [-PlugEfficiency <0-1>]
      返回 PSCustomObject，字段见函数内 $result 的初始化（字段名与顺序固定）。

    注意事项：
      - 目标运行时 Windows PowerShell 5.1，不使用 PS7 专有语法。
      - 本文件无任何顶层副作用：被 dot-source 时只定义函数，不打印、不启动任何东西。
      - 所有数字均按 InvariantCulture 解析，避免区域设置（如逗号小数点）影响。
      - 任何异常情况均返回 Ok=$false 并填充 Error，绝不向外抛异常。
#>

# 增量聚合缓存（跨调用保留）。首次为 $null；换日或检测到断档时自动作废。
$script:SnapCache = $null

function Get-PowerSnapshot {
    [CmdletBinding()]
    param(
        [string]$DataDir = '',
        [double]$Price = 0.5583,
        [double]$PlugEfficiency = 0.87
    )

    # 默认数据目录：<项目根>\PowerMeter\data，由本文件所在目录推导，避免硬编码。
    if ([string]::IsNullOrEmpty($DataDir)) {
        $here = $PSScriptRoot
        if ([string]::IsNullOrEmpty($here)) { $here = Split-Path -Parent $MyInvocation.MyCommand.Path }
        if ([string]::IsNullOrEmpty($here)) { $here = (Get-Location).Path }
        $DataDir = Join-Path (Split-Path -Parent $here) 'PowerMeter\data'
    }

    # ---------------- 常量（参数化常量集中在此，便于核对口径） ----------------
    $BATTERY_FULL_MWH = 54501.0     # 电池满电容量（毫瓦时），用于换算百分比
    $IDLE_W           = 8.13        # 空载模型功率（瓦）——电池供电口径
    $FULL_W           = 49.91       # 满载模型功率（瓦）——电池供电口径
    # 插电口径单独一套。电池供电时系统会降频、屏幕变暗；插电后换成性能模式，
    # 同样占用下实际功耗高一大截。
    #
    # 四工况标定（2026-10-27，智能插座读数）：
    #     CPU 15% / GPU  2%  ->  31 W
    #     CPU 17% / GPU 68%  ->  68 W
    #     CPU 26% / GPU100%  ->  64 W     ← 满载反而略降
    #     CPU 86% / GPU  5%  ->  67 W     ← CPU 重载
    #
    # 关键结论：GPU 利用率超过约 60% 后功耗不再增长（频率被功耗/温度墙压住），
    # 所以 GPU 项要饱和；只看 max(CPU,GPU) 会把 CPU 重载误判成低功耗
    # （实测 CPU 86% 时旧模型给 57.5 W，实际 67 W，差 9.5 W）。
    #
    # 模型：P = 23.37 + 0.470×CPU% + 0.542×min(GPU%, 60)
    # 四工况回测 RMSE = 2.93 W，最大单点误差 4.1 W。
    $AC_BASE_W        = 23.37       # 常数项（插座侧，瓦）
    $AC_CPU_PER_PCT   = 0.470       # 每 1% CPU 增加的瓦数
    $AC_GPU_PER_PCT   = 0.542       # 每 1% GPU 增加的瓦数
    $AC_GPU_CAP_PCT   = 60.0        # GPU 项的饱和点
    $AC_MAX_WALL_W    = 69.0        # 插座侧功率上限（适配器供不出更多）
    $HOLD_W           = 4.0         # 无 CPU/GPU 数据时的保持功率（瓦）
    $MAX_LINES        = 90000       # 全量读取上限（覆盖一整天 1 Hz 数据）
    $INCR_LINES       = 400         # 增量读取窗口；配合下面的缓存，平时只解析几百行
    $SHUTDOWN_GAP_SEC = 28800.0     # 超过 8 小时视为关机，整段不计
    $MIN_GAP_THRESH   = 10.0        # 中断阈值下限（秒）
    $ALIVE_SEC        = 15.0        # 采集器存活判定：最后采样距今 < 15 秒
    $TICKS_PER_SEC    = 10000000.0  # .NET 时间刻度换算：1 秒 = 1000 万 tick

    # ---------------- 统一返回对象：先建全量默认值，失败时只改 Ok / Error ----------------
    $now     = [DateTimeOffset]::Now
    $hourly  = New-Object 'double[]' 24
    $result  = [PSCustomObject][ordered]@{
        Ok             = $true
        Error          = ''
        CurrentW       = $HOLD_W
        WallW          = $HOLD_W
        Quality        = 'hold'
        Source         = 'unknown'
        TodayWh        = 0.0
        TodayKwh       = 0.0
        PlugKwh        = 0.0
        CostYuan       = 0.0
        BatteryPct     = 0
        CpuPct         = 0.0
        GpuPct         = 0.0
        Charging       = $false
        Hourly         = $hourly
        HourlyMax      = 1.0
        Samples        = 0
        AgeSeconds     = 0.0
        CollectorAlive = $false
        UpdatedAt      = $now.ToString('HH:mm:ss')
    }

    # ---------------- 1. 定位当天数据文件 ----------------
    if ([string]::IsNullOrWhiteSpace($DataDir)) {
        $result.Ok    = $false
        $result.Error = '未提供数据目录（DataDir 为空）'
        return $result
    }

    try {
        $day      = $now.LocalDateTime.Date
        $fileName = 'power-' + $day.ToString('yyyyMMdd') + '.csv'
        $path     = Join-Path $DataDir $fileName
    } catch {
        $result.Ok    = $false
        $result.Error = '构造当天文件路径失败：' + $_.Exception.Message
        return $result
    }

    try {
        if (-not [System.IO.Directory]::Exists($DataDir)) {
            $result.Ok    = $false
            $result.Error = '数据目录不存在：' + $DataDir
            return $result
        }
        if (-not [System.IO.File]::Exists($path)) {
            $result.Ok    = $false
            $result.Error = '当天数据文件不存在：' + $path
            return $result
        }
    } catch {
        $result.Ok    = $false
        $result.Error = '检查数据文件失败：' + $_.Exception.Message
        return $result
    }

    # ---------------- 2. 读取尾部 ----------------
    # 全天 1 Hz 数据有 8.6 万行，全量解析要 1.3 秒，不可能每 2 秒做一次。
    # 所以用增量缓存：进程内维护当天累计值，平时只读最后几百行；
    # 只有首次、换日、或窗口覆盖不住新增量时才做全量。
    $prevState = $script:SnapCache
    $readLines = $MAX_LINES
    $canInc = $false
    if ($null -ne $prevState -and $prevState.Path -eq $path) {
        $canInc = $true
        $readLines = $INCR_LINES
        try {
            # 上次登录后文件增长超过窗口容量（例如小部件被挂起过），必须全量
            $grown = ([System.IO.FileInfo]::new($path)).Length - $prevState.Length
            if ($grown -gt ($INCR_LINES * 70)) { $canInc = $false; $readLines = $MAX_LINES }
        } catch {
            $canInc = $false; $readLines = $MAX_LINES
        }
    }

    try {
        $lines = @(Get-Content -LiteralPath $path -Tail $readLines -ErrorAction Stop)
    } catch {
        $result.Ok    = $false
        $result.Error = '读取数据文件失败：' + $_.Exception.Message
        return $result
    }

    if ($null -eq $lines -or $lines.Count -eq 0) {
        $result.Ok    = $false
        $result.Error = '数据文件为空：' + $path
        return $result
    }

    # ---------------- 3. 逐行解析 ----------------
    $inv     = [System.Globalization.CultureInfo]::InvariantCulture
    $nfs     = [System.Globalization.NumberStyles]::Float
    $dts     = [System.Globalization.DateTimeStyles]::None
    $ISO_FMT = 'yyyy-MM-ddTHH:mm:ss.FFFFFFFzzz'   # 采集器实际格式，小数位可省略
    $dto     = [DateTimeOffset]::MinValue
    $num     = 0.0

    $ticksList = New-Object 'System.Collections.Generic.List[System.Int64]'
    $wattList  = New-Object 'System.Collections.Generic.List[System.Double]'
    # 墙插口径功率：插电时 = 系统侧/效率；拔电时为 0（没有从插座取电）。
    # 单独一列是为了避免"把拔电时段也除以效率"造成重复计费。
    $wallList  = New-Object 'System.Collections.Generic.List[System.Double]'

    $prevTicks   = [long]::MinValue
    $isSorted    = $true
    $offTicks    = [long]0

    # 最后一个有效样本的展示字段
    $lastTicks     = [long]0
    $lastWatt      = $HOLD_W
    $lastQuality   = 'hold'
    $lastSourceRaw = 'unknown'
    $lastCharging  = $false
    $lastRemaining = -1.0
    $lastCpuRaw    = ''
    $lastGpuRaw    = ''

    foreach ($line in $lines) {
        if ($null -eq $line) { continue }
        if ($line.Length -eq 0) { continue }

        # 列顺序固定 13 列：0 ts, 1 powerOnline, 2 charging, 3 discharging, 4 discharge_mW,
        # 5 charge_mW, 6 voltage_mV, 7 remaining_mWh, 8 cpu_pct, 9 source, 10 power_W,
        # 11 quality, 12 gpu_pct（早期数据可能没有第 13 列）
        $c = $line.Split(',')
        if ($c.Count -lt 12) { continue }
        # 合法 ts（含偏移）至少 25 字符；该长度判断同一句话顺手滤掉表头 "ts,..." 与各类残行
        if ($c[0].Length -lt 20) { continue }

        # 先用严格的 ISO 精确格式（快 ~25%），失败再退回宽松解析
        $dto = [DateTimeOffset]::MinValue
        if (-not [DateTimeOffset]::TryParseExact($c[0], $ISO_FMT, $inv, $dts, [ref]$dto)) {
            if (-not [DateTimeOffset]::TryParse($c[0], $inv, $dts, [ref]$dto)) { continue }
        }

        # 只统计当天（文件名日期与 ts 日期一致）
        if ($dto.Year -ne $day.Year -or $dto.Month -ne $day.Month -or $dto.Day -ne $day.Day) { continue }

        $srcRaw = $c[9].Trim().ToLowerInvariant()
        $pwRaw  = $c[10].Trim()
        $cpuRaw = $c[8].Trim()
        $gpuRaw = ''
        if ($c.Count -gt 12) { $gpuRaw = $c[12].Trim() }

        # 功率与质量：严格按 measured -> modeled -> hold 三级规则
        $w       = $HOLD_W
        $q       = 'hold'
        $haveW   = $false

        if ($srcRaw -eq 'battery' -and $pwRaw.Length -gt 0) {
            if ([double]::TryParse($pwRaw, $nfs, $inv, [ref]$num)) {
                $w     = $num
                $q     = 'measured'
                $haveW = $true
            }
        }

        if (-not $haveW) {
            $cpuVal = 0.0
            $cpuHas = $false
            if ($cpuRaw.Length -gt 0) {
                if ([double]::TryParse($cpuRaw, $nfs, $inv, [ref]$num)) { $cpuVal = $num; $cpuHas = $true }
            }
            $gpuVal = 0.0
            $gpuHas = $false
            if ($gpuRaw.Length -gt 0) {
                if ([double]::TryParse($gpuRaw, $nfs, $inv, [ref]$num)) { $gpuVal = $num; $gpuHas = $true }
            }

            if ($cpuHas -or $gpuHas) {
                # load = max(cpu, gpu)，空值按 0 处理
                $load = $cpuVal
                if ($gpuVal -gt $load) { $load = $gpuVal }
                if ($load -lt 0.0)   { $load = 0.0 }
                if ($load -gt 100.0) { $load = 100.0 }
                # $w 始终表示"系统侧等效功率"（电池口径），下游统一用 /eff 还原插座侧。
                # 插电时先按插座口径建模，再乘效率折回系统侧，保证两条链路口径一致。
                if ($srcRaw -eq 'ac-idle' -or $srcRaw -eq 'ac-charging') {
                    # 二元模型：CPU 与 GPU 分别计权，GPU 项在 60% 处饱和。
                    # 分不清 CPU 重载和 GPU 重载是旧单变量模型最大的误差来源。
                    $gpuForModel = $gpuVal
                    if ($gpuForModel -gt $AC_GPU_CAP_PCT) { $gpuForModel = $AC_GPU_CAP_PCT }
                    $wallModel = $AC_BASE_W + $AC_CPU_PER_PCT * $cpuVal + $AC_GPU_PER_PCT * $gpuForModel
                    if ($wallModel -lt 0.0) { $wallModel = 0.0 }
                    $w = $wallModel * $PlugEfficiency
                }
                else {
                    $w = $IDLE_W + ($FULL_W - $IDLE_W) * $load / 100.0
                }
                $q = 'modeled'

                # 充电时，充进电池的功率同样是整机在取电的一部分。
                # 早先这里漏掉了它，导致插电充电期间小部件比墙插少报一个充电功率
                # （实测可达 19 W），用户对比智能插座时会看到明显偏小。
                if ($srcRaw -eq 'ac-charging' -and $c.Count -gt 5) {
                    $chgRaw = $c[5].Trim()
                    if ($chgRaw.Length -gt 0) {
                        if ([double]::TryParse($chgRaw, $nfs, $inv, [ref]$num)) {
                            if ($num -gt 0.0) { $w = $w + $num / 1000.0 }
                        }
                    }
                }

                # 功率上限：CPU 和 GPU 同时满载时，两者抢的是同一份功耗预算
                # （受适配器输出与平台 TDP 限制），线性相加会严重高估。
                # 实测 CPU 100% + GPU 84% 时模型算出 108 W，智能插座只有 69 W。
                # 这里是物理上限，不是拟合参数：适配器就是供不出更多。
                if (($srcRaw -eq 'ac-idle' -or $srcRaw -eq 'ac-charging') -and $PlugEfficiency -gt 0) {
                    $wallCap = $AC_MAX_WALL_W * $PlugEfficiency
                    if ($w -gt $wallCap) { $w = $wallCap }
                }
            } else {
                $w = $HOLD_W
                $q = 'hold'
            }
        }

        $ticks = $dto.UtcTicks
        $ticksList.Add($ticks)
        $wattList.Add($w)
        # 墙插口径：只有插电才从插座取电
        if ($srcRaw -eq 'ac-idle' -or $srcRaw -eq 'ac-charging') {
            $wallList.Add($w / $PlugEfficiency)
        }
        else {
            $wallList.Add(0.0)
        }

        if ($ticks -lt $prevTicks) { $isSorted = $false }
        $prevTicks = $ticks

        # 覆盖式记录最后一条样本
        $lastTicks     = $ticks
        $lastWatt      = $w
        $lastQuality   = $q
        $lastSourceRaw = $srcRaw
        $lastCharging  = ($c[2].Trim() -eq '1')
        $lastCpuRaw    = $cpuRaw
        $lastGpuRaw    = $gpuRaw
        $offTicks      = $dto.Offset.Ticks

        $remRaw = $c[7].Trim()
        if ($remRaw.Length -gt 0) {
            if ([double]::TryParse($remRaw, $nfs, $inv, [ref]$num)) { $lastRemaining = $num }
        }
    }

    $n = $ticksList.Count
    if ($n -eq 0) {
        $result.Ok    = $false
        $result.Error = '当天文件中没有可用的采样数据（可能是空文件、仅表头或全部为坏行）'
        return $result
    }

    $ticks = $ticksList.ToArray()
    $watts = $wattList.ToArray()
    $walls = $wallList.ToArray()

    # 正常情况下追加写入天然有序；仅当检测到乱序时才真正排序
    if (-not $isSorted) {
        try {
            $pairs = New-Object 'System.Collections.Generic.List[System.Tuple[System.Int64,System.Double,System.Double]]'
            for ($i = 0; $i -lt $n; $i++) {
                $pairs.Add([System.Tuple]::Create([long]$ticks[$i], [double]$watts[$i], [double]$walls[$i]))
            }
            $pairs.Sort()
            for ($i = 0; $i -lt $n; $i++) {
                $ticks[$i] = $pairs[$i].Item1
                $watts[$i] = $pairs[$i].Item2
                $walls[$i] = $pairs[$i].Item3
            }
        } catch {
            # 排序失败不影响主流程：按原始顺序继续积分
        }
    }

    # ---------------- 4. 采样间隔中位数 -> 中断阈值 ----------------
    $dtsArr   = New-Object 'double[]' ($n - 1)
    $posCount = 0
    for ($i = 1; $i -lt $n; $i++) {
        $sec = ($ticks[$i] - $ticks[$i - 1]) / $TICKS_PER_SEC
        $dtsArr[$i - 1] = $sec
        if ($sec -gt 0.0) { $posCount++ }
    }

    $median = 1.0
    if ($posCount -gt 0) {
        $pos = New-Object 'double[]' $posCount
        $k = 0
        for ($i = 0; $i -lt $dtsArr.Length; $i++) {
            if ($dtsArr[$i] -gt 0.0) { $pos[$k] = $dtsArr[$i]; $k++ }
        }
        [Array]::Sort($pos)
        $mid = [int][Math]::Floor($posCount / 2)
        if (($posCount % 2) -eq 1) {
            $median = $pos[$mid]
        } else {
            $median = ($pos[$mid - 1] + $pos[$mid]) / 2.0
        }
    }

    $gapThreshold = 5.0 * $median
    if ($gapThreshold -lt $MIN_GAP_THRESH) { $gapThreshold = $MIN_GAP_THRESH }

    # ---------------- 5. 当天耗电积分 + 按区间中点归小时桶 ----------------
    $todayWh = 0.0
    $wallWh  = 0.0
    $resumeFrom = -1
    if ($canInc -and $null -ne $prevState -and $n -gt 1) {
        # 增量窗口必须与上次处理的位置接上，否则宁可当作全新计算
        if ($prevState.LastTicks -ge $ticks[0] -and $prevState.LastTicks -le $ticks[$n - 1]) {
            $resumeFrom = $prevState.LastTicks
            $todayWh = $prevState.TodayWh
            $wallWh  = $prevState.WallWh
            [Array]::Copy($prevState.Hourly, $hourly, 24)
        }
    }

    for ($i = 1; $i -lt $n; $i++) {
        if ($resumeFrom -ge 0 -and $ticks[$i] -le $resumeFrom) { continue }  # 已统计过
        $dtSec = $dtsArr[$i - 1]
        if ($dtSec -le 0.0) { continue }                 # 时间倒退 / 重复时间戳
        if ($dtSec -gt $SHUTDOWN_GAP_SEC) { continue }   # 关机段整段不计

        if ($dtSec -gt $gapThreshold) {
            $w     = $HOLD_W                             # 采集中断段按保持功率计
            $wWall = $HOLD_W / $PlugEfficiency
        } else {
            $w     = $watts[$i]                          # 其余用后一个样本的功率
            $wWall = $walls[$i]
        }

        $dtH = $dtSec / 3600.0
        $wh  = $w * $dtH
        $todayWh += $wh
        $wallWh  += $wWall * $dtH

        $midTicks = $ticks[$i - 1] + [long](($ticks[$i] - $ticks[$i - 1]) / 2)
        $hour = ([DateTime]::new([long]($midTicks + $offTicks), [System.DateTimeKind]::Unspecified)).Hour
        if ($hour -ge 0 -and $hour -le 23) { $hourly[$hour] = $hourly[$hour] + $wh }
    }

    $hourlyMax = 1.0
    for ($h = 0; $h -lt 24; $h++) {
        if ($hourly[$h] -gt $hourlyMax) { $hourlyMax = $hourly[$h] }
    }

    # 写回增量缓存：下次调用只需处理这之后的新增行
    try {
        $script:SnapCache = @{
            Path      = $path
            Length    = ([System.IO.FileInfo]::new($path)).Length
            LastTicks = $ticks[$n - 1]
            TodayWh   = $todayWh
            WallWh    = $wallWh
            Hourly    = $hourly.Clone()
        }
    } catch {
        $script:SnapCache = $null
    }

    # ---------------- 6. 组装结果 ----------------
    $eff = $PlugEfficiency
    if ($eff -le 0.0) { $eff = 0.87 }   # 兜底，避免除零

    $todayKwh = $todayWh / 1000.0
    # 插座侧电量只累计真正从插座取的那部分（拔电时段为 0），
    # 早先用 $todayWh/$eff 会把拔电时段也算成墙插取电，充电后又放电就重复计费。
    $plugKwh  = $wallWh / 1000.0

    $batteryPct = 0
    if ($lastRemaining -ge 0.0) {
        $p = [Math]::Round($lastRemaining / $BATTERY_FULL_MWH * 100.0, 0)
        if ($p -lt 0.0)   { $p = 0.0 }
        if ($p -gt 100.0) { $p = 100.0 }
        $batteryPct = [int]$p
    }

    $cpuOut = 0.0
    if ($lastCpuRaw.Length -gt 0) {
        if ([double]::TryParse($lastCpuRaw, $nfs, $inv, [ref]$num)) { $cpuOut = $num }
    }
    $gpuOut = 0.0
    if ($lastGpuRaw.Length -gt 0) {
        if ([double]::TryParse($lastGpuRaw, $nfs, $inv, [ref]$num)) { $gpuOut = $num }
    }

    $displaySource = 'unknown'
    if ($lastSourceRaw -eq 'battery')        { $displaySource = 'battery' }
    elseif ($lastSourceRaw -eq 'ac-idle')    { $displaySource = 'ac-idle' }
    elseif ($lastSourceRaw -eq 'ac-charging'){ $displaySource = 'ac-charging' }

    $age = ($now.UtcTicks - $lastTicks) / $TICKS_PER_SEC

    $result.CurrentW       = [double]$lastWatt
    # 插座侧功率：智能插座量的是适配器输入端，含转换损耗与适配器空载功耗。
    # 电池供电时没有适配器，直接用放电功率。
    # 插座侧 = 系统侧 / 效率。不要再额外加"适配器空载 0.5W"：
    # 标定点（31/68/64/67/69 W）本身就是插座读数，模型的截距 23.37 W
    # 已经包含适配器损耗与空载功耗，再加一次就是重复计算。
    $wallW = $lastWatt
    if ($displaySource -eq 'ac-idle' -or $displaySource -eq 'ac-charging') {
        $wallW = $lastWatt / $eff
    }
    $result.WallW          = [double]$wallW
    $result.Quality        = [string]$lastQuality
    $result.Source         = [string]$displaySource
    $result.TodayWh        = [double]$todayWh
    $result.TodayKwh       = [double]$todayKwh
    $result.PlugKwh        = [double]$plugKwh
    $result.CostYuan       = [double]($plugKwh * $Price)
    $result.BatteryPct     = [int]$batteryPct
    $result.CpuPct         = [double]$cpuOut
    $result.GpuPct         = [double]$gpuOut
    $result.Charging       = [bool]$lastCharging
    $result.Hourly         = $hourly
    $result.HourlyMax      = [double]$hourlyMax
    $result.Samples        = [int]$n
    $result.AgeSeconds     = [double]$age
    $result.CollectorAlive = [bool]($age -lt $ALIVE_SEC)
    $result.UpdatedAt      = $now.ToString('HH:mm:ss')

    return $result
}

# ============================ 用法示例（注释掉，不执行） ============================
#
# # 1) 引入（dot-source），不会打印任何内容
# . .\PowerData.ps1
#
# # 2) 取一次快照
# $s = Get-PowerSnapshot
# if ($s.Ok) {
#     "当前功率: {0:N1} W ({1})"   -f $s.CurrentW, $s.Quality
#     "今日耗电: {0:N2} Wh = {1:N3} 度(插座侧)" -f $s.TodayWh, $s.PlugKwh
#     "今日电费: {0:N2} 元"        -f $s.CostYuan
#     "电池: {0}%  充电: {1}"      -f $s.BatteryPct, $s.Charging
#     "采集器: {0}  延迟 {1:N1}s  样本 {2}" -f $s.CollectorAlive, $s.AgeSeconds, $s.Samples
#     for ($h = 0; $h -lt 24; $h++) {
#         "{0:D2}时 {1,7:N2} Wh" -f $h, $s.Hourly[$h]
#     }
# } else {
#     "取数失败: $($s.Error)"
# }
#
# # 3) 换电价 / 换插座效率（默认 0.5583 元每度、0.87）
# $s2 = Get-PowerSnapshot -Price 0.6 -PlugEfficiency 0.85
#
# # 4) 指向别的数据目录（例如自测用的临时目录）
# $s3 = Get-PowerSnapshot -DataDir 'D:\Temp\power-test'
