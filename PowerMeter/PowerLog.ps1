#Requires -Version 5.1
<#
.SYNOPSIS
    笔记本功率采集器 —— 每秒记录一次电源状态、电池功率与 CPU 占用。

.DESCRIPTION
    数据来源（Windows 原生，无需管理员权限）：
      root/wmi:BatteryStatus  -> DischargeRate / ChargeRate / Voltage / RemainingCapacity / PowerOnline
      Win32_PerfFormattedData_PerfOS_Processor -> CPU 总占用率

    每个采样点写入一行 CSV，按天切分文件：data\power-YYYYMMDD.csv

    source 字段取值：
      battery      电池放电中，power_W 为实测值
      ac-charging  插电且正在充电，charge_mW 为实测充入功率
      ac-idle      插电且电池满，无功率读数（Windows 不暴露输入功率，只能靠 CPU 建模）
      unknown      读取失败

.PARAMETER IntervalSeconds
    采样间隔，默认 1 秒。

.PARAMETER DataDir
    数据目录，默认脚本同级的 data 子目录。

.PARAMETER MaxSamples
    采集多少条后退出，0 表示无限（默认）。调试时用小值。

.PARAMETER Probe
    只读一次并打印，用于确认硬件是否支持，不写文件。

.EXAMPLE
    .\PowerLog.ps1 -Probe

.EXAMPLE
    .\PowerLog.ps1 -IntervalSeconds 1
#>
[CmdletBinding()]
param(
    [int]$IntervalSeconds = 1,
    [string]$DataDir = '',
    [int]$MaxSamples = 0,
    [int]$GpuIntervalSeconds = 15,
    [switch]$Probe
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture

# $PSScriptRoot 在用 -File 启动时可能为空，这里做兜底
if ([string]::IsNullOrEmpty($DataDir)) {
    $base = $PSScriptRoot
    if ([string]::IsNullOrEmpty($base)) { $base = Split-Path -Parent $MyInvocation.MyCommand.Path }
    if ([string]::IsNullOrEmpty($base)) { $base = (Get-Location).Path }
    $DataDir = Join-Path $base 'data'
}
$Header = 'ts,powerOnline,charging,discharging,discharge_mW,charge_mW,voltage_mV,remaining_mWh,cpu_pct,source,power_W,quality,gpu_pct'

function Format-Num([object]$v, [string]$fmt) {
    if ($null -eq $v) { return '' }
    try { return ([double]$v).ToString($fmt, $Inv) } catch { return '' }
}

function Read-Sample {
    $b = $null
    try {
        $b = Get-CimInstance -Namespace 'root/wmi' -ClassName BatteryStatus -ErrorAction Stop |
             Select-Object -First 1
    } catch { $b = $null }

    $cpu = $null
    try {
        $p = Get-CimInstance -ClassName Win32_PerfFormattedData_PerfOS_Processor `
                             -Filter "Name='_Total'" -ErrorAction Stop
        if ($null -ne $p) { $cpu = [double]$p.PercentProcessorTime }
    } catch { $cpu = $null }

    return [pscustomobject]@{ Battery = $b; CpuPct = $cpu }
}

# GPU 占用：取所有 3D 引擎实例的合计（多个进程/引擎会叠加，封顶 100）。
# CIM 路径约 0.4 秒，比性能计数器快 3 倍，但仍不适合每秒调用，所以按 -GpuIntervalSeconds 缓存复用。
function Read-GpuPct {
    try {
        $c = Get-CimInstance -ClassName Win32_PerfFormattedData_GPUPerformanceCounters_GPUEngine -ErrorAction Stop
        $s = ($c | Where-Object { $_.Name -like '*engtype_3d*' } |
              Measure-Object -Property UtilizationPercentage -Sum).Sum
        if ($null -eq $s) { return $null }
        $s = [double]$s
        if ($s -gt 100) { $s = 100 }
        if ($s -lt 0) { $s = 0 }
        return [math]::Round($s, 1)
    } catch { return $null }
}

function Convert-ToRow([object]$s, [object]$gpuPct) {
    $b = $s.Battery
    $online = $false; $charging = $false; $discharging = $false
    $dis = 0.0; $chg = 0.0; $volt = $null; $rem = $null

    if ($null -ne $b) {
        $online      = [bool]$b.PowerOnline
        $charging    = [bool]$b.Charging
        $discharging = [bool]$b.Discharging
        $dis         = [double]$b.DischargeRate
        $chg         = [double]$b.ChargeRate
        $volt        = $b.Voltage
        $rem         = $b.RemainingCapacity
    }

    $source = 'unknown'; $powerW = ''; $quality = 'none'

    if ($discharging -and $dis -gt 0) {
        $source = 'battery'; $quality = 'measured'
        $powerW = Format-Num ($dis / 1000.0) 'F3'
    }
    elseif ($online -and $charging -and $chg -gt 0) {
        $source = 'ac-charging'; $quality = 'estimated'
    }
    elseif ($online) {
        $source = 'ac-idle'; $quality = 'estimated'
    }
    elseif ($discharging) {
        $source = 'battery'; $quality = 'none'
    }

    return [pscustomobject]@{
        ts            = (Get-Date).ToString('o', $Inv)
        powerOnline   = [int]$online
        charging      = [int]$charging
        discharging   = [int]$discharging
        discharge_mW  = Format-Num $dis 'F0'
        charge_mW     = Format-Num $chg 'F0'
        voltage_mV    = Format-Num $volt 'F0'
        remaining_mWh = Format-Num $rem 'F0'
        cpu_pct       = Format-Num $s.CpuPct 'F2'
        source        = $source
        power_W       = $powerW
        quality       = $quality
        gpu_pct       = Format-Num $gpuPct 'F1'
    }
}

if ($Probe) {
    $row = Convert-ToRow (Read-Sample) (Read-GpuPct)
    $row | Format-List
    Write-Host ''
    Write-Host '判读：source=ac-idle 且 power_W 为空，说明本机在插电满电状态下不提供功率读数。'
    return
}

if (-not (Test-Path -LiteralPath $DataDir)) {
    New-Item -ItemType Directory -Path $DataDir -Force | Out-Null
}

# 单实例保护：避免计划任务和手动启动同时采集，产生重复时间戳
$mutex   = New-Object System.Threading.Mutex($false, 'Local\NotebookPowerLog')
try {
    $hasLock = $mutex.WaitOne(0)
}
catch [System.Threading.AbandonedMutexException] {
    # 上一个实例异常退出会留下 abandoned 状态；锁其实已归本进程，按成功处理
    $hasLock = $true
}
if (-not $hasLock) {
    Write-Host '已有一个采集进程在运行，本次直接退出。'
    $mutex.Dispose()
    return
}

# 采集器自己的错误日志：主循环出问题时留痕，避免"无声消失"
$script:LogErrPath = Join-Path $DataDir 'PowerLog.error.log'
function Write-LogErr([string]$msg) {
    try {
        Add-Content -LiteralPath $script:LogErrPath `
                    -Value ('[{0}] {1}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $msg) `
                    -Encoding UTF8
    } catch { }
}

$writer   = $null
$curDate  = ''
$written  = 0
$sw       = [System.Diagnostics.Stopwatch]::StartNew()
$tick     = 0
$gpuCache = $null
$gpuTick  = -9999
$failStreak = 0

try {
    while ($true) {
      try {
        $now    = Get-Date
        $dayKey = $now.ToString('yyyyMMdd', $Inv)

        if ($dayKey -ne $curDate) {
            if ($null -ne $writer) { $writer.Flush(); $writer.Dispose() }
            $path   = Join-Path $DataDir ('power-{0}.csv' -f $dayKey)
            $isNew  = -not (Test-Path -LiteralPath $path)
            $writer = New-Object System.IO.StreamWriter(
                          $path, $true, (New-Object System.Text.UTF8Encoding($false)))
            $writer.AutoFlush = $true
            if ($isNew) { $writer.WriteLine($Header) }
            $curDate = $dayKey
        }

        # GPU 读数慢（约 0.4 s），按 -GpuIntervalSeconds 采样一次后复用
        if ($null -eq $gpuCache -or ($tick - $gpuTick) -ge $GpuIntervalSeconds) {
            $gpuCache = Read-GpuPct
            $gpuTick  = $tick
        }

        $row  = Convert-ToRow (Read-Sample) $gpuCache
        $line = (($row.PSObject.Properties | ForEach-Object { $_.Value }) -join ',')
        $writer.WriteLine($line)
        $written++

        if ($MaxSamples -gt 0 -and $written -ge $MaxSamples) { break }

        # 按绝对时间栅格对齐，避免累计漂移
        $tick++
        $target = $tick * $IntervalSeconds * 1000.0
        $wait   = $target - $sw.Elapsed.TotalMilliseconds
        if ($wait -gt 5) {
            Start-Sleep -Milliseconds ([int]$wait)
        }
        elseif ($wait -lt -2000) {
            # 掉队太久（合盖休眠等）：重排栅格，不补采
            $tick = [int][math]::Ceiling($sw.Elapsed.TotalMilliseconds / ($IntervalSeconds * 1000.0))
        }

        $failStreak = 0
      }
      catch {
        $failStreak++
        Write-LogErr ('采样失败(第 ' + $failStreak + ' 次): ' + $_.Exception.Message)
        # 句柄可能已失效或被占用，丢弃后下一轮重建
        try { if ($null -ne $writer) { $writer.Dispose() } } catch { }
        $writer  = $null
        $curDate = ''
        if ($failStreak -ge 30) {
            Write-LogErr '连续失败 30 次，主动退出等待看护进程重启'
            throw
        }
        Start-Sleep -Milliseconds 500
      }
    }
}
finally {
    if ($null -ne $writer) { $writer.Flush(); $writer.Dispose() }
    if ($hasLock) { try { $mutex.ReleaseMutex() } catch { } }
    $mutex.Dispose()
    if (-not $Probe) { Write-Host ('采集结束，共写入 {0} 条记录到 {1}' -f $written, $DataDir) }
}
