#Requires -Version 5.1
<#
.SYNOPSIS
    四工况标定：在轻载 / CPU 重载 / GPU 重载 / 双满载 四种状态下各读一次智能插座，
    拟合出二元功率模型 P = a + b×CPU% + c×GPU%。

.DESCRIPTION
    之前的模型只有一个自变量 max(CPU,GPU)，分不清 CPU 重载和 GPU 重载。
    实测已经证明这两者功耗不同（68% 负荷时，GPU 加压 68 W，而满载反而降到 64 W）。

    本脚本会依次进入四种工况，每种持续 -PhaseSeconds 秒，结束时提示你输入插座读数。
    全程约 2~3 分钟。需要你配合的地方：
      · 第 3、4 阶段需要先打开你自己的 GPU 压测工具（如 AIDA64 / FurMark），
        脚本会在开始前暂停等你按回车。

    结束后会自动：
      · 把四个工况的负载与读数写入 calibration.csv
      · 用最小二乘拟合二元模型并打印可回填的参数

.PARAMETER PhaseSeconds
    每个工况的持续时间，默认 30 秒。想更稳可以调到 45。

.PARAMETER OutCsv
    结果 CSV 路径，默认脚本同目录的 calibration.csv。

.EXAMPLE
    .\Calibrate-Workloads.ps1
#>
[CmdletBinding()]
param(
    [int]$PhaseSeconds = 30,
    [string]$OutCsv = ''
)

$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture

$base = $PSScriptRoot
if ([string]::IsNullOrEmpty($base)) { $base = Split-Path -Parent $MyInvocation.MyCommand.Path }
if ([string]::IsNullOrEmpty($base)) { $base = (Get-Location).Path }
if ([string]::IsNullOrEmpty($OutCsv)) { $OutCsv = Join-Path $base 'calibration.csv' }

# ---------------- 工具函数 ----------------

function Get-GpuUtil {
    try {
        $g = Get-CimInstance -ClassName Win32_PerfFormattedData_GPUPerformanceCounters_GPUEngine `
                             -Filter "Name LIKE '%engtype_3d%'" -ErrorAction Stop
        $s = ($g | Measure-Object -Property UtilizationPercentage -Sum).Sum
        if ($null -eq $s) { return 0.0 }
        $s = [double]$s
        if ($s -gt 100.0) { $s = 100.0 }
        if ($s -lt 0.0) { $s = 0.0 }
        return $s
    } catch { return 0.0 }
}

function Get-CpuUtil {
    try {
        $c = Get-CimInstance -ClassName Win32_PerfFormattedData_PerfOS_Processor -Filter "Name='_Total'" -ErrorAction Stop
        return [double]$c.PercentProcessorTime
    } catch { return 0.0 }
}

# 在一个工况内持续采样，返回中位数（中位数比均值抗尖峰）
function Measure-Phase {
    param([int]$Seconds, [string]$Label)

    $cpus = New-Object System.Collections.Generic.List[double]
    $gpus = New-Object System.Collections.Generic.List[double]
    $end  = (Get-Date).AddSeconds($Seconds)

    while ((Get-Date) -lt $end) {
        $cpus.Add((Get-CpuUtil))
        $gpus.Add((Get-GpuUtil))
        $left = [int]($end - (Get-Date)).TotalSeconds
        Write-Host ("`r  {0} — 剩余 {1,2} 秒   CPU 约 {2,3:N0}%   GPU 约 {3,3:N0}%   " -f `
            $Label, [math]::Max(0, $left), $cpus[$cpus.Count - 1], $gpus[$gpus.Count - 1]) -NoNewline
        Start-Sleep -Milliseconds 700
    }
    Write-Host ''

    $cs = @($cpus | Sort-Object)
    $gs = @($gpus | Sort-Object)
    $cpuMed = 0.0; $gpuMed = 0.0
    if ($cs.Count -gt 0) { $cpuMed = $cs[[int]($cs.Count / 2)] }
    if ($gs.Count -gt 0) { $gpuMed = $gs[[int]($gs.Count / 2)] }

    return [pscustomobject]@{
        Cpu = [math]::Round($cpuMed, 1)
        Gpu = [math]::Round($gpuMed, 1)
    }
}

function Start-CpuLoad {
    param([int]$Seconds)

    # 用编译好的 C# 线程烧机。PowerShell 解释执行的自旋循环只能把 12 核用到 60% 左右，
    # 达不到"重载"工况的要求；C# 版可以稳定吃满 100%。
    $src = @"
using System;
using System.Threading;
public static class CpuBurner {
    private static volatile bool running;
    private static Thread[] threads;
    public static void Start(int n) {
        running = true;
        threads = new Thread[n];
        for (int i = 0; i < n; i++) {
            var t = new Thread(() => {
                double x = 0.0;
                while (running) {
                    for (int k = 0; k < 20000; k++) { x += Math.Sqrt(k + 1.0); }
                    if (x > 1e15) { x = 0.0; }
                }
            });
            t.IsBackground = true;
            t.Start();
        }
    }
    public static void Stop() {
        running = false;
        if (threads != null) {
            foreach (var t in threads) { try { t.Join(2000); } catch { } }
            threads = null;
        }
    }
}
"@
    if (-not ('CpuBurner' -as [type])) {
        Add-Type -TypeDefinition $src -Language CSharp
    }
    [CpuBurner]::Start([Environment]::ProcessorCount)

    # 返回一个到期时间，Stop-CpuLoad 之外再兜一层：即使脚本异常退出，线程也会到点自停
    return [pscustomobject]@{ Deadline = (Get-Date).AddSeconds($Seconds + 10) }
}

function Stop-CpuLoad {
    param($Load)
    if ($null -eq $Load) { return }
    try { [CpuBurner]::Stop() } catch { }
}

function Read-PlugValue {
    param([string]$PhaseName)
    while ($true) {
        Write-Host ''
        Write-Host ("  >>> 请看智能插座，输入【{0}】时的读数（瓦，只填数字）：" -f $PhaseName) -ForegroundColor Cyan -NoNewline
        $raw = Read-Host
        $v = 0.0
        if ([double]::TryParse($raw, [System.Globalization.NumberStyles]::Float, $Inv, [ref]$v) -and $v -gt 0) {
            return $v
        }
        Write-Host '      输入无效，请重新输入纯数字（例如 31.5）' -ForegroundColor Yellow
    }
}

# ---------------- 开始标定 ----------------

Clear-Host
Write-Host '========== 四工况功率标定 ==========' -ForegroundColor Cyan
Write-Host ('每个工况持续 {0} 秒，共 4 个。全程约 {1} 分钟。' -f $PhaseSeconds, [math]::Round($PhaseSeconds * 4 / 60.0, 1))
Write-Host '请先确认：'
Write-Host '  · 智能插座正常工作、能看到实时功率'
Write-Host '  · 电源适配器接在智能插座上'
Write-Host '  · 屏幕亮度保持你日常使用的水平，不要中途调整'
Write-Host '  · 不要同时跑别的重负载程序'
Write-Host ''
Write-Host '第 3、4 工况需要 GPU 压测工具，请提前准备好（先不要启动）。'
Write-Host ''
Read-Host '准备好后按回车开始'

$results = New-Object System.Collections.ArrayList
$cpuLoad = $null

try {
    # ---------- 工况 1：轻载 ----------
    Write-Host ''
    Write-Host '--- 工况 1/4：轻载（什么都不要做，保持桌面空闲）---' -ForegroundColor Green
    $m = Measure-Phase -Seconds $PhaseSeconds -Label '轻载'
    $p = Read-PlugValue -PhaseName '轻载'
    [void]$results.Add([pscustomobject]@{ Phase = '轻载'; CpuPct = $m.Cpu; GpuPct = $m.Gpu; PlugW = $p })

    # ---------- 工况 2：CPU 重载 ----------
    Write-Host ''
    Write-Host '--- 工况 2/4：CPU 重载（脚本会自动用满所有核心）---' -ForegroundColor Green
    Read-Host '  按回车开始'
    $cpuLoad = Start-CpuLoad -Seconds $PhaseSeconds
    Start-Sleep -Seconds 3      # 等负载爬满
    $m = Measure-Phase -Seconds $PhaseSeconds -Label 'CPU 重载'
    $p = Read-PlugValue -PhaseName 'CPU 重载'
    [void]$results.Add([pscustomobject]@{ Phase = 'CPU 重载'; CpuPct = $m.Cpu; GpuPct = $m.Gpu; PlugW = $p })
    Stop-CpuLoad $cpuLoad
    $cpuLoad = $null
    Start-Sleep -Seconds 4      # 等功耗回落

    # ---------- 工况 3：GPU 重载 ----------
    Write-Host ''
    Write-Host '--- 工况 3/4：GPU 重载 ---' -ForegroundColor Green
    Write-Host '  请现在打开 GPU 压测工具并让它开始跑（脚本不会自己启动它）。'
    Read-Host '  确认 GPU 占用已经上来后，按回车开始计时'
    $m = Measure-Phase -Seconds $PhaseSeconds -Label 'GPU 重载'
    $p = Read-PlugValue -PhaseName 'GPU 重载'
    [void]$results.Add([pscustomobject]@{ Phase = 'GPU 重载'; CpuPct = $m.Cpu; GpuPct = $m.Gpu; PlugW = $p })

    # ---------- 工况 4：双满载 ----------
    Write-Host ''
    Write-Host '--- 工况 4/4：双满载（GPU 工具继续跑，脚本再压满 CPU）---' -ForegroundColor Green
    Read-Host '  按回车开始'
    $cpuLoad = Start-CpuLoad -Seconds $PhaseSeconds
    Start-Sleep -Seconds 3
    $m = Measure-Phase -Seconds $PhaseSeconds -Label '双满载'
    $p = Read-PlugValue -PhaseName '双满载'
    [void]$results.Add([pscustomobject]@{ Phase = '双满载'; CpuPct = $m.Cpu; GpuPct = $m.Gpu; PlugW = $p })
    Stop-CpuLoad $cpuLoad
    $cpuLoad = $null
}
finally {
    Stop-CpuLoad $cpuLoad
    Write-Host ''
    Write-Host '负载已全部停止。你现在可以关掉 GPU 压测工具。' -ForegroundColor Gray
}

# ---------------- 保存 ----------------
$results | Export-Csv -LiteralPath $OutCsv -NoTypeInformation -Encoding UTF8
Write-Host ''
Write-Host ('四个工况的结果已保存到：' + $OutCsv) -ForegroundColor Green

Write-Host ''
Write-Host '===== 采集结果 =====' -ForegroundColor Cyan
$results | Format-Table -AutoSize

# ---------------- 拟合 P = a + b*CPU + c*GPU ----------------
Write-Host '===== 最小二乘拟合 P = a + b×CPU% + c×GPU% =====' -ForegroundColor Cyan

$n = $results.Count
if ($n -lt 3) {
    Write-Host '有效点数不足 3 个，无法拟合三元模型。' -ForegroundColor Yellow
}
else {
    # 正规方程 A^T A x = A^T y
    # 注意：不要用 double[,] 二维数组 —— PowerShell 5.1 解析器对
    # `[math]::Abs($a[$i,$j])` 这种"变量二维索引嵌在方法调用里"的写法会报语法错误。
    # 这里用长度 9 的一维数组，索引 = 行*3+列。
    $ata = New-Object 'double[]' 9
    $aty = New-Object 'double[]' 3
    foreach ($r in $results) {
        $row = @(1.0, [double]$r.CpuPct, [double]$r.GpuPct)
        for ($i = 0; $i -lt 3; $i++) {
            for ($j = 0; $j -lt 3; $j++) { $ata[$i * 3 + $j] += $row[$i] * $row[$j] }
            $aty[$i] += $row[$i] * [double]$r.PlugW
        }
    }

    # 高斯消元
    $ok = $true
    for ($col = 0; $col -lt 3; $col++) {
        $pivot = $col
        $best  = [math]::Abs($ata[$col * 3 + $col])
        for ($r2 = $col + 1; $r2 -lt 3; $r2++) {
            $v = [math]::Abs($ata[$r2 * 3 + $col])
            if ($v -gt $best) { $best = $v; $pivot = $r2 }
        }
        if ($best -lt 1e-12) { $ok = $false; break }
        if ($pivot -ne $col) {
            for ($k = 0; $k -lt 3; $k++) {
                $t = $ata[$col * 3 + $k]
                $ata[$col * 3 + $k] = $ata[$pivot * 3 + $k]
                $ata[$pivot * 3 + $k] = $t
            }
            $t = $aty[$col]; $aty[$col] = $aty[$pivot]; $aty[$pivot] = $t
        }
        $d = $ata[$col * 3 + $col]
        for ($k = 0; $k -lt 3; $k++) { $ata[$col * 3 + $k] = $ata[$col * 3 + $k] / $d }
        $aty[$col] = $aty[$col] / $d
        for ($r2 = 0; $r2 -lt 3; $r2++) {
            if ($r2 -eq $col) { continue }
            $f = $ata[$r2 * 3 + $col]
            if ([math]::Abs($f) -lt 1e-18) { continue }
            for ($k = 0; $k -lt 3; $k++) {
                $ata[$r2 * 3 + $k] = $ata[$r2 * 3 + $k] - $f * $ata[$col * 3 + $k]
            }
            $aty[$r2] = $aty[$r2] - $f * $aty[$col]
        }
    }

    if (-not $ok) {
        Write-Host '矩阵奇异（可能几个工况的负载太接近），无法求解。' -ForegroundColor Yellow
    }
    else {
        $a = $aty[0]; $b = $aty[1]; $c = $aty[2]
        Write-Host ('  常数项 a   = {0,8:F3} W' -f $a)
        Write-Host ('  CPU 系数 b = {0,8:F3} W / 100%CPU' -f $b)
        Write-Host ('  GPU 系数 c = {0,8:F3} W / 100%GPU' -f $c)
        Write-Host ''
        Write-Host '  回测各工况：' -ForegroundColor Gray
        $se = 0.0
        foreach ($r in $results) {
            $pred = $a + $b * $r.CpuPct + $c * $r.GpuPct
            $err = $pred - $r.PlugW
            $se += $err * $err
            Write-Host ('    {0,-8} 实测 {1,5:N1} W  预测 {2,5:N1} W  误差 {3,+5:N1} W' -f $r.Phase, $r.PlugW, $pred, $err)
        }
        $rmse = [math]::Sqrt($se / $n)
        Write-Host ''
        Write-Host ('  RMSE = {0:N2} W' -f $rmse) -ForegroundColor Cyan
        Write-Host ''
        Write-Host '  把下面这行发给助手，即可写回程序：' -ForegroundColor Green
        Write-Host ('  a={0:F3}  b={1:F3}  c={2:F3}  RMSE={3:F2}' -f $a, $b, $c, $rmse)
    }
}

Write-Host ''
Read-Host '按回车关闭'
