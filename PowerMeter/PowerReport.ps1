#Requires -Version 5.1
<#
.SYNOPSIS
    读取 PowerLog 采集的数据，按小时/按天汇总笔记本耗电量。

.DESCRIPTION
    能量计算：对相邻两个采样点之间的时间间隔 dt，用该区间的功率 P 积分（Wh = P × dt）。

    功率来源分三档，分别统计，绝不混为一谈：
      measured  电池放电时电量计的实测值（唯一真正的测量值）
      modeled   插电时按 CPU 占用线性建模：P = IdleW + (MaxW - IdleW) × CPU%
      hold      采样中断（休眠/关机/进程被杀），用 -StandbyW 填补

.PARAMETER Days
    只统计最近多少天，默认 30。

.PARAMETER StandbyW
    采样中断期间的假想功率，默认 4 W（接近实测的现代待机功耗）。

.PARAMETER IdleW / MaxW
    建模参数：CPU 0% 和 100% 时的整机功耗。默认 7 W / 45 W
    （适配 Ryzen 5 7640HS + Radeon 760M 这一档）。用 -Calibrate 可以从实测数据反推。

.PARAMETER PlugEfficiency
    充电器转换效率，默认 0.87。用于把整机耗电换算成插座侧读数。

.PARAMETER Price
    电价，元/度，默认 0.5583。

.PARAMETER Calibrate
    用电池放电的实测样本，最小二乘拟合 IdleW / MaxW 并打印，方便回填。

.EXAMPLE
    .\PowerReport.ps1

.EXAMPLE
    .\PowerReport.ps1 -Days 7 -Calibrate
#>
[CmdletBinding()]
param(
    [string]$DataDir = '',
    [int]$Days = 30,
    [double]$StandbyW = 4.0,
    # 以下两项由 2026-10-26 的两点标定得出（电池供电下 GPU 满载实测），
    # 换机器或换负载形态后应重新跑 -Calibrate 回填。
    [double]$IdleW = 8.13,
    [double]$MaxW = 49.91,
    [double]$PlugEfficiency = 0.87,
    [double]$Price = 0.5583,
    [switch]$Calibrate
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

function Is-Blank([object]$v) {
    return ($null -eq $v) -or ([string]$v).Trim() -eq ''
}

# ---------- 读数据 ----------
$dir = $DataDir
if (-not (Test-Path -LiteralPath $dir)) {
    Write-Host "数据目录不存在：$dir"
    Write-Host '先运行 .\PowerLog.ps1 采集一段时间。'
    return
}

$files = @(Get-ChildItem -LiteralPath $dir -Filter 'power-*.csv' -ErrorAction SilentlyContinue | Sort-Object Name)
if ($files.Count -eq 0) {
    Write-Host "在 $dir 下没找到 power-*.csv。"
    return
}

$cutoff = (Get-Date).Date.AddDays(-[math]::Abs($Days))
$list = New-Object System.Collections.Generic.List[object]

foreach ($f in $files) {
    foreach ($r in (Import-Csv -LiteralPath $f.FullName)) {
        try { $t = [datetimeoffset]::Parse($r.ts, $Inv).LocalDateTime } catch { continue }
        if ($t -lt $cutoff) { continue }
        $list.Add([pscustomobject]@{
            T      = $t
            Source = $r.source
            Dis    = $r.discharge_mW
            Chg    = $r.charge_mW
            Cpu    = $r.cpu_pct
            Gpu    = $r.gpu_pct
            W      = $r.power_W
            Qual   = $r.quality
        })
    }
}

$list.Sort([Comparison[object]]{ param($a, $b) $a.T.CompareTo($b.T) })

# 采样间隔取中位数，据此判定“采样中断”。阈值用 5 倍中位数且不低于 10 秒：
# 采集间隔设成 1 秒还是 60 秒都自动适配，同时容忍 GPU 采样等偶发卡顿。
$dts = New-Object System.Collections.Generic.List[double]
for ($i = 1; $i -lt $list.Count; $i++) {
    $d = ($list[$i].T - $list[$i - 1].T).TotalSeconds
    if ($d -gt 0 -and $d -lt 8 * 3600) { $dts.Add($d) }
}
$dts.Sort()
$medianDt = 1.0
if ($dts.Count -gt 0) { $medianDt = $dts[[int][math]::Floor($dts.Count / 2)] }
$gapThresholdH = [math]::Max(5.0 * $medianDt, 10.0) / 3600.0

if ($list.Count -lt 2) {
    Write-Host "样本太少（$($list.Count) 条），至少需要 2 条才能算间隔。多采集一会儿再来。"
    return
}

Write-Host ("数据文件 {0} 个，样本 {1:N0} 条，时间范围 {2:yyyy-MM-dd HH:mm} ~ {3:yyyy-MM-dd HH:mm}" -f `
    $files.Count, $list.Count, $list[0].T, $list[$list.Count-1].T)
Write-Host ''

# ---------- 功率换算 ----------
function Get-Power([object]$row, [double]$iW, [double]$mW) {
    # 负载取 CPU 与 GPU 中的较大者。
    # 只看 CPU 会严重低估 GPU 负载：实测 GPU 满载（3D 引擎 99%）时功耗可达
    # 空载的 8 倍，而那一刻 CPU 占用只有 43%。
    $hasLoad = (-not (Is-Blank $row.Cpu)) -or (-not (Is-Blank $row.Gpu))
    $load = 0.0
    if (-not (Is-Blank $row.Cpu)) { $load = [double]$row.Cpu }
    if (-not (Is-Blank $row.Gpu)) {
        $g = [double]$row.Gpu
        if ($g -gt $load) { $load = $g }
    }
    $model = $null
    if ($hasLoad) { $model = $iW + ($mW - $iW) * ($load / 100.0) }

    if ($row.Source -eq 'battery' -and -not (Is-Blank $row.W)) {
        return [pscustomobject]@{ W = [double]$row.W; Q = 'measured' }
    }
    if ($null -ne $model) {
        if ($row.Source -eq 'ac-charging') {
            $c = 0.0
            if (-not (Is-Blank $row.Chg)) { $c = [double]$row.Chg / 1000.0 }
            return [pscustomobject]@{ W = ($model + $c); Q = 'modeled' }
        }
        return [pscustomobject]@{ W = $model; Q = 'modeled' }
    }
    return [pscustomobject]@{ W = $null; Q = 'none' }
}

# ---------- 可选：标定 ----------
if ($Calibrate) {
    $xs = New-Object System.Collections.Generic.List[double]
    $ys = New-Object System.Collections.Generic.List[double]
    $loads = New-Object System.Collections.Generic.List[double]
    foreach ($r in $list) {
        if ($r.Source -ne 'battery' -or (Is-Blank $r.W)) { continue }
        if ((Is-Blank $r.Cpu) -and (Is-Blank $r.Gpu)) { continue }
        $load = 0.0
        if (-not (Is-Blank $r.Cpu)) { $load = [double]$r.Cpu }
        if (-not (Is-Blank $r.Gpu)) {
            $g = [double]$r.Gpu
            if ($g -gt $load) { $load = $g }
        }
        $xs.Add($load / 100.0)
        $ys.Add([double]$r.W)
        $loads.Add($load)
    }
    Write-Host ("=== 标定（电池实测样本 {0} 条，负载 = max(CPU, GPU)）===" -f $xs.Count)
    if ($xs.Count -ge 10) {
        $n = $xs.Count
        $loads.Sort()
        $wS = @($ys | Sort-Object)
        $p05 = $loads[[int][math]::Floor($loads.Count * 0.05)]
        $p95 = $loads[[int][math]::Floor([math]::Min($loads.Count - 1, $loads.Count * 0.95))]
        Write-Host ("负载覆盖: P5 {0:N0}%   中位 {1:N0}%   P95 {2:N0}%" -f `
            $p05, $loads[[int][math]::Floor($loads.Count / 2)], $p95)
        Write-Host ("功率覆盖: 最低 {0:N2} W   最高 {1:N2} W" -f $wS[0], $wS[$wS.Count - 1])

        # 分两组取中位数：空载段和满载段。
        # 不用最小二乘——负载分布是双峰的（绝大多数是空载点，少数是满载点），
        # 回归会被空载簇拉低斜率，导致满载端系统性低估（实测 49 W 只拟合出 42 W）。
        $idleY = New-Object System.Collections.Generic.List[double]
        $fullY = New-Object System.Collections.Generic.List[double]
        for ($i = 0; $i -lt $n; $i++) {
            if ($xs[$i] -lt 0.10) { $idleY.Add($ys[$i]) }
            elseif ($xs[$i] -ge 0.90) { $fullY.Add($ys[$i]) }
        }

        $idleW = $IdleW; $maxW = $MaxW
        $method = ''
        if ($idleY.Count -ge 20 -and $fullY.Count -ge 20) {
            $idleS = @($idleY | Sort-Object)
            $fullS = @($fullY | Sort-Object)
            $idleW = $idleS[[int]($idleS.Count / 2)]
            $maxW  = $fullS[[int]($fullS.Count / 2)]
            $method = '两点中位数'
            Write-Host ("空载段: {0:N2} W (n={1})    满载段: {2:N2} W (n={3})" -f `
                $idleW, $idleY.Count, $maxW, $fullY.Count)
        }
        else {
            # 样本不够双峰，退回最小二乘
            $mx = 0.0; $my = 0.0
            for ($i = 0; $i -lt $n; $i++) { $mx += $xs[$i]; $my += $ys[$i] }
            $mx /= $n; $my /= $n
            $num = 0.0; $den = 0.0
            for ($i = 0; $i -lt $n; $i++) {
                $num += ($xs[$i] - $mx) * ($ys[$i] - $my)
                $den += ($xs[$i] - $mx) * ($xs[$i] - $mx)
            }
            if ($den -gt 1e-9) {
                $b = $num / $den
                $idleW = $my - $b * $mx
                $maxW  = $idleW + $b
                $method = '最小二乘'
                Write-Host ("空载段 n={0}, 满载段 n={1}，样本不足双峰，退回回归。" -f $idleY.Count, $fullY.Count)
            }
        }

        Write-Host ("标定结果（{0}）：IdleW = {1:N2} W   MaxW = {2:N2} W" -f $method, $idleW, $maxW)
        Write-Host ("回填用法： .\PowerReport.ps1 -IdleW {0:N2} -MaxW {1:N2}" -f $idleW, $maxW)

        # 在全样本上评估这个模型的实际误差
        $se = 0.0; $seHigh = 0.0; $nHigh = 0
        for ($i = 0; $i -lt $n; $i++) {
            $pred = $idleW + ($maxW - $idleW) * $xs[$i]
            $e = $pred - $ys[$i]
            $se += $e * $e
            if ($xs[$i] -ge 0.90) { $seHigh += $e * $e; $nHigh++ }
        }
        $rmse = [math]::Sqrt($se / $n)
        Write-Host ("模型误差：全样本 RMSE = {0:N2} W" -f $rmse)
        if ($nHigh -gt 0) {
            Write-Host ("           满载段 RMSE = {0:N2} W ({1:N1}%)" -f `
                ([math]::Sqrt($seHigh / $nHigh)), (100.0 * [math]::Sqrt($seHigh / $nHigh) / $maxW))
        }
        if ($nHigh -lt 20) {
            Write-Host ("注意：满载样本只有 {0} 条，建议在电池供电下再压一段。" -f $nHigh)
        }
    }
    else {
        Write-Host '电池实测样本不足（<10），先用默认参数。拔掉电源用一会儿再试。'
    }
    Write-Host ''
}

# ---------- 积分汇总 ----------
$dayBuckets = @{}
$dayHours   = @{}
$srcCount   = @{}
$gapHours   = 0.0
$sleptHours = 0.0

for ($i = 1; $i -lt $list.Count; $i++) {
    $prev = $list[$i - 1]
    $cur  = $list[$i]
    $dt   = ($cur.T - $prev.T).TotalHours
    if ($dt -le 0) { continue }

    # 超过 8 小时视为关机，不计耗电
    if ($dt -gt 8.0) { $sleptHours += $dt; continue }

    $p = Get-Power $cur $IdleW $MaxW
    $q = $p.Q
    $w = $p.W

    # 采样中断（休眠期间进程停摆）：一律按 StandbyW 填补，
    # 不能沿用中断之后那个采样点的功率（那是醒来之后的状态）。
    if ($dt -gt $gapThresholdH -or $q -eq 'none') {
        $w = $StandbyW
        $q = 'hold'
        $gapHours += $dt
    }

    $wh = $w * $dt

    $mid = $prev.T.AddHours($dt / 2.0)
    $key = $mid.ToString('yyyy-MM-dd', $Inv)
    if (-not $dayBuckets.ContainsKey($key)) {
        $dayBuckets[$key] = [pscustomobject]@{
            Date = $key; Measured = 0.0; Modeled = 0.0; Hold = 0.0; Hours = 0.0
        }
    }
    $b = $dayBuckets[$key]
    switch ($q) {
        'measured' { $b.Measured += $wh }
        'modeled'  { $b.Modeled  += $wh }
        'hold'     { $b.Hold     += $wh }
        default    { $b.Hold     += $wh }
    }
    $b.Hours += $dt

    $sk = [string]$cur.Source
    if (-not $srcCount.ContainsKey($sk)) { $srcCount[$sk] = [pscustomobject]@{ N = 0; H = 0.0 } }
    $srcCount[$sk].N++
    $srcCount[$sk].H += $dt
}

# ---------- 打印 ----------
$rows = @($dayBuckets.Values | Sort-Object Date)
if ($rows.Count -eq 0) { Write-Host '没有可统计的区间。'; return }

Write-Host '=== 每日用电汇总 ==='
$fmt = '{0,-12}{1,9}{2,11}{3,11}{4,10}{5,11}{6,13}{7,10}'
Write-Host ($fmt -f '日期', '覆盖(h)', '实测(Wh)', '推算(Wh)', '填补(Wh)', '合计(Wh)', '插座侧(度)', '电费(元)')
Write-Host ('-' * 87)

$totWall = 0.0; $totWh = 0.0; $totHours = 0.0
foreach ($r in $rows) {
    $sum = $r.Measured + $r.Modeled + $r.Hold
    $wall = $sum / $PlugEfficiency / 1000.0
    $totWall += $wall; $totWh += $sum; $totHours += $r.Hours
    Write-Host ($fmt -f $r.Date, ('{0:N2}' -f $r.Hours), ('{0:N1}' -f $r.Measured),
        ('{0:N1}' -f $r.Modeled), ('{0:N1}' -f $r.Hold), ('{0:N1}' -f $sum),
        ('{0:N4}' -f $wall), ('{0:N3}' -f ($wall * $Price)))
}
Write-Host ('-' * 87)
Write-Host ($fmt -f '合计', ('{0:N2}' -f $totHours), ('{0:N1}' -f (@($rows | Measure-Object -Property Measured -Sum)[0].Sum)),
    ('{0:N1}' -f (@($rows | Measure-Object -Property Modeled -Sum)[0].Sum)),
    ('{0:N1}' -f (@($rows | Measure-Object -Property Hold -Sum)[0].Sum)), ('{0:N1}' -f $totWh),
    ('{0:N4}' -f $totWall), ('{0:N3}' -f ($totWall * $Price)))

Write-Host ''
Write-Host '=== 数据来源构成 ==='
foreach ($k in ($srcCount.Keys | Sort-Object)) {
    $h = $srcCount[$k].H
    Write-Host ("{0,-14} {1,8:N0} 条   {2,7:N2} h" -f $k, $srcCount[$k].N, $h)
}
Write-Host ''
Write-Host ("采样中断填补：{0:N2} h    关机跳过的区间：{1:N2} h" -f $gapHours, $sleptHours)
Write-Host ("实测覆盖比例：{0:N1}%（其余靠 CPU 建模与填补）" -f (100.0 * (@($rows | Measure-Object -Property Measured -Sum)[0].Sum) / [math]::Max($totWh,1)))

# ---------- 最近一天的每小时明细 ----------
$last = $rows[$rows.Count - 1]
$hourly  = @{}
$hourlyH = @{}
for ($i = 1; $i -lt $list.Count; $i++) {
    $prev = $list[$i - 1]; $cur = $list[$i]
    $dt = ($cur.T - $prev.T).TotalHours
    if ($dt -le 0 -or $dt -gt 8.0) { continue }
    $mid = $prev.T.AddHours($dt / 2.0)
    if ($mid.ToString('yyyy-MM-dd', $Inv) -ne $last.Date) { continue }
    $p = Get-Power $cur $IdleW $MaxW
    $w = $p.W
    # 与日报保持同一套规则：中断区间一律按 StandbyW 计
    if ($null -eq $w -or $dt -gt $gapThresholdH) { $w = $StandbyW }
    $h = $mid.Hour
    if (-not $hourly.ContainsKey($h)) { $hourly[$h] = 0.0; $hourlyH[$h] = 0.0 }
    $hourly[$h]  += $w * $dt
    $hourlyH[$h] += $dt
}

Write-Host ''
Write-Host ("=== {0} 每小时明细 ===" -f $last.Date)
Write-Host ('{0,-6}{1,12}{2,14}' -f '时段', '电量(Wh)', '平均功率(W)')
foreach ($h in ($hourly.Keys | Sort-Object)) {
    $wh = $hourly[$h]
    $hh = $hourlyH[$h]
    Write-Host ('{0,-6}{1,12:N2}{2,14:N2}' -f ('{0:D2}:00' -f $h), $wh, ($wh / [math]::Max($hh, 1e-9)))
}
