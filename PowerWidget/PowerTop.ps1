#requires -Version 5.1
<#
.SYNOPSIS
    进程级耗电排行（按 CPU + GPU 负载归因）。

.DESCRIPTION
    Windows 不提供"每个进程消耗多少瓦"的接口 —— 任务管理器里的「电源使用情况」
    是内部 ETW 启发式，没有开放给程序。所以这里用两个可获得且与功耗强相关的代理量：

      CPU 占比 = 两次取样之间该进程累计 CPU 时间的增量 / (实际经过时间 × 逻辑核数)
      GPU 占比 = GPU Engine 计数器里按 pid 归组的 3D 引擎利用率合计

    两者相加作为负荷分。GPU 满载时功耗可占整机一半以上，只看 CPU 会漏掉真正的耗电大户。

    性能：CPU 用 Get-Process 差分（约 25 ms），GPU 用 CIM 过滤查询（约 340 ms），
    合计约 370 ms，因此调用方应缓存结果、不要每次刷新都调用。

.PARAMETER Count
    返回前几名，默认 3。

.PARAMETER MinScore
    低于该负荷分的不返回，默认 0.5，避免列出一堆 0.1% 的后台进程。

.PARAMETER ExcludePid
    要排除的进程 id。小部件自己和采集器在刷新时会产生瞬时负载，
    排进榜单会让用户误以为它们在耗电。

.NOTES
    CPU 占比需要两次取样才能算出，**第一次调用返回空数组**，请间隔几百毫秒后再调一次。
#>
[CmdletBinding()]
param(
    [int]$Count = 3,
    [double]$MinScore = 0.5,
    [int[]]$ExcludePid = @()
)

$ErrorActionPreference = 'Stop'

function Get-TopPowerProcesses {
    param(
        [int]$Count = 3,
        [double]$MinScore = 0.5,
        [int[]]$ExcludePid = @()
    )

    $cores = [Environment]::ProcessorCount
    if ($cores -lt 1) { $cores = 1 }

    # ---- 当前 CPU 累计时间快照（Get-Process 比 PerfProc CIM 快一个数量级）----
    # 不要用 [Environment]::TickCount64：本机 PowerShell 5.1 下它返回空值，
    # 会让两次取样之间的时间差算不出来、函数永久提前返回。
    $nowTime = [DateTime]::UtcNow
    $snap = @{}
    $names = @{}
    try {
        foreach ($p in (Get-Process -ErrorAction SilentlyContinue)) {
            try {
                $snap[[int]$p.Id] = [double]$p.TotalProcessorTime.TotalMilliseconds
                $names[[int]$p.Id] = [string]$p.ProcessName
            }
            catch { }
        }
    }
    catch { }

    $prevSnap = $script:PrevProcSnap
    $prevTime = $script:PrevProcTime
    $script:PrevProcSnap = $snap
    $script:PrevProcTime = $nowTime

    if ($null -eq $prevSnap -or $null -eq $prevTime) { return @() }
    $dtMs = ($nowTime - $prevTime).TotalMilliseconds
    if ($dtMs -le 50) { return @() }   # 间隔太短，噪声太大

    # ---- GPU：按 pid 汇总 3D 引擎利用率 ----
    $gpuByPid = @{}
    try {
        $gpu = Get-CimInstance -ClassName Win32_PerfFormattedData_GPUPerformanceCounters_GPUEngine `
                               -Filter "Name LIKE '%engtype_3d%'" -ErrorAction Stop
        foreach ($g in $gpu) {
            $m = [regex]::Match([string]$g.Name, 'pid_(\d+)_.*engtype_3d')
            if (-not $m.Success) { continue }
            $gp = [int]$m.Groups[1].Value
            if ($gp -le 4) { continue }
            $val = [double]$g.UtilizationPercentage
            if ($val -lt 0) { $val = 0 }
            if ($gpuByPid.ContainsKey($gp)) { $gpuByPid[$gp] += $val }
            else { $gpuByPid[$gp] = $val }
        }
    }
    catch { }

    # ---- 合并 CPU 与 GPU ----
    $pids = @($prevSnap.Keys) + @($gpuByPid.Keys)
    # ---- 合并 CPU 与 GPU，按进程名聚合 ----
    # Chrome / Edge / VS Code 这类程序会拆成几十个进程，按 pid 排会出现
    # "1 chrome / 2 chrome" 这种重复行，所以先按名字合并再排序。
    $byName = @{}

    foreach ($procId in ($pids | Sort-Object -Unique)) {
        if ($ExcludePid -contains $procId) { continue }
        $delta = 0.0
        if ($prevSnap.ContainsKey($procId) -and $snap.ContainsKey($procId)) {
            $delta = $snap[$procId] - $prevSnap[$procId]
        }
        if ($delta -lt 0) { $delta = 0 }
        $cpuShare = ($delta / ($dtMs * $cores)) * 100.0
        if ($cpuShare -gt 100) { $cpuShare = 100 }

        $gpuVal = 0.0
        if ($gpuByPid.ContainsKey($procId)) { $gpuVal = $gpuByPid[$procId] }
        if ($gpuVal -gt 100) { $gpuVal = 100 }

        $score = $cpuShare + $gpuVal
        if ($score -le 0) { continue }

        $nm = ''
        if ($names.ContainsKey($procId)) { $nm = $names[$procId] }
        if ([string]::IsNullOrEmpty($nm)) { $nm = ('pid{0}' -f $procId) }

        if ($byName.ContainsKey($nm)) {
            $agg = $byName[$nm]
            $agg.CpuPct += $cpuShare
            $agg.GpuPct += $gpuVal
            $agg.Score  += $score
            $agg.Count  += 1
            if ($score -gt $agg.PeakScore) { $agg.PeakScore = $score; $agg.Pid = [int]$procId }
        }
        else {
            $byName[$nm] = [pscustomobject]@{
                Pid       = [int]$procId
                Name      = [string]$nm
                CpuPct    = $cpuShare
                GpuPct    = $gpuVal
                Score     = $score
                PeakScore = $score
                Count     = 1
            }
        }
    }

    # MinScore 在合并之后过滤：一个程序拆成多个进程时，单看每个都低于阈值，
    # 但合起来可能很可观。
    $rows = @($byName.Values | Where-Object { $_.Score -ge $MinScore })

    $top = @($rows | Sort-Object -Property Score -Descending | Select-Object -First $Count)

    $i = 1
    $out = New-Object System.Collections.ArrayList
    foreach ($t in $top) {
        [void]$out.Add([pscustomobject]@{
            Rank   = $i
            Pid    = $t.Pid
            Name   = $t.Name
            CpuPct = [math]::Round($t.CpuPct, 1)
            GpuPct = [math]::Round($t.GpuPct, 1)
            Score  = [math]::Round($t.Score, 1)
            Count  = $t.Count
        })
        $i++
    }
    return $out.ToArray()
}

# 被 dot-source 引入时不执行查询
if ($MyInvocation.InvocationName -ne '.') {
    $null = Get-TopPowerProcesses -Count $Count -MinScore $MinScore   # 预热，建立第一次快照
    Start-Sleep -Milliseconds 800
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $r = Get-TopPowerProcesses -Count $Count -MinScore $MinScore
    $sw.Stop()
    Write-Output ('第二次查询耗时 {0:N0} ms，共 {1} 条' -f $sw.Elapsed.TotalMilliseconds, @($r).Count)
    $r | Format-Table -AutoSize Rank, Pid, Name, CpuPct, GpuPct, Score
}
