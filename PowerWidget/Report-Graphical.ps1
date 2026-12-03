#Requires -Version 5.1
<#
.SYNOPSIS
    生成图形化用电报告（自包含 HTML，支持在页面里切换时间区间）。

.DESCRIPTION
    读取 PowerMeter\data 下的日文件，把每天的用电量、峰值、时长和 24 小时分布
    打包成 JSON 内嵌进 HTML。页面里的区间切换由浏览器端 JavaScript 完成，
    不需要重新生成文件。

    输出单个 HTML，无外部依赖、不联网。

.PARAMETER Days
    最多收录最近多少天，默认 30。范围越大生成越慢（会降低每天采样密度）。

.PARAMETER Open
    生成后自动用默认浏览器打开。

.EXAMPLE
    .\Report-Graphical.ps1 -Open
#>
[CmdletBinding()]
param(
    [string]$DataDir = '',
    [int]$Days = 30,
    [string]$OutFile = '',
    [switch]$Open
)

$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture

$base = $PSScriptRoot
if ([string]::IsNullOrEmpty($base)) { $base = Split-Path -Parent $MyInvocation.MyCommand.Path }
if ([string]::IsNullOrEmpty($base)) { $base = (Get-Location).Path }
if ([string]::IsNullOrEmpty($DataDir)) { $DataDir = Join-Path (Split-Path -Parent $base) 'PowerMeter\data' }
if ([string]::IsNullOrEmpty($OutFile)) { $OutFile = Join-Path $base '用电报告.html' }

# ============================================================
# 模型常量 —— 必须与 PowerData.ps1 保持一致
# ============================================================
$IDLE_W      = 8.13
$FULL_W      = 49.91
$AC_BASE_W   = 23.37
$AC_CPU      = 0.470
$AC_GPU      = 0.542
$AC_CAP      = 60.0
$AC_MAX_WALL = 69.0
$EFF         = 0.87
$PRICE       = 0.5583

if (-not (Test-Path -LiteralPath $DataDir)) {
    Write-Host "数据目录不存在：$DataDir" -ForegroundColor Red
    exit 1
}

$cutoffDay = (Get-Date).Date.AddDays(-($Days - 1))
$files = @(Get-ChildItem -LiteralPath $DataDir -Filter 'power-*.csv' -ErrorAction SilentlyContinue | Sort-Object Name)
if ($files.Count -eq 0) {
    Write-Host "在 $DataDir 下没有找到 power-*.csv" -ForegroundColor Red
    exit 1
}

$nfs = [System.Globalization.NumberStyles]::Float
$dts = [System.Globalization.DateTimeStyles]::None
$iso = 'yyyy-MM-ddTHH:mm:ss.FFFFFFFzzz'

$dayList  = New-Object System.Collections.ArrayList
$hourlyByDay = @{}

# 每天目标采样数：数据多时抽稀，保证生成速度
$samplesPerDay = 1200

foreach ($f in $files) {
    $dayKey = $f.BaseName -replace '^power-', ''
    $d = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($dayKey, 'yyyyMMdd', $Inv, $dts, [ref]$d)) { continue }
    if ($d -lt $cutoffDay) { continue }

    # 采集器正在写当天文件，必须用 FileShare.ReadWrite，否则会抛"文件正被其他进程使用"
    $lines = @()
    try {
        $fs = [System.IO.File]::Open($f.FullName, [System.IO.FileMode]::Open,
                                     [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $sr = New-Object System.IO.StreamReader($fs, [System.Text.Encoding]::UTF8)
        $raw = $sr.ReadToEnd()
        $sr.Dispose(); $fs.Dispose()
        $lines = $raw.Split("`n")
    }
    catch {
        Write-Warning ('读取失败，已跳过 {0}：{1}' -f $f.Name, $_.Exception.Message)
        continue
    }
    if ($lines.Count -lt 3) { continue }

    $stride = [int][math]::Floor($lines.Count / $samplesPerDay)
    if ($stride -lt 1) { $stride = 1 }

    $prevTick = [long]0
    $dayWall = 0.0; $dayDc = 0.0; $dayMax = 0.0; $dayHours = 0.0
    $hourly = New-Object 'double[]' 24

    for ($i = 1; $i -lt $lines.Count; $i += $stride) {
        $c = $lines[$i].Split(',')
        if ($c.Length -lt 12) { continue }
        $dto = [DateTimeOffset]::MinValue
        if (-not [DateTimeOffset]::TryParseExact($c[0].Trim(), $iso, $Inv, $dts, [ref]$dto)) { continue }

        $src   = $c[9].Trim().ToLowerInvariant()
        $pwRaw = $c[10].Trim()
        $cpu = 0.0; $gpu = 0.0; $chg = 0.0
        if ($c[8].Trim().Length -gt 0) { [void][double]::TryParse($c[8].Trim(), $nfs, $Inv, [ref]$cpu) }
        if ($c.Count -gt 12 -and $c[12].Trim().Length -gt 0) { [void][double]::TryParse($c[12].Trim(), $nfs, $Inv, [ref]$gpu) }
        if ($c.Count -gt 5 -and $c[5].Trim().Length -gt 0) { [void][double]::TryParse($c[5].Trim(), $nfs, $Inv, [ref]$chg) }

        $wallW = 0.0; $dcW = 0.0
        if ($src -eq 'battery' -and $pwRaw.Length -gt 0) {
            $w = 0.0
            if ([double]::TryParse($pwRaw, $nfs, $Inv, [ref]$w)) { $dcW = $w; $wallW = 0.0 }
        }
        elseif ($src -eq 'ac-idle' -or $src -eq 'ac-charging') {
            $g = $gpu
            if ($g -gt $AC_CAP) { $g = $AC_CAP }
            $wallW = $AC_BASE_W + $AC_CPU * $cpu + $AC_GPU * $g
            if ($src -eq 'ac-charging' -and $chg -gt 0) { $wallW += ($chg / 1000.0) / $EFF }
            if ($wallW -gt $AC_MAX_WALL) { $wallW = $AC_MAX_WALL }
            $dcW = $wallW * $EFF
        }
        else { continue }

        $tick = $dto.UtcTicks
        if ($prevTick -gt 0) {
            $dtSec = ($tick - $prevTick) / 10000000.0
            if ($dtSec -gt 0 -and $dtSec -le 28800) {
                $dtH = $dtSec / 3600.0
                $dayWall  += $wallW * $dtH
                $dayDc    += $dcW * $dtH
                $dayHours += $dtH
                if ($wallW -gt $dayMax) { $dayMax = $wallW }
                $mid = [DateTime]::new([long]($prevTick + ($tick - $prevTick) / 2), [System.DateTimeKind]::Unspecified).AddTicks($dto.Offset.Ticks)
                $h = $mid.Hour
                if ($h -ge 0 -and $h -le 23) { $hourly[$h] += $wallW * $dtH }
            }
        }
        $prevTick = $tick
    }

    $hk = $d.ToString('yyyy-MM-dd')
    $hourlyByDay[$hk] = $hourly
    [void]$dayList.Add([pscustomobject]@{
        date  = $hk
        wall  = [math]::Round($dayWall, 2)
        dc    = [math]::Round($dayDc, 2)
        hours = [math]::Round($dayHours, 2)
        max   = [math]::Round($dayMax, 1)
    })
}

if ($dayList.Count -eq 0) {
    Write-Host '没有可统计的数据。' -ForegroundColor Red
    exit 1
}

# ArrayList.Sort 不接受 Comparison 委托，用 Sort-Object 按日期字符串排序
$dayList = @($dayList | Sort-Object { $_.date })

# ---------- 拼 JSON ----------
$sb = New-Object System.Text.StringBuilder
[void]$sb.Append('[')
$first = $true
foreach ($x in $dayList) {
    if (-not $first) { [void]$sb.Append(',') }
    $first = $false
    $h = $hourlyByDay[$x.date]
    $hArr = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt 24; $i++) { [void]$hArr.Add([math]::Round($h[$i], 2)) }
    $hJson = ($hArr -join ',')
    [void]$sb.Append(('{{"date":"{0}","wall":{1},"dc":{2},"hours":{3},"max":{4},"hourly":[{5}]}}' -f `
        $x.date, $x.wall, $x.dc, $x.hours, $x.max, $hJson))
}
[void]$sb.Append(']')
$json = $sb.ToString()

$minDate = $dayList[0].date
$maxDate = $dayList[$dayList.Count - 1].date
$genTime = (Get-Date).ToString('yyyy-MM-dd HH:mm')

$html = @'
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>用电报告</title>
<style>
  :root {
    color-scheme: dark;
    --bg:#0D1017; --panel:#151A23; --panel2:#1B212C; --line:#242C3A;
    --txt:#E7EAF0; --dim:#8A94A6; --dim2:#5B6577;
    --blue1:#93C5FD; --blue2:#2563EB;
    --cyan1:#67E8F9; --cyan2:#0891B2;
  }
  * { box-sizing:border-box; }
  html,body { margin:0; padding:0; }
  body {
    background:radial-gradient(1200px 600px at 20% -10%, #16202F 0%, var(--bg) 55%) fixed;
    color:var(--txt); font-family:"Microsoft YaHei UI","Segoe UI",system-ui,sans-serif;
    padding:26px 30px 40px; min-height:100vh;
  }
  .wrap { max-width:1080px; margin:0 auto; }

  header { display:flex; align-items:flex-end; justify-content:space-between;
           gap:18px; flex-wrap:wrap; margin-bottom:20px; }
  h1 { font-size:20px; font-weight:600; margin:0; letter-spacing:.2px; }
  .sub { color:var(--dim2); font-size:12px; margin-top:5px; }

  .range { display:flex; gap:6px; flex-wrap:wrap; align-items:center; }
  .range button {
    background:var(--panel); color:var(--dim); border:1px solid var(--line);
    border-radius:8px; padding:6px 13px; font-size:12.5px; cursor:pointer;
    font-family:inherit; transition:all .15s;
  }
  .range button:hover { color:var(--txt); border-color:#33405a; }
  .range button.on { background:linear-gradient(180deg,#1E3A8A,#1E40AF);
                     color:#DBEAFE; border-color:#3B82F6; }
  .range .sep { width:1px; height:20px; background:var(--line); margin:0 4px; }
  .range input[type=date] {
    background:var(--panel); color:var(--txt); border:1px solid var(--line);
    border-radius:8px; padding:5px 8px; font-size:12px; font-family:inherit;
  }
  .range input[type=date]::-webkit-calendar-picker-indicator { filter:invert(.6); cursor:pointer; }

  .cards { display:grid; grid-template-columns:repeat(auto-fit,minmax(150px,1fr));
           gap:12px; margin-bottom:18px; }
  .card { background:linear-gradient(180deg,var(--panel2),var(--panel));
          border:1px solid var(--line); border-radius:14px; padding:14px 16px;
          position:relative; overflow:hidden; }
  .card::after { content:""; position:absolute; inset:0 0 auto 0; height:2px;
                 background:linear-gradient(90deg,transparent,#3B82F6,transparent); opacity:.5; }
  .card .k { color:var(--dim2); font-size:11.5px; margin-bottom:7px; letter-spacing:.3px; }
  .card .v { font-size:25px; font-weight:600; letter-spacing:.4px; line-height:1.1;
             font-variant-numeric:tabular-nums; }
  .card .u { font-size:12px; color:var(--dim); margin-left:3px; font-weight:400; }

  section { background:var(--panel); border:1px solid var(--line);
            border-radius:14px; padding:16px 18px 12px; margin-bottom:16px; }
  section h2 { font-size:13px; font-weight:600; color:var(--dim);
               margin:0 0 14px; display:flex; justify-content:space-between; gap:12px; }
  section h2 > span:last-child { color:var(--dim2); font-weight:400; font-size:11.5px; }
  section h2 .ttl { display:flex; align-items:center; gap:9px; color:var(--dim); }
  section h2 .tag { font-style:normal; font-size:10.5px; font-weight:400;
                    color:#9FB3D1; background:#1B2331; border:1px solid #2A3446;
                    border-radius:5px; padding:1px 7px; letter-spacing:.3px; }

  .chart { display:flex; align-items:flex-end; justify-content:center; gap:10px; }
  /* 关键：max-width 封顶。只有 2~3 天时若让 flex 自由拉伸，
     每根柱子会撑到容器宽度的 1/3（约 350px），看起来像三个大色块。 */
  .chart .col { flex:1 1 0; min-width:0; max-width:96px; display:flex; flex-direction:column; }
  .chart .v { height:15px; line-height:15px; font-size:10.5px; color:var(--dim); white-space:nowrap;
              text-align:center; white-space:nowrap; font-variant-numeric:tabular-nums; }
  .chart .track { display:flex; align-items:flex-end; position:relative;
                  border-bottom:1px solid #222A38; }
  /* 日均参考线：每根柱子里画一小段，拼起来就是贯穿的虚线 */
  .chart .track u { position:absolute; left:0; right:0; height:0;
                    border-top:1px dashed #60A5FA; opacity:.45; pointer-events:none; }
  .chart .track i { display:block; width:100%; border-radius:6px 6px 2px 2px;
                    transition:height .4s cubic-bezier(.4,0,.2,1), filter .15s;
                    box-shadow:inset 0 1px 0 rgba(255,255,255,.18); }
  .chart .track i.zero { background:#222936 !important; }
  .chart .col:hover .track i { filter:brightness(1.3); }
  .chart .col:hover .l { color:var(--txt); }
  .chart .l { margin-top:7px; font-size:9.5px; color:var(--dim2);
              text-align:center; white-space:nowrap; overflow:hidden;
              font-variant-numeric:tabular-nums; }

  table { width:100%; border-collapse:collapse; font-size:12.5px; table-layout:fixed; }
  th { text-align:left; color:var(--dim2); font-weight:500; padding:7px 8px;
       border-bottom:1px solid var(--line); font-size:11.5px; white-space:nowrap; }
  td { padding:8px; border-bottom:1px solid #1A202B; }
  tbody tr:hover { background:#1A2130; }
  /* 注意：用 .num 而不是 td.num。
     写成 td.num 时只作用于数据单元格，表头 <th class="num"> 仍被
     th { text-align:left } 左对齐，标题和数字就会错位。 */
  .num { text-align:right; font-variant-numeric:tabular-nums; }
  .bar { background:#1A2130; height:7px; border-radius:4px; overflow:hidden; min-width:60px; }
  .bar i { display:block; height:100%; border-radius:4px;
           background:linear-gradient(90deg,var(--blue2),var(--blue1)); }
  .empty { color:var(--dim2); font-size:12.5px; padding:30px 0; text-align:center; }
  footer { color:#3F4757; font-size:11px; margin-top:10px; line-height:1.7; }
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div>
      <h1>用电报告</h1>
      <div class="sub" id="subtitle"></div>
    </div>
    <div class="range">
      <button data-range="1">今天</button>
      <button data-range="3">近 3 天</button>
      <button data-range="7" class="on">近 7 天</button>
      <button data-range="14">近 14 天</button>
      <button data-range="30">近 30 天</button>
      <span class="sep"></span>
      <input type="date" id="from" />
      <span style="color:#5B6577;font-size:12px">&#8594;</span>
      <input type="date" id="to" />
    </div>
  </header>

  <div class="cards">
    <div class="card"><div class="k">墙插电量</div><div class="v"><b id="c_wall">0</b><span class="u">度</span></div></div>
    <div class="card"><div class="k">电费</div><div class="v"><b id="c_cost">0</b><span class="u">元</span></div></div>
    <div class="card"><div class="k">平均功率</div><div class="v"><b id="c_avg">0</b><span class="u">W</span></div></div>
    <div class="card"><div class="k">峰值功率</div><div class="v"><b id="c_peak">0</b><span class="u">W</span></div></div>
    <div class="card"><div class="k">统计时长</div><div class="v"><b id="c_hours">0</b><span class="u">小时</span></div></div>
  </div>

  <section>
    <h2>
      <span class="ttl">每日用电 <i class="tag">单位 度</i></span>
      <span id="h_day"></span>
    </h2>
    <div class="chart" id="chart_day"></div>
  </section>

  <section>
    <h2>
      <span class="ttl">每小时用电分布 <i class="tag">单位 Wh</i></span>
      <span id="h_hour"></span>
    </h2>
    <div class="chart" id="chart_hour"></div>
  </section>

  <section>
    <h2>每日明细</h2>
    <table>
      <colgroup>
        <col style="width:15%" /><col style="width:18%" /><col style="width:16%" />
        <col style="width:16%" /><col style="width:14%" /><col style="width:21%" />
      </colgroup>
      <thead><tr>
        <th>日期</th><th class="num">电量(度)</th><th class="num">电费(元)</th>
        <th class="num">峰值(W)</th><th class="num">时长(h)</th><th>占比</th>
      </tr></thead>
      <tbody id="tbody"></tbody>
    </table>
  </section>

  <footer>
    墙插电量 = 从插座实际取的电（含适配器损耗），与智能插座、电费同口径；拔电时段不计入。
    电价按 <b id="price"></b> 元/度。模型上限 69 W（适配器输出限制）。
    数据区间 <span id="alldata"></span>。
  </footer>
</div>

<script>
const DATA = __DATA__;
const PRICE = __PRICE__;

const el = id => document.getElementById(id);

function buildChart(container, items, opts) {
  container.innerHTML = '';
  if (!items.length) {
    container.innerHTML = '<div class="empty">所选区间没有数据</div>';
    return;
  }
  const max = Math.max(opts.max || 0, 0.0001);
  // 默认：列多时隔几根标一个，避免日期标签叠字。
  // 但 24 根的小时图必须每根都标——中间那些没标签的柱子只有数值，
  // 看起来会像"数据和时间错位"。
  const labelEvery = opts.labelEvery || (items.length > 16 ? Math.ceil(items.length / 12) : 1);
  // 列很多时（近 30 天 = 30 根柱子）收窄间距、缩小数值字号，否则数字会横向压住。
  const dense = items.length > 20;
  if (dense) { container.style.gap = '4px'; }
  items.forEach((it, i) => {
    const col = document.createElement('div');
    col.className = 'col';

    const v = document.createElement('div');
    v.className = 'v';
    if (dense) { v.style.fontSize = '9px'; }
    v.textContent = it.value > 0
      ? (it.value >= 100 ? it.value.toFixed(0) : (it.value >= 10 ? it.value.toFixed(1) : it.value.toFixed(2)))
      : '';

    const track = document.createElement('div');
    track.className = 'track';
    track.style.height = opts.trackHeight + 'px';
    const bar = document.createElement('i');
    if (it.value > 0) {
      bar.style.height = Math.max(1.5, 100 * it.value / max).toFixed(1) + '%';
      bar.style.background = 'linear-gradient(180deg,' + opts.c1 + ',' + opts.c2 + ')';
    } else {
      bar.style.height = '0%';
      bar.className = 'zero';
    }
    bar.title = it.label + '：' + it.value + ' ' + opts.unit;
    track.appendChild(bar);

    // 日均参考虚线（每列画一段，视觉上连成一条）
    if (opts.avg && opts.avg > 0) {
      const u = document.createElement('u');
      u.style.bottom = Math.min(100, 100 * opts.avg / max).toFixed(1) + '%';
      track.appendChild(u);
    }

    const l = document.createElement('div');
    l.className = 'l';
    l.textContent = (i % labelEvery === 0) ? it.label : '';

    col.append(v, track, l);
    container.appendChild(col);
  });
}

function render(from, to) {
  const rows = DATA.filter(d => d.date >= from && d.date <= to);

  const wall  = rows.reduce((s, r) => s + r.wall, 0);
  const hours = rows.reduce((s, r) => s + r.hours, 0);
  const peak  = rows.reduce((s, r) => Math.max(s, r.max), 0);
  const cost  = wall / 1000 * PRICE;
  const avg   = hours > 0 ? wall / hours : 0;

  // wall 累加的是 Wh，卡片单位是"度"，必须除以 1000
  el('c_wall').textContent  = (wall / 1000).toFixed(2);
  el('c_cost').textContent  = cost.toFixed(2);
  el('c_avg').textContent   = avg.toFixed(0);
  el('c_peak').textContent  = peak.toFixed(0);
  el('c_hours').textContent = hours.toFixed(1);

  el('subtitle').textContent = from + ' ～ ' + to + '　·　' + rows.length + ' 天有数据';
  const dayAvg = rows.length > 0 ? wall / 1000 / rows.length : 0;
  el('h_day').textContent = from + ' ~ ' + to + '　·　日均 ' + dayAvg.toFixed(2) + ' 度';

  const dayItems = rows.map(r => ({ label: r.date.slice(5), value: +(r.wall / 1000).toFixed(3) }));
  buildChart(el('chart_day'), dayItems, {
    max: dayItems.reduce((m, x) => Math.max(m, x.value), 0),
    unit: '度', c1: '#93C5FD', c2: '#2563EB', trackHeight: 148, avg: dayAvg
  });

  const sums = new Array(24).fill(0);
  rows.forEach(r => { for (let h = 0; h < 24; h++) sums[h] += (r.hourly[h] || 0); });
  const hourItems = sums.map((v, h) => ({ label: String(h).padStart(2, '0'), value: v }));
  el('h_hour').textContent = '区间合计 ' + sums.reduce((a, b) => a + b, 0).toFixed(1) + ' Wh';
  buildChart(el('chart_hour'), hourItems, {
    max: hourItems.reduce((m, x) => Math.max(m, x.value), 0),
    unit: 'Wh', c1: '#67E8F9', c2: '#0891B2', trackHeight: 132, labelEvery: 1
  });

  const tb = el('tbody');
  tb.innerHTML = '';
  const maxWall = rows.reduce((m, r) => Math.max(m, r.wall), 1);
  rows.slice().reverse().forEach(r => {
    const tr = document.createElement('tr');
    const kwh = r.wall / 1000;
    const pct = 100 * r.wall / maxWall;
    tr.innerHTML =
      '<td>' + r.date.slice(5) + '</td>' +
      '<td class="num">' + kwh.toFixed(3) + '</td>' +
      '<td class="num">' + (kwh * PRICE).toFixed(2) + '</td>' +
      '<td class="num">' + r.max.toFixed(1) + '</td>' +
      '<td class="num">' + r.hours.toFixed(1) + '</td>' +
      '<td><div class="bar"><i style="width:' + pct.toFixed(1) + '%"></i></div></td>';
    tb.appendChild(tr);
  });
  if (!rows.length) {
    tb.innerHTML = '<tr><td colspan="6" class="empty">所选区间没有数据</td></tr>';
  }
}

const dates = DATA.map(d => d.date);
const minD = dates[0], maxD = dates[dates.length - 1];
el('price').textContent = PRICE;
el('alldata').textContent = minD + ' ~ ' + maxD;
el('from').min = minD; el('from').max = maxD;
el('to').min = minD;   el('to').max = maxD;

// 注意：不能用 toISOString()。本地午夜（UTC+8）转成 UTC 会变成前一天 16:00，
// 再 slice(0,10) 就整体差一天——"今天"按钮会显示成 2 天。
function fmtDate(d) {
  return d.getFullYear() + '-' +
         String(d.getMonth() + 1).padStart(2, '0') + '-' +
         String(d.getDate()).padStart(2, '0');
}
function addDays(dateStr, n) {
  const parts = dateStr.split('-').map(Number);
  const d = new Date(parts[0], parts[1] - 1, parts[2]);   // 本地时区构造
  d.setDate(d.getDate() + n);
  return fmtDate(d);
}

function setRange(days) {
  let from = addDays(maxD, -(days - 1));
  if (from < minD) { from = minD; }
  el('from').value = from;
  el('to').value = maxD;
  render(from, maxD);
}

document.querySelectorAll('.range button').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.range button').forEach(b => b.classList.remove('on'));
    btn.classList.add('on');
    setRange(parseInt(btn.dataset.range, 10));
  });
});

el('from').addEventListener('change', () => {
  document.querySelectorAll('.range button').forEach(b => b.classList.remove('on'));
  const f = el('from').value || minD;
  const t = el('to').value || maxD;
  if (f > t) { el('from').value = t; render(t, t); return; }
  render(f, t);
});
el('to').addEventListener('change', () => {
  document.querySelectorAll('.range button').forEach(b => b.classList.remove('on'));
  const f = el('from').value || minD;
  const t = el('to').value || maxD;
  if (t < f) { el('to').value = f; render(f, f); return; }
  render(f, t);
});

setRange(7);
</script>
</body>
</html>
'@

# ---------- 注入数据 ----------
$html = $html.Replace('__DATA__', $json)
$html = $html.Replace('__PRICE__', $PRICE.ToString($Inv))

[System.IO.File]::WriteAllText($OutFile, $html, (New-Object System.Text.UTF8Encoding($false)))

# ---------- 终端摘要 ----------
$sumWall = 0.0
foreach ($x in $dayList) { $sumWall += $x.wall }
Write-Host ''
Write-Host ('报告已生成：' + $OutFile) -ForegroundColor Green
Write-Host ('  收录 {0} 天：{1} ～ {2}' -f $dayList.Count, $minDate, $maxDate)
Write-Host ('  总电量 {0:N2} 度    电费 {1:N2} 元' -f ($sumWall/1000.0), ($sumWall/1000.0*$PRICE))
Write-Host '  页面内可切换：今天 / 3 天 / 7 天 / 14 天 / 30 天 / 自定义日期'

if ($Open) { Start-Process -FilePath $OutFile }
