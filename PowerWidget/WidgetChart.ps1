#requires -Version 5.1
# WidgetChart.ps1 —— 用电小部件的图表几何层
#
# 本文件是纯函数集合：不引用 WPF、不做任何 I/O、不产生副作用。
# 被 dot-source 引入时只定义函数，不向管道输出任何对象。
# 所有坐标以“绘图区域左上角为原点、Y 轴向下”的屏幕坐标表示。

# ---------------------------------------------------------------------------
# 功能：把 24 个小时的瓦时数组算成 24 根柱子的矩形几何。
# 参数：-Hourly      长度 24 的瓦时数组（不足或为空按 0 处理）
#       -Width       绘图区总宽度（像素），24 根柱子的总宽恰好等于它
#       -Height      绘图区总高度（像素），也是最大柱高
#       -MaxValue    归一化用的最大值；<=0 或非法时按 1 处理
#       -CurrentHour 当前小时（0-23），命中的那根柱子 IsCurrent=$true
# 返回：24 个对象（Hour/X/Y/W/H/IsCurrent/Value）
# ---------------------------------------------------------------------------
function Get-HourlyBars {
    param(
        [double[]]$Hourly,
        [double]$Width,
        [double]$Height,
        [double]$MaxValue,
        [int]$CurrentHour
    )

    $count = 24

    # ---- 宽度与柱宽：柱子之间固定留 1px 间隙 ----
    $gap = 1.0
    $barW = 0.0
    $totalW = $Width
    # 宽度非法（NaN / 无穷 / 负数）时退化为 0 宽，保证不抛异常、不出 NaN
    if ([double]::IsNaN($totalW) -or [double]::IsInfinity($totalW) -or $totalW -lt 0) {
        $totalW = 0.0
    }

    if ($totalW -gt 0) {
        $barW = ($totalW - ($count - 1) * $gap) / $count
        # 宽度太窄、放不下 23px 间隙时，取消间隙并等分，避免出现负柱宽
        if ($barW -le 0) {
            $gap = 0.0
            $barW = $totalW / $count
        }
    }
    else {
        $gap = 0.0
        $barW = 0.0
    }

    # ---- 归一化基准：非法或非正数一律按 1 ----
    $max = $MaxValue
    if ([double]::IsNaN($max) -or [double]::IsInfinity($max) -or $max -le 0) {
        $max = 1.0
    }

    # ---- 可用高度：非法值按 0 ----
    $fullH = $Height
    if ([double]::IsNaN($fullH) -or [double]::IsInfinity($fullH) -or $fullH -lt 0) {
        $fullH = 0.0
    }

    # ---- 整理输入值：缺列 / NaN / 负数统统按 0 ----
    $vals = New-Object 'System.Double[]' $count
    for ($i = 0; $i -lt $count; $i++) {
        $vals[$i] = 0.0
        if ($null -ne $Hourly -and $i -lt $Hourly.Length) {
            $v = $Hourly[$i]
            if (-not [double]::IsNaN($v) -and -not [double]::IsInfinity($v) -and $v -gt 0) {
                $vals[$i] = $v
            }
        }
    }

    # ---- 逐根生成柱子 ----
    $bars = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $count; $i++) {
        $x = $i * ($barW + $gap)
        # 最后一根用右边界回推，保证整体右边缘严格等于 Width
        if ($i -eq $count - 1) {
            $x = $totalW - $barW
        }

        $h = 0.0
        if ($fullH -gt 0 -and $vals[$i] -gt 0) {
            $h = $fullH * $vals[$i] / $max
            if ([double]::IsNaN($h) -or [double]::IsInfinity($h)) {
                $h = 0.0
            }
            if ($h -gt $fullH) {
                $h = $fullH
            }
            if ($h -lt 0) {
                $h = 0.0
            }
        }

        $y = $fullH - $h
        if ($y -lt 0) {
            $y = 0.0
        }

        $isCurrent = $false
        if ($i -eq $CurrentHour) {
            $isCurrent = $true
        }

        $null = $bars.Add([pscustomobject]@{
            Hour      = [int]$i
            X         = [double]$x
            Y         = [double]$y
            W         = [double]$barW
            H         = [double]$h
            IsCurrent = [bool]$isCurrent
            Value     = [double]$vals[$i]
        })
    }

    return $bars.ToArray()
}

# ---------------------------------------------------------------------------
# 功能：把功率格式化成界面上显示的字符串。
# 规则：绝对值 < 10 W 保留 2 位；10-100 W 保留 1 位；>= 100 W 保留 0 位。
#       -Decimals 只在调用方显式传入时覆盖上述规则。
# 始终使用 InvariantCulture（小数点固定为“.”，不受系统区域设置影响）。
# 非法数值（NaN / 无穷）返回 '--'。
# ---------------------------------------------------------------------------
function Format-Power {
    param(
        [double]$Watts,
        [int]$Decimals = 1
    )

    if ([double]::IsNaN($Watts) -or [double]::IsInfinity($Watts)) {
        return '--'
    }

    $mag = [math]::Abs($Watts)

    $digits = 0
    if ($mag -lt 10) {
        $digits = 2
    }
    elseif ($mag -lt 100) {
        $digits = 1
    }
    else {
        $digits = 0
    }

    # 显式传入 -Decimals 时以调用方为准
    if ($PSBoundParameters.ContainsKey('Decimals')) {
        $digits = $Decimals
    }

    if ($digits -lt 0) {
        $digits = 0
    }
    if ($digits -gt 6) {
        $digits = 6
    }

    $fmt = 'F' + $digits
    return $Watts.ToString($fmt, [System.Globalization.CultureInfo]::InvariantCulture)
}

# ---------------------------------------------------------------------------
# 功能：按整机功率给出负载颜色（#AARRGGBB）。
# 规则：< 12 W 绿色（轻载）；< 25 W 蓝色（常规）；< 40 W 琥珀（偏重）；>= 40 W 红色（重载）。
# NaN 视为未知，按常规蓝色处理。
# ---------------------------------------------------------------------------
function Get-LoadColor {
    param(
        [double]$Watts
    )

    if ([double]::IsNaN($Watts) -or [double]::IsInfinity($Watts)) {
        return '#FF60A5FA'
    }
    if ($Watts -lt 12) {
        return '#FF4ADE80'
    }
    if ($Watts -lt 25) {
        return '#FF60A5FA'
    }
    if ($Watts -lt 40) {
        return '#FFFBBF24'
    }
    return '#FFF87171'
}
