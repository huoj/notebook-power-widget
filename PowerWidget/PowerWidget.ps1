#requires -Version 5.1
<#
.SYNOPSIS
    Windows 11 桌面用电小部件。

.DESCRIPTION
    无边框、半透明、可拖动的常驻小窗，每 2 秒从 PowerMeter 的 CSV 读取一次数据，
    显示实时功率、今日用电量、电费、24 小时柱状图和电池状态。

    数据来源：..\PowerMeter\data\power-YYYYMMDD.csv（由 PowerLog.ps1 每秒写入）
    依赖模块：PowerData.ps1（数据层）、WidgetChart.ps1（图表几何层）

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File .\PowerWidget.ps1
#>
[CmdletBinding()]
param(
    [string]$DataDir = '',
    [double]$Price = 0.5583,
    [int]$IntervalMs = 2000,
    [switch]$NoTopmost
)

$ErrorActionPreference = 'Stop'

# ---- 路径解析：$PSScriptRoot 在 -File 启动时可能为空，三级兜底 ----
$base = $PSScriptRoot
if ([string]::IsNullOrEmpty($base)) { $base = Split-Path -Parent $MyInvocation.MyCommand.Path }
if ([string]::IsNullOrEmpty($base)) { $base = (Get-Location).Path }

if ([string]::IsNullOrEmpty($DataDir)) {
    $DataDir = Join-Path (Split-Path -Parent $base) 'PowerMeter\data'
}

# ---- 单实例保护 ----
# 注意：上一个实例异常退出会留下 abandoned mutex，此时 WaitOne 抛
# AbandonedMutexException，但锁其实已经被本进程拿到，必须按成功处理，
# 否则会表现为“启动后瞬间静默退出”。
$mutex = New-Object System.Threading.Mutex($false, 'Local\PowerWidgetSingleInstance')
try {
    $hasLock = $mutex.WaitOne(0)
}
catch [System.Threading.AbandonedMutexException] {
    $hasLock = $true
}
if (-not $hasLock) {
    Write-Host '用电小部件已在运行，本次退出。'
    $mutex.Dispose()
    return
}

$script:ErrLog = Join-Path $base 'PowerWidget.error.log'
function Write-ErrLog([string]$where, [object]$ex) {
    try {
        $line = ('[{0}] {1}: {2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $where, $ex)
        Add-Content -LiteralPath $script:ErrLog -Value $line -Encoding UTF8
    } catch { }
}

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

# ---- 载入并行开发的模块 ----
. (Join-Path $base 'PowerData.ps1')
. (Join-Path $base 'WidgetChart.ps1')
. (Join-Path $base 'PowerTop.ps1')

$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$brushConverter = New-Object System.Windows.Media.BrushConverter

function Brush([string]$hex) {
    return $brushConverter.ConvertFromString($hex)
}

$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="用电小部件" Width="330" Height="292"
        WindowStyle="None" AllowsTransparency="True" Background="Transparent"
        ResizeMode="NoResize" ShowInTaskbar="False" Topmost="True"
        WindowStartupLocation="Manual" SnapsToDevicePixels="True"
        TextOptions.TextFormattingMode="Display">
  <Border x:Name="Root" CornerRadius="16" Background="#F2161A22"
          BorderBrush="#26FFFFFF" BorderThickness="1">
    <Border.ContextMenu>
      <ContextMenu>
        <MenuItem x:Name="MenuTop" Header="取消置顶" />
        <MenuItem x:Name="MenuDock" Header="关闭贴边自动隐藏" />
        <MenuItem x:Name="MenuRefresh" Header="立即刷新" />
        <Separator />
        <MenuItem x:Name="MenuReport" Header="打开用电报告" />
        <MenuItem x:Name="MenuExit" Header="退出" />
      </ContextMenu>
    </Border.ContextMenu>
    <Grid Margin="16,12,16,12">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto" />
        <RowDefinition Height="Auto" />
        <RowDefinition Height="Auto" />
        <RowDefinition Height="*" />
        <RowDefinition Height="Auto" />
        <RowDefinition Height="Auto" />
      </Grid.RowDefinitions>

      <!-- 顶部：状态点 + 标题 + 时间 -->
      <DockPanel Grid.Row="0" LastChildFill="False">
        <Ellipse x:Name="Dot" DockPanel.Dock="Left" Width="7" Height="7"
                 Fill="#FF4ADE80" VerticalAlignment="Center" />
        <TextBlock x:Name="TxtTitle" DockPanel.Dock="Left" Text="用电 · 插座侧" Margin="7,0,0,0"
                   FontFamily="Microsoft YaHei UI" FontSize="11"
                   Foreground="#99FFFFFF" VerticalAlignment="Center" />
        <TextBlock x:Name="TxtClock" DockPanel.Dock="Right" Text="--:--:--"
                   FontFamily="Consolas" FontSize="11"
                   Foreground="#66FFFFFF" VerticalAlignment="Center" />
      </DockPanel>

      <!-- 主数字 -->
      <StackPanel Grid.Row="1" Orientation="Horizontal" Margin="0,6,0,0">
        <TextBlock x:Name="TxtPower" Text="--" FontFamily="Segoe UI Semibold"
                   FontSize="38" Foreground="#FF60A5FA" VerticalAlignment="Bottom" />
        <TextBlock x:Name="TxtUnit" Text="W" FontFamily="Segoe UI" FontSize="14"
                   Foreground="#80FFFFFF" Margin="5,0,0,5" VerticalAlignment="Bottom" />
        <Border x:Name="Badge" CornerRadius="7" Background="#1AFFFFFF"
                Padding="7,2,7,2" Margin="10,0,0,7" VerticalAlignment="Bottom">
          <TextBlock x:Name="TxtBadge" Text="等待" FontFamily="Microsoft YaHei UI"
                     FontSize="10" Foreground="#B3FFFFFF" />
        </Border>
      </StackPanel>

      <!-- 今日汇总 -->
      <TextBlock x:Name="TxtToday" Grid.Row="2" Text="读取中…" Margin="0,2,0,0"
                 FontFamily="Microsoft YaHei UI" FontSize="11.5"
                 Foreground="#B3FFFFFF" />

      <!-- 24 小时柱状图 -->
      <Canvas x:Name="ChartCanvas" Grid.Row="3" Height="46"
              Margin="0,10,0,6" ClipToBounds="True" />

      <!-- 耗电 TOP3：按 CPU+GPU 负荷归因 -->
      <StackPanel Grid.Row="4" Margin="0,0,0,4">
        <TextBlock Text="耗电 TOP3" FontFamily="Microsoft YaHei UI" FontSize="9.5"
                   Foreground="#59FFFFFF" Margin="0,0,0,2" />
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
          </Grid.RowDefinitions>
          <DockPanel Grid.Row="0" Margin="0,1,0,1" LastChildFill="False">
            <TextBlock x:Name="TxtTop1" DockPanel.Dock="Left" Text="1  —"
                       FontFamily="Microsoft YaHei UI" FontSize="10.5"
                       Foreground="#B3FFFFFF" TextTrimming="CharacterEllipsis" Width="232" />
            <TextBlock x:Name="TxtTop1v" DockPanel.Dock="Right" Text=""
                       FontFamily="Consolas" FontSize="10" Foreground="#80FFFFFF" />
          </DockPanel>
          <DockPanel Grid.Row="1" Margin="0,1,0,1" LastChildFill="False">
            <TextBlock x:Name="TxtTop2" DockPanel.Dock="Left" Text="2  —"
                       FontFamily="Microsoft YaHei UI" FontSize="10.5"
                       Foreground="#B3FFFFFF" TextTrimming="CharacterEllipsis" Width="232" />
            <TextBlock x:Name="TxtTop2v" DockPanel.Dock="Right" Text=""
                       FontFamily="Consolas" FontSize="10" Foreground="#80FFFFFF" />
          </DockPanel>
          <DockPanel Grid.Row="2" Margin="0,1,0,1" LastChildFill="False">
            <TextBlock x:Name="TxtTop3" DockPanel.Dock="Left" Text="3  —"
                       FontFamily="Microsoft YaHei UI" FontSize="10.5"
                       Foreground="#B3FFFFFF" TextTrimming="CharacterEllipsis" Width="232" />
            <TextBlock x:Name="TxtTop3v" DockPanel.Dock="Right" Text=""
                       FontFamily="Consolas" FontSize="10" Foreground="#80FFFFFF" />
          </DockPanel>
        </Grid>
      </StackPanel>

      <!-- 底部 -->
      <TextBlock x:Name="TxtFooter" Grid.Row="5" Text="—"
                 FontFamily="Microsoft YaHei UI" FontSize="10.5"
                 Foreground="#70FFFFFF" />
    </Grid>
  </Border>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader ([xml]$xaml)
$win = [Windows.Markup.XamlReader]::Load($reader)

# ---- 取出命名控件 ----
$Root      = $win.FindName('Root')
$Dot       = $win.FindName('Dot')
$TxtTitle  = $win.FindName('TxtTitle')
$TxtClock  = $win.FindName('TxtClock')
$TxtPower  = $win.FindName('TxtPower')
$TxtUnit   = $win.FindName('TxtUnit')
$TxtBadge  = $win.FindName('TxtBadge')
$Badge     = $win.FindName('Badge')
$TxtToday  = $win.FindName('TxtToday')
$Canvas    = $win.FindName('ChartCanvas')
$TxtFooter = $win.FindName('TxtFooter')
$TopNames = @($win.FindName('TxtTop1'), $win.FindName('TxtTop2'), $win.FindName('TxtTop3'))
$TopVals  = @($win.FindName('TxtTop1v'), $win.FindName('TxtTop2v'), $win.FindName('TxtTop3v'))
$MenuTop   = $win.FindName('MenuTop')
$MenuDock  = $win.FindName('MenuDock')
$MenuRefresh = $win.FindName('MenuRefresh')
$MenuReport  = $win.FindName('MenuReport')
$MenuExit    = $win.FindName('MenuExit')

# ---- 收起后显示的小圆圈 ----
# 窗口整个滑出屏幕后，靠这个小圆圈标示位置并显示当前功率；点它或鼠标移上去就展开。
$badgeXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="用电小部件·收起" Width="64" Height="64" WindowStyle="None" AllowsTransparency="True"
        Background="Transparent" ResizeMode="NoResize" ShowInTaskbar="False"
        Topmost="True" ShowActivated="False" WindowStartupLocation="Manual"
        SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Display">
  <Grid>
    <Ellipse x:Name="Ring" Fill="#F2161A22" Stroke="#40FFFFFF" StrokeThickness="1.2" />
    <StackPanel VerticalAlignment="Center" HorizontalAlignment="Center">
      <TextBlock x:Name="Val" Text="--" FontFamily="Segoe UI Semibold" FontSize="17"
                 Foreground="#FF60A5FA" HorizontalAlignment="Center" />
      <TextBlock Text="W" FontFamily="Segoe UI" FontSize="9" Foreground="#80FFFFFF"
                 HorizontalAlignment="Center" Margin="0,-4,0,0" />
    </StackPanel>
  </Grid>
</Window>
'@
$badge = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$badgeXaml)))
$BadgeRing = $badge.FindName('Ring')
$BadgeVal  = $badge.FindName('Val')
$BadgeSize = 64

function Set-BadgePosition([string]$edge) {
    $wa = [System.Windows.SystemParameters]::WorkArea
    $half = $BadgeSize / 2.0
    $l = ($win.Left + $win.Width / 2.0) - $half
    $t = ($win.Top + $win.Height / 2.0) - $half
    if ($edge -eq 'right')  { $l = $wa.Right - $BadgeSize }
    if ($edge -eq 'left')   { $l = $wa.Left }
    if ($edge -eq 'top')    { $t = $wa.Top }
    if ($edge -eq 'bottom') { $t = $wa.Bottom - $BadgeSize }
    # 沿边滑动时保持在可见范围内
    if ($l -lt $wa.Left) { $l = $wa.Left }
    if ($l -gt ($wa.Right - $BadgeSize)) { $l = $wa.Right - $BadgeSize }
    if ($t -lt $wa.Top) { $t = $wa.Top }
    if ($t -gt ($wa.Bottom - $BadgeSize)) { $t = $wa.Bottom - $BadgeSize }
    $badge.Left = $l
    $badge.Top  = $t
}

function Show-Badge {
    try {
        if (-not $badge.IsVisible) {
            Set-BadgePosition $script:DockEdge
            $badge.Show()
        }
    } catch { }
}

function Hide-Badge {
    try { if ($badge.IsVisible) { $badge.Hide() } } catch { }
}

function Show-MainWindow {
    if ($script:DockEdge -eq 'none') { return }
    Hide-Badge
    $pos = Get-DockTarget $script:DockEdge $false
    Move-WindowTo $pos.Left $pos.Top
    $script:IsHidden = $false
}

$badge.Add_MouseEnter({ Show-MainWindow })
$badge.Add_MouseLeftButtonDown({ Show-MainWindow })

# ---- 窗口位置：右下角 ----
# 初始留 60px：必须大于下面的 SnapPx(30)，否则窗口一启动就落在"吸附范围"内，
# 任何一次误触发都会立刻把它吸到边上并收起。
$work = [System.Windows.SystemParameters]::WorkArea
$win.Left = $work.Right - $win.Width - 60
$win.Top  = $work.Bottom - $win.Height - 60

# ---- 屏幕物理边界（DIP）----
# 判定"碰到边缘"必须用物理屏幕边界，不能用 WorkArea：任务栏占掉的那 48 DIP
# 会让"拖到屏幕最底部"离 WorkArea.Bottom 还差 48px，永远达不到吸附阈值。
# 但收起后的落点仍要贴 WorkArea，否则会藏到任务栏后面点不到。
Add-Type -AssemblyName System.Windows.Forms
$script:ScreenDip = $null
try {
    $sc  = [System.Windows.Forms.Screen]::PrimaryScreen
    $wa0 = [System.Windows.SystemParameters]::WorkArea
    # DPI 缩放 = 工作区物理高度 / 工作区 DIP 高度（两者都排除任务栏，比值最稳）
    $dpi = 1.0
    if ($wa0.Height -gt 0) { $dpi = $sc.WorkingArea.Height / $wa0.Height }
    if ($dpi -le 0.1) { $dpi = 1.0 }
    $script:ScreenDip = @{
        Left   = $sc.Bounds.Left / $dpi
        Top    = $sc.Bounds.Top / $dpi
        Right  = $sc.Bounds.Right / $dpi
        Bottom = $sc.Bounds.Bottom / $dpi
        Dpi    = $dpi
    }
} catch {
    $script:ScreenDip = @{ Left = $work.Left; Top = $work.Top; Right = $work.Right; Bottom = $work.Bottom; Dpi = 1.0 }
}


# ---- 贴边自动隐藏 ----
# 行为：拖动松手时若窗口边缘贴近屏幕边缘，就吸附并自动滑出去，只留 $PeekPx 宽的
# 一条窄边；鼠标移进那条窄边再滑回来，移开一会儿又自动收起。
$script:PeekPx    = 6      # 收起后留在屏幕内的宽度（像素），太小会不好点中
$script:SnapPx    = 30     # 距离屏幕边缘多少像素内算"碰到边缘"
$script:DockEdge  = 'none' # none / left / right / top / bottom
$script:IsHidden  = $false
$script:Hovered   = $false
$script:MenuOpen  = $false
$script:DockEnabled = $true

$script:AnimTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:AnimTimer.Interval = [TimeSpan]::FromMilliseconds(12)
$script:AnimTarget = $null
$script:AnimTimer.Add_Tick({
    if ($null -eq $script:AnimTarget) { $script:AnimTimer.Stop(); return }
    $tl = [double]$script:AnimTarget.Left
    $tt = [double]$script:AnimTarget.Top
    $dx = $tl - $win.Left
    $dy = $tt - $win.Top
    if ([math]::Abs($dx) -lt 0.7 -and [math]::Abs($dy) -lt 0.7) {
        $win.Left = $tl
        $win.Top  = $tt
        $script:AnimTarget = $null
        $script:AnimTimer.Stop()
        return
    }
    # 指数逼近，视觉上接近缓出
    $win.Left = $win.Left + $dx * 0.38
    $win.Top  = $win.Top  + $dy * 0.38
})

$script:HideTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:HideTimer.Interval = [TimeSpan]::FromMilliseconds(650)
$script:HideTimer.Add_Tick({
    $script:HideTimer.Stop()
    if ($script:Hovered) { return }
    if ($script:MenuOpen) { return }
    if ($script:DockEdge -eq 'none' -or $script:IsHidden) { return }
    # 先亮出小圆圈，再让窗口滑出去——这样即使滑动出问题，入口也不会丢
    Show-Badge
    $pos = Get-DockTarget $script:DockEdge $true
    Move-WindowTo $pos.Left $pos.Top
    $script:IsHidden = $true
})

function Move-WindowTo([double]$toLeft, [double]$toTop) {
    $script:AnimTarget = @{ Left = $toLeft; Top = $toTop }
    if (-not $script:AnimTimer.IsEnabled) { $script:AnimTimer.Start() }
}

# 拖动结束后判定贴到哪条边
# 判定基准是"物理屏幕边界"（$script:ScreenDip），不是 WorkArea：
# 底边有任务栏时 WorkArea 比屏幕高 48px，用 WorkArea 判定会导致拖到屏幕最底部
# 却离阈值还差 48px，永远吸不上——这正是之前"底边不吸附"的原因。
function Get-DockedEdge {
    $sc = $script:ScreenDip
    $l = $win.Left
    $t = $win.Top
    $r = $l + $win.Width
    $b = $t + $win.Height

    $dl = [math]::Abs($l - $sc.Left)
    $dr = [math]::Abs($sc.Right - $r)
    $dt = [math]::Abs($t - $sc.Top)
    $db = [math]::Abs($sc.Bottom - $b)

    $best  = 'none'
    $bestD = $script:SnapPx + 1.0
    if ($dl -lt $bestD) { $best = 'left';   $bestD = $dl }
    if ($dr -lt $bestD) { $best = 'right';  $bestD = $dr }
    if ($dt -lt $bestD) { $best = 'top';    $bestD = $dt }
    if ($db -lt $bestD) { $best = 'bottom'; $bestD = $db }

    if ($bestD -le $script:SnapPx) { return $best }
    return 'none'
}

# 目标位置：$hidden = $true 时完全滑出屏幕（由小圆圈标示位置）
function Get-DockTarget([string]$edge, [bool]$hidden) {
    $wa = [System.Windows.SystemParameters]::WorkArea
    $l = $win.Left
    $t = $win.Top
    # 展开位置贴 WorkArea（避开任务栏）；收起位置贴物理屏幕边，
    # 否则窗口会有一部分压在任务栏上（贴底时尤其明显）。
    $sc = $script:ScreenDip
    if ($edge -eq 'left') {
        if ($hidden) { $l = $sc.Left - $win.Width } else { $l = $wa.Left }
    }
    elseif ($edge -eq 'right') {
        if ($hidden) { $l = $sc.Right } else { $l = $wa.Right - $win.Width }
    }
    elseif ($edge -eq 'top') {
        if ($hidden) { $t = $sc.Top - $win.Height } else { $t = $wa.Top }
    }
    elseif ($edge -eq 'bottom') {
        if ($hidden) { $t = $sc.Bottom } else { $t = $wa.Bottom - $win.Height }
    }
    return @{ Left = $l; Top = $t }
}

# 拖动松开后调用
function Update-DockAfterDrag {
    $edge = Get-DockedEdge
    $script:DockEdge = $edge
    if ($edge -eq 'none') {
        # 离开边缘：取消贴边状态，不再自动收起
        $script:IsHidden = $false
        $script:HideTimer.Stop()
        return
    }
    # 先吸附到完全贴合的位置，再延时收起（留一点时间让用户看到它贴住了）
    $pos = Get-DockTarget $edge $false
    Move-WindowTo $pos.Left $pos.Top
    $script:IsHidden = $false
    $script:HideTimer.Stop()
    $script:HideTimer.Start()
}

$win.Add_MouseEnter({
    $script:Hovered = $true
    $script:HideTimer.Stop()
    if ($script:DockEdge -ne 'none' -and $script:IsHidden) { Show-MainWindow }
})

$win.Add_MouseLeave({
    $script:Hovered = $false
    if ($script:DockEdge -ne 'none' -and -not $script:IsHidden) {
        $script:HideTimer.Start()
    }
})

# ---- 预览：先建 24 根柱子，之后只更新几何 ----
# 注意：PowerShell 变量名不区分大小写。这里原本叫 $BARS，被下面
# $bars = Get-HourlyBars 覆盖成数组，导致 $i -lt $BARS 报类型错误。
# 现在常量用 $BarCount、几何结果用 $geom，两者不会再撞名。
$BarCount = 24
$CHART_W = 298
$CHART_H = 46
$barRects = New-Object 'System.Windows.Shapes.Rectangle[]' $BarCount
for ($i = 0; $i -lt $BarCount; $i++) {
    $r = New-Object System.Windows.Shapes.Rectangle
    $r.RadiusX = 1.5
    $r.RadiusY = 1.5
    $r.Fill = Brush '#14FFFFFF'
    $r.Width = 10
    $r.Height = 1
    [void]$Canvas.Children.Add($r)
    $barRects[$i] = $r
}

$script:LastSnapshot = $null
$script:TopRows = @()
$script:TopTick = -9999
$script:Tick = 0
$script:LastReviveTry = [DateTime]::MinValue
$script:ReviveNote = ''

# 打开图形化报告：调用 Report-Graphical.ps1 生成 HTML 并用默认浏览器打开
function Open-PowerReport {
    $rep = Join-Path $base 'Report-Graphical.ps1'
    if (Test-Path -LiteralPath $rep) {
        try {
            Start-Process -FilePath 'powershell.exe' `
                          -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File',('"' + $rep + '"'),'-Days','30','-Open' `
                          -WindowStyle Hidden
            return
        } catch { }
    }
    # 退回旧的文字报告
    $cmd = Join-Path (Split-Path -Parent $base) 'PowerMeter\查看用电.cmd'
    if (Test-Path -LiteralPath $cmd) { Start-Process -FilePath $cmd }
}

# 采集器看护：它可能因为休眠、崩溃、被杀而停掉，而小部件只会显示「无数据」，
# 永远等不回来。这里检测到它不在就跑启动器把它拉起来（最多每 60 秒试一次，
# 避免采集器自身启动失败时被疯狂重启）。
function Start-CollectorIfNeeded {
    if (((Get-Date) - $script:LastReviveTry).TotalSeconds -lt 60) { return }
    $script:LastReviveTry = Get-Date

    # 先确认确实没有在跑（排除误判导致的重复启动）
    $alive = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue |
               Where-Object { $_.CommandLine -like '*-File*PowerLog.ps1*' })
    if ($alive.Count -gt 0) { return }

    $vbs = Join-Path ([Environment]::GetFolderPath('Startup')) 'NotebookPowerLog.vbs'
    if (-not (Test-Path -LiteralPath $vbs)) {
        $alt = Join-Path (Split-Path -Parent $base) 'PowerMeter\start-hidden.vbs'
        if (Test-Path -LiteralPath $alt) { $vbs = $alt }
        else {
            Write-ErrLog 'Revive' '找不到采集器启动器，无法自动恢复'
            return
        }
    }

    try {
        Start-Process -FilePath 'wscript.exe' -ArgumentList ('"{0}"' -f $vbs) -ErrorAction Stop
        $script:ReviveNote = '已自动重启采集器'
        Write-ErrLog 'Revive' ('已通过启动器拉起采集器: ' + $vbs)
    }
    catch {
        Write-ErrLog 'Revive' ('启动采集器失败: ' + $_.Exception.Message)
    }
}

# 耗电 TOP3 面板：单次查询约 400 ms（GPU 枚举是大头），
# 所以每 5 次刷新（约 10 秒）才算一次，其余时候复用上次结果。
function Update-TopPanel {
    $script:Tick++
    if (($script:Tick - $script:TopTick) -ge 5) {
        try {
            # 排除小部件自身：它刷新的瞬间会产生负载，排进榜单会误导
            $script:TopRows = @(Get-TopPowerProcesses -Count 3 -MinScore 0.3 -ExcludePid @([int]$PID))
        }
        catch {
            Write-ErrLog 'TopPanel' $_.Exception.Message
        }
        $script:TopTick = $script:Tick
    }

    for ($i = 0; $i -lt 3; $i++) {
        if ($i -lt $script:TopRows.Count) {
            $r = $script:TopRows[$i]
            $nm = [string]$r.Name
            if ($nm.Length -gt 24) { $nm = $nm.Substring(0, 24) }
            $TopNames[$i].Text = ('{0}  {1}' -f ($i + 1), $nm)
            $TopVals[$i].Text = ('{0:F1}%' -f $r.Score)
        }
        else {
            $TopNames[$i].Text = ('{0}  —' -f ($i + 1))
            $TopVals[$i].Text = ''
        }
    }

    if ($script:TopRows.Count -eq 0 -and $script:Tick -lt 3) {
        $TopNames[0].Text = '1  测量中…'
    }
}

function Update-Widget {
  try {
    Update-WidgetCore
  }
  catch {
    Write-ErrLog 'Update-Widget' ($_.Exception.Message + "`n  位置: " + $_.InvocationInfo.PositionMessage + "`n  堆栈: " + $_.ScriptStackTrace)
  }
  try {
    Update-TopPanel
  }
  catch {
    Write-ErrLog 'Update-TopPanel' $_.Exception.Message
  }
}

function Update-WidgetCore {
    $nowHour = (Get-Date).Hour

    try {
        $s = Get-PowerSnapshot -DataDir $DataDir -Price $Price
    }
    catch {
        $TxtPower.Text = '--'
        $TxtPower.Foreground = Brush '#FF6B7280'
        $TxtBadge.Text = '异常'
        $TxtToday.Text = '读取失败'
        $TxtFooter.Text = $_.Exception.Message
        $Dot.Fill = Brush '#FFF87171'
        return
    }

    $script:LastSnapshot = $s

    if (-not $s.Ok) {
        # 没有数据几乎总是因为采集器停了，先尝试把它拉起来
        $script:ReviveNote = ''
        Start-CollectorIfNeeded

        $TxtPower.Text = '--'
        $TxtPower.Foreground = Brush '#FF6B7280'
        $TxtBadge.Text = '无数据'
        $TxtToday.Text = $s.Error
        if ($script:ReviveNote -ne '') {
            $TxtFooter.Text = $script:ReviveNote + '，几秒后自动恢复'
            $Dot.Fill = Brush '#FFFBBF24'
        }
        else {
            $TxtFooter.Text = '采集器已停止，正在尝试恢复…'
            $Dot.Fill = Brush '#FFF87171'
        }
        $TxtClock.Text = (Get-Date).ToString('HH:mm:ss', $Inv)
        for ($i = 0; $i -lt $BarCount; $i++) { $barRects[$i].Height = 1; $barRects[$i].Fill = Brush '#14FFFFFF' }
        try {
            $BadgeVal.Text = '--'
            $BadgeVal.Foreground = Brush '#FF6B7280'
        } catch { }
        return
    }

    # 主数字：显示插座侧功率，和智能插座同口径
    $showW = $s.WallW
    if ($showW -le 0) { $showW = $s.CurrentW }
    $TxtPower.Text = Format-Power $showW
    $TxtPower.Foreground = Brush (Get-LoadColor $showW)

    # 收起时的小圆圈同步显示整数瓦数
    try {
        $BadgeVal.Text = (Format-Power $showW -Decimals 0)
        $BadgeVal.Foreground = Brush (Get-LoadColor $showW)
    } catch { }

    switch ($s.Quality) {
        'measured' { $TxtBadge.Text = '实测' }
        'modeled'  { $TxtBadge.Text = '推算' }
        'hold'     { $TxtBadge.Text = '待机' }
        default    { $TxtBadge.Text = '—' }
    }

    # 标题随电源状态变：拔电时不存在"插座侧"，那个数是电池放电功率
    if ($s.Source -eq 'battery') { $TxtTitle.Text = '用电 · 电池放电' }
    else { $TxtTitle.Text = '用电 · 插座侧' }

    # 今日：墙插口径（与智能插座/电费一致）与整机口径（电脑实际消耗，含电池放电）分开显示。
    # 早先只显示墙插口径，拔电后数字不再增长，容易被误认为"统计坏了"。
    $TxtToday.Text = ('今日墙插 {0:F3} 度 · ¥{1:F2} · 电池 {2}%' -f $s.PlugKwh, $s.CostYuan, $s.BatteryPct)

    # 采集器状态
    if ($s.CollectorAlive) {
        $Dot.Fill = Brush '#FF4ADE80'
        $TxtFooter.Text = ('CPU {0:F0}% · GPU {1:F0}% · 整机 {2:F3} 度' -f $s.CpuPct, $s.GpuPct, $s.TodayKwh)
    }
    else {
        # 文件还在但已经停更：同样尝试恢复采集器
        $script:ReviveNote = ''
        Start-CollectorIfNeeded
        $Dot.Fill = Brush '#FFFBBF24'
        $TxtFooter.Text = ('CPU {0:F0}% · GPU {1:F0}% · 数据已停 {2:F0}s' -f $s.CpuPct, $s.GpuPct, [math]::Max(0, $s.AgeSeconds))
    }

    $TxtClock.Text = $s.UpdatedAt

    # 柱状图（几何结果存 $geom，避免和常量 $BarCount 撞名）
    $geom = Get-HourlyBars -Hourly $s.Hourly -Width $CHART_W -Height $CHART_H `
                           -MaxValue $s.HourlyMax -CurrentHour $nowHour
    for ($i = 0; $i -lt $BarCount; $i++) {
        $b = $geom[$i]
        $rect = $barRects[$i]
        $rect.Width = [math]::Max(1.0, $b.W)
        [System.Windows.Controls.Canvas]::SetLeft($rect, $b.X)
        if ($b.Value -le 0) {
            $rect.Height = 1.5
            [System.Windows.Controls.Canvas]::SetTop($rect, $CHART_H - 1.5)
            $rect.Fill = Brush '#14FFFFFF'
        }
        else {
            $h = [math]::Max(2.0, $b.H)
            $rect.Height = $h
            [System.Windows.Controls.Canvas]::SetTop($rect, $CHART_H - $h)
            if ($b.IsCurrent) { $rect.Fill = Brush '#FF7DD3FC' }
            else { $rect.Fill = Brush '#B338BDF8' }
        }
    }
}

# ---- 右键菜单 ----
$MenuExit.Add_Click({ $win.Close() })

$MenuRefresh.Add_Click({
    Update-Widget
})

$MenuReport.Add_Click({ Open-PowerReport })

$MenuDock.Add_Click({
    $script:DockEnabled = -not $script:DockEnabled
    if ($script:DockEnabled) {
        $MenuDock.Header = '关闭贴边自动隐藏'
    }
    else {
        $MenuDock.Header = '开启贴边自动隐藏'
        $script:HideTimer.Stop()
        # 关闭时如果正收起着，先滑回来并解除贴边
        if ($script:IsHidden -and $script:DockEdge -ne 'none') {
            $pos = Get-DockTarget $script:DockEdge $false
            Move-WindowTo $pos.Left $pos.Top
            $script:IsHidden = $false
        }
        $script:DockEdge = 'none'
    }
})

$MenuTop.Add_Click({
    $win.Topmost = -not $win.Topmost
    if ($win.Topmost) { $MenuTop.Header = '取消置顶' } else { $MenuTop.Header = '保持置顶' }
})

if ($NoTopmost) {
    $win.Topmost = $false
    $MenuTop.Header = '保持置顶'
}

# ---- 拖动 / 双击看报告 ----
$Root.Add_MouseLeftButtonDown({
    param($sender, $e)

    # 关键：先把进行中的滑动动画"落定"，再记录起始位置。
    # 否则鼠标点住正在滑动的窗口时，动画位移会被误判成"用户拖动了窗口"，
    # 导致点一下就重新贴边收起（实测复现过）。
    if ($null -ne $script:AnimTarget) {
        $win.Left = [double]$script:AnimTarget.Left
        $win.Top  = [double]$script:AnimTarget.Top
        $script:AnimTarget = $null
        $script:AnimTimer.Stop()
    }

    if ($e.ClickCount -eq 2) {
        Open-PowerReport
        return
    }

    $beforeL = $win.Left
    $beforeT = $win.Top
    try { $win.DragMove() } catch { }
    # 只是点了一下、窗口并没真的移动：不触发贴边判定。
    if ([math]::Abs($win.Left - $beforeL) -lt 0.5 -and [math]::Abs($win.Top - $beforeT) -lt 0.5) {
        return
    }
    # 松手后判定是否贴到了屏幕边缘
    try { Update-DockAfterDrag } catch { }
})

# 右键菜单打开期间不要自动收起，否则窗口会在菜单还开着的时候滑走
$Root.Add_ContextMenuOpening({
    $script:MenuOpen = $true
    $script:HideTimer.Stop()
})
$Root.Add_ContextMenuClosing({
    $script:MenuOpen = $false
    if ($script:DockEdge -ne 'none' -and -not $script:IsHidden -and -not $script:Hovered) {
        $script:HideTimer.Start()
    }
})

# ---- 定时刷新 ----
$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds($IntervalMs)
$timer.Add_Tick({ Update-Widget })

$win.Add_Loaded({
    try {
        Update-Widget
        $timer.Start()
    }
    catch {
        Write-ErrLog 'Loaded' $_.Exception.ToString()
        throw
    }
})

$win.Add_Closed({
    $timer.Stop()
    $script:HideTimer.Stop()
    $script:AnimTimer.Stop()
    try { $badge.Close() } catch { }
    if ($hasLock) { try { $mutex.ReleaseMutex() } catch { } }
    $mutex.Dispose()
})

try {
    [void]$win.ShowDialog()
}
catch {
    Write-ErrLog 'ShowDialog' $_.Exception.ToString()
    throw
}
