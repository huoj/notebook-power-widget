<#
.SYNOPSIS
    安装「用电小部件」的桌面快捷方式与登录自启项。

.DESCRIPTION
    本脚本做两件事：
      1. 在桌面创建「用电小部件.lnk」，双击就能显示小部件；
      2. 在当前用户的「启动」文件夹创建同名快捷方式，让 Windows 每次登录后自动显示小部件。

    不需要管理员权限。可以重复运行：已有快捷方式会被最新设置覆盖，不会报错。

    如果不想开机自动启动，请加 -NoAutoStart 参数运行。

.PARAMETER NoAutoStart
    只创建桌面快捷方式，不创建启动文件夹里的自启项。

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-Widget.ps1

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-Widget.ps1 -NoAutoStart
#>
[CmdletBinding()]
param(
    [switch]$NoAutoStart
)

$ErrorActionPreference = 'Stop'

# ---------------- 基本路径 ----------------
$WidgetName = '用电小部件'
$LinkFileName = $WidgetName + '.lnk'

$WidgetDir = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($WidgetDir)) {
    # 兼容极端情况：$PSScriptRoot 取不到时，退回到脚本自身位置
    $WidgetDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
}
$WidgetScript = Join-Path $WidgetDir 'PowerWidget.ps1'

# 用系统自带的 Windows PowerShell 5.1 启动小部件（不要用 pwsh 的路径）
$PowerShellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'

# 用 wscript 作为快捷方式的目标，而不是直接指向 powershell.exe。
# 原因：快捷方式直接启动 powershell.exe 时，控制台窗口会先出现再消失（闪一下），
# 通过 VBS 用窗口样式 0 启动，控制台窗口自始至终不会出现。
$WScriptExe = Join-Path $env:SystemRoot 'System32\wscript.exe'
$VbsPath = Join-Path $WidgetDir 'start-widget.vbs'
$WidgetArguments = '"' + $VbsPath + '"'

Write-Host ''
Write-Host ('===== ' + $WidgetName + ' 安装程序 =====') -ForegroundColor Cyan
Write-Host ('小部件主程序：' + $WidgetScript)
Write-Host ('使用的 PowerShell：' + $PowerShellExe)
Write-Host ''

# ---------------- 安装前检查 ----------------
if (-not (Test-Path -LiteralPath $PowerShellExe)) {
    Write-Host ('失败：找不到系统自带的 PowerShell：' + $PowerShellExe) -ForegroundColor Red
    Write-Host '      请确认当前是正常的 Windows 系统后再试。' -ForegroundColor Red
    exit 1
}

if (-not (Test-Path -LiteralPath $WidgetScript)) {
    Write-Host ('失败：找不到小部件主程序：' + $WidgetScript) -ForegroundColor Red
    Write-Host '      请确认 PowerWidget.ps1 和 Install-Widget.ps1 放在同一个文件夹里。' -ForegroundColor Red
    exit 1
}

if (-not (Test-Path -LiteralPath $WScriptExe)) {
    Write-Host ('失败：找不到 Windows 脚本宿主：' + $WScriptExe) -ForegroundColor Red
    exit 1
}

# ---------------- 写出隐藏启动器 ----------------
# 窗口样式 0 = 完全隐藏。这是让控制台窗口彻底不出现的唯一可靠办法。
try {
    $vbsLines = @(
        'Set sh = CreateObject("WScript.Shell")'
        ('sh.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""{0}""", 0, False' -f $WidgetScript)
    )
    [System.IO.File]::WriteAllLines($VbsPath, $vbsLines, (New-Object System.Text.ASCIIEncoding))
    Write-Host ('已写出隐藏启动器：' + $VbsPath) -ForegroundColor Gray
}
catch {
    Write-Host ('失败：无法写出隐藏启动器：' + $_.Exception.Message) -ForegroundColor Red
    exit 1
}

# ---------------- 创建快捷方式的函数 ----------------
function New-WidgetLink {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Shell,

        [Parameter(Mandatory = $true)]
        [string]$LinkPath
    )

    $parentDir = Split-Path -Parent $LinkPath
    if (-not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }

    # 同名快捷方式已存在时，CreateShortcut 会打开它，Save 时直接覆盖，不会报错
    $shortcut = $Shell.CreateShortcut($LinkPath)
    try {
        $shortcut.TargetPath = $WScriptExe
        $shortcut.Arguments = $WidgetArguments
        $shortcut.WorkingDirectory = $WidgetDir
        $shortcut.Description = '用电小部件：桌面功耗与电池信息'
        $shortcut.IconLocation = $PowerShellExe + ',0'
        $shortcut.WindowStyle = 1
        $shortcut.Save()
    }
    finally {
        if ($null -ne $shortcut) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shortcut)
        }
    }

    if (-not (Test-Path -LiteralPath $LinkPath)) {
        throw ('快捷方式没有真正写入磁盘：' + $LinkPath)
    }
}

# ---------------- 开始安装 ----------------
$failed = New-Object System.Collections.ArrayList

$shellApp = $null
try {
    $shellApp = New-Object -ComObject WScript.Shell
}
catch {
    Write-Host '失败：无法创建快捷方式（Windows 脚本宿主 WScript.Shell 不可用）。' -ForegroundColor Red
    Write-Host ('      系统提示：' + $_.Exception.Message) -ForegroundColor Red
    exit 1
}

try {
    # 1) 桌面快捷方式（必须成功）
    $desktopDir = [Environment]::GetFolderPath('Desktop')
    if ([string]::IsNullOrWhiteSpace($desktopDir) -or -not (Test-Path -LiteralPath $desktopDir)) {
        [void]$failed.Add('桌面')
        Write-Host '失败：找不到当前用户的桌面文件夹，桌面快捷方式未创建。' -ForegroundColor Red
    }
    else {
        $desktopLink = Join-Path $desktopDir $LinkFileName
        try {
            New-WidgetLink -Shell $shellApp -LinkPath $desktopLink
            Write-Host ('成功：已在桌面创建快捷方式「' + $LinkFileName + '」') -ForegroundColor Green
            Write-Host ('      位置：' + $desktopLink) -ForegroundColor Gray
        }
        catch {
            [void]$failed.Add('桌面')
            Write-Host ('失败：桌面快捷方式创建失败：' + $_.Exception.Message) -ForegroundColor Red
        }
    }

    # 2) 登录自启项（可用 -NoAutoStart 跳过）
    if ($NoAutoStart) {
        Write-Host '已按 -NoAutoStart 跳过登录自启，不会自动启动。' -ForegroundColor Yellow
    }
    else {
        $startupDir = [Environment]::GetFolderPath('Startup')
        if ([string]::IsNullOrWhiteSpace($startupDir) -or -not (Test-Path -LiteralPath $startupDir)) {
            [void]$failed.Add('启动文件夹')
            Write-Host '失败：找不到当前用户的启动文件夹，登录自启未设置。' -ForegroundColor Red
        }
        else {
            $startupLink = Join-Path $startupDir $LinkFileName
            try {
                New-WidgetLink -Shell $shellApp -LinkPath $startupLink
                Write-Host ('成功：已设置登录自启（启动文件夹里的「' + $LinkFileName + '」）') -ForegroundColor Green
                Write-Host ('      位置：' + $startupLink) -ForegroundColor Gray
            }
            catch {
                [void]$failed.Add('启动文件夹')
                Write-Host ('失败：登录自启快捷方式创建失败：' + $_.Exception.Message) -ForegroundColor Red
            }
        }
    }
}
finally {
    if ($null -ne $shellApp) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shellApp)
    }
}

# ---------------- 结果汇总 ----------------
if ($failed.Count -gt 0) {
    Write-Host ''
    Write-Host ('安装未完成：' + ($failed -join '、') + ' 的快捷方式创建失败。') -ForegroundColor Red
    Write-Host '可以检查上面的提示，然后重新运行本脚本再试一次。' -ForegroundColor Red
    exit 1
}

Write-Host ''
Write-Host '全部完成。' -ForegroundColor Green
Write-Host ('双击桌面上的「' + $LinkFileName + '」即可显示用电小部件。') -ForegroundColor Green
if (-not $NoAutoStart) {
    Write-Host '下次登录 Windows 时会自动显示（不想自启可删除启动文件夹里的快捷方式，见 README.md）。' -ForegroundColor Green
}
Write-Host ''
exit 0
