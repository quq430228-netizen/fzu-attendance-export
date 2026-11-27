[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$service = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $service
$taskName = '晚点名夜间导出'

function Write-Step([string]$Text) { Write-Host "`n== $Text ==" -ForegroundColor Cyan }

function Read-NonEmpty([string]$Prompt, [string]$Default = '') {
    while ($true) {
        $hint = if ($Default) { "$Prompt（直接回车使用：$Default）" } else { $Prompt }
        $value = (Read-Host $hint).Trim()
        if (-not $value) { $value = $Default }
        if ($value) { return $value }
        Write-Host '不能为空，请重新输入。' -ForegroundColor Yellow
    }
}

function Test-Yes([string]$Prompt, [bool]$Default = $true) {
    $hint = if ($Default) { "$Prompt [Y/n]" } else { "$Prompt [y/N]" }
    $value = (Read-Host $hint).Trim()
    if (-not $value) { return $Default }
    return $value -match '^(y|yes|是)$'
}

Write-Host '晚点名未签到名单自动导出 · 安装向导' -ForegroundColor Green
Write-Host '程序目录：' $service

# 第 1 步：运行环境检查
Write-Step '第 1 步：检查运行环境'
if ($PSVersionTable.PSVersion.Major -lt 5) {
    throw '需要 Windows PowerShell 5.1 或更高版本。'
}
$edgeCandidates = @(
    (Join-Path ${env:ProgramFiles(x86)} 'Microsoft\Edge\Application\msedge.exe'),
    (Join-Path $env:ProgramFiles 'Microsoft\Edge\Application\msedge.exe'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\Application\msedge.exe')
)
$edgeFound = @($edgeCandidates | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) })
if ($edgeFound.Count -eq 0) {
    throw '找不到 Microsoft Edge。请先安装 Edge，或稍后在 config.json 的 edgePath 中填写 msedge.exe 的完整路径。'
}
Write-Host 'Microsoft Edge：' $edgeFound[0]
$excelProbe = $null
try {
    $excelProbe = New-Object -ComObject Excel.Application
    $excelProbe.Visible = $false
    Write-Host 'Microsoft Excel：可用（' $excelProbe.Version '）'
} catch {
    throw '无法启动 Microsoft Excel。本工具依赖 Office Excel（WPS 不兼容），请先安装微软 Office。'
} finally {
    if ($excelProbe) { $excelProbe.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excelProbe) }
}

# 第 2 步：基础配置 config.json
Write-Step '第 2 步：基础配置'
$configPath = Join-Path $service 'config.json'
if (Test-Path -LiteralPath $configPath -PathType Leaf) {
    Write-Host 'config.json 已存在，保留现有配置。'
} else {
    Copy-Item -LiteralPath (Join-Path $service 'config.example.json') -Destination $configPath
    Write-Host '已生成 config.json（学校网址、界面标签等默认值，一般无需修改）。'
}

# 第 3 步：班级与年级配置 class-settings.json
Write-Step '第 3 步：班级与年级配置'
$classSettingsPath = Join-Path $service 'class-settings.json'
if ((Test-Path -LiteralPath $classSettingsPath -PathType Leaf) -and (Test-Yes 'class-settings.json 已存在，是否保留现有配置？')) {
    Write-Host '保留现有班级配置。'
} else {
    Write-Host '以下名称必须与学校系统导出的 Excel 中显示的名称一致。'
    $className = Read-NonEmpty '你的班级完整名称（例如 2023级本科风景园林01班）'
    $aliasInput = Read-Host '导出表格“所在班级”列中的名称，多个用逗号分隔（留空则与上面相同）'
    $aliases = @()
    if ($aliasInput.Trim()) {
        $aliases = @($aliasInput.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    } else {
        $aliases = @($className)
    }
    if ($aliases -cnotcontains $className) { $aliases = @($className) + $aliases }
    $gradeYear = Read-NonEmpty '年级四位年份（例如 2023）'
    if ($gradeYear -cnotmatch '^\d{4}$') { throw '年级年份必须是四位数字。' }
    $classImageSuffix = Read-NonEmpty '本班图片文件名后缀（例如 园林班）' '本班'
    $weeklyFileTag = Read-NonEmpty '周表文件名中的年级标识（例如 23级本，生成的文件名形如 2026.11.16-22晚点名未签到情况统计（23级本）.xlsx）'
    $weeklyLegacyFileTag = (Read-Host '旧命名周表的年级标识（没有旧文件可留空）').Trim()
    $settingsObject = [ordered]@{
        className = $className
        classAliases = $aliases
        gradeYear = $gradeYear
        classImageSuffix = $classImageSuffix
        weeklyFileTag = $weeklyFileTag
        weeklyLegacyFileTag = $weeklyLegacyFileTag
    }
    [IO.File]::WriteAllText($classSettingsPath, ($settingsObject | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding($true)))
    Write-Host '已生成 class-settings.json。'
}

# 第 4 步：年级名单 data\weekly-roster.csv
Write-Step '第 4 步：年级名单（夜间导出与周表的基准）'
$rosterPath = Join-Path $service 'data\weekly-roster.csv'
if ((Test-Path -LiteralPath $rosterPath -PathType Leaf) -and (Test-Yes '年级名单已存在，是否保留？')) {
    Write-Host '保留现有年级名单。'
} else {
    Write-Host '请准备一个 CSV 文件（可用 Excel 另存为 CSV UTF-8），表头为 Id,Name,Exempt：'
    Write-Host '  Id     学号（纯数字）'
    Write-Host '  Name   姓名（必须与学校系统一致）'
    Write-Host '  Exempt 是否免签：0 正常签到，1 免签'
    Write-Host '格式示例见 data\weekly-roster.example.csv。'
    $source = (Read-Host '名单 CSV 文件的完整路径（留空跳过，之后自行放入 data\weekly-roster.csv）').Trim().Trim('"')
    if ($source) {
        if (-not (Test-Path -LiteralPath $source -PathType Leaf)) { throw "找不到名单文件：$source" }
        $rows = @(Import-Csv -LiteralPath $source -Encoding UTF8)
        if ($rows.Count -eq 0) { throw '名单文件没有任何学生记录。' }
        $seen = @{}
        foreach ($row in $rows) {
            $id = ([string]$row.Id).Trim()
            $name = ([string]$row.Name).Trim()
            if ($id -notmatch '^\d+$' -or -not $name -or ([string]$row.Exempt).Trim() -cnotin @('0','1') -or $seen.ContainsKey($id)) {
                throw "名单存在无效或重复的记录：学号 [$id] 姓名 [$name]"
            }
            $seen[$id] = $true
        }
        [void](New-Item -ItemType Directory -Path (Join-Path $service 'data') -Force)
        Copy-Item -LiteralPath $source -Destination $rosterPath -Force
        Write-Host "已导入年级名单，共 $($rows.Count) 人。"
    } else {
        Write-Host '已跳过。夜间自动导出前请务必放好名单，否则夜间流程会报错。' -ForegroundColor Yellow
    }
}

# 第 5 步：学校登录密码
Write-Step '第 5 步：学校统一认证密码'
$passwordDir = Join-Path $service '登录密码'
$passwordPath = Join-Path $passwordDir '密码.txt'
if ((Test-Path -LiteralPath $passwordPath -PathType Leaf) -and (Test-Yes '密码文件已存在，是否保留？')) {
    Write-Host '保留现有密码。'
} else {
    $secure = Read-Host '请输入学校统一认证密码（输入时不显示，留空跳过）' -AsSecureString
    $plain = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure))
    if ($plain) {
        [void](New-Item -ItemType Directory -Path $passwordDir -Force)
        [IO.File]::WriteAllText($passwordPath, $plain, (New-Object Text.UTF8Encoding($true)))
        Write-Host '密码已保存到 登录密码\密码.txt（仅保存在本机，请勿上传或分享）。'
    } else {
        Write-Host '已跳过。首次导出前请自行创建 登录密码\密码.txt 并写入密码。' -ForegroundColor Yellow
    }
}

# 第 6 步：每天自动运行时间与定时任务
Write-Step '第 6 步：每天自动运行时间'
$timePattern = '^([01][0-9]|2[0-3]):[0-5][0-9]$'
$runTime = Read-NonEmpty '每天自动导出的北京时间（HH:mm）' '23:00'
if ($runTime -cnotmatch $timePattern) { throw '时间格式必须是 HH:mm，例如 23:00。' }
[IO.File]::WriteAllText((Join-Path $service '定时运行时间.txt'), "$runTime`r`n", (New-Object Text.UTF8Encoding($true)))

$existingTask = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
$register = $true
if ($existingTask) {
    $existingAction = [string]$existingTask.Actions[0].Arguments
    if ($existingAction -like "*$service*") {
        Write-Host '定时任务已指向本目录，更新时间设置。'
    } else {
        Write-Host "已存在同名定时任务，当前指向：$existingAction" -ForegroundColor Yellow
        $register = Test-Yes '是否改为指向本程序目录？（选否将保留原任务）' $false
    }
}
if ($register) {
    $parts = $runTime.Split(':')
    $runAt = [datetime]::Today.AddHours([int]$parts[0]).AddMinutes([int]$parts[1])
    $action = New-ScheduledTaskAction -Execute (Join-Path $env:SystemRoot 'System32\wscript.exe') `
        -Argument ('"{0}"' -f (Join-Path $service 'run-night-hidden.vbs')) -WorkingDirectory $service
    $trigger = New-ScheduledTaskTrigger -Daily -At $runAt
    $principal = New-ScheduledTaskPrincipal -UserId ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name) `
        -LogonType Interactive -RunLevel Limited
    Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal `
        -Description '晚点名未签到名单：每天定时自动导出图片并更新周表' -Force | Out-Null
    Write-Host "已注册定时任务“$taskName”，每天北京时间 $runTime 运行。"
} else {
    Write-Host '未改动现有定时任务。' -ForegroundColor Yellow
}

# 第 7 步：桌面快捷方式
Write-Step '第 7 步：桌面快捷方式'
if (Test-Yes '是否在桌面创建快捷方式（启动导出 / 修改自动运行时间 / 自动运行开关）？') {
    $desktop = [Environment]::GetFolderPath('Desktop')
    $wsh = New-Object -ComObject WScript.Shell
    $shortcuts = @(
        @{ Name = '启动导出.lnk'; Target = (Join-Path $service '启动导出.cmd') },
        @{ Name = '修改自动运行时间.lnk'; Target = (Join-Path $service 'edit-night-time.vbs') },
        @{ Name = '自动运行开关.lnk'; Target = (Join-Path $service 'edit-night-switch.vbs') }
    )
    foreach ($item in $shortcuts) {
        $link = $wsh.CreateShortcut((Join-Path $desktop $item.Name))
        $link.TargetPath = $item.Target
        $link.WorkingDirectory = $service
        $link.Save()
    }
    Write-Host '桌面快捷方式已创建。'
} else {
    Write-Host '已跳过。'
}

Write-Host "`n安装完成！" -ForegroundColor Green
Write-Host '建议现在双击“启动导出”做一次手动导出验证；也可以只检查本地配置：'
Write-Host '  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\export-unsigned.ps1 -SelfTest -NightRun'
