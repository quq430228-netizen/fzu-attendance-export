[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$service = Split-Path -Parent $MyInvocation.MyCommand.Path
$taskName = '晚点名夜间导出'
$taskConfigPath = Join-Path $service 'config.json'
if (Test-Path -LiteralPath $taskConfigPath -PathType Leaf) {
    try {
        $taskConfig = Get-Content -LiteralPath $taskConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($taskConfig.PSObject.Properties['scheduledTaskName'] -and -not [string]::IsNullOrWhiteSpace([string]$taskConfig.scheduledTaskName)) {
            $taskName = ([string]$taskConfig.scheduledTaskName).Trim()
        }
    } catch {}
}

function Test-Yes([string]$Prompt, [bool]$Default = $false) {
    $hint = if ($Default) { "$Prompt [Y/n]" } else { "$Prompt [y/N]" }
    $value = (Read-Host $hint).Trim()
    if (-not $value) { return $Default }
    return $value -match '^(y|yes|是)$'
}

Write-Host '晚点名未签到名单自动导出 · 卸载' -ForegroundColor Green
Write-Host '程序目录：' $service

$task = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
if ($task) {
    $actionPath = [string]$task.Actions[0].Arguments
    if ($actionPath -like "*$service*" -or (Test-Yes "定时任务“$taskName”指向 $actionPath，是否删除？")) {
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
        Write-Host '已删除定时任务。'
    } else {
        Write-Host '保留定时任务。'
    }
} else {
    Write-Host '没有找到定时任务，跳过。'
}

$desktop = [Environment]::GetFolderPath('Desktop')
foreach ($name in @('启动导出.lnk', '配置向导.lnk', '修改自动运行时间.lnk', '自动运行开关.lnk')) {
    $path = Join-Path $desktop $name
    if (Test-Path -LiteralPath $path -PathType Leaf) {
        $wsh = New-Object -ComObject WScript.Shell
        $link = $wsh.CreateShortcut($path)
        if ($link.WorkingDirectory -ceq $service) {
            Remove-Item -LiteralPath $path -Force
            Write-Host "已删除桌面快捷方式：$name"
        }
    }
}

Write-Host "`n定时任务和快捷方式已清理。"
Write-Host '本程序目录（含名单、密码、历史导出）保留在原处，确认不再需要后可手动整个删除。'
