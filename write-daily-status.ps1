[CmdletBinding()]
param([string]$ServiceRoot = $PSScriptRoot)

$ErrorActionPreference = 'Stop'
$logs = Join-Path $ServiceRoot 'logs'
$report = Join-Path $ServiceRoot '每日运行情况.txt'
$zone = [TimeZoneInfo]::FindSystemTimeZoneById('China Standard Time')
$now = [TimeZoneInfo]::ConvertTimeFromUtc([datetime]::UtcNow, $zone)
$entries = @(Get-ChildItem -LiteralPath $logs -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^night-\d{8}-\d{4}\.(started|result)$' } | Sort-Object Name)
$lines = New-Object 'Collections.Generic.List[string]'
$lines.Add('晚点名自动导出 · 每日运行情况（北京时间）')
$lines.Add('更新时间：' + $now.ToString('yyyy-MM-dd HH:mm:ss'))
$lines.Add('程序自动整理，请勿在此文件手写备注；详细日志保存在 logs 文件夹。')
$lines.Add('图片与周表是两个步骤，须分别成功。没有运行记录不等于无人未签到。')
$lines.Add('电脑关机或任务未启动时无法即时写入；下次运行或重新整理时才会标出缺失日期。')
$lines.Add('本文件不是实时监控，查看时请同时留意上面的更新时间。')
$lines.Add('')
if ($entries.Count -gt 0) {
    $first = [datetime]::ParseExact($entries[0].Name.Substring(6,8), 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
    for ($day = $now.Date; $day -ge $first.Date; $day = $day.AddDays(-1)) {
        $dayText = $day.ToString('yyyy-MM-dd')
        $tagPrefix = 'night-' + $day.ToString('yyyyMMdd') + '-'
        $tags = @($entries | Where-Object { $_.Name.StartsWith($tagPrefix) } | ForEach-Object { [IO.Path]::GetFileNameWithoutExtension($_.Name) } | Select-Object -Unique)
        if ($tags.Count -eq 0) {
            if ($day -eq $now.Date) { $lines.Add("$dayText：尚无自动运行记录，可能还未到设定时间。") }
            else { $lines.Add("$dayText：无自动运行记录，请核对是否关机、暂停自动运行或任务未启动；不能据此填写零人。") }
            $lines.Add('')
            continue
        }
        foreach ($tag in $tags) {
            $time = $tag.Substring(15,2) + ':' + $tag.Substring(17,2)
            $resultPath = Join-Path $logs ($tag + '.result')
            $logPath = Join-Path $logs ($tag + '.log')
            $weeklyPath = Join-Path $logs ($tag.Replace('night-', 'weekly-') + '.log')
            $exportLog = if (Test-Path -LiteralPath $logPath) { [IO.File]::ReadAllText($logPath) } else { '' }
            $weeklyLog = if (Test-Path -LiteralPath $weeklyPath) { [IO.File]::ReadAllText($weeklyPath) } else { '' }
            $data = @{}
            if (Test-Path -LiteralPath $resultPath) {
                foreach ($line in [IO.File]::ReadAllLines($resultPath)) {
                    if ($line -match '^([^=]+)=(.*)$') { $data[$Matches[1]] = $Matches[2].Trim() }
                }
                $exportOK = $data['export_exit'] -eq '0'
                $weeklyOK = $data['weekly_exit'] -eq '0'
                $status = if ($exportOK -and $weeklyOK -and $data['exit'] -eq '0') { '成功' } else { '失败／需检查' }
                $lines.Add("$dayText $time【$status】")
                $lines.Add('  图片导出：' + $(if ($exportOK) { '成功' } else { '失败或未完成' }))
                $lines.Add('  周表更新：' + $(if ($weeklyOK) { '成功' } elseif ($data['weekly_exit'] -eq 'skipped') { '未执行（图片导出未成功）' } else { '失败或未完成' }))
                if ($data.ContainsKey('finished')) { $lines.Add('  结束时间：' + $data['finished']) }
                if ($exportLog -match '(?:未签到记录数：|夜间全级\s*)(\d+)\s*(?:。|人)') { $lines.Add('  本次网站未签到人数：' + $Matches[1]) }
                if ($exportLog -match '图片：[ \t]*([^\r\n；]+\.png)') { $lines.Add('  生成图片：' + $Matches[1]) }
                if ($weeklyLog -match '周表已更新：([^\r\n；]+\.xlsx)') { $lines.Add('  更新周表：' + $Matches[1]) }
                if ($status -ne '成功') {
                    $combined = $exportLog + [Environment]::NewLine + $weeklyLog
                    $reason = if ($combined -match 'chrome-error://chromewebdata/|未找到学校统一认证或一站式页面') { '学校网页未能正常打开（网络或网站访问异常）。' }
                    elseif ($combined -match 'being used by another process|正由另一进程使用|另一个程序|被另一个进程|被另一进程') { '文件被占用，请关闭正在打开的目标周表后重试。' }
                    elseif ($combined -match '\[ERROR\]\s*([^\r\n]+)') { $Matches[1] }
                    else { '请查看对应的夜间与周表日志，确认失败步骤。' }
                    $lines.Add('  失败原因：' + $reason)
                    $lines.Add('  详细日志：' + $logPath + '；' + $weeklyPath)
                }
            } else {
                $lines.Add("$dayText $time【已启动，尚无结束结果】")
                $lines.Add('  可能仍在运行，也可能被中断或关机；请查看日志确认。')
            }
            $snapshotPath = Join-Path $ServiceRoot ('data\weekly-snapshots\' + $dayText + '.json')
            if (Test-Path -LiteralPath $snapshotPath) {
                $snapshot = Get-Content -LiteralPath $snapshotPath -Raw -Encoding UTF8 | ConvertFrom-Json
                if ($snapshot.PSObject.Properties.Name -contains 'Note') {
                    $lines.Add('  后续补导记录：' + $snapshot.CapturedAt + '；人数 ' + $snapshot.TotalUnsigned + '；' + $snapshot.Note)
                    $lines.Add('  此项只说明补导名单已保存，周表是否补入仍需核对；原自动运行结果保留。')
                }
            }
            $lines.Add('')
        }
    }
} else { $lines.Add('尚无自动运行日志。') }
$temp = $report + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
try {
    [IO.File]::WriteAllLines($temp, $lines.ToArray(), (New-Object Text.UTF8Encoding($true)))
    if (Test-Path -LiteralPath $report) {
        $reportBackup = $report + '.bak'
        [IO.File]::Replace($temp, $report, $reportBackup)
        if (Test-Path -LiteralPath $reportBackup) { Remove-Item -LiteralPath $reportBackup -Force }
    }
    else { [IO.File]::Move($temp, $report) }
} finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force } }
Write-Output ('每日运行情况已更新：' + $report)
