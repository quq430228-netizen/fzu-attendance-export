$ErrorActionPreference='Stop'
$service=Split-Path -Parent $MyInvocation.MyCommand.Path
$timeFile=Join-Path $service '定时运行时间.txt'
$configured=(Get-Content -LiteralPath $timeFile -Raw -Encoding UTF8).Trim()
if($configured -notmatch '^([01][0-9]|2[0-3]):[0-5][0-9]$'){throw '定时运行时间.txt 只能填写 HH:mm，例如 23:00。'}
$beijing=[TimeZoneInfo]::FindSystemTimeZoneById('China Standard Time')
$now=[TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow,$beijing)
if($now.ToString('HH:mm') -cne $configured){exit 0}
$mutex=[Threading.Mutex]::new($false,'Local\FzuLateCheckinNightScheduler')
$locked=$false
try{
    try{$locked=$mutex.WaitOne(0,$false)}catch [Threading.AbandonedMutexException]{$locked=$true}
    if(!$locked){exit 0}
    $logs=Join-Path $service 'logs'
    [void](New-Item -ItemType Directory -Path $logs -Force)
    $tag=$now.ToString('yyyyMMdd')+'-'+$configured.Replace(':','')
    $marker=Join-Path $logs "night-$tag.started"
    try{$stream=[IO.File]::Open($marker,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None);$stream.Dispose()}
    catch [IO.IOException]{exit 0}
    try { & (Join-Path $service 'write-daily-status.ps1') -ServiceRoot $service | Out-Null }
    catch { Add-Content -LiteralPath (Join-Path $logs 'daily-status-errors.log') -Value $_.Exception.Message -Encoding UTF8 }
    $log=Join-Path $logs "night-$tag.log"
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $service 'export-unsigned.ps1') -NightRun -NoDialogs *> $log
    $exportCode=$LASTEXITCODE
    $weeklyCode='skipped'
    if($exportCode -eq 0){
        $weeklyOutput=$null
        try{
            $config=Get-Content -LiteralPath (Join-Path $service 'config.json') -Raw -Encoding UTF8 | ConvertFrom-Json
            if($config.nightWeeklyDirectory){$weeklyOutput=$config.nightWeeklyDirectory}
        }catch{}
        $weeklyLog=Join-Path $logs "weekly-$tag.log"
        $weeklyArgs=@('-NoProfile','-ExecutionPolicy','Bypass','-File',(Join-Path $service 'update-weekly-summary.ps1'),'-TargetDate',$now.ToString('yyyy-MM-dd'))
        if($weeklyOutput){$weeklyArgs+=@('-OutputDirectory',$weeklyOutput)}
        & powershell.exe @weeklyArgs *> $weeklyLog
        $weeklyCode=$LASTEXITCODE
    }
    $code=if($exportCode -eq 0 -and $weeklyCode -eq 0){0}else{1}
    [IO.File]::WriteAllText((Join-Path $logs "night-$tag.result"),"exit=$code`r`nexport_exit=$exportCode`r`nweekly_exit=$weeklyCode`r`nfinished=$([DateTime]::Now.ToString('s'))",(New-Object Text.UTF8Encoding($true)))
    exit $code
}finally{
    if ($locked -and $tag) {
        try { & (Join-Path $service 'write-daily-status.ps1') -ServiceRoot $service | Out-Null }
        catch { Add-Content -LiteralPath (Join-Path $logs 'daily-status-errors.log') -Value $_.Exception.Message -Encoding UTF8 }
    }
    if($locked){$mutex.ReleaseMutex()}
    $mutex.Dispose()
}
