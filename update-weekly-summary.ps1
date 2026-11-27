[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$TargetDate,
    [string]$SourceDirectory,
    [string]$SnapshotDirectory,
    [string]$OutputDirectory,
    [string]$TemplatePath,
    [string]$RosterPath,
    [string]$ClassSettingsPath,
    [string[]]$SourcePaths = @(),
    [string]$OutputSuffix = ''
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$service = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $SourceDirectory) { $SourceDirectory = Join-Path $service 'outputs\11点未点名单' }
if (-not $SnapshotDirectory) { $SnapshotDirectory = Join-Path $service 'data\weekly-snapshots' }
if (-not $OutputDirectory) { $OutputDirectory = Join-Path $service 'outputs\11点未点名单\周表' }
if (-not $TemplatePath) { $TemplatePath = Join-Path $service 'weekly-template.xlsx' }

if (-not $RosterPath) { $RosterPath = Join-Path $service 'data\weekly-roster.csv' }
if (-not (Test-Path -LiteralPath $RosterPath -PathType Leaf)) { throw "找不到周表年级名单：$RosterPath" }

if (-not $ClassSettingsPath) { $ClassSettingsPath = Join-Path $service 'class-settings.json' }

# Excel COM 不识别相对路径，统一转为绝对路径
$SourceDirectory = [IO.Path]::GetFullPath($SourceDirectory)
$SnapshotDirectory = [IO.Path]::GetFullPath($SnapshotDirectory)
$OutputDirectory = [IO.Path]::GetFullPath($OutputDirectory)
$TemplatePath = [IO.Path]::GetFullPath($TemplatePath)
$RosterPath = [IO.Path]::GetFullPath($RosterPath)
$ClassSettingsPath = [IO.Path]::GetFullPath($ClassSettingsPath)
if (-not (Test-Path -LiteralPath $ClassSettingsPath -PathType Leaf)) { throw "找不到班级配置文件：$ClassSettingsPath" }
$classSettings = Get-Content -LiteralPath $ClassSettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
$gradeYear = [string]$classSettings.gradeYear
if ($gradeYear -cnotmatch '^\d{4}$') { throw '班级配置缺少 gradeYear（四位年级年份，例如 2023）。' }
$weeklyFileTag = [string]$classSettings.weeklyFileTag
if ([string]::IsNullOrWhiteSpace($weeklyFileTag)) { throw '班级配置缺少 weeklyFileTag（周表文件名中的年级标识，例如 23级本）。' }
$weeklyLegacyFileTag = [string]$classSettings.weeklyLegacyFileTag

function Parse-Day([string]$Value) {
    $parsed = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($Value, 'yyyy-MM-dd',
            [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::None, [ref]$parsed)) {
        throw "无效日期：$Value"
    }
    return $parsed.Date
}

function Read-UnsignedSource([object]$Excel, [string]$Path, [string]$GradeYear) {
    $book = $null
    $sheet = $null
    try {
        $book = $Excel.Workbooks.Open($Path, 0, $true)
        $sheet = $book.Worksheets.Item(1)
        $columns = @{}
        $lastColumn = [int]$sheet.UsedRange.Columns.Count
        for ($c = 1; $c -le $lastColumn; $c++) {
            $heading = ([string]$sheet.Cells.Item(1, $c).Text).Trim()
            if ($heading -and -not $columns.ContainsKey($heading)) { $columns[$heading] = $c }
        }
        $required = @('日期', '学生姓名', '学号', '签到状态')
        foreach ($heading in $required) {
            if (-not $columns.ContainsKey($heading)) { throw "源文件缺少 $heading：$Path" }
        }
        $rows = New-Object 'Collections.Generic.List[object]'
        $foundDate = $null
        $lastRow = [int]($sheet.UsedRange.Row + $sheet.UsedRange.Rows.Count - 1)
        for ($r = 2; $r -le $lastRow; $r++) {
            $dateText = ([string]$sheet.Cells.Item($r, $columns['日期']).Text).Trim()
            $name = ([string]$sheet.Cells.Item($r, $columns['学生姓名']).Text).Trim()
            $id = ([string]$sheet.Cells.Item($r, $columns['学号']).Text).Trim()
            $status = ([string]$sheet.Cells.Item($r, $columns['签到状态']).Text).Trim()
            if (-not $dateText -and -not $name -and -not $id -and -not $status) { continue }
            $date = (Parse-Day $dateText).ToString('yyyy-MM-dd')
            if ($foundDate -and $foundDate -cne $date) { throw "源文件包含多个日期：$Path" }
            $foundDate = $date
            if ($status -cne '未签到' -or -not $name -or -not $id -or $id -match '[#Ee+]') {
                throw "源文件第 $r 行的签到状态或身份字段无效：$Path"
            }
            if (-not $columns.ContainsKey('所在年级')) { throw "源文件缺少所在年级：$Path" }
            $grade = ([string]$sheet.Cells.Item($r, $columns['所在年级']).Text).Trim()
            if ($grade -cne $GradeYear) { continue }
            $rows.Add([pscustomobject]@{ Id = $id; Name = $name })
        }
        if (-not $foundDate) {
            $filename = [IO.Path]::GetFileName($Path)
            if ($filename -notmatch '^(\d{4}-\d{2}-\d{2})_') {
                throw "空名单的文件名必须以查询日期开头：$Path"
            }
            $foundDate = (Parse-Day $Matches[1]).ToString('yyyy-MM-dd')
        }
        return [pscustomobject]@{ Date = $foundDate; Rows = $rows.ToArray(); Path = $Path }
    } finally {
        if ($book) { $book.Close($false) }
        foreach ($item in @($sheet, $book)) {
            if ($item) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item) }
        }
    }
}

function Read-WeeklySnapshot([string]$Path) {
    $filename = [IO.Path]::GetFileName($Path)
    if ($filename -notmatch '^(\d{4}-\d{2}-\d{2})\.json$') { throw "周表内部记录文件名无效：$Path" }
    $expectedDate = (Parse-Day $Matches[1]).ToString('yyyy-MM-dd')
    $document = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($null -eq $document -or [string]$document.Date -cne $expectedDate -or
        -not ($document.PSObject.Properties.Name -contains 'Rows')) {
        throw "周表内部记录日期或结构无效：$Path"
    }
    $rows = New-Object 'Collections.Generic.List[object]'
    foreach ($record in @($document.Rows)) {
        $id = ([string]$record.Id).Trim()
        $name = ([string]$record.Name).Trim()
        if (-not $id -or -not $name -or $id -match '[#Ee+]') { throw "周表内部记录身份字段无效：$Path" }
        $rows.Add([pscustomobject]@{ Id = $id; Name = $name })
    }
    if ([int]$document.TotalUnsigned -lt $rows.Count) { throw "周表内部记录人数无效：$Path" }
    return [pscustomobject]@{ Date = $expectedDate; Rows = $rows.ToArray(); Path = $Path }
}

$date = Parse-Day $TargetDate
$monday = $date.AddDays(-(([int]$date.DayOfWeek + 6) % 7))
$sunday = $monday.AddDays(6)
$weekStart = $monday.ToString('yyyy-MM-dd')
$weekEnd = $sunday.ToString('yyyy-MM-dd')
$weekLabel = $monday.ToString('yyyy.MM.dd') + '-' + $(if ($monday.Year -eq $sunday.Year -and $monday.Month -eq $sunday.Month) { $sunday.ToString('dd') } else { $sunday.ToString('yyyy.MM.dd') })
$previousMonday = $monday.AddDays(-7)
$previousSunday = $monday.AddDays(-1)
$previousLabel = $previousMonday.ToString('yyyy.MM.dd') + '-' + $(if ($previousMonday.Year -eq $previousSunday.Year -and $previousMonday.Month -eq $previousSunday.Month) { $previousSunday.ToString('dd') } else { $previousSunday.ToString('yyyy.MM.dd') })
$currentTail = '晚点名未签到情况统计（' + $weeklyFileTag + '）' + $OutputSuffix + '.xlsx'
$legacyTail = if ([string]::IsNullOrWhiteSpace($weeklyLegacyFileTag)) { $null } else { '晚点名未签到情况统计（' + $weeklyLegacyFileTag + '）' + $OutputSuffix + '.xlsx' }
$currentExists = Test-Path -LiteralPath (Join-Path $OutputDirectory ($weekLabel + $currentTail)) -PathType Leaf
$legacyExists = ($null -ne $legacyTail) -and (Test-Path -LiteralPath (Join-Path $OutputDirectory ($weekLabel + $legacyTail)) -PathType Leaf)
if ($currentExists -and $legacyExists) { throw "同一周存在两份不同命名的汇总表：$weekLabel" }
$weeklyTail = if ($currentExists) { $currentTail } elseif ($legacyExists) { $legacyTail } elseif (Test-Path -LiteralPath (Join-Path $OutputDirectory ($previousLabel + $currentTail)) -PathType Leaf) { $currentTail } elseif ($legacyTail) { $legacyTail } else { $currentTail }
$weeklyName = $weekLabel + $weeklyTail
$target = Join-Path $OutputDirectory $weeklyName
if (-not (Test-Path -LiteralPath $TemplatePath -PathType Leaf)) { throw "找不到周表模板：$TemplatePath" }
[void](New-Item -ItemType Directory -Path $OutputDirectory -Force)

$candidatePaths = New-Object 'Collections.Generic.List[string]'
if (@($SourcePaths).Count -gt 0) {
    foreach ($path in $SourcePaths) { $candidatePaths.Add([IO.Path]::GetFullPath($path)) }
} else {
    for ($day = $monday; $day -le $sunday; $day = $day.AddDays(1)) {
        foreach ($file in @(Get-ChildItem -LiteralPath $SourceDirectory -Filter ($day.ToString('yyyy-MM-dd') + '_*_全级.xlsx') -File -ErrorAction SilentlyContinue)) {
            $candidatePaths.Add($file.FullName)
        }
        $snapshot = Join-Path $SnapshotDirectory ($day.ToString('yyyy-MM-dd') + '.json')
        if (Test-Path -LiteralPath $snapshot -PathType Leaf) { $candidatePaths.Add($snapshot) }
    }
}
foreach ($path in $candidatePaths) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "找不到名单源文件：$path" }
}

$excel = $null
$book = $null
$sheet = $null
$temp = Join-Path $OutputDirectory ([IO.Path]::GetFileNameWithoutExtension($weeklyName) + '.' + [guid]::NewGuid().ToString('N') + '.tmp.xlsx')
$backup = $target + '.bak'
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $snapshots = @{}
    foreach ($path in $candidatePaths) {
        $source = if ([IO.Path]::GetExtension($path) -ieq '.json') {
            Read-WeeklySnapshot -Path $path
        } else {
            Read-UnsignedSource -Excel $excel -Path $path -GradeYear $gradeYear
        }
        if ($source.Date -lt $weekStart -or $source.Date -gt $weekEnd) {
            throw "源文件日期不在目标周：$($source.Path)"
        }
        if (-not $snapshots.ContainsKey($source.Date) -or
            (Get-Item -LiteralPath $path).LastWriteTime -gt (Get-Item -LiteralPath $snapshots[$source.Date].Path).LastWriteTime) {
            $snapshots[$source.Date] = $source
        }
    }
    foreach ($marker in @(Get-ChildItem -LiteralPath $SourceDirectory -Filter '*_零人.txt' -File -ErrorAction SilentlyContinue)) {
        if ($marker.Name -match '^(\d{4}-\d{2}-\d{2})_零人\.txt$') {
            $markerDate = (Parse-Day $Matches[1]).ToString('yyyy-MM-dd')
            if ($markerDate -ge $weekStart -and $markerDate -le $weekEnd -and -not $snapshots.ContainsKey($markerDate)) {
                $snapshots[$markerDate] = [pscustomobject]@{ Date = $markerDate; Rows = @(); Path = $marker.FullName }
            }
        }
    }
    if ($snapshots.Count -eq 0) { throw "目标周 $weekLabel 没有任何已查询日期。" }

    $students = @{}
    foreach ($entry in @(Import-Csv -LiteralPath $RosterPath -Encoding UTF8)) {
        $id = ([string]$entry.Id).Trim()
        $name = ([string]$entry.Name).Trim()
        if ($id -notmatch '^\d+$' -or -not $name -or $entry.Exempt -cnotin @('0','1') -or $students.ContainsKey($id)) {
            throw "周表年级名单存在无效或重复的记录：$RosterPath"
        }
        $students[$id] = [pscustomobject]@{
            Id = $id; Name = $name; Exempt = ($entry.Exempt -ceq '1')
            Absent = (New-Object 'Collections.Generic.HashSet[string]')
        }
    }
    if ($students.Count -eq 0) { throw "周表年级名单为空：$RosterPath" }

    foreach ($dayText in @($snapshots.Keys | Sort-Object)) {
        $outsideRoster = New-Object 'Collections.Generic.HashSet[string]'
        foreach ($record in @($snapshots[$dayText].Rows)) {
            if (-not $students.ContainsKey($record.Id)) {
                [void]$outsideRoster.Add($record.Id)
                continue
            }
            $student = $students[$record.Id]
            if ($student.Name -cne $record.Name) { throw "年级名单与未签到记录姓名不一致：$($record.Id)" }
            if (-not $student.Exempt) { [void]$student.Absent.Add($dayText) }
        }
        if ($outsideRoster.Count) {
            Write-Warning "$dayText 有 $($outsideRoster.Count) 条学号不在年级基准名单，未计入周表。"
        }
    }
    $ordered = @($students.Values | Sort-Object Id)

    $existingWeek = Test-Path -LiteralPath $target -PathType Leaf
    $previousName = $previousLabel + $weeklyTail
    $previousTarget = Join-Path $OutputDirectory $previousName
    $base = if ($existingWeek) { $target } elseif (Test-Path -LiteralPath $previousTarget -PathType Leaf) { $previousTarget } else { $TemplatePath }
    Copy-Item -LiteralPath $base -Destination $temp -ErrorAction Stop
    $book = $excel.Workbooks.Open($temp, 0, $false)
    $sheet = $book.Worksheets.Item(1)
    $headers = @('学号', '姓名', '周一', '周二', '周三', '周四', '周五', '周六', '周日', '总计', '备注')
    for ($c = 1; $c -le $headers.Count; $c++) {
        if (([string]$sheet.Cells.Item(4, $c).Text).Trim() -cne $headers[$c - 1]) {
            throw "周表表头不匹配：第 $c 列"
        }
    }
    $lastRow = [Math]::Max(38, [int]($sheet.UsedRange.Row + $sheet.UsedRange.Rows.Count - 1))
    $remarks = @{}
    if ($existingWeek) {
        for ($r = 5; $r -le $lastRow; $r++) {
            $id = ([string]$sheet.Cells.Item($r, 1).Text).Trim()
            if ($id) {
                if ($remarks.ContainsKey($id)) { throw "原周表存在重复学号：$id" }
                $remarks[$id] = [string]$sheet.Cells.Item($r, 11).Value2
            }
        }
    }
    $neededLastRow = [Math]::Max($lastRow, 4 + $ordered.Count)
    for ($r = $lastRow + 1; $r -le $neededLastRow; $r++) {
        [void]$sheet.Rows.Item($lastRow).Copy($sheet.Rows.Item($r))
    }
    $sheet.Range("A5:K$neededLastRow").ClearContents()
    $sheet.Range("A5:B$neededLastRow").NumberFormat = '@'

    $title = [string]$sheet.Cells.Item(2, 1).Value2
    $note = [string]$sheet.Cells.Item(1, 1).Value2
    $weekPattern = '\d{4}\.\d{2}\.\d{1,2}-(?:\d{4}\.\d{2}\.)?\d{1,2}'
    if ($title -notmatch $weekPattern) { throw '周表标题中找不到日期范围。' }
    $sheet.Cells.Item(2, 1).Value2 = [regex]::Replace($title, $weekPattern, $weekLabel)
    $sheet.Cells.Item(1, 1).Value2 = [regex]::Replace($note, $weekPattern, $weekLabel)

    for ($i = 0; $i -lt $ordered.Count; $i++) {
        $row = $i + 5
        $student = $ordered[$i]
        $sheet.Cells.Item($row, 1).Value2 = [string]$student.Id
        $sheet.Cells.Item($row, 2).Value2 = [string]$student.Name
        for ($weekday = 0; $weekday -lt 7; $weekday++) {
            $dayText = $monday.AddDays($weekday).ToString('yyyy-MM-dd')
            if ($student.Exempt -or $snapshots.ContainsKey($dayText)) {
                $sheet.Cells.Item($row, $weekday + 3).Value2 = [int]$student.Absent.Contains($dayText)
            }
        }
        if ($student.Exempt) {
            $sheet.Cells.Item($row, 11).Value2 = '无需签到'
        } elseif ($remarks.ContainsKey($student.Id) -and $remarks[$student.Id] -cne '无需签到') {
            $sheet.Cells.Item($row, 11).Value2 = $remarks[$student.Id]
        }
    }
    for ($r = 5; $r -le $neededLastRow; $r++) {
        $sheet.Cells.Item($r, 10).Formula = "=SUM(C${r}:I${r})"
    }
    $excel.CalculateFull()
    $book.Save()
    $book.Close($false)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet); $sheet = $null
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book); $book = $null

    if (Test-Path -LiteralPath $target -PathType Leaf) {
        [IO.File]::Replace($temp, $target, $backup)
        if (Test-Path -LiteralPath $backup) { Remove-Item -LiteralPath $backup -Force }
    } else {
        [IO.File]::Move($temp, $target)
    }
    Write-Host "周表已更新：$target；已处理 $($snapshots.Count) 天；不重复学生 $($ordered.Count) 人。"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($item in @($sheet, $book, $excel)) {
        if ($item) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item) }
    }
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
