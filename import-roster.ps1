# 名单导入：把 xlsx 或 CSV 名单转换为 data\weekly-roster.csv（Id,Name,Exempt）。
# 被 配置向导.ps1 使用。调用方需已定义 $service、$rosterPath。
# 名单导入：xlsx 或 CSV → data\weekly-roster.csv
function Import-RosterFile([string]$Source) {
    [void](New-Item -ItemType Directory -Path (Join-Path $service 'data') -Force)
    $rows = New-Object 'Collections.Generic.List[object]'
    if ([IO.Path]::GetExtension($Source) -ieq '.xlsx') {
        $excel = $null; $book = $null; $sheet = $null
        try {
            $excel = New-Object -ComObject Excel.Application
            $excel.Visible = $false; $excel.DisplayAlerts = $false
            $book = $excel.Workbooks.Open([IO.Path]::GetFullPath($Source), 0, $true)
            $sheet = $book.Worksheets.Item(1)
            $columns = @{}
            for ($c = 1; $c -le $sheet.UsedRange.Columns.Count; $c++) {
                $heading = ([string]$sheet.Cells.Item(1, $c).Text).Trim()
                if ($heading -and -not $columns.ContainsKey($heading)) { $columns[$heading] = $c }
            }
            foreach ($name in @('学号', '姓名', '是否免签')) {
                if (-not $columns.ContainsKey($name)) { throw "名单缺少表头【$name】（表头行必须是：学号、姓名、是否免签）" }
            }
            for ($r = 2; $r -le ($sheet.UsedRange.Row + $sheet.UsedRange.Rows.Count - 1); $r++) {
                # 学号可能是 Excel 数值型，用 Value2 读取避免列宽不够时显示成科学计数法
                $idRaw = $sheet.Cells.Item($r, $columns['学号']).Value2
                $id = if ($idRaw -is [double]) { $idRaw.ToString('0') } elseif ($null -ne $idRaw) { ([string]$idRaw).Trim() } else { '' }
                $name = ([string]$sheet.Cells.Item($r, $columns['姓名']).Text).Trim()
                $exempt = ([string]$sheet.Cells.Item($r, $columns['是否免签']).Text).Trim()
                if (-not $id -and -not $name) { continue }
                if ($exempt -eq '') { $exempt = '0' }
                $rows.Add([pscustomobject]@{ Id = $id; Name = $name; Exempt = $exempt })
            }
        } finally {
            if ($book) { $book.Close($false) }
            if ($excel) { $excel.Quit() }
            foreach ($obj in @($sheet, $book, $excel)) {
                if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
            }
        }
    } else {
        $raw = Import-Csv -LiteralPath $Source -Encoding UTF8
        $headers = @($raw[0].PSObject.Properties.Name)
        if ($headers -ccontains '学号' -and $headers -ccontains '姓名') {
            foreach ($row in $raw) {
                $id = ([string]$row.'学号').Trim()
                $name = ([string]$row.'姓名').Trim()
                if (-not $id -and -not $name) { continue }
                $exempt = ([string]$row.'是否免签').Trim()
                if ($exempt -eq '') { $exempt = '0' }
                $rows.Add([pscustomobject]@{ Id = $id; Name = $name; Exempt = $exempt })
            }
        } else {
            # 兼容英文表头 Id,Name,Exempt
            foreach ($row in $raw) {
                $id = ([string]$row.Id).Trim()
                $name = ([string]$row.Name).Trim()
                if (-not $id -and -not $name) { continue }
                $exempt = ([string]$row.Exempt).Trim()
                if ($exempt -eq '') { $exempt = '0' }
                $rows.Add([pscustomobject]@{ Id = $id; Name = $name; Exempt = $exempt })
            }
        }
    }
    if ($rows.Count -eq 0) { throw '名单里没有读到任何学生记录。' }
    $seen = @{}
    foreach ($row in $rows) {
        if ($row.Id -notmatch '^\d+$' -or -not $row.Name -or $row.Exempt -cnotin @('0','1') -or $seen.ContainsKey($row.Id)) {
            throw "名单存在无效或重复的记录：学号 [$($row.Id)] 姓名 [$($row.Name)] 是否免签 [$($row.Exempt)]。是否免签只能填 0（正常签到）或 1（免签）。"
        }
        $seen[$row.Id] = $true
    }
    $lines = @('Id,Name,Exempt') + @($rows | ForEach-Object { "$($_.Id),$($_.Name),$($_.Exempt)" })
    [IO.File]::WriteAllLines($rosterPath, $lines, (New-Object Text.UTF8Encoding($true)))
    return $rows.Count
}
