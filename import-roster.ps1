# 名单导入：把 xlsx 或 CSV 名单转换为 data\weekly-roster.csv（Id,Name,Exempt）。
# 被 配置向导.ps1 使用。调用方需已定义 $service、$rosterPath。

function ConvertTo-RosterExempt {
    param([AllowEmptyString()][string]$Value)
    $text = $Value.Trim()
    if (-not $text -or $text -cin @('0', '否', '无', '正常', '正常签到')) { return '0' }
    if ($text -cin @('1', '是', '免签', '无需签到')) { return '1' }
    return $text
}

function Import-RosterFile([string]$Source) {
    [void](New-Item -ItemType Directory -Path (Join-Path $service 'data') -Force)
    $rows = New-Object 'Collections.Generic.List[object]'
    if ([IO.Path]::GetExtension($Source) -ieq '.xlsx') {
        $excel = $null; $book = $null; $sheet = $null
        try {
            $excel = New-Object -ComObject Excel.Application
            $excel.Visible = $false; $excel.DisplayAlerts = $false
            $book = $excel.Workbooks.Open([IO.Path]::GetFullPath($Source), 0, $true)

            # 不固定第一个工作表或第一行：可能有隐藏表、说明行，逐表寻找完整表头。
            $columns = $null
            $headerRow = 0
            $detected = New-Object 'Collections.Generic.List[string]'
            foreach ($candidate in $book.Worksheets) {
                $used = $candidate.UsedRange
                $firstRow = [int]$used.Row
                $lastHeaderRow = [Math]::Min($firstRow + 9, $firstRow + [int]$used.Rows.Count - 1)
                $firstColumn = [int]$used.Column
                $lastColumn = $firstColumn + [int]$used.Columns.Count - 1
                $firstRowHeadings = New-Object 'Collections.Generic.List[string]'

                for ($r = $firstRow; $r -le $lastHeaderRow; $r++) {
                    $candidateColumns = @{}
                    for ($c = $firstColumn; $c -le $lastColumn; $c++) {
                        # Value2 不受列宽和显示格式影响；去掉全角空格、零宽字符等不可见空白。
                        $heading = (([string]$candidate.Cells.Item($r, $c).Value2) -replace '[\s 　﻿]', '')
                        if ($heading -and -not $candidateColumns.ContainsKey($heading)) {
                            $candidateColumns[$heading] = $c
                            if ($r -eq $firstRow) { $firstRowHeadings.Add($heading) }
                        }
                    }
                    $complete = $true
                    foreach ($name in @('学号', '姓名', '是否免签')) {
                        if (-not $candidateColumns.ContainsKey($name)) { $complete = $false; break }
                    }
                    if ($complete) {
                        $sheet = $candidate
                        $columns = $candidateColumns
                        $headerRow = $r
                        break
                    }
                }
                $detected.Add("$($candidate.Name)：$($firstRowHeadings -join '、')")
                if ($sheet) { break }
            }
            if (-not $sheet) {
                throw "未找到完整表头【学号、姓名、是否免签】。检测到的工作表：$($detected -join '；')"
            }

            $lastRow = [int]$sheet.UsedRange.Row + [int]$sheet.UsedRange.Rows.Count - 1
            for ($r = $headerRow + 1; $r -le $lastRow; $r++) {
                # 学号可能是 Excel 数值型，用 Value2 读取避免科学计数法。
                $idRaw = $sheet.Cells.Item($r, $columns['学号']).Value2
                $id = if ($idRaw -is [double]) { $idRaw.ToString('0') } elseif ($null -ne $idRaw) { ([string]$idRaw).Trim() } else { '' }
                $name = ([string]$sheet.Cells.Item($r, $columns['姓名']).Value2).Trim()
                $exempt = ConvertTo-RosterExempt -Value ([string]$sheet.Cells.Item($r, $columns['是否免签']).Value2)
                if (-not $id -and -not $name) { continue }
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
                $exempt = ConvertTo-RosterExempt -Value ([string]$row.'是否免签')
                $rows.Add([pscustomobject]@{ Id = $id; Name = $name; Exempt = $exempt })
            }
        } else {
            # 兼容英文表头 Id,Name,Exempt
            foreach ($row in $raw) {
                $id = ([string]$row.Id).Trim()
                $name = ([string]$row.Name).Trim()
                if (-not $id -and -not $name) { continue }
                $exempt = ConvertTo-RosterExempt -Value ([string]$row.Exempt)
                $rows.Add([pscustomobject]@{ Id = $id; Name = $name; Exempt = $exempt })
            }
        }
    }
    if ($rows.Count -eq 0) { throw '名单里没有读到任何学生记录。' }
    $seen = @{}
    foreach ($row in $rows) {
        if ($row.Id -notmatch '^\d+$' -or -not $row.Name -or $row.Exempt -cnotin @('0','1') -or $seen.ContainsKey($row.Id)) {
            throw "名单存在无效或重复的记录：学号 [$($row.Id)] 姓名 [$($row.Name)] 是否免签 [$($row.Exempt)]。是否免签可填 0/1 或 否/是，留空按否处理。"
        }
        $seen[$row.Id] = $true
    }
    $lines = @('Id,Name,Exempt') + @($rows | ForEach-Object { "$($_.Id),$($_.Name),$($_.Exempt)" })
    [IO.File]::WriteAllLines($rosterPath, $lines, (New-Object Text.UTF8Encoding($true)))
    return $rows.Count
}
