function Get-ClassRows {
    param([object[]]$Rows, $Settings)
    @($Rows | Where-Object { $Settings.classAliases -ccontains ([string]$_.Class).Trim() })
}

function Get-ListFingerprint {
    param([object[]]$Rows, [string]$ClassName)
    [string[]]$lines = @($Rows | ForEach-Object {
        @(([string]$_.Name).Trim(), ([string]$_.Id).Trim(), $ClassName) | ConvertTo-Json -Compress
    })
    [Array]::Sort($lines, [StringComparer]::Ordinal)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes(($lines -join "`n"))))).Replace('-', '').ToLowerInvariant() }
    finally { $sha.Dispose() }
}

function Get-FileSha256 {
    param([string]$Path)
    $stream=[IO.File]::OpenRead($Path)
    $sha=[Security.Cryptography.SHA256]::Create()
    try { ([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-','') }
    finally {$sha.Dispose();$stream.Dispose()}
}

function Write-AtomicJson {
    param([string]$Path, $Value)
    $temp = $Path + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    $json = $Value | ConvertTo-Json -Depth 20
    [IO.File]::WriteAllText($temp, $json, (New-Object Text.UTF8Encoding($true)))
    if ([IO.File]::Exists($Path)) {
        $backup = $Path + '.bak'
        [IO.File]::Replace($temp, $Path, $backup)
        if ([IO.File]::Exists($backup)) { [IO.File]::Delete($backup) }
    }
    else { [IO.File]::Move($temp, $Path) }
}

function Initialize-AttendanceRenderer {
    Add-Type -AssemblyName System.Drawing
    if ('AttendanceImageRenderer' -as [type]) { return }
    Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Drawing.Text;

public static class AttendanceImageRenderer {
    private const int Width = 1800;
    private const int Left = 40;
    private const int TableTop = 218;
    private static readonly int[] Columns = { 460, 320, 940 };

    public static void Save(string[][] rows, string title, string queryDate, string capturedAt, string destination, bool fullRoster) {
        if (rows == null) throw new ArgumentNullException("rows");
        using (var bodyFont = new Font("Microsoft YaHei", 30f, FontStyle.Regular, GraphicsUnit.Pixel))
        using (var headerFont = new Font("Microsoft YaHei", 32f, FontStyle.Bold, GraphicsUnit.Pixel))
        using (var titleFont = new Font("Microsoft YaHei", 47f, FontStyle.Bold, GraphicsUnit.Pixel))
        using (var infoFont = new Font("Microsoft YaHei", 27f, FontStyle.Regular, GraphicsUnit.Pixel))
        using (var format = new StringFormat())
        using (var measuring = new Bitmap(1, 1))
        using (var measureGraphics = Graphics.FromImage(measuring)) {
            format.Alignment = StringAlignment.Near;
            format.LineAlignment = StringAlignment.Center;
            format.Trimming = StringTrimming.None;
            int[] rowHeights = new int[rows.Length];
            int dataHeight = 0;
            for (int i = 0; i < rows.Length; i++) {
                if (rows[i] == null || rows[i].Length != 3)
                    throw new InvalidOperationException("名单行必须包含姓名、学号和班级。");
                int height = 66;
                for (int column = 0; column < 3; column++) {
                    string value = rows[i][column] ?? "";
                    if (value.Length == 0) throw new InvalidOperationException("名单行含有空白身份字段。");
                    SizeF measured = measureGraphics.MeasureString(value, bodyFont,
                        new SizeF(Columns[column] - 24, 10000), format);
                    height = Math.Max(height, (int)Math.Ceiling(measured.Height) + 16);
                }
                rowHeights[i] = height;
                dataHeight = checked(dataHeight + height);
            }
            if (rows.Length == 0) dataHeight = 150;
            int heightTotal = checked(TableTop + 76 + dataHeight + 86);
            using (var image = new Bitmap(Width, heightTotal, PixelFormat.Format24bppRgb))
            using (var graphics = Graphics.FromImage(image))
            using (var border = new Pen(Color.FromArgb(76, 88, 103), 2))
            using (var headerBrush = new SolidBrush(Color.FromArgb(234, 241, 248))) {
                graphics.Clear(Color.White);
                graphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                graphics.DrawString((fullRoster ? title + "晚点名签到情况" : title + "未签到名单"), titleFont, Brushes.Black,
                    new RectangleF(Left, 28, Width - 2 * Left, 75), format);
                graphics.DrawString("查询日期：" + queryDate + "    提取时间：" + capturedAt,
                    infoFont, Brushes.Black, new RectangleF(Left, 112, Width - 2 * Left, 55), format);
                graphics.FillRectangle(headerBrush, Left, TableTop, Width - 2 * Left, 76);
                string[] headers = { "学生姓名", "学号", fullRoster ? "签到情况" : "所在班级" };
                int x = Left;
                for (int column = 0; column < 3; column++) {
                    graphics.DrawString(headers[column], headerFont, Brushes.Black,
                        new RectangleF(x + 12, TableTop + 4, Columns[column] - 24, 68), format);
                    x += Columns[column];
                }
                int y = TableTop + 76;
                if (rows.Length == 0) {
                    graphics.DrawString("无人未签到", bodyFont, Brushes.Black,
                        new RectangleF(Left + 12, y, Width - 2 * Left - 24, dataHeight), format);
                    y += dataHeight;
                } else {
                    for (int i = 0; i < rows.Length; i++) {
                        x = Left;
                        for (int column = 0; column < 3; column++) {
                            graphics.DrawString(rows[i][column], bodyFont, Brushes.Black,
                                new RectangleF(x + 12, y + 4, Columns[column] - 24, rowHeights[i] - 8), format);
                            x += Columns[column];
                        }
                        y += rowHeights[i];
                        graphics.DrawLine(border, Left, y, Width - Left, y);
                    }
                }
                int lineX = Left;
                graphics.DrawRectangle(border, Left, TableTop, Width - 2 * Left, y - TableTop);
                for (int column = 0; column < 2; column++) {
                    lineX += Columns[column];
                    graphics.DrawLine(border, lineX, TableTop, lineX, y);
                }
                graphics.DrawLine(border, Left, TableTop + 76, Width - Left, TableTop + 76);
                graphics.DrawString("共 " + rows.Length + " 人", infoFont, Brushes.Black,
                    new RectangleF(Left, y + 15, Width - 2 * Left, 58), format);
                image.Save(destination, ImageFormat.Png);
            }
        }
    }
}
'@
}

function Save-DirectAttendanceImage {
    param([object[]]$Rows, [string]$Title, [string]$QueryDate, [string]$CapturedAt,
          [string]$OutputDirectory, [string]$RunTimestamp, [string]$Suffix, [switch]$FullRoster)
    Initialize-AttendanceRenderer
    $destination = Join-Path $OutputDirectory ("${RunTimestamp}_${Suffix}.png")
    if (Test-Path -LiteralPath $destination) { throw "目标图片已存在：$destination" }
    $matrix = [Array]::CreateInstance([string[]], $Rows.Count)
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $matrix[$i] = [string[]]@([string]$Rows[$i].Name, [string]$Rows[$i].Id, [string]$Rows[$i].Class)
    }
    [AttendanceImageRenderer]::Save($matrix, $Title, $QueryDate, $CapturedAt, $destination, [bool]$FullRoster)
    return $destination
}

function Get-NightAttendanceRows {
    param([object[]]$UnsignedRows, [string]$RosterPath)

    $unsigned = @{}
    foreach ($record in $UnsignedRows) {
        $id = [string]$record.Id
        $name = [string]$record.Name
        if ($unsigned.ContainsKey($id) -and $unsigned[$id] -cne $name) { throw "同一未签到学号对应不同姓名：$id" }
        $unsigned[$id] = $name
    }
    $seen = @{}
    $roster = @(Import-Csv -LiteralPath $RosterPath -Encoding UTF8 | Sort-Object Id)
    if (-not $roster.Count) { throw "周表年级名单为空：$RosterPath" }
    foreach ($student in $roster) {
        $id = ([string]$student.Id).Trim()
        $name = ([string]$student.Name).Trim()
        if ($id -notmatch '^\d+$' -or -not $name -or $student.Exempt -cnotin @('0','1') -or $seen.ContainsKey($id)) {
            throw "周表年级名单存在无效或重复的记录：$RosterPath"
        }
        $seen[$id] = $true
        if ($unsigned.ContainsKey($id) -and $unsigned[$id] -cne $name) { throw "年级名单与未签到记录姓名不一致：$id" }
        $status = if ($student.Exempt -ceq '1') { '无需签到' } elseif ($unsigned.ContainsKey($id)) { '未签到（1）' } else { '已签到（0）' }
        [pscustomobject]@{Id=$id; Name=$name; Class=$status}
    }
}

function New-EmptyAttendanceImages {
    param([string]$OutputDirectory, [string]$RunTimestamp, [string]$QueryDate, $ClassSettings, [switch]$GradeOnly, [string]$RosterPath)
    $capturedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $gradeRows = @()
    if ($GradeOnly) { $gradeRows = @(Get-NightAttendanceRows -UnsignedRows @() -RosterPath $RosterPath) }
    $grade = Save-DirectAttendanceImage -FullRoster:$GradeOnly -Rows $gradeRows -Title '全年级' -QueryDate $QueryDate -CapturedAt $capturedAt -OutputDirectory $OutputDirectory -RunTimestamp $RunTimestamp -Suffix '全级'
    $own = if ($GradeOnly) { $null } else { Save-DirectAttendanceImage -Rows @() -Title ([string]$ClassSettings.className) -QueryDate $QueryDate -CapturedAt $capturedAt -OutputDirectory $OutputDirectory -RunTimestamp $RunTimestamp -Suffix ([string]$ClassSettings.classImageSuffix) }
    return [pscustomobject]@{gradeCount=0;classCount=0;gradeImage=$grade;classImage=$own}
}

function New-EmptyAttendanceWorkbook {
    param([string]$Path,[string]$QueryDate)
    $excel=$null;$book=$null;$sheet=$null
    try{
        $excel=New-Object -ComObject Excel.Application
        $excel.Visible=$false;$excel.DisplayAlerts=$false
        $book=$excel.Workbooks.Add();$sheet=$book.Worksheets.Item(1)
        $headers=@('日期','学生姓名','学号','所在班级','签到状态')
        for($i=0;$i -lt $headers.Count;$i++){$sheet.Cells.Item(1,$i+1)=$headers[$i]}
        $book.SaveAs($Path,51)
        $book.Close($false);$book=$null
    }finally{
        if($book){$book.Close($false)}
        if($excel){$excel.Quit()}
        foreach($obj in @($sheet,$book,$excel)){if($obj){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)}}
    }
}

function Export-AttendanceImages {
    param([string]$SourcePath, [string]$OutputDirectory, [string]$RunTimestamp, [string]$QueryDate, $ClassSettings, [switch]$GradeOnly, [string]$RosterPath)
    $excel=$null; $book=$null; $sheet=$null
    $rows=New-Object 'Collections.Generic.List[object]'
    $capturedAt=Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    try {
        $excel=New-Object -ComObject Excel.Application
        $excel.Visible=$false; $excel.DisplayAlerts=$false; $excel.ScreenUpdating=$false
        $book=$excel.Workbooks.Open($SourcePath,0,$true)
        $sheet=$book.Worksheets.Item(1)
        $map=@{}
        for($c=1;$c -le $sheet.UsedRange.Columns.Count;$c++) {
            $h=([string]$sheet.Cells.Item(1,$c).Text).Trim()
            if(@('日期','学生姓名','学号','所在班级','所在年级','签到状态') -ccontains $h) {
                if($map.ContainsKey($h)){throw "源文件有重复表头：$h"}; $map[$h]=$c
            }
        }
        foreach($h in @('日期','学生姓名','学号','所在班级','签到状态')) {if(!$map.ContainsKey($h)){throw "源文件缺少表头：$h"}}
        if($GradeOnly -and !$map.ContainsKey('所在年级')){throw '夜间源文件缺少所在年级，无法更新周表。'}
        for($r=2;$r -le $sheet.UsedRange.Rows.Count;$r++) {
            $date=([string]$sheet.Cells.Item($r,$map['日期']).Text).Trim()
            $name=([string]$sheet.Cells.Item($r,$map['学生姓名']).Text).Trim()
            $id=([string]$sheet.Cells.Item($r,$map['学号']).Text).Trim()
            $class=([string]$sheet.Cells.Item($r,$map['所在班级']).Text).Trim()
            $status=([string]$sheet.Cells.Item($r,$map['签到状态']).Text).Trim()
            $year=if($GradeOnly){([string]$sheet.Cells.Item($r,$map['所在年级']).Text).Trim()}else{''}
            if(!$date -and !$name -and !$id -and !$class -and !$status){continue}
            if($date -cne $QueryDate -or $status -cne '未签到'){throw "第 $r 行日期 [$date]、签到状态 [$status] 与查询日期 [$QueryDate] 不符，停止生成。"}
            if(!$name -or !$id -or !$class -or $id -match '[#Ee+]'){throw "第 $r 行身份字段不完整或学号显示异常，停止生成。"}
            $rows.Add([pscustomobject]@{Name=$name;Id=$id;Class=$class;Year=$year})
        }
        $book.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet); $sheet=$null
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book); $book=$null
        $own=@(Get-ClassRows -Rows $rows.ToArray() -Settings $ClassSettings)
        $weeklyRows=@($rows.ToArray() | Where-Object { $_.Year -ceq ([string]$ClassSettings.gradeYear) } | ForEach-Object { [pscustomobject]@{Id=[string]$_.Id;Name=[string]$_.Name} })
        $gradeRows = if ($GradeOnly) { @(Get-NightAttendanceRows -UnsignedRows $weeklyRows -RosterPath $RosterPath) } else { $rows.ToArray() }
        $grade=Save-DirectAttendanceImage -FullRoster:$GradeOnly -Rows @($gradeRows) -Title '全年级' -QueryDate $QueryDate -CapturedAt $capturedAt -OutputDirectory $OutputDirectory -RunTimestamp $RunTimestamp -Suffix '全级'
        $class=if ($GradeOnly) { $null } else { Save-DirectAttendanceImage -Rows $own -Title ([string]$ClassSettings.className) -QueryDate $QueryDate -CapturedAt $capturedAt -OutputDirectory $OutputDirectory -RunTimestamp $RunTimestamp -Suffix ([string]$ClassSettings.classImageSuffix) }

        $result=[pscustomobject]@{gradeCount=$rows.Count;classCount=$own.Count;gradeImages=@($grade);classImages=@();weeklyRows=$weeklyRows}
        if (!$GradeOnly) { $result.classImages=@($class) }
        return $result
    } finally {
        if($book){$book.Close($false)}
        if($excel){$excel.Quit()}
        foreach($obj in @($sheet,$book,$excel)){if($obj){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)}}
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}
