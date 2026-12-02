[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$service = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $service
. (Join-Path $service 'import-roster.ps1')

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$taskName = '晚点名夜间导出'
$configPath = Join-Path $service 'config.json'
$classSettingsPath = Join-Path $service 'class-settings.json'
$passwordDir = Join-Path $service '登录密码'
$passwordPath = Join-Path $passwordDir '密码.txt'
$rosterPath = Join-Path $service 'data\weekly-roster.csv'
$timeFilePath = Join-Path $service '定时运行时间.txt'

function Read-ExistingJson([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    try { return Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json } catch { return $null }
}

$config = Read-ExistingJson $configPath
if ($config -and $config.PSObject.Properties['scheduledTaskName'] -and -not [string]::IsNullOrWhiteSpace([string]$config.scheduledTaskName)) {
    $taskName = ([string]$config.scheduledTaskName).Trim()
}
$defaults = @{
    account = if ($config -and $config.loginAccount) { [string]$config.loginAccount } else { '' }
    gradeYear = ''
    weeklyTag = ''
    runTime = if (Test-Path -LiteralPath $timeFilePath -PathType Leaf) { (Get-Content -LiteralPath $timeFilePath -Raw -Encoding UTF8).Trim() } else { '23:00' }
    manualImageDir = if ($config -and $config.outputDirectory) { [string]$config.outputDirectory } else { 'outputs' }
    nightImageDir = if ($config -and $config.nightImageDirectory) { [string]$config.nightImageDirectory } else { 'outputs\11点未点名单\图片' }
    weeklyDir = if ($config -and $config.nightWeeklyDirectory) { [string]$config.nightWeeklyDirectory } else { 'outputs\11点未点名单\周表' }
}
$classSettings = Read-ExistingJson $classSettingsPath
if ($classSettings) {
    if ($classSettings.gradeYear) { $defaults.gradeYear = [string]$classSettings.gradeYear }
    if ($classSettings.weeklyFileTag) { $defaults.weeklyTag = [string]$classSettings.weeklyFileTag }
}

# ---------- 界面 ----------
$form = New-Object Windows.Forms.Form
$form.Text = '晚点名自动导出 · 初始配置'
$form.Size = New-Object Drawing.Size(620, 620)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.Font = New-Object Drawing.Font('Microsoft YaHei', 9)

function Add-Label([string]$Text, [int]$X, [int]$Y) {
    $label = New-Object Windows.Forms.Label
    $label.Text = $Text
    $label.AutoSize = $true
    $label.Location = New-Object Drawing.Point($X, $Y)
    $form.Controls.Add($label)
    return $label
}
function Add-TextBox([int]$X, [int]$Y, [int]$Width, [string]$Value) {
    $box = New-Object Windows.Forms.TextBox
    $box.Location = New-Object Drawing.Point($X, $Y)
    $box.Width = $Width
    $box.Text = $Value
    $form.Controls.Add($box)
    return $box
}

Add-Label '统一认证学号（保存后登录时自动填写）：' 24 20 | Out-Null
$accountBox = Add-TextBox 24 40 300 $defaults.account

Add-Label '统一认证密码：' 24 72 | Out-Null
$passwordBox = New-Object Windows.Forms.TextBox
$passwordBox.Location = New-Object Drawing.Point(24, 92)
$passwordBox.Width = 300
$passwordBox.UseSystemPasswordChar = $true
$form.Controls.Add($passwordBox)
$note1 = Add-Label '（留空表示沿用之前保存的密码）' 336 96

Add-Label '年级四位年份（例如 2023）：' 24 124 | Out-Null
$gradeBox = Add-TextBox 24 144 120 $defaults.gradeYear

Add-Label '周表文件名中的年级标识（例如 23级本）：' 24 176 | Out-Null
$weeklyTagBox = Add-TextBox 24 196 200 $defaults.weeklyTag
$note2 = Add-Label '生成的周表名形如 2026.11.23-29晚点名未签到情况统计（23级本）.xlsx' 240 200

Add-Label '每晚自动运行时间（HH:mm，北京时间）：' 24 228 | Out-Null
$timeBox = Add-TextBox 24 248 100 $defaults.runTime

Add-Label '年级学生名单（表头：学号、姓名、是否免签；免签填 是/否 或 1/0）：' 24 280 | Out-Null
$rosterBox = Add-TextBox 24 300 420 ''
$rosterBox.ReadOnly = $true
$browseRoster = New-Object Windows.Forms.Button
$browseRoster.Text = '浏览…'
$browseRoster.Location = New-Object Drawing.Point(456, 298)
$browseRoster.Width = 80
$form.Controls.Add($browseRoster)

Add-Label '手动导出图片保存位置：' 24 332 | Out-Null
$manualDirBox = Add-TextBox 24 352 420 $defaults.manualImageDir
$browseManual = New-Object Windows.Forms.Button
$browseManual.Text = '浏览…'
$browseManual.Location = New-Object Drawing.Point(456, 350)
$browseManual.Width = 80
$form.Controls.Add($browseManual)

Add-Label '每晚自动图片保存位置：' 24 384 | Out-Null
$nightDirBox = Add-TextBox 24 404 420 $defaults.nightImageDir
$browseNight = New-Object Windows.Forms.Button
$browseNight.Location = New-Object Drawing.Point(456, 402)
$browseNight.Width = 80
$browseNight.Text = '浏览…'
$form.Controls.Add($browseNight)

Add-Label '每周汇总表（周表）保存位置：' 24 436 | Out-Null
$weeklyDirBox = Add-TextBox 24 456 420 $defaults.weeklyDir
$browseWeekly = New-Object Windows.Forms.Button
$browseWeekly.Text = '浏览…'
$browseWeekly.Location = New-Object Drawing.Point(456, 454)
$browseWeekly.Width = 80
$form.Controls.Add($browseWeekly)

$hint = Add-Label '周表模板由程序自动维护（首次自动生成，之后每周沿用上周格式），无需自己准备。' 24 492

$saveButton = New-Object Windows.Forms.Button
$saveButton.Text = '保存配置'
$saveButton.Size = New-Object Drawing.Size(110, 32)
$saveButton.Location = New-Object Drawing.Point(210, 528)
$form.Controls.Add($saveButton)
$form.AcceptButton = $saveButton

$cancelButton = New-Object Windows.Forms.Button
$cancelButton.Text = '取消'
$cancelButton.Size = New-Object Drawing.Size(80, 32)
$cancelButton.Location = New-Object Drawing.Point(335, 528)
$cancelButton.DialogResult = [Windows.Forms.DialogResult]::Cancel
$form.Controls.Add($cancelButton)
$form.CancelButton = $cancelButton

# 浏览按钮
$browseRoster.Add_Click({
    $dialog = New-Object Windows.Forms.OpenFileDialog
    $dialog.Filter = '学生名单 (xlsx 和 CSV)|*.xlsx;*.csv|全部文件|*.*'
    $dialog.Title = '选择年级学生名单'
    if ($dialog.ShowDialog() -eq [Windows.Forms.DialogResult]::OK) { $rosterBox.Text = $dialog.FileName }
})
foreach ($pair in @(@($browseManual, $manualDirBox), @($browseNight, $nightDirBox), @($browseWeekly, $weeklyDirBox))) {
    $pair[0].Add_Click({
        $box = $pair[1]
        $dialog = New-Object Windows.Forms.FolderBrowserDialog
        $dialog.Description = '选择保存位置'
        if ($dialog.ShowDialog() -eq [Windows.Forms.DialogResult]::OK) { $box.Text = $dialog.SelectedPath }
    }.GetNewClosure())
}

$saveButton.Add_Click({
    try {
        $account = $accountBox.Text.Trim()
        $password = $passwordBox.Text
        $gradeYear = $gradeBox.Text.Trim()
        $weeklyTag = $weeklyTagBox.Text.Trim()
        $runTime = $timeBox.Text.Trim()
        $manualDir = $manualDirBox.Text.Trim()
        $nightDir = $nightDirBox.Text.Trim()
        $weeklyDir = $weeklyDirBox.Text.Trim()

        if (-not $account) { throw '请填写统一认证学号，保存后程序会自动填写学号和密码登录。' }
        if ($gradeYear -cnotmatch '^\d{4}$') { throw '年级年份必须是四位数字，例如 2023。' }
        if (-not $weeklyTag) { throw '周表年级标识不能为空，例如 23级本。' }
        if ($runTime -cnotmatch '^([01][0-9]|2[0-3]):[0-5][0-9]$') { throw '运行时间格式必须是 HH:mm，例如 23:00。' }
        if (-not $manualDir -or -not $nightDir -or -not $weeklyDir) { throw '三个保存位置都必须填写。' }
        if (-not $password -and -not (Test-Path -LiteralPath $passwordPath -PathType Leaf)) { throw '请输入统一认证密码。' }

        # 写 class-settings.json（沿用已有的班级名称，没有则用年级标识）
        $className = if ($classSettings -and $classSettings.className) { [string]$classSettings.className } else { "$gradeYear 级" }
        $classAliases = if ($classSettings -and $classSettings.classAliases) { @($classSettings.classAliases) } else { @($className) }
        $classImageSuffix = if ($classSettings -and $classSettings.classImageSuffix) { [string]$classSettings.classImageSuffix } else { '本班' }
        $legacyTag = if ($classSettings -and $classSettings.weeklyLegacyFileTag) { [string]$classSettings.weeklyLegacyFileTag } else { '' }
        $settingsObject = [ordered]@{
            className = $className
            classAliases = $classAliases
            gradeYear = $gradeYear
            classImageSuffix = $classImageSuffix
            weeklyFileTag = $weeklyTag
            weeklyLegacyFileTag = $legacyTag
        }
        [IO.File]::WriteAllText($classSettingsPath, ($settingsObject | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding($true)))

        # 写 config.json（保留未涉及的字段）
        if (-not ($config -and (Test-Path -LiteralPath $configPath -PathType Leaf))) {
            Copy-Item -LiteralPath (Join-Path $service 'config.example.json') -Destination $configPath -Force
            $config = Read-ExistingJson $configPath
        }
        $config | Add-Member -NotePropertyName loginAccount -NotePropertyValue $account -Force
        $config | Add-Member -NotePropertyName outputDirectory -NotePropertyValue $manualDir -Force
        $config | Add-Member -NotePropertyName nightImageDirectory -NotePropertyValue $nightDir -Force
        $config | Add-Member -NotePropertyName nightWeeklyDirectory -NotePropertyValue $weeklyDir -Force
        [IO.File]::WriteAllText($configPath, ($config | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($true)))

        # 写密码
        if ($password) {
            [void](New-Item -ItemType Directory -Path $passwordDir -Force)
            [IO.File]::WriteAllText($passwordPath, $password, (New-Object Text.UTF8Encoding($true)))
        }

        # 导入名单
        $rosterMessage = '未改动'
        if ($rosterBox.Text.Trim()) {
            $count = Import-RosterFile -Source $rosterBox.Text.Trim()
            $rosterMessage = "已导入 $count 人"
        } elseif (-not (Test-Path -LiteralPath $rosterPath -PathType Leaf)) {
            throw '请选择年级学生名单文件（每晚自动导出和周表都需要它）。'
        }

        # 运行时间 + 定时任务
        [IO.File]::WriteAllText($timeFilePath, "$runTime`r`n", (New-Object Text.UTF8Encoding($true)))
        $parts = $runTime.Split(':')
        $runAt = [datetime]::Today.AddHours([int]$parts[0]).AddMinutes([int]$parts[1])
        $existingTask = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
        $needRegister = $true
        if ($existingTask) {
            $existingAction = [string]$existingTask.Actions[0].Arguments
            if ($existingAction -like "*$service*") {
                $needRegister = $true   # 同一目录，直接更新触发时间
            } else {
                $answer = [Windows.Forms.MessageBox]::Show(
                    "已存在同名定时任务【$taskName】，当前指向：`n$existingAction`n`n是否改为指向本程序？",
                    '定时任务冲突', 'YesNo', 'Warning')
                $needRegister = ($answer -eq [Windows.Forms.DialogResult]::Yes)
            }
        }
        if ($needRegister) {
            $action = New-ScheduledTaskAction -Execute (Join-Path $env:SystemRoot 'System32\wscript.exe') `
                -Argument ('"{0}"' -f (Join-Path $service 'run-night-hidden.vbs')) -WorkingDirectory $service
            $trigger = New-ScheduledTaskTrigger -Daily -At $runAt
            $principal = New-ScheduledTaskPrincipal -UserId ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name) `
                -LogonType Interactive -RunLevel Limited
            Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal `
                -Description '晚点名未签到名单：每天定时自动导出图片并更新周表' -Force | Out-Null
        }

        # 桌面快捷方式
        try {
            $desktop = [Environment]::GetFolderPath('Desktop')
            $wsh = New-Object -ComObject WScript.Shell
            foreach ($item in @(
                @{ Name = '启动导出.lnk'; Target = (Join-Path $service '启动导出.cmd') },
                @{ Name = '配置向导.lnk'; Target = (Join-Path $service '配置向导.vbs') },
                @{ Name = '修改自动运行时间.lnk'; Target = (Join-Path $service 'edit-night-time.vbs') },
                @{ Name = '自动运行开关.lnk'; Target = (Join-Path $service 'edit-night-switch.vbs') }
            )) {
                $link = $wsh.CreateShortcut((Join-Path $desktop $item.Name))
                $link.TargetPath = $item.Target
                $link.WorkingDirectory = $service
                $link.Save()
            }
        } catch {
            # 快捷方式失败不阻断保存
        }

        [Windows.Forms.MessageBox]::Show(
            "配置已保存！`n`n账号/密码：已写入本地（$rosterMessage）`n年级：$gradeYear（周表标识 $weeklyTag）`n每晚 $runTime 自动运行`n手动图片：$manualDir`n夜间图片：$nightDir`n周表：$weeklyDir`n`n桌面已创建快捷方式，双击【启动导出】即可手动导出一次试试。",
            '保存成功', 'OK', 'Information') | Out-Null
        $form.Close()
    } catch {
        [Windows.Forms.MessageBox]::Show("保存失败：$($_.Exception.Message)", '初始配置', 'OK', 'Error') | Out-Null
    }
})

[void]$form.ShowDialog()
$form.Dispose()
