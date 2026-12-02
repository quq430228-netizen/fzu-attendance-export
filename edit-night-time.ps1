param([string]$ApplyTime)

$ErrorActionPreference = 'Stop'
$serviceRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$timeFile = Join-Path $serviceRoot '定时运行时间.txt'
$taskName = '晚点名夜间导出'
$taskConfigPath = Join-Path $serviceRoot 'config.json'
if (Test-Path -LiteralPath $taskConfigPath -PathType Leaf) {
    try {
        $taskConfig = Get-Content -LiteralPath $taskConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($taskConfig.PSObject.Properties['scheduledTaskName'] -and -not [string]::IsNullOrWhiteSpace([string]$taskConfig.scheduledTaskName)) {
            $taskName = ([string]$taskConfig.scheduledTaskName).Trim()
        }
    } catch {}
}
$timePattern = '^([01][0-9]|2[0-3]):[0-5][0-9]$'

function Get-CurrentTime {
    $value = (Get-Content -LiteralPath $timeFile -Raw -Encoding UTF8).Trim()
    if ($value -cnotmatch $timePattern) { throw '定时运行时间.txt 格式错误，请联系维护人员。' }
    return $value
}

function Set-RunTime {
    param([string]$NewTime)
    if ($NewTime -cnotmatch $timePattern) { throw '请输入 00:00 到 23:59 之间的北京时间。' }

    $oldTime = Get-CurrentTime
    $task = Get-ScheduledTask -TaskName $taskName -ErrorAction Stop
    $oldTriggers = @($task.Triggers)
    $parts = $NewTime.Split(':')
    $runAt = [datetime]::Today.AddHours([int]$parts[0]).AddMinutes([int]$parts[1])
    $newTrigger = New-ScheduledTaskTrigger -Daily -At $runAt
    $taskChanged = $false
    try {
        Set-ScheduledTask -TaskName $taskName -Trigger $newTrigger -ErrorAction Stop | Out-Null
        $taskChanged = $true
        [IO.File]::WriteAllText($timeFile, "$NewTime`r`n", (New-Object Text.UTF8Encoding($true)))
    } catch {
        $failure = $_
        if ($taskChanged) {
            try { Set-ScheduledTask -TaskName $taskName -Trigger $oldTriggers -ErrorAction Stop | Out-Null } catch {}
        }
        try { [IO.File]::WriteAllText($timeFile, "$oldTime`r`n", (New-Object Text.UTF8Encoding($true))) } catch {}
        throw $failure
    }
}

if ($ApplyTime) {
    Set-RunTime -NewTime $ApplyTime
    Write-Output "每天北京时间 $ApplyTime 自动运行。"
    exit 0
}

Add-Type -AssemblyName System.Windows.Forms
[Windows.Forms.Application]::EnableVisualStyles()
$form = New-Object Windows.Forms.Form
$form.Text = '修改自动运行时间'
$form.Size = New-Object Drawing.Size(390, 195)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.MinimizeBox = $false
$form.TopMost = $true

$label = New-Object Windows.Forms.Label
$label.Text = '选择每天自动导出的北京时间：'
$label.AutoSize = $true
$label.Location = New-Object Drawing.Point(22, 20)
$form.Controls.Add($label)

$picker = New-Object Windows.Forms.DateTimePicker
$picker.Format = 'Custom'
$picker.CustomFormat = 'HH:mm'
$picker.ShowUpDown = $true
$picker.Width = 110
$picker.Location = New-Object Drawing.Point(25, 54)
try {
    $current = Get-CurrentTime
    $parts = $current.Split(':')
    $picker.Value = [datetime]::Today.AddHours([int]$parts[0]).AddMinutes([int]$parts[1])
} catch {
    [Windows.Forms.MessageBox]::Show($_.Exception.Message, '无法读取运行时间', 'OK', 'Error') | Out-Null
    exit 1
}
$form.Controls.Add($picker)

$hint = New-Object Windows.Forms.Label
$hint.Text = '保存后立即更新 Windows 定时任务。'
$hint.AutoSize = $true
$hint.Location = New-Object Drawing.Point(22, 94)
$form.Controls.Add($hint)

$saveButton = New-Object Windows.Forms.Button
$saveButton.Text = '保存'
$saveButton.Size = New-Object Drawing.Size(75, 28)
$saveButton.Location = New-Object Drawing.Point(199, 120)
$saveButton.Add_Click({ $form.DialogResult = [Windows.Forms.DialogResult]::OK })
$form.Controls.Add($saveButton)
$form.AcceptButton = $saveButton

$cancelButton = New-Object Windows.Forms.Button
$cancelButton.Text = '取消'
$cancelButton.Size = New-Object Drawing.Size(75, 28)
$cancelButton.Location = New-Object Drawing.Point(282, 120)
$cancelButton.Add_Click({ $form.DialogResult = [Windows.Forms.DialogResult]::Cancel })
$form.Controls.Add($cancelButton)
$form.CancelButton = $cancelButton

$dialogResult = $form.ShowDialog()
if ($dialogResult -ne [Windows.Forms.DialogResult]::OK) { exit 0 }

$newTime = $picker.Value.ToString('HH:mm')
try {
    Set-RunTime -NewTime $newTime
    [Windows.Forms.MessageBox]::Show("已设置为每天北京时间 $newTime 自动运行。", '保存成功', 'OK', 'Information') | Out-Null
} catch {
    [Windows.Forms.MessageBox]::Show("保存失败：$($_.Exception.Message)", '修改自动运行时间', 'OK', 'Error') | Out-Null
    exit 1
}
