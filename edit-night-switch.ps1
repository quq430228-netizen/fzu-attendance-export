param([ValidateSet('On','Off')][string]$ApplyState, [switch]$SelfTest)

$ErrorActionPreference = 'Stop'
$serviceRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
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

function Get-NightEnabled {
    $task = Get-ScheduledTask -TaskName $taskName -TaskPath '\' -ErrorAction Stop
    return [bool]$task.Settings.Enabled
}

function Set-NightEnabled([bool]$Enabled) {
    if ($Enabled) {
        Enable-ScheduledTask -TaskName $taskName -TaskPath '\' -ErrorAction Stop | Out-Null
    } else {
        Disable-ScheduledTask -TaskName $taskName -TaskPath '\' -ErrorAction Stop | Out-Null
    }
    if ((Get-NightEnabled) -ne $Enabled) { throw '保存后的任务状态与选择不一致，请重新打开检查。' }
}

if ($ApplyState) {
    Set-NightEnabled ($ApplyState -eq 'On')
    Write-Output ('自动运行：' + $(if (Get-NightEnabled) { '开启' } else { '关闭' }))
    exit 0
}

Add-Type -AssemblyName System.Windows.Forms
[Windows.Forms.Application]::EnableVisualStyles()
try {
    $enabled = Get-NightEnabled
    $time = (Get-Content -LiteralPath (Join-Path $serviceRoot '定时运行时间.txt') -Raw -Encoding UTF8).Trim()
    if ($time -notmatch '^([01][0-9]|2[0-3]):[0-5][0-9]$') { throw '自动运行时间格式无效。' }
} catch {
    if ($SelfTest) { throw }
    [Windows.Forms.MessageBox]::Show($_.Exception.Message, '无法读取自动运行设置', 'OK', 'Error') | Out-Null
    exit 1
}

$form = New-Object Windows.Forms.Form
$form.Text = '自动运行开关'
$form.ClientSize = New-Object Drawing.Size(410, 200)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.MinimizeBox = $false
$form.TopMost = $true

$label = New-Object Windows.Forms.Label
$label.Text = "每天北京时间 $time 自动导出："
$label.AutoSize = $true
$label.Location = New-Object Drawing.Point(24, 22)
$form.Controls.Add($label)

$choice = New-Object Windows.Forms.ComboBox
$choice.DropDownStyle = 'DropDownList'
$choice.Location = New-Object Drawing.Point(26, 55)
$choice.Width = 150
[void]$choice.Items.Add('开启')
[void]$choice.Items.Add('关闭')
$choice.SelectedIndex = if ($enabled) { 0 } else { 1 }
$form.Controls.Add($choice)

$hint = New-Object Windows.Forms.Label
$hint.Text = '假期选择“关闭”并保存，返校后改回“开启”。' + [Environment]::NewLine + '此开关控制定时导出；仍可双击“启动导出”手动运行。'
$hint.AutoSize = $true
$hint.Location = New-Object Drawing.Point(24, 96)
$form.Controls.Add($hint)

$save = New-Object Windows.Forms.Button
$save.Text = '保存'
$save.Size = New-Object Drawing.Size(75, 28)
$save.Location = New-Object Drawing.Point(216, 154)
$save.Add_Click({
    try {
        Set-NightEnabled ($choice.SelectedIndex -eq 0)
        $form.DialogResult = [Windows.Forms.DialogResult]::OK
        $form.Close()
    } catch {
        [Windows.Forms.MessageBox]::Show("保存失败：$($_.Exception.Message)", '自动运行开关', 'OK', 'Error') | Out-Null
    }
})
$form.Controls.Add($save)
$form.AcceptButton = $save
$cancel = New-Object Windows.Forms.Button
$cancel.Text = '取消'
$cancel.Size = New-Object Drawing.Size(75, 28)
$cancel.Location = New-Object Drawing.Point(306, 154)
$cancel.DialogResult = [Windows.Forms.DialogResult]::Cancel
$form.Controls.Add($cancel)
$form.CancelButton = $cancel
try {
    if ($SelfTest) {
        if ($choice.Items.Count -ne 2 -or ($choice.SelectedIndex -eq 0) -ne $enabled) { throw '开关界面状态检查失败。' }
        Write-Output ("开关界面通过；当前：" + $choice.SelectedItem + "；北京时间：$time")
    } else { [void]$form.ShowDialog() }
} finally { $form.Dispose() }
