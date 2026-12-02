[CmdletBinding()]
param(
    [switch]$SelfTest,
    [switch]$ConnectionTest,
    [switch]$ClickApplicationOnly,
    [switch]$ClickUnsignedOnly,
    [switch]$ClickExportConfirmOnly,
    [switch]$KeepBrowserOpen,
    [switch]$NightRun,
    [string]$QueryDate,
    [switch]$NoDialogs
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:ServiceRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$script:RunTimestamp = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss-fff'
$script:ConfigPath = Join-Path $script:ServiceRoot 'config.json'
$script:ClassSettingsPath = Join-Path $script:ServiceRoot 'class-settings.json'
$script:PasswordPath = Join-Path (Join-Path $script:ServiceRoot '登录密码') '密码.txt'
$script:CdpSocket = $null
$script:CdpCommandId = 0
$script:BrowserStarted = $false
$script:DownloadDirectory = $null
$script:LogFile = $null
$script:ConnectionTestProfile = $null
$script:EdgeProcess = $null
$script:InstanceMutex = $null
$script:InstanceMutexAcquired = $false
. (Join-Path $script:ServiceRoot 'attendance-data.ps1')

function Show-ResultMessage {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [Parameter(Mandatory = $true)][ValidateSet('Info', 'Error')][string]$Kind
    )

    if ($NoDialogs) {
        Write-Host $Message
        return
    }

    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        $icon = if ($Kind -eq 'Error') {
            [System.Windows.Forms.MessageBoxIcon]::Error
        } else {
            [System.Windows.Forms.MessageBoxIcon]::Information
        }
        [void][System.Windows.Forms.MessageBox]::Show(
            $Message,
            '晚点名未签到名单导出',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            $icon
        )
    } catch {
        Write-Host $Message
    }
}

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO'
    )

    $line = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Write-Host $line
    if ($script:LogFile) {
        Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8
    }
}

function Resolve-ConfiguredPath {
    param(
        [Parameter(Mandatory = $true)][string]$Value,
        [switch]$RelativeToService
    )

    $expanded = [Environment]::ExpandEnvironmentVariables($Value)
    if ($RelativeToService -and -not [System.IO.Path]::IsPathRooted($expanded)) {
        return [System.IO.Path]::GetFullPath((Join-Path $script:ServiceRoot $expanded))
    }
    return [System.IO.Path]::GetFullPath($expanded)
}

function Read-Configuration {
    if (-not (Test-Path -LiteralPath $script:ConfigPath -PathType Leaf)) {
        throw "找不到配置文件：$script:ConfigPath"
    }

    try {
        $config = Get-Content -LiteralPath $script:ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
    } catch {
        throw "config.json 格式无效：$($_.Exception.Message)"
    }

    foreach ($property in @('portalUrl', 'outputDirectory', 'logDirectory', 'profileDirectory', 'debuggingPort', 'timeouts', 'labels')) {
        if ($null -eq $config.$property) {
            throw "config.json 缺少配置项：$property"
        }
    }

    if (-not $config.PSObject.Properties['nightImageDirectory'] -or [string]::IsNullOrWhiteSpace([string]$config.nightImageDirectory)) {
        $config | Add-Member -NotePropertyName nightImageDirectory -NotePropertyValue 'outputs\11点未点名单\图片' -Force
    }
    if (-not $config.PSObject.Properties['nightWeeklyDirectory'] -or [string]::IsNullOrWhiteSpace([string]$config.nightWeeklyDirectory)) {
        $config | Add-Member -NotePropertyName nightWeeklyDirectory -NotePropertyValue 'outputs\11点未点名单\周表' -Force
    }

    $portalUri = $null
    if (-not [Uri]::TryCreate([string]$config.portalUrl, [UriKind]::Absolute, [ref]$portalUri) -or $portalUri.Scheme -ne 'https') {
        throw 'portalUrl 必须是有效的 HTTPS 地址。'
    }

    foreach ($timeoutName in @('pageSeconds', 'loginSeconds', 'downloadSeconds')) {
        if ([int]$config.timeouts.$timeoutName -le 0) {
            throw "超时时间必须大于 0：$timeoutName"
        }
    }

    if ([int]$config.debuggingPort -lt 1024 -or [int]$config.debuggingPort -gt 65535) {
        throw 'debuggingPort 必须是 1024 到 65535 之间的端口号。'
    }

    foreach ($labelName in @('application', 'queryMenu', 'statistics', 'reset', 'query', 'unsigned', 'export', 'exportDialog', 'confirm')) {
        if ([string]::IsNullOrWhiteSpace([string]$config.labels.$labelName)) {
            throw "页面标签不能为空：$labelName"
        }
    }

    if (-not (Test-Path -LiteralPath $script:PasswordPath -PathType Leaf)) {
        throw "找不到登录密码文件：$script:PasswordPath"
    }
    $password = (Get-Content -LiteralPath $script:PasswordPath -Raw -Encoding UTF8).Trim()
    if ([string]::IsNullOrWhiteSpace($password)) {
        throw "登录密码文件为空：$script:PasswordPath"
    }
    $config | Add-Member -NotePropertyName loginPassword -NotePropertyValue $password -Force
    $loginAccount = ''
    if ($config.PSObject.Properties['loginAccount']) { $loginAccount = ([string]$config.loginAccount).Trim() }
    if ([string]::IsNullOrWhiteSpace($loginAccount)) {
        throw '未配置统一认证学号。请运行 配置向导.vbs，填写学号后保存配置。'
    }
    $config | Add-Member -NotePropertyName loginAccount -NotePropertyValue $loginAccount -Force

    return $config
}

function Read-ClassSettings {
    if (-not (Test-Path -LiteralPath $script:ClassSettingsPath -PathType Leaf)) {
        throw "找不到班级配置文件：$script:ClassSettingsPath"
    }
    $settings = Get-Content -LiteralPath $script:ClassSettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
    if ([string]::IsNullOrWhiteSpace([string]$settings.className) -or @($settings.classAliases).Count -eq 0) {
        throw '班级配置缺少 className 或 classAliases。'
    }
    if ([string]$settings.gradeYear -cnotmatch '^\d{4}$') {
        throw '班级配置缺少 gradeYear（四位年级年份，例如 2023）。'
    }
    if ([string]::IsNullOrWhiteSpace([string]$settings.classImageSuffix)) {
        throw '班级配置缺少 classImageSuffix（本班图片文件名后缀，例如 园林班）。'
    }
    if ([string]::IsNullOrWhiteSpace([string]$settings.weeklyFileTag)) {
        throw '班级配置缺少 weeklyFileTag（周表文件名中的年级标识，例如 23级本）。'
    }
    return $settings
}

function Find-EdgePath {
    param([string]$ConfiguredPath)

    $candidates = @()
    if (-not [string]::IsNullOrWhiteSpace($ConfiguredPath)) {
        $candidates += [Environment]::ExpandEnvironmentVariables($ConfiguredPath)
    }
    $candidates += @(
        (Join-Path ${env:ProgramFiles(x86)} 'Microsoft\Edge\Application\msedge.exe'),
        (Join-Path $env:ProgramFiles 'Microsoft\Edge\Application\msedge.exe'),
        (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\Application\msedge.exe')
    )

    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path -LiteralPath $candidate -PathType Leaf)) {
            return (Resolve-Path -LiteralPath $candidate).Path
        }
    }
    throw '找不到 Microsoft Edge。请安装 Edge，或在 config.json 的 edgePath 中填写 msedge.exe 的完整路径。'
}

function Get-FreeTcpPort {
    $listener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0)
    try {
        $listener.Start()
        return ([System.Net.IPEndPoint]$listener.LocalEndpoint).Port
    } finally {
        $listener.Stop()
    }
}

function Get-CdpJson {
    param(
        [Parameter(Mandatory = $true)][int]$Port,
        [Parameter(Mandatory = $true)][string]$Path
    )

    return Invoke-RestMethod -Uri "http://127.0.0.1:$Port$Path" -Method Get -TimeoutSec 3 -UseBasicParsing
}

function Wait-CdpReady {
    param(
        [Parameter(Mandatory = $true)][int]$Port,
        [Parameter(Mandatory = $true)][int]$TimeoutSeconds
    )

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    do {
        try {
            $version = Get-CdpJson -Port $Port -Path '/json/version'
            if ($version.webSocketDebuggerUrl) {
                return $version
            }
        } catch {
            Start-Sleep -Milliseconds 250
        }
    } while ((Get-Date) -lt $deadline)

    throw 'Edge 已启动，但无法连接自动化调试端口。'
}

function Get-PageTargets {
    param([Parameter(Mandatory = $true)][int]$Port)

    # Windows PowerShell 5 can return a JSON array as one nested Object[] when
    # Invoke-RestMethod is called through another function. Assign it first so
    # the array subexpression enumerates the individual DevTools targets.
    $targetResponse = Get-CdpJson -Port $Port -Path '/json/list'
    $targets = @($targetResponse)
    return @($targets | ForEach-Object {
        $typeProperty = $_.PSObject.Properties['type']
        $socketProperty = $_.PSObject.Properties['webSocketDebuggerUrl']
        if ($typeProperty -and $typeProperty.Value -eq 'page' -and $socketProperty -and $socketProperty.Value) {
            $urlProperty = $_.PSObject.Properties['url']
            $titleProperty = $_.PSObject.Properties['title']
            $idProperty = $_.PSObject.Properties['id']
            [PSCustomObject]@{
                id = if ($idProperty) { [string]$idProperty.Value } else { '' }
                type = 'page'
                title = if ($titleProperty) { [string]$titleProperty.Value } else { '' }
                url = if ($urlProperty) { [string]$urlProperty.Value } else { '' }
                webSocketDebuggerUrl = [string]$socketProperty.Value
            }
        }
    })
}

function Disconnect-Cdp {
    if ($script:CdpSocket) {
        try {
            if ($script:CdpSocket.State -eq [System.Net.WebSockets.WebSocketState]::Open) {
                $script:CdpSocket.CloseAsync(
                    [System.Net.WebSockets.WebSocketCloseStatus]::NormalClosure,
                    'switch target',
                    [Threading.CancellationToken]::None
                ).GetAwaiter().GetResult()
            }
        } catch {
            # The page can close its socket before the client does.
        }
        $script:CdpSocket.Dispose()
        $script:CdpSocket = $null
    }
}

function Set-DownloadBehavior {
    if (-not $script:DownloadDirectory) { return }

    # Edge 在登录跳转、打开新标签页后可能换 CDP 目标；每个目标都要设置，
    # 否则文件会落回 Edge 默认的“下载”目录，程序等待临时目录直到超时。
    $parameters = @{
        behavior = 'allow'
        downloadPath = $script:DownloadDirectory
        eventsEnabled = $true
    }
    $browserBehaviorSet = $false
    $browserError = ''
    try {
        [void](Send-CdpCommand -Method 'Browser.setDownloadBehavior' -Parameters $parameters)
        $browserBehaviorSet = $true
    } catch {
        $browserError = $_.Exception.Message
    }
    try {
        # 兼容仍只支持页面级下载设置的 Edge 版本。
        [void](Send-CdpCommand -Method 'Page.setDownloadBehavior' -Parameters @{
            behavior = 'allow'
            downloadPath = $script:DownloadDirectory
        })
    } catch {
        if (-not $browserBehaviorSet) {
            throw "无法设置 Edge 下载目录：$browserError；$($_.Exception.Message)"
        }
    }
}

function Connect-CdpTarget {
    param([Parameter(Mandatory = $true)][string]$WebSocketUrl)

    Disconnect-Cdp
    $socket = [System.Net.WebSockets.ClientWebSocket]::new()
    $socket.Options.KeepAliveInterval = [TimeSpan]::FromSeconds(20)
    $socket.Options.Proxy = [System.Net.GlobalProxySelection]::GetEmptyWebProxy()
    try {
        $socket.ConnectAsync([Uri]$WebSocketUrl, [Threading.CancellationToken]::None).GetAwaiter().GetResult()
    } catch {
        $socket.Dispose()
        throw "无法连接 Edge 页面调试目标（$WebSocketUrl）：$($_.Exception.Message)"
    }
    $script:CdpSocket = $socket
    $script:CdpCommandId = 0
}

function Receive-CdpMessage {
    if (-not $script:CdpSocket) {
        throw 'CDP 尚未连接。'
    }

    $stream = [System.IO.MemoryStream]::new()
    try {
        do {
            $buffer = New-Object byte[] 65536
            $segment = [ArraySegment[byte]]::new($buffer)
            $result = $script:CdpSocket.ReceiveAsync($segment, [Threading.CancellationToken]::None).GetAwaiter().GetResult()
            if ($result.MessageType -eq [System.Net.WebSockets.WebSocketMessageType]::Close) {
                throw '网页自动化连接已关闭。'
            }
            $stream.Write($buffer, 0, $result.Count)
        } while (-not $result.EndOfMessage)

        return [Text.Encoding]::UTF8.GetString($stream.ToArray()) | ConvertFrom-Json
    } finally {
        $stream.Dispose()
    }
}

function Send-CdpCommand {
    param(
        [Parameter(Mandatory = $true)][string]$Method,
        [hashtable]$Parameters = @{}
    )

    if (-not $script:CdpSocket -or $script:CdpSocket.State -ne [System.Net.WebSockets.WebSocketState]::Open) {
        throw '网页自动化连接不可用。'
    }

    $script:CdpCommandId++
    $commandId = $script:CdpCommandId
    $payload = @{ id = $commandId; method = $Method; params = $Parameters } | ConvertTo-Json -Compress -Depth 20
    $bytes = [Text.Encoding]::UTF8.GetBytes($payload)
    $segment = [ArraySegment[byte]]::new($bytes)
    [void]$script:CdpSocket.SendAsync(
        $segment,
        [System.Net.WebSockets.WebSocketMessageType]::Text,
        $true,
        [Threading.CancellationToken]::None
    ).GetAwaiter().GetResult()

    while ($true) {
        $message = Receive-CdpMessage
        $idProperty = $message.PSObject.Properties['id']
        if ($idProperty -and [int]$idProperty.Value -eq $commandId) {
            $errorProperty = $message.PSObject.Properties['error']
            if ($errorProperty -and $errorProperty.Value) {
                throw "CDP 命令失败 ($Method)：$($message.error.message)"
            }
            return $message.result
        }
    }
}

function Invoke-PageScript {
    param([Parameter(Mandatory = $true)][string]$Script)

    $response = Send-CdpCommand -Method 'Runtime.evaluate' -Parameters @{
        expression = $Script
        returnByValue = $true
        awaitPromise = $true
        userGesture = $true
    }

    $exceptionProperty = $response.PSObject.Properties['exceptionDetails']
    if ($exceptionProperty -and $exceptionProperty.Value) {
        $description = $response.exceptionDetails.exception.description
        if (-not $description) {
            $description = $response.exceptionDetails.text
        }
        throw "页面脚本执行失败：$description"
    }
    $valueProperty = $response.result.PSObject.Properties['value']
    if ($valueProperty) {
        return $valueProperty.Value
    }
    return $null
}

function Select-AutomationPage {
    param(
        [Parameter(Mandatory = $true)][int]$Port,
        [Parameter(Mandatory = $true)][int]$TimeoutSeconds,
        [switch]$RequireApplicationPage
    )

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    $lastFailure = $null
    $observedUrls = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    do {
        try {
            $targets = @(Get-PageTargets -Port $Port)
            foreach ($target in $targets) {
                try {
                    $webSocketUrl = [string]$target.webSocketDebuggerUrl
                    [void](Connect-CdpTarget -WebSocketUrl $webSocketUrl)
                    [void](Send-CdpCommand -Method 'Runtime.enable')
                    [void](Send-CdpCommand -Method 'Page.enable')
                    Set-DownloadBehavior

                    $actualUrl = [string](Invoke-PageScript -Script 'window.location.href')
                    if ([string]::IsNullOrWhiteSpace($actualUrl)) {
                        $actualUrl = [string]$target.url
                    }
                    if (-not [string]::IsNullOrWhiteSpace($actualUrl)) {
                        [void]$observedUrls.Add($actualUrl)
                    }

                    $isMatch = if ($RequireApplicationPage) {
                        $actualUrl -match '^https?://yzsxg\.fzu\.edu\.cn(?:/|$)'
                    } else {
                        $actualUrl -match '^https?://(?:yzsxg|sso)\.fzu\.edu\.cn(?:/|$)'
                    }
                    if ($isMatch) {
                        return [PSCustomObject]@{
                            id = [string]$target.id
                            title = [string]$target.title
                            url = $actualUrl
                            webSocketDebuggerUrl = $webSocketUrl
                        }
                    }
                    Disconnect-Cdp
                } catch {
                    $lastFailure = $_.Exception.Message
                    Disconnect-Cdp
                }
            }
        } catch {
            $lastFailure = $_.Exception.Message
            Disconnect-Cdp
        }
        Start-Sleep -Milliseconds 500
    } while ((Get-Date) -lt $deadline)

    $failureSuffix = if ([string]::IsNullOrWhiteSpace($lastFailure)) { '' } else { " 最近一次连接错误：$lastFailure" }
    $observedSuffix = if ($observedUrls.Count -eq 0) { '' } else { " 已看到页面：$([string]::Join(', ', $observedUrls))" }
    if ($RequireApplicationPage) {
        throw "等待登录或进入一站式页面超时。$failureSuffix$observedSuffix"
    }
    throw "未找到学校统一认证或一站式页面。$failureSuffix$observedSuffix"
}

function Wait-PageCondition {
    param(
        [Parameter(Mandatory = $true)][string]$Script,
        [Parameter(Mandatory = $true)][int]$TimeoutSeconds,
        [Parameter(Mandatory = $true)][string]$FailureMessage
    )

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    do {
        try {
            if (Invoke-PageScript -Script $Script) {
                return
            }
        } catch {
            # A route change may briefly replace the document.
        }
        Start-Sleep -Milliseconds 500
    } while ((Get-Date) -lt $deadline)

    throw $FailureMessage
}

function ConvertTo-JsString {
    # 保留空字符串兼容，避免 PowerShell Mandatory 参数绑定失败。
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Value)
    return ($Value | ConvertTo-Json -Compress)
}

function Invoke-AutomaticLogin {
    param(
        [Parameter(Mandatory = $true)][string]$Password,
        [Parameter(Mandatory = $true)][string]$Account,
        [Parameter(Mandatory = $true)][int]$TimeoutSeconds
    )

    $jsPassword = ConvertTo-JsString $Password
    $jsAccount = ConvertTo-JsString $Account
    $fillPasswordScript = @"
(() => {
  const visible = element => {
    const style = getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.visibility !== 'hidden' && style.display !== 'none' && rect.width > 0 && rect.height > 0;
  };
  const passwordInput = [...document.querySelectorAll('input')].find(input =>
    visible(input) && (input.type === 'password' || input.autocomplete === 'current-password' ||
      (input.placeholder || '').includes('密码'))
  );
  if (!passwordInput) return false;
  const account = $jsAccount;
  const accountInput = [...document.querySelectorAll('input')]
    .filter(input => visible(input) && input !== passwordInput)
    .find(input => (input.type === 'text' || input.type === 'tel' || input.type === '') &&
      !(input.placeholder || '').includes('验证') && !input.readOnly);
  if (!accountInput) return false;
  if (accountInput.value !== account) {
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    accountInput.focus();
    setter.call(accountInput, account);
    accountInput.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: account }));
    accountInput.dispatchEvent(new Event('change', { bubbles: true }));
  }
  if (accountInput.value !== account) return false;
  const password = $jsPassword;
  const valueSetter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
  passwordInput.focus();
  valueSetter.call(passwordInput, password);
  passwordInput.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: password }));
  passwordInput.dispatchEvent(new Event('change', { bubbles: true }));
  return accountInput.value === account && passwordInput.value === password;
})()
"@
    Wait-PageCondition -Script $fillPasswordScript -TimeoutSeconds $TimeoutSeconds -FailureMessage '未能自动填写统一认证学号和密码。请确认配置向导中的学号正确，且当前停留在“用户名密码”登录页。'

    $submitLoginScript = @'
(() => {
  const visible = element => {
    const style = getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.visibility !== 'hidden' && style.display !== 'none' && rect.width > 0 && rect.height > 0;
  };
  const passwordInput = [...document.querySelectorAll('input')].find(input =>
    visible(input) && input.value.length > 0 && (input.type === 'password' || input.autocomplete === 'current-password' ||
      (input.placeholder || '').includes('密码'))
  );
  if (!passwordInput) return false;

  const form = passwordInput.closest('form');
  const normalize = value => (value || '').replace(/\s+/g, '').trim();
  const candidates = [...document.querySelectorAll('button, input[type="submit"], [role="button"]')].filter(visible);
  const loginButton = candidates.find(element =>
    element.type === 'submit' || /^(登录|登陆|确定)$/.test(normalize(element.innerText || element.value || element.textContent))
  );
  if (loginButton) {
    loginButton.click();
    return true;
  }
  if (form) {
    if (typeof form.requestSubmit === 'function') form.requestSubmit();
    else form.submit();
    return true;
  }
  return false;
})()
'@

    Wait-PageCondition -Script $submitLoginScript -TimeoutSeconds $TimeoutSeconds -FailureMessage '找不到登录按钮，自动登录未能提交。'
}

function Get-ClickTextScript {
    param(
        [Parameter(Mandatory = $true)][string]$Text,
        [switch]$Contains
    )

    $jsText = ConvertTo-JsString $Text
    $comparison = if ($Contains) { 'value.includes(target)' } else { 'value === target' }
    return @"
(() => {
  const target = $jsText;
  const normalize = value => (value || '').replace(/\s+/g, ' ').trim();
  const visible = element => {
    const style = getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.visibility !== 'hidden' && style.display !== 'none' &&
      rect.width > 0 && rect.height > 0 && rect.bottom > 0 && rect.right > 0 &&
      rect.top < innerHeight && rect.left < innerWidth;
  };
  const candidates = [...document.querySelectorAll('button, a, [role="button"], [role="tab"], li, label, span, div')]
    .filter(visible)
    .map(element => ({ element, value: normalize(element.innerText || element.textContent) }))
    .filter(({ value }) => $comparison)
    .sort((left, right) => {
      const preferred = element => /^(BUTTON|A|LI|LABEL)$/.test(element.tagName) || element.getAttribute('role') ? 0 : 1;
      return preferred(left.element) - preferred(right.element) || left.value.length - right.value.length;
    });
  if (!candidates.length) return false;
  const source = candidates[0].element;
  const clickable = source.closest('button, a, [role="button"], [role="tab"], li, label, .el-menu-item, .el-tabs__item, [class*="cardRoot"]') ||
    [...function* () { for (let element = source; element; element = element.parentElement) yield element; }()]
      .find(element => typeof element.onclick === 'function' || getComputedStyle(element).cursor === 'pointer') ||
    source;
  clickable.scrollIntoView({ block: 'center', inline: 'center' });
  clickable.click();
  return true;
})()
"@
}

function Click-PageText {
    param(
        [Parameter(Mandatory = $true)][string]$Text,
        [Parameter(Mandatory = $true)][int]$TimeoutSeconds,
        [switch]$Contains
    )

    $script = Get-ClickTextScript -Text $Text -Contains:$Contains
    Wait-PageCondition -Script $script -TimeoutSeconds $TimeoutSeconds -FailureMessage "找不到或无法点击页面文字：$Text"
}

function Wait-DocumentText {
    param(
        [Parameter(Mandatory = $true)][string]$Text,
        [Parameter(Mandatory = $true)][int]$TimeoutSeconds
    )

    $jsText = ConvertTo-JsString $Text
    $script = "document.body && (document.body.innerText || '').includes($jsText)"
    Wait-PageCondition -Script $script -TimeoutSeconds $TimeoutSeconds -FailureMessage "等待页面内容超时：$Text"
}

function Set-QueryDateAndClearClass {
    param([Parameter(Mandatory = $true)][string]$Date)

    $jsDate = ConvertTo-JsString $Date
    $dateInputReadyScript = @'
(() => {
  const visible = element => {
    const style = getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.visibility !== 'hidden' && style.display !== 'none' &&
      rect.width > 0 && rect.height > 0 && rect.bottom > 0 && rect.right > 0 &&
      rect.top < innerHeight && rect.left < innerWidth;
  };
  const dateInput = [...document.querySelectorAll('input')].find(input =>
    visible(input) && ((input.placeholder || '').includes('日期') || /^\d{4}-\d{2}-\d{2}$/.test(input.value || ''))
  );
  if (dateInput) return true;
  const expandButton = document.querySelector('.lb-LBObjectParameterFormExpandButton-root');
  if (expandButton && !expandButton.dataset.automationExpandRequested) {
    expandButton.dataset.automationExpandRequested = 'true';
    expandButton.click();
  }
  return false;
})()
'@
    Wait-PageCondition -Script $dateInputReadyScript -TimeoutSeconds 15 -FailureMessage '无法展开查询条件或找到日期输入框。'

    $script = @"
(() => {
  const visible = element => {
    const style = getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.visibility !== 'hidden' && style.display !== 'none' &&
      rect.width > 0 && rect.height > 0 && rect.bottom > 0 && rect.right > 0 &&
      rect.top < innerHeight && rect.left < innerWidth;
  };
  const inputs = [...document.querySelectorAll('input')].filter(visible);
  const dateInput = inputs.find(input => /^\d{4}-\d{2}-\d{2}$/.test(input.value || '')) ||
    inputs.find(input => (input.placeholder || '').includes('日期'));
  if (!dateInput) return false;
  const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
  setter.call(dateInput, $jsDate);
  dateInput.dispatchEvent(new Event('input', { bubbles: true }));
  dateInput.dispatchEvent(new Event('change', { bubbles: true }));

  const classInput = inputs.find(input => (input.placeholder || '').includes('班级'));
  if (classInput && classInput.value) {
    setter.call(classInput, '');
    classInput.dispatchEvent(new Event('input', { bubbles: true }));
    classInput.dispatchEvent(new Event('change', { bubbles: true }));
  }
  return dateInput.value === $jsDate;
})()
"@
    if (-not (Invoke-PageScript -Script $script)) {
        throw '无法设置查询日期，请检查签到统计页面是否改版。'
    }
}

function Wait-TableResult {
    param([Parameter(Mandatory = $true)][int]$TimeoutSeconds)

    $script = @'
(() => {
  const text = document.body ? (document.body.innerText || '') : '';
  const normalize = value => (value || '').replace(/\s+/g, ' ').trim();
  const loading = [...document.querySelectorAll('.el-loading-mask, .ant-spin-spinning')].some(element => {
    const style = getComputedStyle(element);
    return style.display !== 'none' && style.visibility !== 'hidden';
  });
  if (loading) return false;
  const unsignedActive = [...document.querySelectorAll('[role="tab"], button')].some(element =>
    normalize(element.innerText || element.textContent) === '未签到' &&
    (element.getAttribute('aria-selected') === 'true' || element.classList.contains('Mui-selected'))
  );
  if (!unsignedActive) return false;
  const rows = [...document.querySelectorAll('tbody tr')].filter(row => {
    const style = getComputedStyle(row);
    const rect = row.getBoundingClientRect();
    return style.display !== 'none' && style.visibility !== 'hidden' &&
      rect.width > 0 && rect.height > 0 && rect.bottom > 0;
  });
  if (rows.some(row => normalize(row.innerText || row.textContent).includes('已签到'))) return false;
  return /共\s*\d+\s*条/.test(text) || /暂无数据|暂无记录|无数据/.test(text) || rows.length > 0;
})()
'@
    Wait-PageCondition -Script $script -TimeoutSeconds $TimeoutSeconds -FailureMessage '等待未签到查询结果超时。'
}

function Get-ResultCount {
    $script = @'
(() => {
  const text = document.body ? (document.body.innerText || '') : '';
  const matches = [...text.matchAll(/共\s*(\d+)\s*条/g)].map(match => Number(match[1]));
  if (matches.length) return matches[matches.length - 1];
  const visibleRows = [...document.querySelectorAll('tbody tr')].filter(row => {
    const style = getComputedStyle(row);
    return style.display !== 'none' && style.visibility !== 'hidden';
  });
  if (visibleRows.length) return -visibleRows.length;
  return 0;
})()
'@
    return [int](Invoke-PageScript -Script $script)
}

function Select-ExportDefaults {
    $script = @'
(() => {
  const visible = element => {
    const style = getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.visibility !== 'hidden' && style.display !== 'none' &&
      rect.width > 0 && rect.height > 0 && rect.bottom > 0 && rect.right > 0 &&
      rect.top < innerHeight && rect.left < innerWidth;
  };
  const dialogs = [...document.querySelectorAll('[role="dialog"], .el-dialog, .ant-modal')].filter(visible);
  const dialog = dialogs.find(item => (item.innerText || '').includes('请选择导出范围'));
  if (!dialog) return false;
  const labels = [...dialog.querySelectorAll('label')].filter(visible);
  const xlsx = labels.find(label => /Office\s*xlsx格式导出/i.test(label.innerText || label.textContent || ''));
  if (xlsx && !xlsx.querySelector('input[type="radio"]')?.checked) xlsx.click();
  const all = labels.filter(label => /^\s*全部导出\s*$/.test(label.innerText || label.textContent || ''));
  all.forEach(label => {
    if (!label.querySelector('input[type="radio"]')?.checked) label.click();
  });
  return Boolean(xlsx?.querySelector('input[type="radio"]')?.checked) &&
    all.length >= 2 && all.every(label => label.querySelector('input[type="radio"]')?.checked);
})()
'@
    if (-not (Invoke-PageScript -Script $script)) {
        throw '导出对话框选项与预期不一致，已停止以避免导出错误范围。'
    }
}

function Click-ExportDialogConfirm {
    param([Parameter(Mandatory = $true)][int]$TimeoutSeconds)

    $script = @'
(() => {
  const visible = element => {
    const style = getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.visibility !== 'hidden' && style.display !== 'none' && rect.width > 0 && rect.height > 0;
  };
  const normalize = value => (value || '').replace(/\s+/g, ' ').trim();
  const dialog = [...document.querySelectorAll('[role="dialog"], .lb-MuiDialog-paper, .el-dialog, .ant-modal')]
    .filter(visible)
    .find(element => (element.innerText || '').includes('请选择导出范围'));
  if (!dialog) return false;
  const confirm = [...dialog.querySelectorAll('button')]
    .filter(visible)
    .find(button => normalize(button.innerText || button.textContent) === '确定' && !button.disabled);
  if (!confirm) return false;
  confirm.click();
  return true;
})()
'@
    Wait-PageCondition -Script $script -TimeoutSeconds $TimeoutSeconds -FailureMessage '找不到导出弹窗中的“确定”按钮。'
}

function Wait-DownloadComplete {
    param(
        [Parameter(Mandatory = $true)][string[]]$Directories,
        [Parameter(Mandatory = $true)][datetime]$NotBefore,
        [Parameter(Mandatory = $true)][int]$TimeoutSeconds
    )

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    $cutoff = $NotBefore.AddSeconds(-2)
    $lastPath = $null
    $lastSize = -1L
    $stableChecks = 0
    do {
        $files = @(
            foreach ($directory in ($Directories | Select-Object -Unique)) {
                Get-ChildItem -LiteralPath $directory -File -ErrorAction SilentlyContinue | Where-Object {
                    $_.LastWriteTime -ge $cutoff
                }
            }
        )
        $partial = @($files | Where-Object {
            $_.Extension -in @('.crdownload', '.tmp', '.partial')
        })
        $completed = @($files | Where-Object {
            $_.Extension -eq '.xlsx' -and -not $_.Name.StartsWith('~$')
        } | Sort-Object LastWriteTime -Descending)

        if ($completed.Count -gt 0 -and $partial.Count -eq 0) {
            $candidate = $completed[0]
            if ($candidate.FullName -eq $lastPath -and $candidate.Length -eq $lastSize -and $candidate.Length -gt 0) {
                $stableChecks++
            } else {
                $lastPath = $candidate.FullName
                $lastSize = $candidate.Length
                $stableChecks = 0
            }
            if ($stableChecks -ge 2) {
                return $candidate
            }
        }

        Start-Sleep -Seconds 1
    } while ((Get-Date) -lt $deadline)

    throw '等待 Excel 下载完成超时。'
}

function Close-AutomationBrowser {
    if ($script:CdpSocket) {
        try {
            [void](Send-CdpCommand -Method 'Browser.close')
            $script:CdpSocket = $null
        } catch {
            Disconnect-Cdp
        }
    }

    if ($script:EdgeProcess) {
        try {
            $script:EdgeProcess.Refresh()
            if (-not $script:EdgeProcess.HasExited) {
                Stop-Process -Id $script:EdgeProcess.Id -Force -ErrorAction Stop
            }
        } catch {
            # Browser.close may already have ended the process.
        }
    }
}

$exitCode = 1
$workDirectory = $null
try {
    $config = Read-Configuration
    $classSettings = Read-ClassSettings
    $edgePath = Find-EdgePath -ConfiguredPath ([string]$config.edgePath)
    $outputDirectory = if ($NightRun) { Resolve-ConfiguredPath -Value ([string]$config.nightImageDirectory) -RelativeToService } else { Resolve-ConfiguredPath -Value ([string]$config.outputDirectory) -RelativeToService }
    $weeklySnapshotDirectory = if ($NightRun) { Join-Path $script:ServiceRoot 'data\weekly-snapshots' } else { $null }
    $logDirectory = Resolve-ConfiguredPath -Value ([string]$config.logDirectory) -RelativeToService
    $profileDirectory = Resolve-ConfiguredPath -Value ([string]$config.profileDirectory)

    if ($ConnectionTest) {
        $script:ConnectionTestProfile = Join-Path ([System.IO.Path]::GetTempPath()) ('late-checkin-edge-test-' + [Guid]::NewGuid().ToString('N'))
        $profileDirectory = $script:ConnectionTestProfile
    }

    if ($SelfTest) {
        Write-Host '配置文件：通过'
        Write-Host "本班：$($classSettings.className)"
        Write-Host "Microsoft Edge：$edgePath"
        Write-Host "结果目录：$outputDirectory"
        Write-Host "日志目录：$logDirectory"
        Write-Host "登录资料目录：$profileDirectory"
        # 回归检查：空字符串参数绑定失败会阻断登录脚本生成。
        if ((ConvertTo-JsString '') -cne '""') { throw '自检失败：空字符串无法转换为 JavaScript 字符串。' }
        Write-Host '自检完成。'
        exit 0
    }

    $script:InstanceMutex = [Threading.Mutex]::new($false, 'Local\FzuLateCheckinUnsignedExport')
    try {
        $script:InstanceMutexAcquired = $script:InstanceMutex.WaitOne(0, $false)
    } catch [Threading.AbandonedMutexException] {
        $script:InstanceMutexAcquired = $true
    }
    if (-not $script:InstanceMutexAcquired) {
        throw '导出程序已经在运行。请回到先前打开的 Edge 或命令窗口继续操作，不要重复双击启动。'
    }

    foreach ($directory in @($outputDirectory, $logDirectory, $profileDirectory)) {
        [void](New-Item -ItemType Directory -Path $directory -Force)
    }
    if ($NightRun) { [void](New-Item -ItemType Directory -Path $weeklySnapshotDirectory -Force) }
    $workDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ('late-checkin-export-' + [Guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $workDirectory)
    $script:LogFile = Join-Path $logDirectory ('export-{0}.log' -f (Get-Date -Format 'yyyy-MM-dd'))
    $script:DownloadDirectory = $workDirectory

    Write-Log '开始导出当天全部班级的未签到名单。'
    $port = [int]$config.debuggingPort
    $existingBrowser = $false
    try {
        $version = Get-CdpJson -Port $port -Path '/json/version'
        $existingBrowser = [bool]$version.webSocketDebuggerUrl
    } catch {
        $existingBrowser = $false
    }
    if (-not $existingBrowser) {
        $portBusy = $false
        $probe = $null
        try {
            $probe = [System.Net.Sockets.TcpClient]::new()
            $probe.Connect([System.Net.IPAddress]::Loopback, $port)
            $portBusy = $true
        } catch {
            $portBusy = $false
        } finally {
            if ($probe) { $probe.Close() }
        }
        if ($portBusy) {
            $freePort = Get-FreeTcpPort
            Write-Log "调试端口 $port 被其他程序占用，改用空闲端口 $freePort。"
            $port = $freePort
        }
    }

    if ($existingBrowser) {
        Write-Log "检测到已打开的自动化 Edge，继续使用调试端口 $port。"
    } else {
        Write-Log "正在启动自动化 Edge，调试端口 $port。"
        $edgeArguments = @(
            "--remote-debugging-port=$port",
            '--remote-allow-origins=*',
            "--user-data-dir=`"$profileDirectory`"",
            '--no-first-run',
            '--no-default-browser-check',
            '--disable-features=msEdgeSidebarV2',
            '--new-window',
            [string]$config.portalUrl
        )
        $script:EdgeProcess = Start-Process -FilePath $edgePath -ArgumentList $edgeArguments -PassThru
        $script:BrowserStarted = $true
        [void](Wait-CdpReady -Port $port -TimeoutSeconds ([int]$config.timeouts.pageSeconds))
        Write-Log "自动化 Edge 已连接，调试端口 $port。"
    }
    $initialTarget = Select-AutomationPage -Port $port -TimeoutSeconds ([int]$config.timeouts.pageSeconds)

    Set-DownloadBehavior

    $initialUrl = [string](Invoke-PageScript -Script 'window.location.href')
    if ([string]::IsNullOrWhiteSpace($initialUrl)) {
        $initialUrl = [string]$initialTarget.url
    }

    if ($ConnectionTest) {
        Write-Log "Edge/CDP 连接测试通过，当前页面：$initialUrl"
        $exitCode = 0
        return
    }

    if ($initialUrl -match 'sso\.fzu\.edu\.cn') {
        Write-Log '检测到统一认证页面，正在自动填写学号和密码并登录。'
        Invoke-AutomaticLogin -Password ([string]$config.loginPassword) -Account ([string]$config.loginAccount) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
        Write-Log '登录信息已提交，等待进入一站式首页。'
    }

    Write-Log '正在等待统一认证完成并进入一站式首页。'
    [void](Select-AutomationPage -Port $port -TimeoutSeconds ([int]$config.timeouts.loginSeconds) -RequireApplicationPage)
    Write-Log '已进入一站式页面。'

    $appReady = [bool](Invoke-PageScript -Script "document.body && (document.body.innerText || '').includes($(ConvertTo-JsString ([string]$config.labels.queryMenu)))")
    if ($ClickApplicationOnly -and $appReady) {
        Write-Log '晚点名管理（教师端）已经打开，无需重复点击。'
        $exitCode = 0
        return
    }

    if (-not $appReady) {
        Wait-DocumentText -Text ([string]$config.labels.application) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
        Click-PageText -Text ([string]$config.labels.application) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
        Write-Log '已打开晚点名管理（教师端）。'

        Disconnect-Cdp
        $appDeadline = (Get-Date).AddSeconds([int]$config.timeouts.pageSeconds)
        do {
            try {
                $targets = @(Get-PageTargets -Port $port)
                foreach ($candidate in $targets) {
                    $webSocketUrl = [string]$candidate.webSocketDebuggerUrl
                    [void](Connect-CdpTarget -WebSocketUrl $webSocketUrl)
                    [void](Send-CdpCommand -Method 'Runtime.enable')
                    [void](Send-CdpCommand -Method 'Page.enable')
                    if (Invoke-PageScript -Script "document.body && (document.body.innerText || '').includes($(ConvertTo-JsString ([string]$config.labels.queryMenu)))") {
                        $appReady = $true
                        break
                    }
                    Disconnect-Cdp
                }
            } catch {
                Disconnect-Cdp
            }
            if ($appReady) {
                break
            }
            Start-Sleep -Milliseconds 500
        } while ((Get-Date) -lt $appDeadline)
        if (-not $appReady) {
            throw '晚点名管理页面未在规定时间内打开。'
        }
    } else {
        Write-Log '晚点名管理（教师端）已经打开，继续当前页面。'
    }

    if ($ClickApplicationOnly) {
        Write-Log '晚点名管理（教师端）页面已就绪，图标点击测试完成。'
        $exitCode = 0
        return
    }

    Write-Log '晚点名管理页面已就绪，开始进入签到统计。'
    Click-PageText -Text ([string]$config.labels.queryMenu) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    Click-PageText -Text ([string]$config.labels.statistics) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    Wait-DocumentText -Text ([string]$config.labels.unsigned) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)

    if ($ClickUnsignedOnly -or $ClickExportConfirmOnly) {
        Click-PageText -Text ([string]$config.labels.unsigned) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
        $unsignedText = ConvertTo-JsString ([string]$config.labels.unsigned)
        Wait-PageCondition -Script @"
(() => [...document.querySelectorAll('[role="tab"]')].some(element =>
  (element.innerText || element.textContent || '').replace(/\s+/g, ' ').trim() === $unsignedText &&
  (element.getAttribute('aria-selected') === 'true' || element.classList.contains('Mui-selected'))
))()
"@ -TimeoutSeconds ([int]$config.timeouts.pageSeconds) -FailureMessage '未签到标签未能激活。'
        Write-Log '“未签到”标签已经点击并处于选中状态。'
        if ($ClickUnsignedOnly) {
            $exitCode = 0
            return
        }
    }

    if ($ClickExportConfirmOnly) {
        Click-PageText -Text ([string]$config.labels.export) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
        Wait-DocumentText -Text ([string]$config.labels.exportDialog) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
        Select-ExportDefaults
        Click-ExportDialogConfirm -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
        $dialogText = ConvertTo-JsString ([string]$config.labels.exportDialog)
        Wait-PageCondition -Script "!document.body || !(document.body.innerText || '').includes($dialogText) || (document.body.innerText || '').includes('处理中，请稍候')" -TimeoutSeconds ([int]$config.timeouts.pageSeconds) -FailureMessage '点击确定后页面未进入导出处理状态。'
        Write-Log '已点击“导出”并在导出范围弹窗中点击“确定”，页面已接受导出请求。'
        $exitCode = 0
        return
    }

    Click-PageText -Text ([string]$config.labels.reset) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    if ($QueryDate) {
        $parsedQueryDate = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($QueryDate, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsedQueryDate)) { throw "无效查询日期：$QueryDate" }
        $queryDate = $parsedQueryDate.ToString('yyyy-MM-dd')
        $script:RunTimestamp = $queryDate + '_补导于_' + (Get-Date -Format 'yyyy-MM-dd_HH-mm-ss-fff')
    } else {
        $queryDate = Get-Date -Format 'yyyy-MM-dd'
    }
    Set-QueryDateAndClearClass -Date $queryDate
    Click-PageText -Text ([string]$config.labels.unsigned) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    $unsignedText = ConvertTo-JsString ([string]$config.labels.unsigned)
    Wait-PageCondition -Script @"
(() => {
  const normalize = value => (value || '').replace(/\s+/g, ' ').trim();
  return [...document.querySelectorAll('[role="tab"], button')].some(element =>
    normalize(element.innerText || element.textContent) === $unsignedText &&
    (element.getAttribute('aria-selected') === 'true' || element.classList.contains('Mui-selected'))
  );
})()
"@ -TimeoutSeconds ([int]$config.timeouts.pageSeconds) -FailureMessage '未签到标签未能激活。'
    Start-Sleep -Milliseconds 500
    Click-PageText -Text ([string]$config.labels.query) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    Write-Log "已切换到未签到并查询 $queryDate，等待表格加载。"
    Start-Sleep -Seconds 1
    Wait-TableResult -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    if ($QueryDate) {
        $pageRowDate = [string](Invoke-PageScript -Script '(() => { const dates = (document.body?.innerText || "").match(/\d{4}-\d{1,2}-\d{1,2}/g) || []; return [...new Set(dates)].slice(0, 5).join(","); })()')
        Write-Log "历史查询页面首行日期：$pageRowDate"
        if ($pageRowDate -and $pageRowDate -cne $queryDate) { throw "页面日期 $pageRowDate 与查询日期 $queryDate 不符。" }
    }

    $recordCount = Get-ResultCount
    if ($recordCount -lt 0) { Write-Log "查询完成，当前页显示 $(-$recordCount) 条未签到记录；导出后按日期和状态核对全部记录。" }
    else { Write-Log "查询完成，未签到记录数：$recordCount。" }
    if ($recordCount -eq 0) {
        $images = New-EmptyAttendanceImages -OutputDirectory $outputDirectory -RunTimestamp $script:RunTimestamp -QueryDate $queryDate -ClassSettings $classSettings -GradeOnly:$NightRun -RosterPath (Join-Path $script:ServiceRoot 'data\weekly-roster.csv')
        if ($NightRun) {
            $snapshotPath = Join-Path $weeklySnapshotDirectory "$queryDate.json"
            Write-AtomicJson -Path $snapshotPath -Value ([pscustomobject]@{Date=$queryDate;CapturedAt=(Get-Date -Format 'yyyy-MM-dd HH:mm:ss');TotalUnsigned=0;Rows=@()})
            $message="今日（$queryDate）无人未签到。已生成全员签到情况图片并记录周表零人结果：$($images.gradeImage)"
        } else {
            $message = "今日（$queryDate）无人未签到。已生成全级图片：$($images.gradeImage)"
        }
        Write-Log $message
        Show-ResultMessage -Kind Info -Message $message
        $exitCode = 0
        return
    }

    # 在最终导出页面再设置一次，避免登录后新标签页沿用 Edge 默认下载目录。
    Set-DownloadBehavior
    $downloadStartedAt = Get-Date
    Click-PageText -Text ([string]$config.labels.export) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    Wait-DocumentText -Text ([string]$config.labels.exportDialog) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    Select-ExportDefaults
    if ($NightRun) {
        Click-ExportDialogConfirm -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    } else {
        Click-PageText -Text ([string]$config.labels.confirm) -TimeoutSeconds ([int]$config.timeouts.pageSeconds)
    }
    Write-Log '已确认网页导出，等待下载完成。'

    $download = Wait-DownloadComplete `
        -Directories @($script:DownloadDirectory, $outputDirectory, (Resolve-ConfiguredPath -Value ([string]$config.outputDirectory) -RelativeToService)) `
        -NotBefore $downloadStartedAt `
        -TimeoutSeconds ([int]$config.timeouts.downloadSeconds)
    $sourceWorkbook = Join-Path $workDirectory 'source.xlsx'
    Move-Item -LiteralPath $download.FullName -Destination $sourceWorkbook
    $images = Export-AttendanceImages -SourcePath $sourceWorkbook -OutputDirectory $workDirectory -RunTimestamp $script:RunTimestamp -QueryDate $queryDate -ClassSettings $classSettings -GradeOnly:$NightRun -RosterPath (Join-Path $script:ServiceRoot 'data\weekly-roster.csv')
    if ($recordCount -gt 0 -and $images.gradeCount -ne $recordCount) { throw "源文件人数 $($images.gradeCount) 与网页人数 $recordCount 不一致，停止生成。" }
    if ($recordCount -lt 0 -and $images.gradeCount -lt (-$recordCount)) { throw "源文件人数 $($images.gradeCount) 少于当前页 $(-$recordCount) 条，停止生成。" }
    $pageImages = @($images.gradeImages) + @($images.classImages)
    $expectedCount=1
    if ($pageImages.Count -ne $expectedCount -or
        (Split-Path -Leaf $pageImages[0]) -cne "${script:RunTimestamp}_全级.png") {
        throw '最终图片数量或文件名不符合当前运行模式。'
    }
    $destinations = @($pageImages | ForEach-Object { Join-Path $outputDirectory (Split-Path -Leaf $_) })
    foreach ($destination in $destinations) {
        if (Test-Path -LiteralPath $destination) { throw "本次时间戳的目标图片已存在：$destination" }
    }
    for ($i = 0; $i -lt $pageImages.Count; $i++) {
        Move-Item -LiteralPath $pageImages[$i] -Destination $destinations[$i]
    }
    if($NightRun){
        $snapshotPath = Join-Path $weeklySnapshotDirectory "$queryDate.json"
        Write-AtomicJson -Path $snapshotPath -Value ([pscustomobject]@{Date=$queryDate;CapturedAt=(Get-Date -Format 'yyyy-MM-dd HH:mm:ss');TotalUnsigned=$images.gradeCount;Rows=@($images.weeklyRows)})
        Write-Log "夜间全级 $($images.gradeCount) 人；图片：$($destinations[0])；周表内部记录：$snapshotPath"
    }else{
        Write-Log "全年级 $($images.gradeCount) 人；图片：$($destinations -join '；')"
    }
    if (-not $KeepBrowserOpen) { Close-AutomationBrowser }
    $exitCode = 0
} catch {
    $errorMessage = $_.Exception.Message
    $errorLocation = $_.ScriptStackTrace
    if ([string]::IsNullOrWhiteSpace($errorLocation)) {
        Write-Log -Level ERROR -Message $errorMessage
    } else {
        Write-Log -Level ERROR -Message "$errorMessage`r`n位置：$errorLocation"
    }
    if (-not $ConnectionTest) {
        Show-ResultMessage -Kind Error -Message "导出失败：$errorMessage`r`n`r`n详细信息已写入 logs 目录。"
    }
    $exitCode = 1
} finally {
    if (-not $KeepBrowserOpen) {
        Close-AutomationBrowser
    } else {
        Disconnect-Cdp
    }
    if ($script:ConnectionTestProfile -and (Test-Path -LiteralPath $script:ConnectionTestProfile)) {
        Start-Sleep -Milliseconds 500
        try {
            [System.IO.Directory]::Delete($script:ConnectionTestProfile, $true)
        } catch {
            # Edge can hold profile files briefly after Browser.close; TEMP will clean them later.
        }
    }
    if ($script:InstanceMutex) {
        if ($script:InstanceMutexAcquired) {
            try {
                $script:InstanceMutex.ReleaseMutex()
            } catch {
                # The mutex may already be released while PowerShell is shutting down.
            }
        }
        $script:InstanceMutex.Dispose()
    }
    if ($workDirectory -and (Test-Path -LiteralPath $workDirectory)) {
        $tempRoot = [System.IO.Path]::GetFullPath([System.IO.Path]::GetTempPath()).TrimEnd('\') + '\'
        $resolvedWork = [System.IO.Path]::GetFullPath($workDirectory)
        if ($resolvedWork.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase) -and [System.IO.Path]::GetFileName($resolvedWork).StartsWith('late-checkin-export-')) {
            Remove-Item -LiteralPath $resolvedWork -Recurse -Force
        }
    }
}

exit $exitCode
