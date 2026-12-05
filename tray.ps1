param()
$ErrorActionPreference='Stop'
$trayMutex=[System.Threading.Mutex]::new($false,'Local\WPSCopilot-Tray-38892')
$ownsMutex=$false
$tray=$null
$timer=$null
$client=$null
$appContext=$null
$appIcon=$null
try {
    try {$ownsMutex=$trayMutex.WaitOne(0)} catch [System.Threading.AbandonedMutexException] {$ownsMutex=$true}
    if(-not $ownsMutex){exit 0}
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    Add-Type -AssemblyName System.Net.Http
    [System.Windows.Forms.Application]::EnableVisualStyles()
    $script:servicePath=Join-Path $PSScriptRoot 'src/server.mjs'
    $script:ownedProcess=$null
    $script:ownedStart=$null
    $script:pendingHealth=$null
    $script:nextCheck=[DateTime]::MinValue
    $script:closing=$false
    $appContext=[System.Windows.Forms.ApplicationContext]::new()
    $appIcon=[System.Drawing.Icon]::new((Join-Path $PSScriptRoot 'assets/wpscopilot.ico'))
    $tray=[System.Windows.Forms.NotifyIcon]::new()
    $tray.Icon=$appIcon
    $tray.Text='WPSCopilot - 正在检查'
    $menu=[System.Windows.Forms.ContextMenuStrip]::new()
    $status=$menu.Items.Add('正在检查服务…')
    $status.Enabled=$false
    [void]$menu.Items.Add([System.Windows.Forms.ToolStripSeparator]::new())
    . (Join-Path $PSScriptRoot 'scripts/autostart.ps1')
    $autoStartItem=$menu.Items.Add('开机自启动')
    $autoStartItem.CheckOnClick=$false
    $menu.Add_Opening({
        try {
            $autoStartItem.Checked=Get-WPSAutoStart -Root $PSScriptRoot
            $autoStartItem.Enabled=$true
        } catch {$autoStartItem.Checked=$false;$autoStartItem.Enabled=$false}
    })
    $autoStartItem.Add_Click({
        try {
            $enabled=Get-WPSAutoStart -Root $PSScriptRoot
            Set-WPSAutoStart -Root $PSScriptRoot -Enabled (-not $enabled)
            $autoStartItem.Checked=Get-WPSAutoStart -Root $PSScriptRoot
        } catch {
            $tray.ShowBalloonTip(5000,'WPSCopilot','无法更新开机自启动设置，请重试。',[System.Windows.Forms.ToolTipIcon]::Error)
        }
    })
    [void]$menu.Items.Add([System.Windows.Forms.ToolStripSeparator]::new())
    $restartItem=$menu.Items.Add('重启服务（更新代码后用）')
    $exitItem=$menu.Items.Add('退出 WPSCopilot')
    $tray.ContextMenuStrip=$menu
    $tray.Visible=$true
    $client=[System.Net.Http.HttpClient]::new()
    $client.Timeout=[TimeSpan]::FromSeconds(2)

    function Find-OwnedService {
        # Bind to the actual listening PID and exact script argument, not all Node processes.
        $listener=Get-NetTCPConnection -LocalAddress '127.0.0.1' -LocalPort 38892 -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1
        if(-not $listener){return $null}
        $native=Get-CimInstance Win32_Process -Filter ("ProcessId="+$listener.OwningProcess)
        $argument='(?:^|\s)"?'+[regex]::Escape($script:servicePath)+'"?(?=\s|$)'
        if($native.Name -ne 'node.exe' -or $native.CommandLine -notmatch $argument){return $null}
        return Get-Process -Id $listener.OwningProcess -ErrorAction SilentlyContinue
    }
    function Stop-OwnedService {
        $current=Find-OwnedService
        if($current){
            # The process object pins the PID plus creation time against PID reuse.
            $created=$current.StartTime
            $current.Refresh()
            if(-not $current.HasExited -and $current.StartTime -eq $created){$current.Kill();return $current.WaitForExit(5000)}
        }
        return $true
    }
    # The service fixes its served-file list at start, so new code needs a new process. start.ps1 does the
    # launch and readiness check in its own hidden process; the tray stays responsive and keeps polling health.
    $restartItem.Add_Click({
        $restartItem.Enabled=$false
        try {
            $status.Text='正在重启服务…';$tray.Text='WPSCopilot - 正在重启'
            if(-not (Stop-OwnedService)){throw '旧服务没有在5秒内退出'}
            Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') -ArgumentList ('-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "'+(Join-Path $PSScriptRoot 'start.ps1')+'" -Background') -WorkingDirectory $PSScriptRoot -WindowStyle Hidden | Out-Null
            $script:pendingHealth=$null;$script:nextCheck=[DateTime]::UtcNow.AddSeconds(2)
            $tray.ShowBalloonTip(4000,'WPSCopilot','服务正在重启，完成后请关掉并重新打开 WPS 里的 WPSCopilot 侧栏。',[System.Windows.Forms.ToolTipIcon]::Info)
        } catch {
            $status.Text='重启失败，请重试'
            $tray.ShowBalloonTip(5000,'WPSCopilot','重启服务失败：'+$_.Exception.Message,[System.Windows.Forms.ToolTipIcon]::Error)
        } finally {$restartItem.Enabled=$true}
    })
    $exitItem.Add_Click({
        $script:closing=$true
        $timer.Stop()
        try {
            [void](Stop-OwnedService)
            $tray.Visible=$false
            $appContext.ExitThread()
        } catch {
            $script:closing=$false
            $status.Text='退出失败，请重试'
            $tray.Text='WPSCopilot - 退出失败'
            $timer.Start()
        }
    })
    $timer=[System.Windows.Forms.Timer]::new()
    $timer.Interval=500
    $timer.Add_Tick({
        if($script:closing){return}
        try {
            if($script:pendingHealth -and $script:pendingHealth.IsCompleted){
                $ok=$false
                try {$health=$script:pendingHealth.GetAwaiter().GetResult() | ConvertFrom-Json;$ok=$health.app -eq 'WPSCopilot'}catch{}
                $script:pendingHealth=$null
                $script:nextCheck=[DateTime]::UtcNow.AddSeconds(3)
                if($ok){$status.Text='服务运行中';$tray.Text='WPSCopilot - 运行中';$tray.Icon=$appIcon}
                else {$status.Text='服务未连接';$tray.Text='WPSCopilot - 服务未连接';$tray.Icon=[System.Drawing.SystemIcons]::Warning}
            }
            if(-not $script:pendingHealth -and [DateTime]::UtcNow -ge $script:nextCheck){
                $script:pendingHealth=$client.GetStringAsync('http://127.0.0.1:38892/health')
            }
        } catch {$status.Text='状态检查失败';$tray.Text='WPSCopilot - 状态检查失败'}
    })
    $timer.Start()
    [System.Windows.Forms.Application]::Run($appContext)
} finally {
    if($timer){$timer.Stop();$timer.Dispose()}
    if($tray){$tray.Visible=$false;$tray.Dispose()}
    if($client){$client.Dispose()}
    if($appIcon){$appIcon.Dispose()}
    if($appContext){$appContext.Dispose()}
    if($ownsMutex){$trayMutex.ReleaseMutex()}
    $trayMutex.Dispose()
}
