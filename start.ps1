param([switch]$Install, [switch]$Background)
$ErrorActionPreference='Stop'
$root=$PSScriptRoot
$mutex=$null
$locked=$false
try {
    # Serialize double-clicks, including registration and the readiness check.
    $mutex=[System.Threading.Mutex]::new($false,'Local\WPSCopilot-Launcher-38892')
    try {$locked=$mutex.WaitOne(30000)} catch [System.Threading.AbandonedMutexException] {$locked=$true}
    if(-not $locked){throw '启动仍在进行，请稍后重试。'}
$node=(Get-Command node.exe -ErrorAction SilentlyContinue).Source
if(-not $node){throw '需要安装Node.js 20以上版本。'}
if(-not (Test-Path $node)){throw '需要 Node.js 20 或以上版本。'}
$running=$false
try{$health=Invoke-RestMethod 'http://127.0.0.1:38892/health' -TimeoutSec 2;$running=$health.app -eq 'WPSCopilot'}catch{}
if(-not $running){
    $version=& $node --version
    if($LASTEXITCODE -ne 0 -or $version -notmatch '^v(\d+)\.' -or [int]$Matches[1] -lt 20){throw '需要 Node.js 20 或以上版本。'}
    New-Item -ItemType Directory -Force (Join-Path $root 'logs') | Out-Null
    if($Background){$env:WPSCOPILOT_PORT='38892'}
    $server=Start-Process -FilePath $node -ArgumentList ('"'+(Join-Path $root 'src/server.mjs')+'"') -WorkingDirectory $root -WindowStyle Hidden -RedirectStandardOutput (Join-Path $root 'logs/server.log') -RedirectStandardError (Join-Path $root 'logs/server-error.log') -PassThru
    $health=$null
    for($i=0;$i -lt 40;$i++){
        if($server.HasExited){break}
        try{$health=Invoke-RestMethod 'http://127.0.0.1:38892/health' -TimeoutSec 1;if($health.app -eq 'WPSCopilot'){break}}catch{}
        Start-Sleep -Milliseconds 250
    }
    if($server.HasExited -or $health.app -ne 'WPSCopilot'){throw '本地服务未启动，请检查 logs/server-error.log，确认端口 38892 未被其他程序占用。'}
}
if($Install){
    $dir=Join-Path $env:APPDATA 'kingsoft/wps/jsaddons';New-Item -ItemType Directory -Force $dir | Out-Null
    $file=Join-Path $dir 'publish.xml'
    if(Test-Path $file){[xml]$xml=Get-Content -LiteralPath $file -Encoding UTF8}
    else{[xml]$xml='<jsplugins></jsplugins>'}
    $entry=$xml.SelectSingleNode('/jsplugins/jspluginonline[@name="WPSCopilot"]')
    $changed=$false
    if(-not $entry){$entry=$xml.CreateElement('jspluginonline');[void]$xml.DocumentElement.AppendChild($entry);$changed=$true}
    foreach($kv in @{name='WPSCopilot';type='wps';url='http://127.0.0.1:38892/';debug='';enable='enable_dev';install='null'}.GetEnumerator()){
        if(-not $entry.HasAttribute($kv.Key) -or $entry.GetAttribute($kv.Key) -ne $kv.Value){$entry.SetAttribute($kv.Key,$kv.Value);$changed=$true}
    }
    if($changed){
        if(Test-Path $file){Copy-Item -LiteralPath $file -Destination ($file+'.backup-'+(Get-Date -Format 'yyyyMMdd-HHmmss-fff'))}
        $xml.Save($file)
    }
    Write-Host '已登记 WPS JS 简洁版；在新启动的 WPS 中打开 WPSCopilot → 打开对话。'
}
Write-Host '服务已就绪：http://127.0.0.1:38892'
if($Background){
    # The tray always runs in Windows PowerShell, whichever PowerShell started this script.
    Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') -ArgumentList ('-NoProfile -NonInteractive -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "'+(Join-Path $root 'tray.ps1')+'"') -WorkingDirectory $root -WindowStyle Hidden | Out-Null
}
} catch {
    if(-not $Background){throw}
    $message=$_.Exception.Message
    try {
        New-Item -ItemType Directory -Force (Join-Path $root 'logs') | Out-Null
        Set-Content -LiteralPath (Join-Path $root 'logs/startup-error.log') -Value ((Get-Date -Format 's')+"`r`n"+$message) -Encoding UTF8
    } catch {}
    Add-Type -AssemblyName System.Windows.Forms
    [void][System.Windows.Forms.MessageBox]::Show($message,'WPSCopilot 启动失败','OK','Error')
    exit 1
} finally {
    if($locked){$mutex.ReleaseMutex()}
    if($mutex){$mutex.Dispose()}
}
