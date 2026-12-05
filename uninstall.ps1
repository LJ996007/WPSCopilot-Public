$ErrorActionPreference='Stop'
$file=Join-Path $env:APPDATA 'kingsoft/wps/jsaddons/publish.xml'
. (Join-Path $PSScriptRoot 'scripts/autostart.ps1')
Set-WPSAutoStart -Root $PSScriptRoot -Enabled $false
if(Test-Path $file){
    Copy-Item -LiteralPath $file -Destination ($file+'.backup-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
    [xml]$xml=Get-Content -LiteralPath $file -Encoding UTF8
    $entry=$xml.SelectSingleNode('/jsplugins/jspluginonline[@name="WPSCopilot"]')
    if($entry){[void]$xml.DocumentElement.RemoveChild($entry);$xml.Save($file)}
}
$scriptPath=Join-Path $PSScriptRoot 'src/server.mjs'
Get-CimInstance Win32_Process -Filter "Name='node.exe'" | Where-Object {$_.CommandLine -and $_.CommandLine.Contains($scriptPath)} | ForEach-Object {Stop-Process -Id $_.ProcessId -Force}
Write-Host '已移除 WPSCopilot 登记并停止其服务。其他加载项未改动。'
