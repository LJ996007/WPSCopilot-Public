# HKCU only: no elevation, COM, scheduled tasks, or document access.
function Get-WPSAutoStartCommand {
    param([Parameter(Mandatory=$true)][string]$Root)
    $powershell=Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    return ('"'+$powershell+'" -NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "'+(Join-Path $Root 'start.ps1')+'" -Install -Background')
}
function Get-WPSAutoStart {
    param([Parameter(Mandatory=$true)][string]$Root,
        [string]$RegistryPath='Software\Microsoft\Windows\CurrentVersion\Run')
    $key=[Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($RegistryPath)
    try {
        if(-not $key){return $false}
        return $key.GetValue('WPSCopilot') -ceq (Get-WPSAutoStartCommand -Root $Root)
    } finally {if($key){$key.Dispose()}}
}
function Set-WPSAutoStart {
    param([Parameter(Mandatory=$true)][string]$Root,
        [Parameter(Mandatory=$true)][bool]$Enabled,
        [string]$RegistryPath='Software\Microsoft\Windows\CurrentVersion\Run')
    $key=[Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($RegistryPath)
    try {
        if($Enabled){
            $key.SetValue('WPSCopilot',(Get-WPSAutoStartCommand -Root $Root),[Microsoft.Win32.RegistryValueKind]::String)
        } else {$key.DeleteValue('WPSCopilot',$false)}
        $key.Flush()
    } finally {if($key){$key.Dispose()}}
    if((Get-WPSAutoStart -Root $Root -RegistryPath $RegistryPath) -ne $Enabled){throw 'Startup setting readback failed.'}
}
