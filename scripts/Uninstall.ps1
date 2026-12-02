[CmdletBinding(SupportsShouldProcess)]
param([switch]$RemoveSettings)
. (Join-Path $PSScriptRoot 'Common.ps1')
Assert-ExcelClosed
$destination = Get-InstalledPath
Assert-FileUnlocked $destination
if (-not $PSCmdlet.ShouldProcess($destination, 'Unregister and remove Excel add-in')) { return }
$excel = $null; $addin = $null; $addins = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $addins = $excel.AddIns
    for ($i = 1; $i -le $addins.Count; $i++) {
        $addin = $addins.Item($i)
        if ([string]::Equals($addin.FullName, $destination, [StringComparison]::OrdinalIgnoreCase)) { $addin.Installed = $false }
        Release-Com $addin; $addin = $null
    }
} finally {
    if ($null -ne $excel) { $excel.Quit() }
    Release-Com $addin; Release-Com $addins; Release-Com $excel
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
if (Test-Path -LiteralPath $destination) { Remove-Item -LiteralPath $destination -Force }
if ($RemoveSettings) {
    $settingsRoot = [IO.Path]::GetFullPath((Join-Path $env:APPDATA 'LinuxLogFormatter'))
    $expectedRoot = [IO.Path]::GetFullPath($env:APPDATA).TrimEnd('\') + '\LinuxLogFormatter'
    if (-not [string]::Equals($settingsRoot, $expectedRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Unsafe settings path.' }
    # Only our known files are removed; unknown files and the containing directory are retained.
    foreach ($name in @('settings.ini', 'settings.ini.bak', 'settings.ini.tmp')) {
        $path = Join-Path $settingsRoot $name
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    }
}
Write-Host 'Linux Log Formatter was unregistered and removed. Restart Excel to refresh its add-in list.'
