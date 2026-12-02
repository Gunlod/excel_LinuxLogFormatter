[CmdletBinding(SupportsShouldProcess)]
param([string]$Source)
. (Join-Path $PSScriptRoot 'Common.ps1')
if (-not $Source) { $Source = Join-Path $script:ProjectRoot 'dist\LinuxLogFormatter.xlam' }
$Source = [IO.Path]::GetFullPath($Source)
Assert-Package $Source
Assert-ExcelClosed
$destination = Get-InstalledPath
Assert-FileUnlocked $destination
if (-not $PSCmdlet.ShouldProcess($destination, 'Install and register Excel add-in')) { return }
$excel = $null; $addin = $null; $rollback = $destination + '.previous'
$oldInstalled = $false; $copied = $false; $restored = $false; $installed = $false; $backupCreated = $false
$hadPrevious = Test-Path -LiteralPath $destination
if ($Source -eq $destination) { throw 'Source must differ from the installed destination.' }
if (Test-Path -LiteralPath $rollback) { throw "A previous recovery backup exists. Inspect it before retrying: $rollback" }
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    if ([double]$excel.Version -lt 16) { throw 'Excel 2016 or later is required.' }
    # Capture and unload the previous registration before replacing its file.
    for ($i = 1; $i -le $excel.AddIns.Count; $i++) {
        $addin = $excel.AddIns.Item($i)
        if ([string]::Equals($addin.FullName, $destination, [StringComparison]::OrdinalIgnoreCase)) {
            $oldInstalled = [bool]$addin.Installed
            $addin.Installed = $false
        }
        Release-Com $addin; $addin = $null
    }
    $excel.Quit(); Release-Com $excel; $excel = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Assert-FileUnlocked $destination
    New-Item -ItemType Directory -Path (Split-Path $destination) -Force | Out-Null
    if ($hadPrevious) {
        Copy-Item -LiteralPath $destination -Destination $rollback -Force
        $backupCreated = $true
    }
    $copied = $true
    Copy-Item -LiteralPath $Source -Destination $destination -Force
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $addin = $excel.AddIns.Add($destination, $false)
    $addin.Installed = $true
    $installed = $true
    Write-Host "Installed: $destination"
} catch {
    $failure = $_
    if ($null -ne $addin) { try { $addin.Installed = $false } catch { Write-Warning $_.Exception.Message } }
    if ($null -ne $excel) { $excel.Quit(); Release-Com $excel; $excel = $null }
    Release-Com $addin; $addin = $null
    if ($copied) {
        if ($hadPrevious) { Copy-Item -LiteralPath $rollback -Destination $destination -Force; $restored = $true }
        elseif (Test-Path -LiteralPath $destination) { Remove-Item -LiteralPath $destination -Force }
    }
    if ($oldInstalled -and (Test-Path -LiteralPath $destination)) {
        try {
            $excel = New-Object -ComObject Excel.Application
            $excel.Visible = $false; $excel.DisplayAlerts = $false
            $addin = $excel.AddIns.Add($destination, $false)
            $addin.Installed = $true
        } catch { Write-Warning ('Previous add-in registration could not be restored: ' + $_.Exception.Message) }
    }
    throw $failure
} finally {
    if ($null -ne $excel) { $excel.Quit() }
    Release-Com $addin; Release-Com $excel
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($backupCreated -and ($installed -or $restored -or -not $copied) -and (Test-Path -LiteralPath $rollback)) {
        Remove-Item -LiteralPath $rollback -Force
    }
}
