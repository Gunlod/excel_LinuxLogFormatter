[CmdletBinding()]
param()
. (Join-Path $PSScriptRoot 'Common.ps1')
Assert-ExcelClosed
$artifact = Join-Path $script:ProjectRoot 'dist\LinuxLogFormatter.xlam'
Assert-Package $artifact
$resultDir = Join-Path $script:ProjectRoot 'tests\results'
New-Item -ItemType Directory -Path $resultDir -Force | Out-Null
$excel = $null; $book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    if ([double]$excel.Version -lt 16) { throw 'Excel 2016 or later is required for integration tests.' }
    # No macro security settings are changed. Trust/sign the built add-in using normal Office policy.
    $book = $excel.Workbooks.Open($artifact)
    $result = $excel.Run("'" + $book.Name + "'!RunAllTests", $script:ProjectRoot)
    if ($result -notlike 'PASS:*') { throw "Unexpected VBA test result: $result" }
    Write-Utf8 (Join-Path $resultDir 'excel.txt') ([string]$result)
    Write-Host $result
} finally {
    if ($null -ne $book) { $book.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    Release-Com $book; Release-Com $excel
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
