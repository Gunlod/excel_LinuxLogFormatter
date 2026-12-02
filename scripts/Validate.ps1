[CmdletBinding()]
param()
. (Join-Path $PSScriptRoot 'Common.ps1')
$checks = 0; $regexCases = 0
function Check([bool]$Condition, [string]$Description) {
    if (-not $Condition) { throw $Description }
    $script:checks++
}

# This validates source structure and actual VBScript.RegExp prompt patterns.
# It does not execute VBA or prove Excel rich-text/undo behavior.
foreach ($file in Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.ps1') {
    $tokens = $null; $errors = $null
    [void][Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
    Check ($errors.Count -eq 0) ('PowerShell syntax: ' + $file.Name + ': ' + ($errors -join ', '))
}
$version = Get-AppVersion
Check ($version -eq '1.0.0') 'Initial version'
$encoding = [Text.Encoding]::GetEncoding([Text.Encoding]::Default.CodePage,
    [Text.EncoderExceptionFallback]::new(), [Text.DecoderExceptionFallback]::new())
foreach ($file in @(Get-ChildItem (Join-Path $script:ProjectRoot 'src') -Recurse -File | Where-Object { $_.Extension -in '.bas','.cls','.frm' }) +
    @(Get-ChildItem (Join-Path $script:ProjectRoot 'tests') -Filter '*.bas')) {
    $text = Read-Utf8 $file.FullName
    Check ($text -match '(?m)^Option Explicit\s*$') ('Option Explicit: ' + $file.Name)
    Check ($text -match 'Attribute VB_Name = "\w+"') ('VBA module name: ' + $file.Name)
    $bytes = $encoding.GetBytes($text)
    Check ($encoding.GetString($bytes) -ceq $text) ('Lossless ANSI conversion: ' + $file.Name)
    foreach ($line in $text -split '\r?\n') {
        Check ($line.Length -le 1023) ('VBA line length: ' + $file.Name)
    }
}
[xml]$ribbon = Read-Utf8 (Join-Path $script:ProjectRoot 'src/ribbon/customUI14.xml')
Check ($ribbon.DocumentElement.NamespaceURI -eq 'http://schemas.microsoft.com/office/2009/07/customui') 'Ribbon namespace'
$buttons = @($ribbon.SelectNodes('//*[local-name()="button"]'))
Check ($buttons.Count -eq 6) 'Six ribbon buttons'
$callbacks = Read-Utf8 (Join-Path $script:ProjectRoot 'src/modules/modRibbon.bas')
foreach ($button in $buttons) { Check ($callbacks -match ('Public Sub ' + $button.onAction + '\(')) ('Ribbon callback: ' + $button.onAction) }
$layout = Read-Utf8 (Join-Path $script:ProjectRoot 'src/forms/frmSettings.layout.json') | ConvertFrom-Json
$form = Read-Utf8 (Join-Path $script:ProjectRoot 'src/forms/frmSettings.frm')
$names = @($layout.controls | ForEach-Object { $_.name })
Check (($names | Select-Object -Unique).Count -eq $names.Count) 'Unique form controls'
foreach ($event in [regex]::Matches($form, 'Private Sub (\w+)_(Click|Change)\(')) {
    Check ($event.Groups[1].Value -in $names) ('Form event target: ' + $event.Groups[1].Value)
}
foreach ($spec in $layout.controls) {
    Check ($spec.x -ge 0 -and $spec.y -ge 0 -and $spec.x + $spec.w -le $layout.width -and $spec.y + $spec.h -le $layout.height) ('Form bounds: ' + $spec.name)
}
$engines = [Collections.Generic.List[object]]::new()
try {
    foreach ($rule in Get-DefaultRules) {
        $engine = New-Object -ComObject VBScript.RegExp
        $engine.Pattern = $rule.Pattern; $engine.Global = $false; $engine.IgnoreCase = $false
        $engines.Add($engine)
    }
    foreach ($fixture in @('sles','opensuse','rhel','ubuntu','virtualenv','timestamp','false-positive')) {
        $expected = $fixture -ne 'false-positive'
        foreach ($line in (Read-Utf8 (Join-Path $script:ProjectRoot "tests/fixtures/$fixture.log")) -split '\r\n|\n|\r') {
            if ($line.Length -eq 0) { continue }
            $candidate = $line -replace '^(\[(\d{4}-\d{2}-\d{2} )?\d{2}:\d{2}:\d{2}\]|(\d{4}-\d{2}-\d{2} )?\d{2}:\d{2}:\d{2})[ \t]+', ''
            $matched = $false
            foreach ($engine in $engines) {
                $matchesList = $engine.Execute($candidate)
                if ($matchesList.Count -gt 0) {
                    $match = $matchesList.Item(0)
                    $matched = $match.FirstIndex -eq 0 -and $match.Length -gt 0 -and $candidate.Substring($match.Length).Trim([char[]]" `t").Length -gt 0
                    Release-Com $match
                }
                Release-Com $matchesList
                if ($matched) { break }
            }
            Check ($matched -eq $expected) ("Prompt fixture mismatch ($fixture): $line")
            $regexCases++
        }
    }
    $invalid = New-Object -ComObject VBScript.RegExp
    $invalid.Pattern = '^['
    $rejected = $false
    try { $null = $invalid.Test('sample') } catch { $rejected = $true }
    Check $rejected 'VBScript rejects invalid regex'
    Release-Com $invalid
} finally { foreach ($engine in $engines) { Release-Com $engine } }
$generated = Get-DefaultsModule
Check ($generated -match 'Public Function CreateDefaultRules\(\) As Collection') 'Generated default module'
Check (([regex]::Matches($generated, 'Set rule = New clsPromptRule')).Count -eq 3) 'Generated rule count'
$result = "PASS: $checks source/fixture checks; $regexCases prompt fixture cases using VBScript.RegExp. Excel/VBA integration was not executed."
$resultDir = Join-Path $script:ProjectRoot 'tests/results'
New-Item -ItemType Directory -Path $resultDir -Force | Out-Null
Write-Utf8 (Join-Path $resultDir 'source.txt') $result
Write-Host $result
