Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$script:ProjectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))

function Read-Utf8([string]$Path) {
    [IO.File]::ReadAllText($Path, [Text.UTF8Encoding]::new($false, $true))
}

function Write-Utf8([string]$Path, [string]$Text) {
    [IO.File]::WriteAllText($Path, $Text, [Text.UTF8Encoding]::new($false))
}

function Get-AppVersion {
    $version = (Read-Utf8 (Join-Path $script:ProjectRoot 'VERSION')).Trim()
    if ($version -notmatch '^\d+\.\d+\.\d+$') { throw 'VERSION must contain major.minor.patch.' }
    $version
}

function Get-DefaultRules {
    $rules = [Collections.Generic.List[object]]::new()
    $current = $null
    foreach ($line in (Read-Utf8 (Join-Path $script:ProjectRoot 'config/default-rules.ini')) -split '\r?\n') {
        if ($line -match '^\[([a-z]+)\]$') {
            $current = [ordered]@{ Id = $Matches[1]; Name = ''; Pattern = ''; Enabled = $true }
            $rules.Add($current)
        } elseif ($line -match '^(name|pattern|enabled)=(.*)$') {
            if ($null -eq $current) { throw 'Default rule section missing.' }
            switch ($Matches[1]) {
                'name' { $current.Name = $Matches[2] }
                'pattern' { $current.Pattern = $Matches[2] }
                'enabled' { $current.Enabled = $Matches[2] -eq '1' }
            }
        }
    }
    if ($rules.Count -ne 3) { throw 'Three default prompt families are required.' }
    foreach ($rule in $rules) {
        if (-not $rule.Name -or -not $rule.Pattern.StartsWith('^')) { throw 'Invalid default rule.' }
    }
    $rules.ToArray()
}

function Get-DefaultsModule {
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add('Attribute VB_Name = "modDefaults"')
    $lines.Add('Option Explicit')
    $lines.Add('Public Function CreateDefaultRules() As Collection')
    $lines.Add('    Dim rules As New Collection, rule As clsPromptRule')
    foreach ($rule in Get-DefaultRules) {
        $lines.Add('    Set rule = New clsPromptRule')
        $lines.Add('    rule.Name = "' + $rule.Name.Replace('"','""') + '"')
        $lines.Add('    rule.Pattern = "' + $rule.Pattern.Replace('"','""') + '"')
        $lines.Add('    rule.BuiltinId = "' + $rule.Id + '"')
        $lines.Add('    rule.Enabled = ' + $(if ($rule.Enabled) { 'True' } else { 'False' }))
        $lines.Add('    rules.Add rule')
    }
    $lines.Add('    Set CreateDefaultRules = rules')
    $lines.Add('End Function')
    $lines -join "`r`n"
}

function Release-Com([object]$Object) {
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
    }
}

function Assert-ExcelClosed {
    if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) {
        throw 'Excel is running. Close all Excel windows before installation or removal.'
    }
}

function Assert-FileUnlocked([string]$Path) {
    if (Test-Path -LiteralPath $Path) {
        $stream = [IO.File]::Open($Path, 'Open', 'ReadWrite', 'None')
        $stream.Dispose()
    }
}

function Get-InstalledPath {
    if (-not $env:APPDATA) { throw 'APPDATA is not available.' }
    Join-Path $env:APPDATA 'Microsoft\AddIns\LinuxLogFormatter.xlam'
}

function Assert-Package([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($name in @('[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/vbaProject.bin', 'customUI/customUI14.xml')) {
            if ($null -eq $zip.GetEntry($name)) { throw "Missing package part: $name" }
        }
        $reader = [IO.StreamReader]::new($zip.GetEntry('_rels/.rels').Open())
        try { [xml]$rels = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $rel = @($rels.DocumentElement.ChildNodes | Where-Object {
            $_.Type -eq 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility' -and
            $_.Target -eq 'customUI/customUI14.xml'
        })
        if ($rel.Count -ne 1) { throw 'Ribbon relationship is missing or duplicated.' }
        $reader = [IO.StreamReader]::new($zip.GetEntry('[Content_Types].xml').Open())
        try { [xml]$types = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $main = @($types.DocumentElement.ChildNodes | Where-Object {
            $_.LocalName -eq 'Override' -and $_.PartName -eq '/xl/workbook.xml'
        })
        if ($main.Count -ne 1 -or $main[0].ContentType -ne 'application/vnd.ms-excel.addin.macroEnabled.main+xml') {
            throw 'The workbook is not an Excel add-in.'
        }
        foreach ($part in $zip.Entries | Where-Object { $_.FullName.EndsWith('.xml') -or $_.FullName.EndsWith('.rels') }) {
            $reader = [IO.StreamReader]::new($part.Open())
            try { [xml]$ignored = $reader.ReadToEnd() } finally { $reader.Dispose() }
        }
        if ($zip.GetEntry('xl/vbaProject.bin').Length -lt 512) { throw 'VBA project is empty.' }
    } finally { $zip.Dispose() }
}
