[CmdletBinding()]
param([switch]$IncludeTests)
. (Join-Path $PSScriptRoot 'Common.ps1')

$excel = $null; $book = $null; $project = $null; $components = $null
$component = $null; $designer = $null; $control = $null; $codeModule = $null
$stage = Join-Path $script:ProjectRoot ('.build\' + [guid]::NewGuid().ToString('N'))
$output = Join-Path $script:ProjectRoot 'dist\LinuxLogFormatter.xlam'
$success = $false

try {
    $version = Get-AppVersion
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    New-Item -ItemType Directory -Path (Split-Path $output) -Force | Out-Null
    if ($null -eq [type]::GetTypeFromProgID('Excel.Application')) { throw 'Excel is not installed.' }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    if ([double]$excel.Version -lt 16) { throw "Excel 2016 or later is required. Detected version: $($excel.Version)." }
    $book = $excel.Workbooks.Add()
    try {
        $project = $book.VBProject
        $components = $project.VBComponents
        $null = $components.Count
    } catch {
        throw ('VBA project access failed. In Excel Trust Center > Macro Settings, enable Trust access to the VBA project object model for this build. No security setting was changed. ' + $_.Exception.Message)
    }
    $project.Name = 'LinuxLogFormatter'
    # Excel/VBA/Office references are supplied by Excel; adding a UserForm supplies MSForms.
    $encoding = [Text.Encoding]::GetEncoding([Text.Encoding]::Default.CodePage,
        [Text.EncoderExceptionFallback]::new(), [Text.DecoderExceptionFallback]::new())
    $sources = @(Get-ChildItem -LiteralPath (Join-Path $script:ProjectRoot 'src\classes') -Filter '*.cls')
    $sources += @(Get-ChildItem -LiteralPath (Join-Path $script:ProjectRoot 'src\modules') -Filter '*.bas')
    if ($IncludeTests) { $sources += @(Get-ChildItem -LiteralPath (Join-Path $script:ProjectRoot 'tests') -Filter '*.bas') }
    foreach ($source in $sources) {
        $text = (Read-Utf8 $source.FullName).Replace('@@VERSION@@', $version)
        $text = $text -replace '\r?\n', "`r`n"
        $converted = Join-Path $stage $source.Name
        [IO.File]::WriteAllText($converted, $text, $encoding)
        $component = $components.Import($converted)
        Release-Com $component; $component = $null
    }
    $defaultsPath = Join-Path $stage 'modDefaults.bas'
    [IO.File]::WriteAllText($defaultsPath, (Get-DefaultsModule), $encoding)
    $component = $components.Import($defaultsPath)
    Release-Com $component; $component = $null

    # Designer metadata is deterministic JSON; no opaque binary .frx is needed in Git.
    $layout = Read-Utf8 (Join-Path $script:ProjectRoot 'src\forms\frmSettings.layout.json') | ConvertFrom-Json
    $component = $components.Add(3)
    $component.Name = 'frmSettings'
    $designer = $component.Designer
    $designer.Caption = 'Linux Log Formatter 設定'
    $designer.Width = $layout.width
    $designer.Height = $layout.height
    $designer.Font.Name = 'Meiryo UI'
    $designer.Font.Size = 9
    $tabIndex = 0
    foreach ($spec in $layout.controls) {
        $control = $designer.Controls.Add('Forms.' + $spec.type + '.1', $spec.name, $true)
        $control.Left = $spec.x; $control.Top = $spec.y
        $control.Width = $spec.w; $control.Height = $spec.h
        if ($spec.PSObject.Properties.Name -contains 'caption') { $control.Caption = $spec.caption }
        if ($spec.type -ne 'Label') { $control.TabIndex = $tabIndex; $tabIndex++ }
        if ($spec.PSObject.Properties.Name -contains 'multiLine') {
            $control.MultiLine = $spec.multiLine
            $control.EnterKeyBehavior = $true
            $control.ScrollBars = 3
            $control.WordWrap = $false
        }
        if ($spec.PSObject.Properties.Name -contains 'locked') { $control.Locked = $spec.locked }
        if ($spec.PSObject.Properties.Name -contains 'default') { $control.Default = $spec.default }
        if ($spec.PSObject.Properties.Name -contains 'cancel') { $control.Cancel = $spec.cancel }
        Release-Com $control; $control = $null
    }
    $formText = Read-Utf8 (Join-Path $script:ProjectRoot 'src\forms\frmSettings.frm')
    $formCode = ($formText -split "'--CODE--", 2)[1]
    $codeModule = $component.CodeModule
    $codeModule.AddFromString($formCode)
    Release-Com $codeModule; $codeModule = $null
    Release-Com $designer; $designer = $null
    Release-Com $component; $component = $null
    $book.IsAddin = $true
    $artifact = Join-Path $stage 'LinuxLogFormatter.xlam'
    $book.SaveAs($artifact, 55)
    $book.Close($false)
    Release-Com $book; $book = $null
    $excel.Quit()
    Release-Com $components; $components = $null
    Release-Com $project; $project = $null
    Release-Com $excel; $excel = $null

    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::Open($artifact, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $entry = $zip.CreateEntry('customUI/customUI14.xml')
        $writer = [IO.StreamWriter]::new($entry.Open(), [Text.UTF8Encoding]::new($false))
        try { $writer.Write((Read-Utf8 (Join-Path $script:ProjectRoot 'src\ribbon\customUI14.xml'))) } finally { $writer.Dispose() }
        $entry = $zip.GetEntry('_rels/.rels')
        $reader = [IO.StreamReader]::new($entry.Open())
        try { [xml]$rels = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $rel = $rels.CreateElement('Relationship', $rels.DocumentElement.NamespaceURI)
        $rel.SetAttribute('Id', 'rIdLinuxLogFormatterRibbon')
        $rel.SetAttribute('Type', 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility')
        $rel.SetAttribute('Target', 'customUI/customUI14.xml')
        [void]$rels.DocumentElement.AppendChild($rel)
        $entry.Delete()
        $entry = $zip.CreateEntry('_rels/.rels')
        $writer = [IO.StreamWriter]::new($entry.Open(), [Text.UTF8Encoding]::new($false))
        try { $rels.Save($writer) } finally { $writer.Dispose() }
        $entry = $zip.GetEntry('[Content_Types].xml')
        $reader = [IO.StreamReader]::new($entry.Open())
        try { [xml]$types = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $part = $types.CreateElement('Override', $types.DocumentElement.NamespaceURI)
        $part.SetAttribute('PartName', '/customUI/customUI14.xml')
        $part.SetAttribute('ContentType', 'application/xml')
        [void]$types.DocumentElement.AppendChild($part)
        $entry.Delete()
        $entry = $zip.CreateEntry('[Content_Types].xml')
        $writer = [IO.StreamWriter]::new($entry.Open(), [Text.UTF8Encoding]::new($false))
        try { $types.Save($writer) } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }
    Assert-Package $artifact
    Assert-FileUnlocked $output
    Copy-Item -LiteralPath $artifact -Destination $output -Force
    $success = $true
    Write-Host "Built Linux Log Formatter $version`: $output"
    if ($IncludeTests) { Write-Host 'Test modules included. Run scripts/Test-Excel.ps1 to execute them.' }
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch { Write-Warning $_.Exception.Message } }
    if ($null -ne $excel) { try { $excel.Quit() } catch { Write-Warning $_.Exception.Message } }
    foreach ($obj in @($control, $codeModule, $designer, $component, $components, $project, $book, $excel)) { Release-Com $obj }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    # Delete only the verified per-build staging directory, never a computed parent directory.
    $stageRoot = [IO.Path]::GetFullPath((Join-Path $script:ProjectRoot '.build')) + [IO.Path]::DirectorySeparatorChar
    if ([IO.Path]::GetFullPath($stage).StartsWith($stageRoot, [StringComparison]::OrdinalIgnoreCase)) {
        if ($success) { Remove-Item -LiteralPath $stage -Recurse -Force }
    }
}
