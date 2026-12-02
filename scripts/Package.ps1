[CmdletBinding()]
param()
. (Join-Path $PSScriptRoot 'Common.ps1')

# Source release only: a verified Excel binary is built and distributed separately.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$version = Get-AppVersion
$packageName = "LinuxLogFormatter-$version-source"
$outputDir = Join-Path $script:ProjectRoot 'dist'
$archivePath = Join-Path $outputDir ($packageName + '.zip')
$checksumPath = $archivePath + '.sha256'
$notesPath = Join-Path $outputDir "LinuxLogFormatter-$version-release-notes.md"
$temporaryDir = Join-Path $script:ProjectRoot '.build'
New-Item -ItemType Directory -Path $outputDir, $temporaryDir -Force | Out-Null
$temporaryPath = Join-Path $temporaryDir ('package-' + [guid]::NewGuid().ToString('N') + '.zip')
$files = [Collections.Generic.SortedDictionary[string,string]]::new([StringComparer]::Ordinal)

function Add-SourceFile([string]$RelativePath) {
    $relative = $RelativePath.Replace('\', '/')
    $absolute = [IO.Path]::GetFullPath((Join-Path $script:ProjectRoot $relative))
    $prefix = $script:ProjectRoot.TrimEnd('\') + '\'
    if (-not $absolute.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Source path is outside the project: $relative"
    }
    $item = Get-Item -LiteralPath $absolute
    if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Linked source file is not supported: $relative" }
    $files.Add($relative, $absolute)
}

foreach ($relative in @('.gitattributes', '.gitignore', 'VERSION', 'README.md', 'LICENSE', 'CHANGELOG.md', 'dist/.gitkeep', 'dist/BUILD-STATUS.md')) {
    Add-SourceFile $relative
}
$sourceGroups = @(
    @{ Directory = 'src'; Extensions = @('.bas', '.cls', '.frm', '.frx', '.json', '.xml'); Recurse = $true },
    @{ Directory = 'config'; Extensions = @('.ini'); Recurse = $false },
    @{ Directory = 'docs'; Extensions = @('.md'); Recurse = $false },
    @{ Directory = 'scripts'; Extensions = @('.ps1'); Recurse = $false },
    @{ Directory = 'tests'; Extensions = @('.bas'); Recurse = $false },
    @{ Directory = 'tests/fixtures'; Extensions = @('.log'); Recurse = $false }
)
foreach ($group in $sourceGroups) {
    foreach ($file in Get-ChildItem -LiteralPath (Join-Path $script:ProjectRoot $group.Directory) -File -Recurse:$group.Recurse) {
        if ($file.Extension -in $group.Extensions) {
            Add-SourceFile ($file.FullName.Substring($script:ProjectRoot.Length + 1))
        }
    }
}

$notes = @"
# Linux Log Formatter $version — ソース配布版

Linux の作業ログのコマンド入力行を Excel 上で着色する VBA アドインのソース一式です。

## 同梱内容

- VBA モジュール・クラス、RibbonX、日本語設定画面の定義
- 標準判定ルール、ビルド・インストール・アンインストールスクリプト
- 判定・書式・Undo のテストコード、合成サンプルログ
- README、導入手順、開発・仕様・検証ドキュメント
- ファイルごとの SHA-256 を記載した PACKAGE-MANIFEST.sha256

## ビルド状況

この ZIP はソース配布用です。LinuxLogFormatter.xlam は含みません。
開発環境は Excel 2010 のため、対応対象の Excel 2016 以降でのビルドと統合テストは未完了です。
GitHub Releases へ掲載する場合は、ソース版であることを明記し、Pre-release として扱ってください。

## 利用準備

ZIP を展開し、README.md と docs/Installation.md の設定手順を確認してください。
Windows と Excel 2016 以降で、展開先のフォルダーから次を実行します。

    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Validate.ps1
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Build.ps1 -IncludeTests
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Test-Excel.ps1

検証後、Build.ps1 をテストなしで再実行し、Install.ps1 で導入します。
未確認項目は docs/Verification.md を参照してください。MIT License。
"@
$notes = $notes.TrimEnd() + "`n"
$utf8 = [Text.UTF8Encoding]::new($false)
$hashes = [Collections.Generic.SortedDictionary[string,string]]::new([StringComparer]::Ordinal)
foreach ($pair in $files.GetEnumerator()) {
    $hashes.Add($pair.Key, (Get-FileHash -LiteralPath $pair.Value -Algorithm SHA256).Hash.ToLowerInvariant())
}

function Hash-Bytes([byte[]]$Bytes) {
    $algorithm = [Security.Cryptography.SHA256]::Create()
    try { ([BitConverter]::ToString($algorithm.ComputeHash($Bytes))).Replace('-', '').ToLowerInvariant() }
    finally { $algorithm.Dispose() }
}

$hashes.Add('RELEASE-NOTES.md', (Hash-Bytes ($utf8.GetBytes($notes))))
$manifest = (($hashes.GetEnumerator() | ForEach-Object { $_.Value + '  ' + $_.Key }) -join "`n") + "`n"
$fixedTimestamp = [DateTimeOffset]::new(2000, 1, 1, 0, 0, 0, [TimeSpan]::Zero)

try {
    $zip = [IO.Compression.ZipFile]::Open($temporaryPath, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($pair in $files.GetEnumerator()) {
            $entry = $zip.CreateEntry(($packageName + '/' + $pair.Key), [IO.Compression.CompressionLevel]::Optimal)
            $entry.LastWriteTime = $fixedTimestamp
            $source = [IO.File]::OpenRead($pair.Value)
            $destination = $entry.Open()
            try { $source.CopyTo($destination) }
            finally { $destination.Dispose(); $source.Dispose() }
        }
        foreach ($generated in @(
            @{ Name = 'RELEASE-NOTES.md'; Content = $notes },
            @{ Name = 'PACKAGE-MANIFEST.sha256'; Content = $manifest }
        )) {
            $entry = $zip.CreateEntry($packageName + '/' + $generated.Name, [IO.Compression.CompressionLevel]::Optimal)
            $entry.LastWriteTime = $fixedTimestamp
            $stream = $entry.Open()
            try {
                $bytes = $utf8.GetBytes($generated.Content)
                $stream.Write($bytes, 0, $bytes.Length)
            } finally { $stream.Dispose() }
        }
    } finally { $zip.Dispose() }

    # Read every entry back and compare its decompressed SHA-256 with the original.
    $zip = [IO.Compression.ZipFile]::OpenRead($temporaryPath)
    try {
        if ($zip.Entries.Count -ne $files.Count + 2) { throw 'Unexpected archive entry count.' }
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($entry in $zip.Entries) {
            if (-not $seen.Add($entry.FullName)) { throw "Duplicate ZIP entry: $($entry.FullName)" }
            if (-not $entry.FullName.StartsWith($packageName + '/', [StringComparison]::Ordinal)) { throw 'Unexpected ZIP root.' }
            $relative = $entry.FullName.Substring($packageName.Length + 1)
            if ($relative -eq 'PACKAGE-MANIFEST.sha256') {
                $expectedHash = Hash-Bytes ($utf8.GetBytes($manifest))
            } else {
                if (-not $hashes.ContainsKey($relative)) { throw "Unexpected ZIP entry: $relative" }
                $expectedHash = $hashes[$relative]
            }
            $stream = $entry.Open()
            $algorithm = [Security.Cryptography.SHA256]::Create()
            try { $actualHash = ([BitConverter]::ToString($algorithm.ComputeHash($stream))).Replace('-', '').ToLowerInvariant() }
            finally { $algorithm.Dispose(); $stream.Dispose() }
            if ($actualHash -cne $expectedHash) { throw "Archive content mismatch: $relative" }
        }
    } finally { $zip.Dispose() }

    Move-Item -LiteralPath $temporaryPath -Destination $archivePath -Force
    $archiveHash = (Get-FileHash -LiteralPath $archivePath -Algorithm SHA256).Hash.ToLowerInvariant()
    Write-Utf8 $checksumPath ($archiveHash + '  ' + [IO.Path]::GetFileName($archivePath) + "`n")
    Write-Utf8 $notesPath $notes
    Write-Host "Created: $archivePath"
    Write-Host "Verified: $($files.Count + 2) entries (source release; no .xlam)"
    Write-Host "SHA256: $archiveHash"
} finally {
    if (Test-Path -LiteralPath $temporaryPath) { Remove-Item -LiteralPath $temporaryPath -Force }
}
