<#
.SYNOPSIS
    Packages the Spreadsheet Header Verbalizer NVDA add-on into
    Bin\spreadsheetHeaderVerbalizer-<version>.nvda-addon.
    The version is read from manifest.ini. After a successful build, packages
    of other versions are deleted from the Bin folder.
#>
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path

$ManifestPath = Join-Path $Root "manifest.ini"
$m = Select-String -Path $ManifestPath -Pattern '^version\s*=\s*"?([^"\s]+)"?\s*$' | Select-Object -First 1
if (-not $m) { throw "No version found in $ManifestPath" }
$Ver = $m.Matches[0].Groups[1].Value

$BinDir = Join-Path $Root "Bin"
New-Item -ItemType Directory -Path $BinDir -Force | Out-Null
$OutFile = Join-Path $BinDir ("spreadsheetHeaderVerbalizer-" + $Ver + ".nvda-addon")
if (Test-Path $OutFile) {
    Remove-Item $OutFile -Force
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$Zip = [System.IO.Compression.ZipFile]::Open($OutFile, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    $IncludeItems = @("manifest.ini", "LICENSE", "globalPlugins", "doc")
    foreach ($item in $IncludeItems) {
        $fullPath = Join-Path $Root $item
        if (-not (Test-Path $fullPath)) { throw "Missing from the project folder: $item" }
        if (Test-Path $fullPath -PathType Leaf) {
            [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($Zip, $fullPath, $item) | Out-Null
        } else {
            $files = Get-ChildItem -Path $fullPath -Recurse -File | Where-Object {
                $_.FullName -notmatch '[\\/]__pycache__[\\/]' -and $_.Extension -ne '.pyc' -and $_.Extension -ne '.pyo'
            }
            foreach ($f in $files) {
                $rel = $f.FullName.Substring($Root.Length).Replace('\', '/').TrimStart('/')
                [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($Zip, $f.FullName, $rel) | Out-Null
            }
        }
    }
} finally {
    $Zip.Dispose()
}

Write-Host "Successfully built NVDA add-on: $OutFile"

# A failed build stops the script before this point, so old packages are kept.
Get-ChildItem -Path $BinDir -Filter "spreadsheetHeaderVerbalizer-*.nvda-addon" -File |
    Where-Object { $_.FullName -ne $OutFile } |
    ForEach-Object {
        Remove-Item -LiteralPath $_.FullName -Force
        Write-Host "Deleted old package: $($_.Name)"
    }

Get-Item $OutFile | Select-Object FullName, Length
