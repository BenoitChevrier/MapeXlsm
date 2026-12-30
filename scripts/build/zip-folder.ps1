# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
<#
  MapeXlsm build tooling - zips the content of a folder, subfolders included, at the root of the archive.
  Called by xdevBuildAddIn>PackageRelease on a staging folder that already holds the release
  files under their final names. An existing -Zip is replaced.
  The entries are named one by one, with forward slashes: Compress-Archive of Windows PowerShell 5.1
  writes backslashes, which other systems take for a part of the file name.
  Exit: 0 ok | 1 error | 3 folder not found.
  Windows PowerShell 5.1.
#>
param(
    [Parameter(Mandatory=$true)][string]$Folder,
    [Parameter(Mandatory=$true)][string]$Zip
)
$ErrorActionPreference = 'Stop'
try {
    if (-not (Test-Path -LiteralPath $Folder)) { Write-Error "Folder not found: $Folder"; exit 3 }
    if (Test-Path -LiteralPath $Zip) { Remove-Item -LiteralPath $Zip -Force }
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $root = (Get-Item -LiteralPath $Folder).FullName.TrimEnd('\') + '\'
    $archive = [System.IO.Compression.ZipFile]::Open($Zip, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($item in Get-ChildItem -LiteralPath $root -File -Recurse) {
            $name = $item.FullName.Substring($root.Length).Replace('\', '/')
            [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                $archive, $item.FullName, $name, [System.IO.Compression.CompressionLevel]::Optimal)
        }
    }
    finally { $archive.Dispose() }
    exit 0
}
catch {
    Write-Error $_
    exit 1
}
