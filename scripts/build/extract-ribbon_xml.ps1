# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
<#
  MapeXlsm build tooling - extract the ribbon customUI14 XML from an OOXML workbook.
  Reads /customUI/customUI14.xml from -Source and writes it to -Out (UTF-8, no BOM).
  Exit: 0 ok | 1 error | 2 no customUI14 part | 3 file not found.
  Windows PowerShell 5.1.
#>
param(
    [Parameter(Mandatory=$true)][string]$Source,
    [Parameter(Mandatory=$true)][string]$Out
)
$ErrorActionPreference = 'Stop'
try {
    if (-not (Test-Path -LiteralPath $Source)) { Write-Error "Source not found: $Source"; exit 3 }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $entryName = 'customUI/customUI14.xml'
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Source)
    try {
        $entry = $zip.Entries | Where-Object { $_.FullName -eq $entryName } | Select-Object -First 1
        if ($null -eq $entry) { Write-Error "No '$entryName' part in $Source"; exit 2 }
        $reader = New-Object System.IO.StreamReader($entry.Open())
        try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $zip.Dispose() }

    $dir = Split-Path -Parent $Out
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    $enc = New-Object System.Text.UTF8Encoding($false)   # no BOM -> clean git diffs
    [System.IO.File]::WriteAllText($Out, $xml, $enc)
    Write-Host "Extracted customUI14.xml -> $Out"
    exit 0
} catch {
    Write-Error $_
    exit 1
}