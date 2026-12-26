# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
<#
  MapeXlsm build tooling - takes out of a closed Excel file what Excel writes in it about the person and the
  machine: author, last author, folder of the last save, printer, account of a commenter.
  Called by xdevBuildAddIn>CleanPackage on the seed, the two libraries and the built add-in. Excel writes all
  of it again at every save: the libraries are cleaned before they are hashed, never after.
  A file with nothing to clean is not rewritten, so its hash holds.
  Exit: 0 ok | 1 error (the file is open, for instance) | 3 file not found.
  Windows PowerShell 5.1.
#>
param([Parameter(Mandatory=$true)][string]$Target)
$ErrorActionPreference = 'Stop'

$neutral = 'MapeXlsm'
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Read-Part($entry) {
    $reader = New-Object System.IO.StreamReader($entry.Open(), $utf8)
    try { $reader.ReadToEnd() } finally { $reader.Dispose() }
}

# The text of a part once cleaned ; the same text when it holds nothing to clean
function Get-CleanText([string]$name, [string]$text) {
    if ($name -eq 'docProps/core.xml') {
        return $text -replace '(<(dc:creator|cp:lastModifiedBy)>)[^<]*', ('${1}' + $neutral)
    }
    if ($name -eq 'xl/workbook.xml') {
        $inside = '(?:(?!</mc:AlternateContent>).)*'
        return $text -replace "(?s)<mc:AlternateContent$inside<x15ac:absPath$inside</mc:AlternateContent>", ''
    }
    if ($name -like 'xl/persons/*') {
        return $text -replace 'displayName="[^"]*"', "displayName=`"$neutral`"" `
                     -replace 'userId="[^"]*"', "userId=`"$neutral`"" `
                     -replace 'providerId="[^"]*"', 'providerId="None"'
    }
    if ($name -eq '[Content_Types].xml') {
        return $text -replace '<Override PartName="/xl/printerSettings/[^>]*/>', ''
    }
    if ($name -like 'xl/worksheets/_rels/*') {
        return $text -replace '<Relationship [^>]*relationships/printerSettings"[^>]*/>', ''
    }
    return $text -replace '(<pageSetup\b[^>]*?) r:id="[^"]*"', '$1'
}

try {
    if (-not (Test-Path -LiteralPath $Target)) { [Console]::Error.WriteLine("File not found: $Target"); exit 3 }
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    # Read first: opened for update, an archive is written again even when nothing changes
    $toDelete = @()
    $toWrite = @{}
    $archive = [System.IO.Compression.ZipFile]::OpenRead($Target)
    try {
        foreach ($entry in $archive.Entries) {
            $name = $entry.FullName
            if ($name -like 'xl/printerSettings/*') { $toDelete += $name; continue }
            if ($name -notmatch '^(docProps/core\.xml|xl/workbook\.xml|xl/persons/[^/]+\.xml|\[Content_Types\]\.xml|xl/worksheets/(_rels/)?[^/]+)$') { continue }
            $text = Read-Part $entry
            $clean = Get-CleanText $name $text
            if ($clean -cne $text) { $toWrite[$name] = $clean }
        }
    }
    finally { $archive.Dispose() }
    if ($toDelete.Count -eq 0 -and $toWrite.Count -eq 0) { exit 0 }

    $archive = [System.IO.Compression.ZipFile]::Open($Target, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        foreach ($name in $toDelete) { $archive.GetEntry($name).Delete() }
        foreach ($name in $toWrite.Keys) {
            $archive.GetEntry($name).Delete()
            $entry = $archive.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
            $writer = New-Object System.IO.StreamWriter($entry.Open(), $utf8)
            try { $writer.Write($toWrite[$name]) } finally { $writer.Dispose() }
        }
    }
    finally { $archive.Dispose() }
    exit 0
}
catch {
    Write-Error $_
    exit 1
}
