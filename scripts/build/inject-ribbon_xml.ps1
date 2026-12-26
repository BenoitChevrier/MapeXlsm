# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
<#
  MapeXlsm build tooling - inject a ribbon customUI14 XML into an OOXML workbook.
  Adds or replaces /customUI/customUI14.xml in -Target and recreates its package
  relationship. System.IO.Packaging maintains [Content_Types].xml and _rels.
  -Target must be closed (not open in Excel).
  Exit: 0 ok | 1 error | 3 file not found.
  Windows PowerShell 5.1.
#>
param(
    [Parameter(Mandatory=$true)][string]$Target,
    [Parameter(Mandatory=$true)][string]$In
)
$ErrorActionPreference = 'Stop'
$relType = 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility'
try {
    if (-not (Test-Path -LiteralPath $Target)) { Write-Error "Target not found: $Target"; exit 3 }
    if (-not (Test-Path -LiteralPath $In))     { Write-Error "Ribbon XML not found: $In"; exit 3 }
    $xml = [System.IO.File]::ReadAllText($In)

    Add-Type -AssemblyName WindowsBase
    $pkg = [System.IO.Packaging.Package]::Open($Target, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite)
    try {
        $uri = New-Object System.Uri('/customUI/customUI14.xml', [System.UriKind]::Relative)

        # drop any existing extensibility relationship and part, to avoid duplicates
        foreach ($r in @($pkg.GetRelationshipsByType($relType))) { $pkg.DeleteRelationship($r.Id) }
        if ($pkg.PartExists($uri)) { $pkg.DeletePart($uri) }

        $part = $pkg.CreatePart($uri, 'application/xml')
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($xml)
        $stream = $part.GetStream([System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
        try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }

        [void]$pkg.CreateRelationship($uri, [System.IO.Packaging.TargetMode]::Internal, $relType)
    } finally {
        $pkg.Close()
    }
    Write-Host "Injected $In -> $Target (customUI14)"
    exit 0
} catch {
    Write-Error $_
    exit 1
}