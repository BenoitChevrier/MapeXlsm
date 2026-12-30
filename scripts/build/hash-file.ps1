# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
<#
  MapeXlsm build tooling - SHA-256 of one file, written to a text file.
  Called by xdevBuildAddIn>LibraryHash: the build module is self-contained and cannot call the
  add-in's own SHA-256 (fmodCryptoFunctions), which verifies the same hash at runtime.
  -Out receives the hash alone, lower case, ASCII, no newline.
  Exit: 0 ok | 1 error | 3 file not found.
  Windows PowerShell 5.1.
#>
param(
    [Parameter(Mandatory=$true)][string]$Path,
    [Parameter(Mandatory=$true)][string]$Out
)
$ErrorActionPreference = 'Stop'
try {
    if (-not (Test-Path -LiteralPath $Path)) { Write-Error "File not found: $Path"; exit 3 }
    $hash = (Get-FileHash -Algorithm SHA256 -LiteralPath $Path).Hash.ToLowerInvariant()
    Set-Content -LiteralPath $Out -Value $hash -Encoding ASCII -NoNewline
    exit 0
}
catch {
    Write-Error $_
    exit 1
}
