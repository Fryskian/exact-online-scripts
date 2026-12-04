#requires -Version 7.2
[CmdletBinding()]
param(
    [guid]$ClientId,
    [securestring]$ClientSecret,
    [uri]$RedirectUri,
    [ValidateNotNullOrEmpty()][string]$EnvFile,
    [ValidateNotNullOrEmpty()][string]$CsvPath
)

& (Join-Path $PSScriptRoot 'Invoke-ExactLoonjournaal.ps1') -Inventarisatie @PSBoundParameters
