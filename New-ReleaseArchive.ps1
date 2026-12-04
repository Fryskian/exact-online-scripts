#requires -Version 7.2
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidatePattern('^\d+\.\d+\.\d+(?:-[0-9A-Za-z]+(?:[.-][0-9A-Za-z]+)*)?$')]
    [string]$Version,
    [string]$OutputDirectory = '.'
)

$ErrorActionPreference = 'Stop'
$directory = (Get-Item -LiteralPath $OutputDirectory).FullName
$destination = Join-Path $directory "exact-online-loonjournaal-v$Version.zip"
$template = Join-Path $PSScriptRoot '.env.example'
foreach ($line in [IO.File]::ReadLines($template)) {
    if ($line -notmatch '^\s*(?:#.*|EXACT_(?:CLIENT_ID|CLIENT_SECRET|REDIRECT_URI|OFFICE_DIVISION)\s*=\s*)?$') {
        throw 'Het configuratiesjabloon mag alleen commentaarregels en lege instellingen bevatten.'
    }
}

$files = @('README.md','Invoke-ExactLoonjournaal.ps1','Test-ExactLoonjournaal.ps1',
    'New-ReleaseArchive.ps1','.env.example','.gitignore','.github/workflows/test.yml')
foreach ($optional in @('LICENSE','CHANGELOG.md')) {
    if (Test-Path -LiteralPath (Join-Path $PSScriptRoot $optional) -PathType Leaf) { $files += $optional }
}

$temporary = Join-Path $directory ([guid]::NewGuid().ToString() + '.tmp')
try {
    $archive = [IO.Compression.ZipFile]::Open($temporary,'Create')
    try {
        foreach ($name in $files) {
            $source = Join-Path $PSScriptRoot $name
            $null = [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive,$source,$name)
        }
        $null = [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive,$template,'.env')
    } finally { $archive.Dispose() }
    [IO.File]::Move($temporary,$destination)
    Write-Output $destination
} finally {
    if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
}
