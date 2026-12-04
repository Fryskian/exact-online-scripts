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

$files = @('README.md','Export-ExactDagboek94.ps1','Set-ExactDagboek94Btw.ps1','Invoke-ExactLoonjournaal.ps1','Test-ExactLoonjournaal.ps1',
    'New-ReleaseArchive.ps1','.env.example','.gitignore','.github/workflows/test.yml',
    '.github/workflows/release.yml','VERSION')
foreach ($optional in @('LICENSE','CHANGELOG.md')) {
    if (Test-Path -LiteralPath (Join-Path $PSScriptRoot $optional) -PathType Leaf) { $files += $optional }
}

# ZIP-datum onafhankelijk van checkout en bouwmoment.
$timestamp = [DateTimeOffset]::new(2000,1,1,0,0,0,[TimeSpan]::Zero)
$temporary = Join-Path $directory ([guid]::NewGuid().ToString() + '.tmp')
try {
    $archive = [IO.Compression.ZipFile]::Open($temporary,'Create')
    try {
        foreach ($name in $files + '.env') {
            $source = if ($name -eq '.env') { $template } else { Join-Path $PSScriptRoot $name }
            $entry = $archive.CreateEntry($name)
            $entry.LastWriteTime = $timestamp
            $inputStream = [IO.File]::OpenRead($source)
            try {
                $outputStream = $entry.Open()
                try { $inputStream.CopyTo($outputStream) } finally { $outputStream.Dispose() }
            } finally { $inputStream.Dispose() }
        }
    } finally { $archive.Dispose() }
    [IO.File]::Move($temporary,$destination)
    Write-Output $destination
} finally {
    if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
}
