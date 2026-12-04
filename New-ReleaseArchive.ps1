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
    'plakken/Inventarisatie-plakken.ps1','plakken/Btw-wijzigen-plakken.ps1','plakken/Zoek-Loondagboeken.ps1',
    'plakken/Btw-loondagboeken.ps1',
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

        # Eén complete console-invoer, met alle functies uit dezelfde bron als het losse script.
        foreach ($variant in @(
            @{ File = 'Inventarisatie-plakken.txt'; Source = 'Export-ExactDagboek94.ps1'; Start = 'Export-ExactDagboek94 -Menu' }
            @{ File = 'Btw-wijzigen-plakken.txt'; Source = 'Set-ExactDagboek94Btw.ps1'; Start = 'Set-ExactDagboek94Btw' }
        )) {
            $name = [IO.Path]::GetFileNameWithoutExtension($variant.Source)
            $body = [IO.File]::ReadAllText((Join-Path $PSScriptRoot $variant.Source)).ReplaceLineEndings("`n")
            $entry = $archive.CreateEntry($variant.File)
            $entry.LastWriteTime = $timestamp
            $writer = [IO.StreamWriter]::new($entry.Open(),[Text.UTF8Encoding]::new($false))
            try {
                $writer.NewLine = "`n"
                $writer.WriteLine("if (`$PSVersionTable.PSVersion -ge [version]'7.2') {")
                $writer.WriteLine("function $name {")
                $writer.WriteLine($body.TrimEnd())
                $writer.WriteLine('}')
                $writer.WriteLine($variant.Start)
                $writer.Write("} else { Write-Error 'Open PowerShell 7.2 of hoger en plak de tekst opnieuw.' }")
            } finally { $writer.Dispose() }
        }
    } finally { $archive.Dispose() }
    [IO.File]::Move($temporary,$destination)
    Write-Output $destination
} finally {
    if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
}
