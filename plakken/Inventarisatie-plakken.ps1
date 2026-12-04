if ($PSVersionTable.PSVersion -ge [version]'7.2') {
function Export-ExactDagboek94 {
#requires -Version 7.2
<#
.SYNOPSIS
    Exporteert de status van dagboek 94 voor een CSV-werklijst of alle zichtbare administraties.
.DESCRIPTION
    Zelfstandige REST-inventarisatie. Schrijft een Excel-CSV en een afzonderlijk actielog.
#>
[CmdletBinding()]
param(
    [guid]$ClientId,
    [securestring]$ClientSecret,
    [uri]$RedirectUri,
    [ValidateNotNullOrEmpty()][string]$EnvFile,
    [ValidateNotNullOrEmpty()][string]$CsvPath,
    [Alias('Werklijst')][ValidateNotNullOrEmpty()][string]$InputCsv,
    [switch]$Menu
)

$ErrorActionPreference = 'Stop'
$base = 'https://start.exactonline.nl'
$runId = [guid]::NewGuid()
$session = @{}
$ownId = $null
$csvWriter = $auditWriter = $null

function New-CsvWriter([string]$Path, [string[]]$Columns) {
    $stream = [IO.File]::Open($Path,'CreateNew','ReadWrite','Read')
    try {
        $writer = [IO.StreamWriter]::new($stream,[Text.UTF8Encoding]::new($true))
        $writer.AutoFlush = $true
        $writer.WriteLine('"' + ($Columns -join '";"') + '"')
        return $writer
    } catch { $stream.Dispose(); throw }
}

function Write-CsvRecord($Writer, $Record) {
    $copy = $Record | Select-Object *
    foreach ($field in $copy.PSObject.Properties) {
        if ($field.Value -is [string] -and $field.Value -match '^\s*[=+@-]|^[\t\r\n]') {
            $field.Value = "'" + $field.Value
        }
    }
    $Writer.WriteLine(@($copy | ConvertTo-Csv -Delimiter ';')[1])
}

function Write-Action($RequestId, $Method, $Resource, $Division, $Status, $HttpStatus = $null) {
    $entry = [pscustomobject][ordered]@{
        TijdUTC=[datetime]::UtcNow.ToString('o'); RunId=$runId; Fase=$phase; ActieId=$RequestId
        Kantoor=$null; Division=$Division; UitvoerendeGebruiker=$ownId
        Referentiegebruiker=$null
        Methode=$Method; Onderdeel=$Resource; Status=$Status; HTTP=$HttpStatus
    }
    try { Write-CsvRecord $auditWriter $entry }
    catch { $session.StopRun = $true; throw 'Schrijven naar het verplichte actielog is mislukt.' }
}

function Read-Number([string]$Prompt, [int]$Maximum = [int]::MaxValue, [int]$Default = 0) {
    if ($Default) { $Prompt += " [Enter = $Default]" }
    while ($true) {
        $answer = Read-Host $Prompt
        if ($null -eq $answer) { throw 'De invoer is onderbroken.' }
        if ($Default -and [string]::IsNullOrWhiteSpace($answer)) { return $Default }
        $number = 0
        if ([int]::TryParse($answer, [ref]$number) -and $number -ge 1 -and $number -le $Maximum) { return $number }
        Write-Host "Vul een geheel getal van 1 tot en met $Maximum in."
    }
}

function New-InventoryRow($Division) {
    [pscustomobject][ordered]@{
        Divisiecode = $Division.Code
        Administratie = $Division.Description
        Dagboek94Bestaat = 'Onbekend'
        Dagboeknaam = ''
        NaamIsLoonjournaalposten = 'Onbekend'
        BtwIngeschakeld = 'Onbekend'
        DagboekID = ''
        Status = 'Onbekend'
    }
}

function Get-InventoryDivisions([int]$ActiveDivision) {
    $list = "/api/v1/$ActiveDivision/system/Divisions?" + '$select=Code,Description'
    $divisions = [Collections.Generic.SortedDictionary[int,object]]::new()
    foreach ($division in @(Read-OData $list -Collection)) {
        $code = 0
        if (![int]::TryParse([string]$division.Code, [ref]$code) -or $code -lt 1) {
            throw 'De administratielijst bevat een ongeldige divisiecode. De inventarisatie is afgebroken.'
        }
        if (!$divisions.ContainsKey($code)) { $divisions.Add($code, $division) }
    }
    $divisions.Values
}

function Read-CsvDivisions([string]$Path) {
    $item = Get-Item -LiteralPath $Path
    if ($item -isnot [IO.FileInfo] -or $item.Extension -ine '.csv') { throw 'Kies een CSV-bestand.' }
    $reader = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($item.FullName,[Text.Encoding]::UTF8,$true)
    try {
        $reader.SetDelimiters(';')
        $header = $reader.ReadFields()
        if (!$header -or @($header -ieq 'Divisiecode').Count -ne 1) {
            throw 'De CSV moet precies één kolom Divisiecode bevatten. Gebruik een puntkomma als scheidingsteken.'
        }
        $codeIndex = [Array]::FindIndex([string[]]$header,[Predicate[string]]{ param($h) $h -ieq 'Divisiecode' })
        $nameIndex = [Array]::FindIndex([string[]]$header,[Predicate[string]]{ param($h) $h -ieq 'Administratie' })
        $seen = [Collections.Generic.HashSet[int]]::new()
        while (!$reader.EndOfData) {
            $line = $reader.LineNumber
            $fields = $reader.ReadFields()
            $code = 0
            if ($fields.Count -ne $header.Count -or $fields[$codeIndex] -notmatch '^[0-9]+$' -or
                ![int]::TryParse($fields[$codeIndex],[ref]$code) -or $code -lt 1) {
                throw "Ongeldige CSV-regel $line. Controleer het aantal kolommen en de technische Divisiecode."
            }
            if ($seen.Add($code)) {
                [pscustomobject]@{ Code=$code; Description=$(if ($nameIndex -ge 0) { $fields[$nameIndex] }) }
            }
        }
    } finally { $reader.Dispose() }
}

function Export-JournalInventory([object[]]$Divisions) {
    $incomplete = 0
    foreach ($division in $Divisions) {
        $row = New-InventoryRow $division
        if ($session.StopRun) {
            $row.Status = 'Overgeslagen na het stoppen van de API-aanroepen'
        } else {
            try {
                $journalPath = "/api/v1/$($division.Code)/financial/Journals?" + '$select=ID,Division,Code,Description,AllowVAT&$filter=Code%20eq%20%2794%27'
                $journals = @(Read-OData $journalPath -Collection)
                foreach ($journal in $journals) {
                    if ($journal.Division -ne ([int]$division.Code) -or ![string]::Equals([string]$journal.Code, '94', [StringComparison]::Ordinal)) {
                        throw 'Exact retourneerde een andere divisie of dagboekcode.'
                    }
                }
                if (!$journals.Count) {
                    $row.Dagboek94Bestaat = 'Nee'
                    $row.NaamIsLoonjournaalposten = $row.BtwIngeschakeld = 'N.v.t.'
                    $row.Status = 'Gecontroleerd'
                } else {
                    $row.Dagboek94Bestaat = 'Ja'
                    if ($journals.Count -ne 1) { throw 'Meerdere dagboeken met code 94.' }
                    $journal = $journals[0]
                    $row.DagboekID = [string]$journal.ID
                    if ($journal.Description -is [string]) {
                        $row.Dagboeknaam = $journal.Description
                        $row.NaamIsLoonjournaalposten = if ([string]::Equals($journal.Description, 'Loonjournaalposten', [StringComparison]::Ordinal)) { 'Ja' } else { 'Nee' }
                    }
                    if ($journal.AllowVAT -is [bool]) {
                        $row.BtwIngeschakeld = if ($journal.AllowVAT) { 'Ja' } else { 'Nee' }
                    }
                    $row.Status = if ('Onbekend' -in @($row.NaamIsLoonjournaalposten, $row.BtwIngeschakeld)) { 'Naam of btw-instelling ontbreekt in het antwoord' } else { 'Gecontroleerd' }
                }
            } catch {
                $row.Status = $_.Exception.Message
            }
        }
        Write-CsvRecord $csvWriter $row
        if ($row.Status -ne 'Gecontroleerd') { $incomplete++ }
    }
    Write-Host "Administraties in CSV: $($divisions.Count). Onvolledig gecontroleerd: $incomplete."
    if ($incomplete) {
        Write-Warning "Bekijk de kolom Status voor $incomplete onvolledige controle(s)."
    }
    if ($session.StopRun) { throw 'Inventarisatie onderbroken. Alle opgehaalde divisies staan in het rapport.' }
}

function Get-AuthorizationCode([string]$Reply, [string]$State) {
    $callback = $null
    if (![uri]::TryCreate($Reply.Trim(), [UriKind]::Absolute, [ref]$callback) -or
        $callback.UserInfo -or $callback.Fragment -or
        $callback.GetLeftPart([UriPartial]::Path) -cne $RedirectUri.AbsoluteUri) {
        throw 'Plak de volledige URL van de geregistreerde callback uit de adresbalk.'
    }
    $query = [Web.HttpUtility]::ParseQueryString($callback.Query)
    if ($query['error']) { throw 'Exact heeft de autorisatie geweigerd.' }
    if (@($query.GetValues('state')).Count -ne 1 -or $query['state'] -cne $State -or
        @($query.GetValues('code')).Count -ne 1 -or [string]::IsNullOrWhiteSpace($query['code'])) {
        throw 'De autorisatiecode of de koppeling aan deze inlogpoging ontbreekt of is ongeldig.'
    }
    $query['code']
}

function Read-AppSettings([string]$Path) {
    $settings = @{}
    $keys = @{
        EXACT_CLIENT_ID='ClientId'; EXACT_CLIENT_SECRET='ClientSecret'
        EXACT_REDIRECT_URI='RedirectUri'
        exactdev_client_id='ClientId'; exactdev_client_secret='ClientSecret'
        exactdev_redirect_uri='RedirectUri'
    }
    foreach ($line in [IO.File]::ReadLines((Get-Item -LiteralPath $Path -ErrorAction Stop).FullName)) {
        if ($line -notmatch '^\s*(?:export\s+)?([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)$') { continue }
        $key = $keys[$Matches[1]]
        if (!$key) { continue }
        $value = $Matches[2].Trim()
        if ($value.StartsWith('"') -or $value.StartsWith("'")) {
            if ($value.Length -lt 2 -or $value[-1] -ne $value[0]) { throw "Onafgesloten waarde voor $key in het instellingenbestand." }
            $value = $value.Substring(1,$value.Length-2)
        }
        if (!$value) { continue }
        if ($settings.ContainsKey($key)) { throw "Dubbele instelling $key in het instellingenbestand." }
        $settings[$key] = $value
    }
    return $settings
}

function Save-ExactSession {
    if (!$session.Remember) { return }
    $temporary = "$($session.File).$([guid]::NewGuid()).tmp"
    try {
        $data = @{
            ClientId=$ClientId.ToString(); Access=$session.Access; Refresh=$session.Refresh
            Expires=([DateTimeOffset]$session.Expires).ToUnixTimeSeconds(); Login=$session.Login
        } | ConvertTo-Json -Compress
        $secret = ConvertTo-SecureString $data -AsPlainText -Force
        try { $protected = ConvertFrom-SecureString $secret } finally { $secret.Dispose() }
        [IO.File]::WriteAllText($temporary,$protected)
        [IO.File]::Move($temporary,$session.File,$true)
    } catch {
        $session.StopRun = $true
        Write-Action $runId SAVE 'Lokale aanmelding' $null 'Opslaan mislukt'
        throw 'Opslaan van de versleutelde Exact-aanmelding is mislukt. Controleer de profielmap en kies bij de volgende start opnieuw inloggen.'
    } finally { [IO.File]::Delete($temporary) }
    Write-Action $runId SAVE 'Lokale aanmelding' $null 'Versleuteld opgeslagen'
}

function Read-ExactSession {
    $secret = ConvertTo-SecureString ([IO.File]::ReadAllText($session.File))
    try { $data = (ConvertFrom-SecureString $secret -AsPlainText) | ConvertFrom-Json -AsHashtable }
    finally { $secret.Dispose() }
    if ($data.ClientId -ne $ClientId.ToString() -or $data.Access -isnot [string] -or !$data.Access -or
        $data.Refresh -isnot [string] -or !$data.Refresh -or $null -eq $data.Expires) {
        throw 'Ongeldige opgeslagen aanmelding.'
    }
    $session.Expires = [DateTimeOffset]::FromUnixTimeSeconds($data.Expires).UtcDateTime
    $session.Access = $data.Access
    $session.Refresh = $data.Refresh
    $session.Login = $data.Login
}

function Read-ClientSecretIfMissing {
    if (!$session.ClientSecret) { $session.ClientSecret = Read-Host 'Client secret van de Exact-app' -AsSecureString }
}

function Set-ExactToken([hashtable]$Grant) {
    Read-ClientSecretIfMissing
    $requestId = [guid]::NewGuid()
    $operation = "OAuth/$($Grant.grant_type)"
    Write-Action $requestId POST $operation $null 'Gestart'
    $httpStatus = $null
    $problem = 'Tokenaanvraag voorbereiden mislukt'
    $hint = ''
    $refreshRejected = $false
    try {
        $Grant.client_id = $ClientId.ToString()
        $Grant.client_secret = ConvertFrom-SecureString $session.ClientSecret -AsPlainText
        $problem = 'Geen HTTP-antwoord'
        $res = Invoke-WebRequest -Method POST -Uri "$base/api/oauth2/token" -Body $Grant -ContentType 'application/x-www-form-urlencoded' -Headers @{Accept='application/json'} -SkipHttpErrorCheck:$true -MaximumRedirection 0 -TimeoutSec 30 -Verbose:$false -Debug:$false
        $httpStatus = [int]$res.StatusCode
        $problem = 'Geen geldige JSON-tokenrespons'
        $token = (Get-ResponseText $res) | ConvertFrom-Json -AsHashtable -ErrorAction SilentlyContinue
        if ($httpStatus -lt 200 -or $httpStatus -ge 300 -or $token.error) {
            $problem = 'Tokenaanvraag geweigerd'
            if ($Grant.grant_type -eq 'refresh_token' -and $httpStatus -in 400,401 -and (
                $token.error -eq 'invalid_grant' -or
                ($token.error -eq 'invalid_request' -and $token.error_description -like '*Old refresh token used*'))) {
                $refreshRejected = $true
            }
            # Neem uitsluitend vaste foutcodes over. Vrije servertekst kan de request of sleutels bevatten.
            switch -CaseSensitive ([string]$token.error) {
                'invalid_client' { $problem = 'invalid_client'; $hint = 'Controleer de Client ID en het client secret van dezelfde appregistratie.' }
                'invalid_grant'  { $problem = 'invalid_grant'; $hint = 'Start een nieuwe aanmelding en gebruik de nieuwe callback direct. Controleer de geregistreerde redirect-URI.' }
                'invalid_request' { $problem = 'invalid_request'; $hint = 'Controleer de appregistratie en de geregistreerde redirect-URI.' }
                { $_ -cin @('unauthorized_client','access_denied','unsupported_grant_type','invalid_scope','server_error','temporarily_unavailable') } { $problem = $_ }
            }
            throw 'Tokenaanvraag geweigerd.'
        }
        $seconds = 0
        if ($token -isnot [Collections.IDictionary] -or $token.access_token -isnot [string] -or !$token.access_token -or
            $token.refresh_token -isnot [string] -or !$token.refresh_token -or
            ![int]::TryParse([string]$token.expires_in,[ref]$seconds) -or $seconds -lt 1) {
            throw 'Ontbrekende of ongeldige tokenvelden.'
        }
        $session.Access = $token.access_token
        $session.Refresh = $token.refresh_token
        $session.Expires = [datetime]::UtcNow.AddSeconds($seconds)
    } catch {
        $session.StopRun = $true
        if ($problem -eq 'Geen HTTP-antwoord') {
            if ($_.Exception -is [Management.Automation.ParameterBindingException]) { $problem = 'PowerShell heeft de tokenaanroep lokaal geweigerd (ParameterBindingException)' }
            elseif ($_.Exception.Response.StatusCode) { $httpStatus = [int]$_.Exception.Response.StatusCode; $problem = 'HTTP-verzoek mislukt' }
            else { $problem += " ($($_.Exception.GetBaseException().GetType().Name))"; $hint = 'Controleer de verbinding met start.exactonline.nl.' }
        }
        Write-Action $requestId POST $operation $null $problem $httpStatus
        $statusLabel = if ($httpStatus) { " (HTTP $httpStatus)" }
        if ($refreshRejected) { $hint = 'Kies bij de volgende start opnieuw inloggen.' }
        $failure = [InvalidOperationException]::new(("$operation$statusLabel - $problem. $hint".Trim()))
        $failure.Data['RefreshRejected'] = $refreshRejected
        throw $failure
    }
    finally { $Grant.Clear() }
    try { Save-ExactSession } finally { Write-Action $requestId POST $operation $null 'Geslaagd' $httpStatus }
}

function Connect-Exact {
    if ($IsWindows) {
        $directory = Join-Path $env:LOCALAPPDATA 'ExactOnlineScripts/Sessies'
        $null = [IO.Directory]::CreateDirectory($directory)
        $session.File = Join-Path $directory "$ClientId.token"
        try {
            # Houd hetzelfde slot vast tijdens latere tokenrotaties in deze run.
            $session.Lock = [IO.FileStream]::new("$($session.File).lock",'OpenOrCreate','ReadWrite','None',4096,[IO.FileOptions]::DeleteOnClose)
        } catch [IO.IOException] {
            throw 'Kan het aanmeldbestand niet vergrendelen. Sluit een andere run voor deze Exact-app en controleer de profielmap.'
        }
        if ([IO.File]::Exists($session.File)) {
            $session.Remember = $true
            $needsRecovery = $true
            try { Read-ExactSession }
            catch { Write-Warning 'De opgeslagen aanmelding is onleesbaar. Je kunt deze vervangen door opnieuw in te loggen.' }
            if ($session.Refresh) {
                Write-Action $runId LOAD 'Lokale aanmelding' $null 'Gelezen'
                $label = if ($session.Login) { $session.Login } else { 'gebruiker nog onbekend' }
                Write-Host "1. Opgeslagen aanmelding gebruiken ($label)   2. Opnieuw inloggen bij Exact"
                $needsRecovery = (Read-Number 'Welke aanmelding wil je gebruiken?' 2 1) -eq 1
                if ($needsRecovery) {
                    if ([datetime]::UtcNow -lt $session.Expires.AddSeconds(-5)) { return }
                    try {
                        Set-ExactToken @{grant_type='refresh_token'; refresh_token=$session.Refresh}
                        return
                    } catch {
                        if (!$_.Exception.Data['RefreshRejected']) { throw }
                        Write-Warning 'Exact heeft het opgeslagen refresh-token geweigerd.'
                    }
                }
            }
            if ($needsRecovery) {
                Write-Host '1. Opnieuw inloggen en de aanmelding bewaren   2. Stoppen'
                if ((Read-Number 'Hoe wil je verder?' 2 2) -eq 2) { throw 'Aanmelding geannuleerd.' }
                $session.StopRun = $false
            }
        } else {
            Write-Host '1. Inloggen en de aanmelding op deze pc bewaren   2. Alleen voor deze run inloggen'
            $session.Remember = (Read-Number 'Wil je de Exact-aanmelding bewaren?' 2 1) -eq 1
        }
    }
    $session.Login = $null
    Connect-ExactBrowser
}

function Connect-ExactBrowser {
    Read-ClientSecretIfMissing
    if (!$RedirectUri) {
        $configuredUri = $null
        $answer = Read-Host 'Welke HTTPS-callback-URL is geregistreerd voor deze Exact-app?'
        if (![uri]::TryCreate($answer,[UriKind]::Absolute,[ref]$configuredUri)) { throw 'Geef de volledige geregistreerde callback-URL op.' }
        $RedirectUri = $configuredUri
        Assert-RedirectUri $RedirectUri
    }
    $state = [Convert]::ToHexString([Security.Cryptography.RandomNumberGenerator]::GetBytes(32))
    $encoded = [uri]::EscapeDataString($RedirectUri.AbsoluteUri)
    $authUrl = "$base/api/oauth2/auth?client_id=$ClientId&redirect_uri=$encoded&response_type=code&force_login=1&state=$state"
    Write-Host "Meld je aan als de gebruiker van wie je de administraties wilt exporteren. $authUrl"
    $authId = [guid]::NewGuid()
    Write-Action $authId BROWSER '/api/oauth2/auth' $null 'Gestart'
    $reply = $null
    try {
        Start-Process $authUrl
        $reply = Read-Host 'Plak de volledige terugkeer-URL uit de adresbalk en druk op Enter' -AsSecureString
        $code = Get-AuthorizationCode (ConvertFrom-SecureString $reply -AsPlainText) $state
    } catch {
        Write-Action $authId BROWSER '/api/oauth2/auth' $null 'Mislukt'
        throw
    } finally { if ($reply) { $reply.Dispose() } }
    Write-Action $authId BROWSER '/api/oauth2/auth' $null 'Callback gecontroleerd'
    Set-ExactToken @{grant_type='authorization_code'; code=$code; redirect_uri=$RedirectUri.AbsoluteUri}
}

function Get-ExactRest([string]$Path) {
    if (!$Path.StartsWith('/api/v1/', [StringComparison]::Ordinal)) { throw 'Onverwacht REST-pad.' }
    $resource = ($Path -split '\?',2)[0]
    $logDivision = if ($resource -match '^/api/v1/(\d+)/') { [int]$Matches[1] }
    for ($attempt=0; $attempt -lt 4; $attempt++) {
        if ([datetime]::UtcNow -ge $session.Expires.AddSeconds(-5)) {
            Set-ExactToken @{grant_type='refresh_token'; refresh_token=$session.Refresh}
        }
        $headers = @{ Authorization="Bearer $($session.Access)"; Accept='application/json' }
        $requestId = [guid]::NewGuid()
        Write-Action $requestId GET $resource $logDivision 'Gestart'
        try {
            $response = Invoke-WebRequest -Method GET -Uri "$base$Path" -Headers $headers -TimeoutSec 45 -MaximumRedirection 0 -SkipHttpErrorCheck:$true -Verbose:$false -Debug:$false
        } catch {
            $session.StopRun = $true
            Write-Action $requestId GET $resource $logDivision 'Verbindingsfout'
            throw 'Verbindingsfout bij Exact (GET). Lees de status terug voor een nieuwe poging.'
        }
        $status = [int]$response.StatusCode
        if ($status -ge 200 -and $status -lt 300) {
            Write-Action $requestId GET $resource $logDivision 'Antwoord ontvangen' $status
            return $response
        }
        $reason = 'HTTP-fout'
        if ($status -eq 403) {
            $reason = switch -Regex (Get-ResponseText $response) {
                'not within division scope|buiten het administratiebereik' { 'Geweigerd: administratie buiten appmachtiging'; break }
                'application scope violated|insufficient.scope|cannot (read|write).*scope' { 'Geweigerd: datascope van de app'; break }
                'insufficient rights|onvoldoende rechten|missing privilege' { 'Geweigerd: onvoldoende gebruikersrechten'; break }
                default { 'Geweigerd: oorzaak niet gespecificeerd' }
            }
        }
        Write-Action $requestId GET $resource $logDivision $reason $status
        if ($status -eq 429 -and $attempt -lt 3) {
            $wait = 60
            $retry = [string]($response.Headers['Retry-After'] | Select-Object -First 1)
            if ($retry -match '^\d+$') { $wait = [math]::Max(1,[long]$retry) }
            if ($wait -gt 120 -or [string]$response.Headers['X-RateLimit-Remaining'] -eq '0') {
                $session.StopRun = $true
                throw 'Het Exact-quotum is bereikt. Hervat later.'
            }
            Start-Sleep -Seconds $wait
            continue
        }
        if ($status -in 401,429) { $session.StopRun = $true }
        if ($status -eq 401 -and $session.Remember) { throw 'Exact HTTP 401. Start het script opnieuw en kies opnieuw inloggen bij Exact.' }
        if ($status -eq 403) { throw "Exact HTTP 403 bij GET $resource. $reason." }
        throw "Exact HTTP $status bij GET. Controleer rechten, app-toestemming en API-limieten."
    }
}

function Get-ResponseText($Response) {
    if ($Response.Content -is [byte[]]) {
        return [Text.Encoding]::UTF8.GetString($Response.Content).TrimStart([char]0xfeff)
    }
    return [string]$Response.Content
}

function Read-OData([string]$Path, [switch]$Collection) {
    $initial = [uri]("$base$Path")
    $seen = [Collections.Generic.HashSet[string]]::new()
    while ($Path) {
        if (!$seen.Add($Path)) { throw 'Herhaalde REST-pagina.' }
        $response = Get-ExactRest $Path
        try { $data = (Get-ResponseText $response) | ConvertFrom-Json -ErrorAction Stop }
        catch { throw 'Exact retourneerde onleesbare JSON.' }
        if ($null -eq $data.d -or ($Collection -and $data.d.results -isnot [array])) { throw 'Onverwachte Exact REST-respons.' }
        if ($null -ne $data.d.PSObject.Properties['results']) { $data.d.results } else { $data.d }
        $Path = $null
        if ($data.d.__next) {
            $next = [uri]::new($initial,[string]$data.d.__next)
            if ($next.Authority -ne $initial.Authority -or $next.Scheme -ne 'https' -or
                $next.AbsolutePath -cne $initial.AbsolutePath -or $next.UserInfo -or $next.Fragment) {
                throw 'Onverwachte vervolg-URL van Exact.'
            }
            $Path = $next.PathAndQuery
        }
    }
}

function Assert-RedirectUri([uri]$Uri) {
    if (!$Uri.IsAbsoluteUri -or $Uri.Scheme -ne 'https' -or !$Uri.Host -or
        !$Uri.IsDefaultPort -or $Uri.UserInfo -or $Uri.Query -or $Uri.Fragment) {
        throw 'Gebruik de geregistreerde HTTPS-callback op het eigen domein, op de standaardpoort, zonder inloggegevens, query of fragment.'
    }
}

if ($Menu -and !$InputCsv) {
    Write-Host '1. Divisies uit een CSV-werklijst   2. Alle zichtbare administraties'
    if ((Read-Number 'Welk bereik wil je inventariseren?' 2 1) -eq 1) {
        $InputCsv = ([string](Read-Host 'Pad naar de CSV-werklijst')).Trim().Trim('"')
        if (!$InputCsv) { throw 'Geef het pad naar de CSV-werklijst op.' }
    }
}
if ($InputCsv) {
    $divisions = @(Read-CsvDivisions $InputCsv)
    if (!$divisions.Count) { throw 'De CSV-werklijst bevat geen divisiecodes.' }
}
if (!$PSBoundParameters.ContainsKey('EnvFile')) {
    $settingsDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $defaultEnv = Join-Path $settingsDir '.env'
    if (Test-Path -LiteralPath $defaultEnv -PathType Leaf -ErrorAction Stop) { $EnvFile = $defaultEnv }
}
if ($EnvFile) {
    $appSettings = Read-AppSettings $EnvFile
    try {
        if (!$PSBoundParameters.ContainsKey('ClientId') -and $appSettings.ClientId) {
            $configuredId = [guid]::Empty
            if (![guid]::TryParse($appSettings.ClientId,[ref]$configuredId) -or $configuredId -eq [guid]::Empty) { throw 'Ongeldige Client ID in het instellingenbestand.' }
            $ClientId = $configuredId
        }
        if (!$PSBoundParameters.ContainsKey('ClientSecret') -and $appSettings.ClientSecret) {
            $ClientSecret = ConvertTo-SecureString $appSettings.ClientSecret -AsPlainText -Force
        }
        if (!$PSBoundParameters.ContainsKey('RedirectUri') -and $appSettings.RedirectUri) {
            $configuredUri = $null
            if (![uri]::TryCreate($appSettings.RedirectUri,[UriKind]::Absolute,[ref]$configuredUri)) { throw 'Ongeldige redirect-URI in het instellingenbestand.' }
            $RedirectUri = $configuredUri
        }
    } finally { $appSettings.Clear() }
}
if ($RedirectUri) { Assert-RedirectUri $RedirectUri }

if (!$CsvPath) {
    $CsvPath = ".\btw-94-$(Get-Date -Format 'yyyyMMdd-HHmmss')-$($runId.ToString('N').Substring(0,8)).csv"
}
if (!$PSBoundParameters.ContainsKey('ClientId') -and !$ClientId) {
    do {
        $answer = Read-Host 'Client ID (GUID) van de Exact-appregistratie'
        if ($null -eq $answer) { throw 'De invoer is onderbroken.' }
        $parsedId = [guid]::Empty
        $valid = [guid]::TryParse($answer, [ref]$parsedId) -and $parsedId -ne [guid]::Empty
        if (!$valid) { Write-Host 'Vul de volledige Client ID van de appregistratie in.' }
    } until ($valid)
    $ClientId = $parsedId
}
if ($ClientId -eq [guid]::Empty) { throw 'Vul de Client ID van de appregistratie in.' }

$mode = if ($InputCsv) { "$($divisions.Count) unieke divisies uit de werklijst (REST)" } else { 'alle zichtbare administraties (REST)' }
Write-Host "Bereik: $mode. Modus: Alleen-lezen."

$session.ClientSecret = $ClientSecret
try {
    $phase = 'Aanmelding'
    $provider = $null
    $drive = $null
    $file = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CsvPath,[ref]$provider,[ref]$drive)
    if ($provider.Name -ne 'FileSystem' -or [IO.Path]::GetExtension($file) -ne '.csv') { throw 'Geef een nieuw .csv-bestand in een bestaande map op.' }
    $prefix = [IO.Path]::Combine([IO.Path]::GetDirectoryName($file),[IO.Path]::GetFileNameWithoutExtension($file))
    if (Test-Path -LiteralPath $file) { throw 'Het CSV-bestand bestaat al. Kies een nieuwe bestandsnaam.' }
    $auditWriter = New-CsvWriter "$prefix-acties.csv" @('TijdUTC','RunId','Fase','ActieId','Kantoor','Division','UitvoerendeGebruiker','Referentiegebruiker','Methode','Onderdeel','Status','HTTP')
    Write-Host "Resultaten: $file"
    Write-Host "Actielog: $prefix-acties.csv"
    Connect-Exact
    $phase = 'Selectie'
    $identity = @(Read-OData '/api/v1/current/Me?$select=UserID,UserName,FullName,CurrentDivision')
    $activeDivision = 0
    if ($identity.Count -ne 1 -or ![int]::TryParse([string]$identity[0].CurrentDivision, [ref]$activeDivision) -or $activeDivision -lt 1) {
        throw 'Exact heeft geen eenduidige actieve divisie teruggegeven.'
    }
    $label = "$($identity[0].UserName) (divisie $activeDivision)"
    if ($session.Remember -and $session.Login -cne $label) {
        $session.Login = $label
        Save-ExactSession
    }
    $ownId = [guid]$identity[0].UserID
    if ($ownId -eq [guid]::Empty) { throw 'De aangemelde gebruiker kon niet worden vastgesteld.' }
    Write-Host "Aangemeld als $($identity[0].FullName). Actieve divisie: $activeDivision."
    $phase = 'Inventarisatie'
    if (!$InputCsv) { $divisions = @(Get-InventoryDivisions $activeDivision) }
    $csvWriter = New-CsvWriter $file (New-InventoryRow $null).PSObject.Properties.Name
    Export-JournalInventory $divisions
    Write-Action $runId RUN $mode $null 'Afgerond'
} catch {
    if ($auditWriter) { Write-Action $runId RUN $mode $null 'Afgebroken' }
    throw
} finally {
    if ($session.Lock) { $session.Lock.Dispose() }
    $session.Clear()
    if ($csvWriter) { $csvWriter.Dispose() }
    if ($auditWriter) { $auditWriter.Dispose() }
}
}
Export-ExactDagboek94 -Menu
} else { Write-Error 'Open PowerShell 7.2 of hoger en plak de tekst opnieuw.' }