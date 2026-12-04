#requires -Version 7.2
[CmdletBinding()]
param(
    [guid]$ClientId,
    [ValidateRange(1,2147483647)][int]$OfficeDivision,
    [ValidateRange(1,2147483647)][int]$TestDivision,
    [guid]$ReferenceUserId = [guid]::Empty,
    [switch]$ReadOnly = $true,
    [switch]$TestOnly = $true,
    [switch]$FullRun,
    [switch]$DryRun,
    [ValidateNotNullOrEmpty()][string]$CsvPath,
    [uri]$RedirectUri,
    [securestring]$ClientSecret,
    [switch]$Menu,
    [ValidateRange(1,2147483647)][int]$TargetDivision,
    [ValidateNotNullOrEmpty()][string]$EnvFile,
    [ValidateNotNullOrEmpty()][string]$ReferenceUser,
    [switch]$Inventarisatie
)

$ErrorActionPreference = 'Stop'
$base = 'https://start.exactonline.nl'
$session = @{}
$scopeIds = [Collections.Generic.HashSet[int]]::new()
$journalSelect = '$select=ID,Division,Code,Description,Type,AllowVAT,IsBlocked'
$showMenu = $Menu -or $PSBoundParameters.Count -eq 0 -or ($EnvFile -and $PSBoundParameters.Count -eq 1)
$runId = [guid]::NewGuid()
$ownId = $null
$approvedPlan = @{}
$productionApproved = $false
$csvWriter = $auditWriter = $planLock = $null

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
        Kantoor=$(if (!$Inventarisatie) { $OfficeDivision }); Division=$Division; UitvoerendeGebruiker=$ownId
        Referentiegebruiker=$(if (!$Inventarisatie) { $ReferenceUserId })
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

function New-DivisionResult($Row, [bool]$Accessible) {
    [pscustomobject][ordered]@{
        Division = $Row.Division
        Administratie = $Row.Name
        Toegang = if ($Accessible) { 'Aanwezig' } else { 'Ontbreekt' }
        Dagboeknaam = $null
        BtwVoor = $null
        BtwNa = $null
        Status = ''
        Fout = $null
        Modus = $runMode
        UitvoerendeGebruiker = $ownId
        Referentiegebruiker = $ReferenceUserId
        GeplandeToegangsactie = if ($Accessible) { 'Geen' } else { 'Toevoegen' }
        EinddatumToeTeKennenToegang = if (!$Accessible -and $todayNL) { $todayNL.ToString('yyyy-MM-dd') }
        EinddatumReferentietoegang = $Row.EndDate
        VerloopToegang = if ($Accessible) { 'Bestaande toegang behouden' } else { 'Tijdelijk tot en met einddatum' }
        GeplandeBtwActie = 'Onbekend'
        DagboekID = $null
        Kantoor = $OfficeDivision
        RunId = $runId
    }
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
        EXACT_REDIRECT_URI='RedirectUri'; EXACT_OFFICE_DIVISION='OfficeDivision'
        exactdev_client_id='ClientId'; exactdev_client_secret='ClientSecret'
        exactdev_redirect_uri='RedirectUri'; exactdev_kantoor_administratie_divisiecode='OfficeDivision'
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
    if ($Inventarisatie) { Write-Host "Meld je aan als de gebruiker van wie je de administraties wilt exporteren. $authUrl" }
    else { Write-Host "Meld je bij Exact aan voor kantoor-divisie $OfficeDivision. Open zo nodig zelf de link: $authUrl" }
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

function Invoke-Exact([string]$Path, [string]$Method = 'GET', [string]$Body, [int]$Target, [string]$ETag) {
    if ($Inventarisatie -and ($Method -cne 'GET' -or !$Path.StartsWith('/api/v1/'))) { throw 'Inventarisatie staat uitsluitend REST-leesaanroepen toe.' }
    if (!$Path.StartsWith('/api/v1/') -and !$Path.StartsWith('/docs/XML')) { throw 'Onverwacht API-pad.' }
    if ($Method -ne 'GET') {
        if ($DryRun -or $ReadOnly -or !$scopeIds.Contains($Target)) { throw 'Schrijfopdracht buiten de geselecteerde modus.' }
        if ([TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([datetime]::UtcNow,'Europe/Amsterdam').Date -ne $todayNL) {
            throw 'De Nederlandse kalenderdag is gewijzigd. Start een nieuwe run voor actuele rechten en einddatums.'
        }
        $isGrant = $Method -ceq 'POST' -and $Path -ceq "/docs/XMLUpload.aspx?Topic=UserAdministrations&_Division_=$OfficeDivision"
        $isVat = $Method -ceq 'PUT' -and $Path -cmatch "^/api/v1/$Target/financial/Journals\(guid'[0-9a-f-]{36}'\)$" -and $Body -ceq '{"AllowVAT":true}'
        if (!$isGrant -and !$isVat) { throw 'Onbekende schrijfopdracht.' }
        if (!$TestOnly -and (!$productionApproved -or !$approvedPlan.ContainsKey($Target))) {
            throw 'Geen goedgekeurd productieplan voor deze divisie.'
        }
    }
    $xml = $Path.StartsWith('/docs/')
    for ($attempt=0; $attempt -lt 4; $attempt++) {
        if ([datetime]::UtcNow -ge $session.Expires.AddSeconds(-5)) {
            Set-ExactToken @{grant_type='refresh_token'; refresh_token=$session.Refresh}
        }
        $headers = @{ Authorization="Bearer $($session.Access)"; Accept= $(if ($xml) {'application/xml'} else {'application/json'}) }
        if ($ETag) { $headers['If-Match'] = $ETag }
        $options = @{Uri="$base$Path"; Method=$Method; Headers=$headers; TimeoutSec=45; MaximumRedirection=0; SkipHttpErrorCheck=$true; Verbose=$false; Debug=$false}
        if ($Method -ne 'GET') {
            $options.Body = [Text.Encoding]::UTF8.GetBytes($Body)
            $options.ContentType = if ($xml) {'application/xml; charset=utf-8'} else {'application/json'}
        }
        $requestId = [guid]::NewGuid()
        $resource = ($Path -split '\?',2)[0]
        if ($xml -and $Path -match '[?&]Topic=UserAdministrations(?:&|$)') { $resource += '?Topic=UserAdministrations' }
        $logDivision = if ($Target) { $Target } elseif ($resource -match '^/api/v1/(\d+)/') { [int]$Matches[1] } elseif (!$Inventarisatie) { $OfficeDivision }
        Write-Action $requestId $Method $resource $logDivision 'Gestart'
        try { $response = Invoke-WebRequest @options }
        catch {
            $session.StopRun = $true
            Write-Action $requestId $Method $resource $logDivision 'Verbindingsfout'
            throw "Verbindingsfout bij Exact ($Method). Lees de status terug voor een nieuwe poging."
        }
        $status = [int]$response.StatusCode
        $httpResult = if ($status -ge 200 -and $status -lt 300) { 'Antwoord ontvangen' } else { 'HTTP-fout' }
        if ($status -eq 403) {
            # Alleen bekende categorieën opslaan. Een foutpagina kan gebruikers- of sessiegegevens bevatten.
            $httpResult = switch -Regex (Get-ResponseText $response) {
                'not within division scope|buiten het administratiebereik' { 'Geweigerd: administratie buiten appmachtiging'; break }
                'application scope violated|insufficient.scope|cannot (read|write).*scope' { 'Geweigerd: datascope van de app'; break }
                'insufficient rights|onvoldoende rechten|missing privilege' { 'Geweigerd: onvoldoende gebruikersrechten'; break }
                default { 'Geweigerd: oorzaak niet gespecificeerd' }
            }
        }
        if ($xml -and $status -ge 200 -and $status -lt 300) {
            try { $document = Read-ExactXml $response } catch {
                $session.StopRun = $true
                $reason = $_.Exception.Message
                if ($Method -eq 'POST') { $reason += ' Controleer de toewijzing in Exact voordat je opnieuw schrijft.' }
                Write-Action $requestId $Method $resource $logDivision $reason $status
                throw "Exact HTTP $status bij $Method $resource (divisie $logDivision). $reason"
            }
            Write-Action $requestId $Method $resource $logDivision 'Exact-XML gelezen' $status
            return ,$document
        }
        Write-Action $requestId $Method $resource $logDivision $httpResult $status
        if ($status -eq 429 -and $Method -eq 'GET' -and $attempt -lt 3) {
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
        if ($status -lt 200 -or $status -ge 300) {
            if ($status -in 401,429 -or ($status -ge 500 -and !$Inventarisatie)) { $session.StopRun = $true }
            if ($status -eq 401 -and $session.Remember) { throw 'Exact HTTP 401. Start het script opnieuw en kies opnieuw inloggen bij Exact.' }
            if ($status -eq 403) {
                if ($Inventarisatie) { throw "Exact HTTP 403 bij $Method $resource. $httpResult." }
                $explanation = "Exact HTTP 403 bij $Method $resource. $httpResult. Kantoor $OfficeDivision, doeldivisie $logDivision."
                if ($xml -and $resource.EndsWith('?Topic=UserAdministrations')) {
                    $operation = if ($Method -eq 'GET') { 'Lezen van administratietoewijzingen' } else { 'Aanvragen van tijdelijke toegang' }
                    throw "$explanation $operation via XML is geweigerd. Nieuwe appregistraties hebben alleen REST-toegang. Zie https://status.exact.com/incidents/k57dpy7yjhkj"
                }
                throw $explanation
            }
            throw "Exact HTTP $status bij $Method. Controleer rechten, app-toestemming en API-limieten."
        }
        return $response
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
        $response = Invoke-Exact $Path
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

function Read-ExactXml($Response) {
    $settings = [Xml.XmlReaderSettings]::new()
    $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $doc = [Xml.XmlDocument]::new()
    $doc.XmlResolver = $null
    $stream = $Response.RawContentStream
    $ownedInput = $reader = $null
    try {
        if ($stream -is [IO.Stream] -and $stream.CanSeek -and $stream.CanRead) {
            $stream.Position = 0
            $reader = [Xml.XmlReader]::Create($stream, $settings)
        } elseif ($Response.Content -is [byte[]]) {
            $ownedInput = [IO.MemoryStream]::new($Response.Content, $false)
            $reader = [Xml.XmlReader]::Create($ownedInput, $settings)
        } else {
            $body = ([string]$Response.Content).TrimStart([char]0xfeff)
            $ownedInput = [IO.StringReader]::new($body)
            $reader = [Xml.XmlReader]::Create($ownedInput, $settings)
        }
        $doc.Load($reader)
        if ($doc.DocumentElement.LocalName -cne 'eExact') { throw [FormatException]::new() }
    } catch {
        # Toon alleen categorieën en parserpositie. Een foutpagina kan sessie- of klantgegevens bevatten.
        $media = ([string]$Response.Headers['Content-Type'] -split ';', 2)[0].Trim().ToLowerInvariant()
        if ($media -notin @('application/xml','text/xml','text/html','application/xhtml+xml','application/json','text/plain','application/octet-stream','application/zip','application/gzip')) { $media = 'onbekend' }
        $content = $Response.Content
        $prefix = if ($content -is [byte[]]) {
            [Text.Encoding]::UTF8.GetString($content, 0, [Math]::Min(128, $content.Length))
        } else {
            $text = [string]$content
            $text.Substring(0, [Math]::Min(128, $text.Length))
        }
        $prefix = $prefix.TrimStart([char]0xfeff).TrimStart()
        $format = if ($doc.DocumentElement.LocalName -ieq 'html' -or $prefix -match '^(?:<!doctype\s+html\b|<html\b)' -or $media -in 'text/html','application/xhtml+xml') { 'HTML' }
            elseif ($prefix -match '^[\[{]' -or $media -eq 'application/json') { 'JSON' }
            elseif (!$content.Length -and !($stream -is [IO.Stream] -and $stream.CanSeek -and $stream.Length)) { 'leeg antwoord' }
            elseif ($doc.DocumentElement -and $doc.DocumentElement.LocalName -cne 'eExact') { 'ander XML-document' }
            else { 'onleesbare XML of ander formaat' }
        $failure = $_.Exception.GetBaseException()
        $position = if ($failure -is [Xml.XmlException]) { " Regel $($failure.LineNumber), positie $($failure.LinePosition)." }
        throw "Exact-XML verwacht, ontvangen: $format (Content-Type: $media).$position"
    } finally {
        if ($reader) { $reader.Dispose() }
        if ($ownedInput) { $ownedInput.Dispose() }
    }
    $errorNode = $doc.SelectSingleNode('/eExact/Messages/Message[not(@type="2")]')
    if ($errorNode) { throw 'Exact meldt een fout in het eExact-antwoord.' }
    return ,$doc
}

function Get-Assignments([int]$OnlyDivision = 0, [string]$Login) {
    $path = "/docs/XMLDownload.aspx?Topic=UserAdministrations&_Division_=$OfficeDivision"
    if ($OnlyDivision) { $path += "&Params_AdministrationCode=$OnlyDivision" }
    if ($Login) { $path += '&Params_UserName=' + [uri]::EscapeDataString($Login) }
    $url = $path
    $seen = [Collections.Generic.HashSet[string]]::new()
    do {
        $doc = Invoke-Exact -Path $url -Target $OnlyDivision
        $topic = $doc.SelectSingleNode('/eExact/Topics/Topic[@code="UserAdministrations"]')
        $records = $doc.SelectNodes('/eExact/UserAdministrations/UserAdministration')
        if (!$topic -or !$topic.HasAttribute('count') -or [int]$topic.pagesize -lt 1 -or [int]$topic.GetAttribute('count') -ne $records.Count) {
            throw 'Onvolledige pagina met administratierechten.'
        }
        foreach ($record in $records) {
            $division = [int]$record.Administration.GetAttribute('code')
            if ($OnlyDivision -and $OnlyDivision -ne $division) { continue }
            if ($Login -and $record.User.GetAttribute('username') -ine $Login) { continue }
            $userId = [guid]$record.User.GetAttribute('ID')
            if ($division -lt 1 -or $userId -eq [guid]::Empty) { throw 'Ongeldige gebruikerskoppeling.' }
            $end = [string]$record.EndDate
            if ($end) {
                $endDate = [Xml.XmlConvert]::ToDateTime($end,[Xml.XmlDateTimeSerializationMode]::Unspecified).Date
                if ($endDate -lt $todayNL) { continue }
                $end = $endDate.ToString('yyyy-MM-dd')
            }
            [pscustomobject]@{Division=$division; Name=[string]$record.Administration.Name; UserId=$userId; FullName=[string]$record.User.FullName; Login=$record.User.GetAttribute('username'); EndDate=$end}
        }
        if ($records.Count -lt [int]$topic.pagesize) { break }
        $cursor = $topic.GetAttribute('ts_d')
        if ($cursor -notmatch '^0x[0-9a-f]+$' -or !$seen.Add($cursor)) { throw 'XML-paginering is onvolledig.' }
        $url = "$path&TSPaging=$cursor"
    } while ($true)
}

function Resolve-OwnAccess($Result, $CurrentAssignments) {
    $Division = $Result.Division
    $Result.GeplandeToegangsactie = 'Onbekend'
    $Result.EinddatumToeTeKennenToegang = $null
    $current = if ($null -ne $CurrentAssignments) { $CurrentAssignments } else { @(Get-Assignments $Division) }
    $source = @($current | Where-Object UserId -eq $ReferenceUserId)
    if ($source.Count -ne 1) { throw 'De actuele brontoewijzing ontbreekt of is niet uniek.' }
    $alreadyAccessible = $ownId -in $current.UserId
    if (!$alreadyAccessible) {
        # Ook toegang via een andere route behouden als de eigen XML-toewijzing ontbreekt.
        $visible = @(Read-OData ("/api/v1/$OfficeDivision/system/Divisions?" + '$select=Code&$filter=Code%20eq%20' + $Division))
        if (@($visible | Where-Object { [int]$_.Code -ne $Division }).Count) { throw 'Onverwachte divisie in de controle van eigen toegang.' }
        $alreadyAccessible = $visible.Count -gt 0
    }
    if ($alreadyAccessible) {
        $Result.Toegang = 'Aanwezig'
        $Result.GeplandeToegangsactie = 'Geen'
        $Result.EinddatumToeTeKennenToegang = $null
        $Result.VerloopToegang = 'Bestaande toegang behouden'
        return
    }
    $Result.GeplandeToegangsactie = 'Toevoegen'
    $Result.EinddatumReferentietoegang = $source[0].EndDate
    $Result.EinddatumToeTeKennenToegang = $todayNL.ToString('yyyy-MM-dd')
    if ($DryRun -or $ReadOnly) { return }
    if (!$TestOnly -and ($approvedPlan[$Division].GeplandeToegangsactie -ne 'Toevoegen' -or
        $approvedPlan[$Division].EinddatumToeTeKennenToegang -cne $Result.EinddatumToeTeKennenToegang -or
        [string]$approvedPlan[$Division].EinddatumReferentietoegang -cne [string]$source[0].EndDate)) {
        throw 'De benodigde toekenning of einddatum wijkt af van het goedgekeurde plan. Start een nieuwe run.'
    }
    $Result.Toegang = 'Toekenning nog niet bevestigd'
    $escaped = [Security.SecurityElement]::Escape($ownLogin)
    $end = $Result.EinddatumToeTeKennenToegang
    $body = "<eExact><UserAdministrations><UserAdministration><User ID='{$ownId}' username='$escaped'/><Administration code='$Division'/><EndDate>$end</EndDate></UserAdministration></UserAdministrations></eExact>"
    $path = "/docs/XMLUpload.aspx?Topic=UserAdministrations&_Division_=$OfficeDivision"
    Write-Action $runId TOEGANG 'Tijdelijke toewijzing' $Division "Aanvraag met einddatum $end"
    $null = Invoke-Exact -Path $path -Method POST -Body $body -Target $Division
    $verified = @(Get-Assignments $Division | Where-Object UserId -eq $ownId)
    if ($verified.Count -ne 1 -or $verified[0].EndDate -cne $end) {
        throw "De tijdelijke toekenning tot en met $end is niet bevestigd. Controleer de eigen toewijzing in Exact voor divisie $Division."
    }
    Write-Action $runId TOEGANG 'Tijdelijke toewijzing' $Division "Einddatum $end teruggelezen"
    $Result.Toegang = 'Toegevoegd en teruggelezen'
}

function Assert-TargetJournal($Journal, [int]$Division, [guid]$Id) {
    if ([int]$Journal.Division -ne $Division -or [guid]$Journal.ID -ne $Id -or $Id -eq [guid]::Empty -or
        ![string]::Equals([string]$Journal.Code,'94',[StringComparison]::Ordinal) -or
        ![string]::Equals([string]$Journal.Description,'Loonjournaalposten',[StringComparison]::Ordinal) -or
        [int]$Journal.Type -ne 90 -or $Journal.IsBlocked -isnot [bool] -or $Journal.IsBlocked -or
        $Journal.AllowVAT -isnot [bool]) { throw 'Identiteit, type of status van het dagboek wijkt af.' }
}

function Update-Journal($Result) {
    $division = $Result.Division
    $path = "/api/v1/$division/financial/Journals"
    $rows = @(Read-OData ("${path}?" + $journalSelect + '&$filter=Code%20eq%20%2794%27'))
    if ($rows.Count -eq 0) { $Result.Status = 'Dagboek 94 ontbreekt'; $Result.GeplandeBtwActie = 'Geen'; return }
    if ($rows.Count -ne 1) { $Result.Status = 'Geen unieke match'; $Result.GeplandeBtwActie = 'Geen'; return }
    $journal = $rows[0]
    $Result.Dagboeknaam = $journal.Description
    if (![string]::Equals([string]$journal.Description,'Loonjournaalposten',[StringComparison]::Ordinal) -or
        ![string]::Equals([string]$journal.Code,'94',[StringComparison]::Ordinal)) {
        $Result.Status = 'Code of naam wijkt af'; $Result.GeplandeBtwActie = 'Geen'; return
    }
    $id = [guid]$journal.ID
    Assert-TargetJournal $journal $division $id
    $Result.DagboekID = $id
    $Result.BtwVoor = $journal.AllowVAT
    $Result.BtwNa = $journal.AllowVAT
    if ($journal.AllowVAT) { $Result.Status = 'Stond al aan'; $Result.GeplandeBtwActie = 'Geen'; return }
    if ($ReadOnly -and !$DryRun) {
        $Result.GeplandeBtwActie = 'Aanzetten'
        $Result.Status = 'Zou btw aanzetten'
        return
    }

    $key = "$path(guid'$id')"
    $check = @(Read-OData ("${key}?" + $journalSelect))
    if ($check.Count -ne 1) { throw 'Dagboek ontbreekt bij tweede controle.' }
    Assert-TargetJournal $check[0] $division $id
    if ($check[0].AllowVAT) { $Result.BtwNa = $true; $Result.Status = 'Stond inmiddels aan'; $Result.GeplandeBtwActie = 'Geen'; return }
    $Result.GeplandeBtwActie = 'Aanzetten'
    if ($DryRun) { $Result.Status = 'Zou btw aanzetten'; return }
    if (!$TestOnly) {
        $approved = $approvedPlan[$division]
        if ($approved.GeplandeBtwActie -ne 'Voorwaardelijk na toegang' -and
            ($approved.GeplandeBtwActie -ne 'Aanzetten' -or $approved.DagboekID -ne $id)) {
            throw 'De btw-wijziging op dit dagboek valt buiten het goedgekeurde plan. Start een nieuwe run.'
        }
    }
    $Result.BtwNa = $null
    $null = Invoke-Exact -Path $key -Method PUT -Body '{"AllowVAT":true}' -Target $division -ETag $check[0].__metadata.etag
    $after = @(Read-OData ("${key}?" + $journalSelect))
    if ($after.Count -ne 1) { throw 'Teruglezing leverde geen uniek dagboek op.' }
    Assert-TargetJournal $after[0] $division $id
    $Result.BtwNa = $after[0].AllowVAT
    if (!$Result.BtwNa) { throw 'Btw staat bij teruglezing nog uit.' }
    $Result.Status = 'Btw aangezet en teruggelezen'
}

function Invoke-Divisions($Writer, [string]$Phase) {
    $runMode = $Phase
    $DryRun = $Phase -eq 'Dry-run'
    $failedDivisions = 0
    foreach ($row in $selected) {
        $accessible = $row.Division -in $ownRows.Division
        $result = New-DivisionResult $row $accessible
        try {
            $current = $null
            if ($scopeLogin -or (!$DryRun -and !$ReadOnly)) {
                $current = @(Get-Assignments $row.Division)
                if (@($current | Where-Object UserId -eq $ReferenceUserId).Count -ne 1) {
                    throw 'De geselecteerde referentietoegang is vervallen of niet uniek.'
                }
                $accessible = $ownId -in $current.UserId
                $result = New-DivisionResult $row $accessible
            }
            if (!$accessible) { Resolve-OwnAccess $result $current }
            if ($result.Toegang -eq 'Ontbreekt') {
                $result.Status = 'Zou toegang toevoegen; btw onbekend'
                $result.GeplandeBtwActie = 'Voorwaardelijk na toegang'
            } else {
                Update-Journal $result
            }
        } catch {
            $failedDivisions++
            $result.Status = 'Fout'
            $result.Fout = $_.Exception.Message
        }
        Write-CsvRecord $Writer $result
        $result
        if ($result.Status -eq 'Fout' -and (!$DryRun -or $session.StopRun)) {
            throw "Run gestopt bij divisie $($row.Division): $($result.Fout)"
        }
    }
    if ($failedDivisions) { throw "Dry-run onvolledig voor $failedDivisions van $($selected.Count) administraties. Bekijk de rijen met status Fout." }
}

if ($Inventarisatie) {
    foreach ($parameter in @('OfficeDivision','TestDivision','TargetDivision','ReferenceUser','ReferenceUserId','TestOnly','FullRun','DryRun','ReadOnly','Menu')) {
        if ($PSBoundParameters.ContainsKey($parameter)) { throw "De inventarisatie gebruikt alle zichtbare administraties. Laat -$parameter weg." }
    }
}
if ($ReferenceUser -and $ReferenceUserId -ne [guid]::Empty) { throw 'Geef één referentiegebruiker op via inlognaam of UserID.' }
if (!$PSBoundParameters.ContainsKey('EnvFile')) {
    $defaultEnv = Join-Path $PSScriptRoot '.env'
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
        if (!$Inventarisatie -and !$PSBoundParameters.ContainsKey('OfficeDivision') -and $appSettings.OfficeDivision) {
            $configuredOffice = 0
            if (![int]::TryParse($appSettings.OfficeDivision,[ref]$configuredOffice) -or $configuredOffice -lt 1) { throw 'Ongeldig kantoornummer in het instellingenbestand.' }
            $OfficeDivision = $configuredOffice
        }
    } finally { $appSettings.Clear() }
}
function Assert-RedirectUri([uri]$Uri) {
    if (!$Uri.IsAbsoluteUri -or $Uri.Scheme -ne 'https' -or !$Uri.Host -or
        !$Uri.IsDefaultPort -or $Uri.UserInfo -or $Uri.Query -or $Uri.Fragment) {
        throw 'Gebruik de geregistreerde HTTPS-callback op het eigen domein, op de standaardpoort, zonder inloggegevens, query of fragment.'
    }
}
if ($RedirectUri) { Assert-RedirectUri $RedirectUri }
if ($showMenu -and !$Inventarisatie) {
    Write-Host 'Exact Online | Dagboek 94 - Loonjournaalposten'
    if (!$TargetDivision -and !$PSBoundParameters.ContainsKey('TestOnly') -and !$PSBoundParameters.ContainsKey('FullRun')) {
        Write-Host '1. Alleen de testadministratie   2. Maximaal vijf klantadministraties   3. Alle klantadministraties   4. Eén technische divisiecode'
        $scopeChoice = Read-Number 'Welke administraties wil je selecteren?' 4 1
        $TestOnly = $scopeChoice -eq 1
        $FullRun = $scopeChoice -eq 3
        if ($scopeChoice -eq 4) { $TargetDivision = Read-Number 'Technische divisiecode van de doeladministratie (Division in de link van de gekozen rij)' }
    }
    if (!$PSBoundParameters.ContainsKey('ReadOnly') -and !$PSBoundParameters.ContainsKey('DryRun')) {
        Write-Host '1. Alleen lezen   2. Dry-run (toon geplande wijzigingen)   3. Uitvoeren (rechten en btw wijzigen)'
        $actionChoice = Read-Number 'Wat wil je doen?' 3 1
        $ReadOnly = $actionChoice -ne 3
        $DryRun = $actionChoice -eq 2
    }
}
if (!$CsvPath) {
    $CsvPath = ".\btw-94-$(Get-Date -Format 'yyyyMMdd-HHmmss')-$($runId.ToString('N').Substring(0,8)).csv"
    if ($showMenu) {
        $answer = Read-Host "Pad naar nieuw CSV-rapport [Enter = $CsvPath]"
        if ($null -eq $answer) { throw 'De invoer is onderbroken.' }
        if (![string]::IsNullOrWhiteSpace($answer)) { $CsvPath = $answer.Trim().Trim('"') }
    }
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
if (!$Inventarisatie -and !$OfficeDivision) { $OfficeDivision = Read-Number 'Technisch divisienummer van het kantoor (_Division_)' }
if (!$Inventarisatie -and !$PSBoundParameters.ContainsKey('TestDivision')) { $TestDivision = Read-Number 'Technisch divisienummer van de testadministratie (_Division_)' }
if ($TargetDivision) {
    if ($FullRun -or ($PSBoundParameters.ContainsKey('TestOnly') -and [bool]$TestOnly -ne ($TargetDivision -eq $TestDivision))) {
        throw 'Het opgegeven bereik is in strijd met de doeldivisie.'
    }
    $TestOnly = $TargetDivision -eq $TestDivision
    if (!$TestOnly -and $TargetDivision -eq $OfficeDivision) { throw 'Het kantoor valt buiten het productiebereik.' }
}
$runMode = if ($DryRun) { 'Dry-run' } elseif ($ReadOnly) { 'Alleen-lezen' } else { 'Uitvoering' }
$mode = if ($Inventarisatie) { 'alle zichtbare administraties (REST)' } elseif ($TestOnly) { "testadministratie $TestDivision" } elseif ($TargetDivision) { "productiedivisie $TargetDivision" } elseif ($FullRun) { 'alle geselecteerde productieadministraties' } else { 'maximaal vijf productieadministraties' }
$productionWrite = !$TestOnly -and !$ReadOnly -and !$DryRun
Write-Host "Bereik: $mode. Modus: $runMode."
$session.ClientSecret = $ClientSecret
try {
    $phase = 'Aanmelding'
    $provider = $null
    $drive = $null
    $file = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CsvPath,[ref]$provider,[ref]$drive)
    if ($provider.Name -ne 'FileSystem' -or [IO.Path]::GetExtension($file) -ne '.csv') { throw 'Geef een nieuw .csv-bestand in een bestaande map op.' }
    $prefix = [IO.Path]::Combine([IO.Path]::GetDirectoryName($file),[IO.Path]::GetFileNameWithoutExtension($file))
    if ($Inventarisatie) {
        if (Test-Path -LiteralPath $file) { throw 'Het CSV-bestand bestaat al. Kies een nieuwe bestandsnaam.' }
    } else {
        $columns = (New-DivisionResult $null $false).PSObject.Properties.Name
        $csvWriter = New-CsvWriter $file $columns
    }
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
    if ($Inventarisatie) {
        $ownId = [guid]$identity[0].UserID
        if ($ownId -eq [guid]::Empty) { throw 'De aangemelde gebruiker kon niet worden vastgesteld.' }
        Write-Host "Aangemeld als $($identity[0].FullName). Actieve divisie: $activeDivision."
        $phase = 'Inventarisatie'
        $divisions = @(Get-InventoryDivisions $activeDivision)
        $csvWriter = New-CsvWriter $file (New-InventoryRow $null).PSObject.Properties.Name
        Export-JournalInventory $divisions
        Write-Action $runId RUN $mode $null 'Afgerond'
        return
    }
    if ($activeDivision -ne $OfficeDivision) {
        Write-Action $runId CONTROLE 'OAuth-divisie' $activeDivision 'Actieve divisie wijkt af van het ingestelde kantoor'
        throw "Exact meldt actieve divisie $activeDivision. Het ingestelde kantoor is $OfficeDivision. Open kantooradministratie $OfficeDivision in Exact met de uitvoerende gebruiker en start een nieuwe aanmelding."
    }
    $ownId = [guid]$identity[0].UserID
    $ownLogin = [string]$identity[0].UserName
    if ($ownId -eq [guid]::Empty -or !$ownLogin) { throw 'De aangemelde gebruiker kon niet worden vastgesteld.' }
    Write-Host "Aangemeld als $($identity[0].FullName) ($ownId), kantoor $OfficeDivision."
    $todayNL = [TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([datetime]::UtcNow,'Europe/Amsterdam').Date
    $filterDivision = if ($TargetDivision) { $TargetDivision } elseif ($TestOnly) { $TestDivision } else { 0 }
    $scopeLogin = $ReferenceUser
    if (!$scopeLogin -and $ReferenceUserId -eq [guid]::Empty) {
        $scopeLogin = Read-Host 'Welke gebruiker bepaalt het bereik? Typ de exacte Exact-inlognaam of UserID (Enter = kiezen uit lijst)'
        if ($null -eq $scopeLogin) { throw 'De gebruikerskeuze is onderbroken.' }
    }
    if ($scopeLogin) {
        $scopeLogin = $scopeLogin.Trim()
        if (!$scopeLogin) { throw 'Vul de exacte inlognaam of UserID in.' }
        $typedId = [guid]::Empty
        if ([guid]::TryParse($scopeLogin,[ref]$typedId)) {
            if ($typedId -eq [guid]::Empty) { throw 'Een lege UserID is geen geldige gebruiker.' }
            $ReferenceUserId = $typedId
            $scopeLogin = $null
        }
    }
    $assignments = @(Get-Assignments -OnlyDivision $filterDivision -Login $scopeLogin)
    if ($scopeLogin) {
        $matchesByLogin = @($assignments | Sort-Object UserId -Unique)
        if ($matchesByLogin.Count -ne 1) { throw 'De exacte inlognaam heeft geen unieke, actieve gebruiker in dit bereik.' }
        $ReferenceUserId = $matchesByLogin[0].UserId
    }
    if ($ReferenceUserId -eq [guid]::Empty) {
        if (!$assignments.Count) { throw 'Geen administratietoewijzingen gevonden in het geselecteerde bereik.' }
        $users = @($assignments | Sort-Object UserId -Unique | Sort-Object FullName,Login,UserId)
        for ($i = 0; $i -lt $users.Count; $i++) {
            Write-Host ("{0}. {1} ({2}) - {3}" -f ($i + 1), $users[$i].FullName, $users[$i].Login, $users[$i].UserId)
        }
        $index = Read-Number 'Van welke gebruiker wil je de administraties selecteren?' $users.Count
        $ReferenceUserId = $users[$index - 1].UserId
    }
    $sourceRows = @($assignments | Where-Object UserId -eq $ReferenceUserId)
    if (!$sourceRows.Count) { throw 'De referentiegebruiker heeft geen zichtbare toewijzingen in dit bereik.' }
    $ownRows = @($assignments | Where-Object UserId -eq $ownId)
    $loginRow = $ownRows | Select-Object -First 1
    if (!$loginRow -and ($DryRun -or !$ReadOnly) -and $TestOnly -and $TestDivision -ne $OfficeDivision) {
        $loginRow = Get-Assignments $OfficeDivision | Where-Object UserId -eq $ownId | Select-Object -First 1
    }
    if ($loginRow.Login) { $ownLogin = $loginRow.Login }
    $selected = @($sourceRows | Where-Object {
        if ($TargetDivision) { $_.Division -eq $TargetDivision } elseif ($TestOnly) { $_.Division -eq $TestDivision } else { $_.Division -notin @($OfficeDivision,$TestDivision) }
    } | Sort-Object -Property Division -Unique)
    if (!$TestOnly -and !$FullRun) { $selected = @($selected | Select-Object -First 5) }
    foreach ($row in $selected) { $null = $scopeIds.Add($row.Division) }
    Write-Host "$($selected.Count) administratie(s) geselecteerd uit de rechten van $ReferenceUserId."
    if ($TargetDivision) { Write-Host "Geselecteerd: $TargetDivision - $($selected[0].Name)" }
    if ($productionWrite) {
        $planFile = "$prefix-dry-run.csv"
        $planWriter = New-CsvWriter $planFile $columns
        Write-Host "Verplicht dry-runrapport: $planFile"
        try {
            foreach ($item in @(Invoke-Divisions $planWriter 'Dry-run')) {
                $approvedPlan.Add([int]$item.Division,$item)
            }
            if ($approvedPlan.Count -ne $selected.Count) { throw 'Het dry-runrapport is onvolledig.' }
            $planWriter.Flush()
            $planWriter.BaseStream.Position = 0
            $planHash = (Get-FileHash -InputStream $planWriter.BaseStream -Algorithm SHA256).Hash
        } finally { $planWriter.Dispose() }
        $phase = 'Beoordeling'
        $planLock = [IO.File]::Open($planFile,'Open','Read','Read')
        if ((Get-FileHash -LiteralPath $planFile -Algorithm SHA256).Hash -cne $planHash) { throw 'Het opgeslagen dry-runrapport is gewijzigd.' }
        Invoke-Item -LiteralPath $planFile -ErrorAction Stop
        Write-Action $runId REVIEW $planHash $null 'Openen aangevraagd'
        Write-Host 'Controleer in de plan-CSV de referentiegebruiker, divisies, einddatum van tijdelijke toegang en btw-acties.'
        Write-Host 'Voorwaardelijk na toegang betekent dat btw pas na toekenning kan worden gecontroleerd en zo nodig aangezet.'
    }
    if ($selected.Count -gt 0 -and !$ReadOnly -and !$DryRun) {
        Write-Host "Schrijfrun in kantoor $OfficeDivision als $ownLogin. Bereik: $mode."
        Write-Host "Referentiegebruiker: $($sourceRows[0].FullName) ($ReferenceUserId). Aantal administraties: $($selected.Count)."
        Write-Host "Ontbrekende eigen toegang krijgt als einddatum $($todayNL.ToString('yyyy-MM-dd')) (Nederlandse tijd). Het script controleert de einddatum vóór de dagboekactie. Bestaande toegang blijft behouden."
        $question = if ($productionWrite) { 'Typ exact IKBENBEWUST om te bevestigen dat het geopende CSV-rapport correct is en dit plan mag worden uitgevoerd' } else { 'Typ exact IKBENBEWUST om de testschrijfrun te starten' }
        $confirmation = Read-Host "$question (Enter = annuleren)"
        if (![string]::Equals($confirmation, 'IKBENBEWUST', [StringComparison]::Ordinal)) {
            Write-Action $runId REVIEW $mode $null 'Geannuleerd'
            throw 'Schrijfrun geannuleerd vóór de eerste wijziging.'
        }
        if ($productionWrite) {
            if ((Get-FileHash -LiteralPath $planFile -Algorithm SHA256).Hash -cne $planHash) { throw 'Het beoordeelde dry-runrapport is verdwenen of gewijzigd.' }
            Write-Action $runId REVIEW $planHash $null 'CSV goedgekeurd'
            $productionApproved = $true
        } else {
            Write-Action $runId REVIEW $mode $TestDivision 'Testuitvoering bevestigd'
        }
    }
    $phase = $runMode
    Invoke-Divisions $csvWriter $runMode
    Write-Action $runId RUN $mode $null 'Afgerond'
} catch {
    if ($auditWriter) { Write-Action $runId RUN $mode $null 'Afgebroken' }
    throw
} finally {
    if ($session.Lock) { $session.Lock.Dispose() }
    $session.Clear()
    if ($planLock) { $planLock.Dispose() }
    if ($csvWriter) { $csvWriter.Dispose() }
    if ($auditWriter) { $auditWriter.Dispose() }
}
