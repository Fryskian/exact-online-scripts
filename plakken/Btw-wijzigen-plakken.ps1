if ($PSVersionTable.PSVersion -ge [version]'7.2') {
function Set-ExactDagboek94Btw {
#requires -Version 7.2
<#
.SYNOPSIS
    Zet btw aan op dagboek 94 Loonjournaalposten in divisies uit een CSV.
.DESCRIPTION
    Maakt een dry-runrapport. Uitvoeren vereist beoordeling van het rapport en de bevestiging IKBENBEWUST.
#>
[CmdletBinding()]
param(
    [guid]$ClientId,
    [securestring]$ClientSecret,
    [uri]$RedirectUri,
    [ValidateNotNullOrEmpty()][string]$EnvFile,
    [Alias('CsvPath')][ValidateNotNullOrEmpty()][string]$InputCsv,
    [ValidateNotNullOrEmpty()][string]$RapportPad,
    [Alias('ReadOnly')][switch]$DryRun,
    [switch]$Uitvoeren,
    [switch]$Pilot,
    [switch]$FullRun,
    [Alias('TestDivision')][ValidateRange(1,2147483647)][int]$TargetDivision
)

$ErrorActionPreference = 'Stop'
$base = 'https://start.exactonline.nl'
$runId = [guid]::NewGuid()
$session = @{}
$ownId = $null
$csvWriter = $auditWriter = $planLock = $null
$journalSelect = '$select=ID,Division,Code,Description,Type,AllowVAT,IsBlocked'
$approvedTargets = @{}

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
    Write-Host "Meld je aan als de Exact-gebruiker die de CSV-divisies mag controleren of wijzigen. $authUrl"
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
        if ($status -eq 403) {
            $denied = [UnauthorizedAccessException]::new("Exact HTTP 403 bij GET $resource. $reason.")
            throw $denied
        }
        throw "Exact HTTP $status bij GET. Controleer rechten, app-toestemming en API-limieten."
    }
}

function Get-ResponseText($Response) {
    if ($Response.Content -is [byte[]]) {
        return [Text.Encoding]::UTF8.GetString($Response.Content).TrimStart([char]0xfeff)
    }
    return [string]$Response.Content
}

function Read-OData([string]$Path, [switch]$Collection, [ref]$ETag) {
    $initial = [uri]("$base$Path")
    $seen = [Collections.Generic.HashSet[string]]::new()
    while ($Path) {
        if (!$seen.Add($Path)) { throw 'Herhaalde REST-pagina.' }
        $response = Get-ExactRest $Path
        try { $data = (Get-ResponseText $response) | ConvertFrom-Json -ErrorAction Stop }
        catch { throw 'Exact retourneerde onleesbare JSON.' }
        if ($null -eq $data.d -or ($Collection -and $data.d.results -isnot [array])) { throw 'Onverwachte Exact REST-respons.' }
        if ($ETag) { $ETag.Value = [string]($response.Headers['ETag'] | Select-Object -First 1) }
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
                [pscustomobject]@{ Code=$code; Naam=$(if ($nameIndex -ge 0) { $fields[$nameIndex] }) }
            }
        }
    } finally { $reader.Dispose() }
}

function New-PlanRow($Division) {
    [pscustomobject][ordered]@{
        Divisiecode=$Division.Code; AdministratieUitCsv=$Division.Naam; Dagboeknaam=''; DagboekID=''
        BtwVoor='Onbekend'; GeplandeActie='Geen'; BtwNa='Onbekend'; Status=''; Toelichting=''
    }
}

function Get-JournalStatus($Journal, [int]$Division, [guid]$Id) {
    if ($Id -eq [guid]::Empty -or [string]$Journal.Division -cne $Division.ToString() -or
        [guid]$Journal.ID -ne $Id -or ![string]::Equals([string]$Journal.Code,'94',[StringComparison]::Ordinal)) {
        return 'Identiteit dagboek wijkt af'
    }
    if (![string]::Equals([string]$Journal.Description,'Loonjournaalposten',[StringComparison]::Ordinal)) { return 'Afwijkende dagboeknaam' }
    if ([string]$Journal.Type -cne '90') { return 'Geen memoriaaldagboek (type 90)' }
    if ($Journal.IsBlocked -isnot [bool] -or $Journal.AllowVAT -isnot [bool]) { return 'Onbekende blokkering of btw-stand' }
    if ($Journal.IsBlocked) { return 'Dagboek geblokkeerd' }
    if ($Journal.AllowVAT) { return 'Btw staat al aan' }
    return 'Btw staat uit'
}

function Read-VatPlan($Row) {
    $path = "/api/v1/$($Row.Divisiecode)/financial/Journals?" + $journalSelect + '&$filter=Code%20eq%20%2794%27'
    $journals = @(Read-OData $path -Collection)
    if (!$journals.Count) { $Row.Status = 'Dagboek 94 ontbreekt'; return }
    if ($journals.Count -ne 1) { $Row.Status = 'Geen uniek dagboek 94'; return }
    $journal = $journals[0]
    $id = [guid]$journal.ID
    $Row.Dagboeknaam = [string]$journal.Description
    $Row.DagboekID = $id
    $Row.Status = Get-JournalStatus $journal $Row.Divisiecode $id
    if ($journal.AllowVAT -is [bool]) {
        $Row.BtwVoor = if ($journal.AllowVAT) { 'Aan' } else { 'Uit' }
    }
    if ($Row.Status -ceq 'Btw staat uit') { $Row.GeplandeActie = 'Aanzetten' }
}

function Set-PlannedVat($Row) {
    $division = $Row.Divisiecode
    $id = [guid]$Row.DagboekID
    if (!$Uitvoeren -or $DryRun -or !$approvedTargets.ContainsKey($division) -or $approvedTargets[$division] -ne $id) {
        throw 'Dit dagboek valt buiten het goedgekeurde CSV-plan.'
    }
    $key = "/api/v1/$division/financial/Journals(guid'$id')"
    $query = "${key}?" + $journalSelect
    $etag = $null
    $before = @(Read-OData $query -ETag ([ref]$etag))
    if ($before.Count -ne 1) { throw 'Geen uniek dagboek bij de hercontrole.' }
    $Row.Status = Get-JournalStatus $before[0] $division $id
    if ($Row.Status -ceq 'Btw staat al aan') { $Row.BtwNa = 'Aan'; return }
    if ($Row.Status -cne 'Btw staat uit') { $Row.Toelichting = 'Overgeslagen na hercontrole.'; return }
    if (!$etag) { $etag = [string]$before[0].__metadata.etag }
    $headers = @{ Authorization="Bearer $($session.Access)"; Accept='application/json' }
    if ($etag) { $headers['If-Match'] = $etag }
    $requestId = [guid]::NewGuid()
    Write-Action $requestId PUT $key $division 'Gestart'
    $Row.Status = 'Wijziging onbevestigd'
    try {
        $response = Invoke-WebRequest -Method PUT -Uri "$base$key" -Headers $headers -Body ([Text.Encoding]::UTF8.GetBytes('{"AllowVAT":true}')) -ContentType 'application/json; charset=utf-8' -SkipHttpErrorCheck:$true -MaximumRedirection 0 -TimeoutSec 45 -Verbose:$false -Debug:$false
    } catch {
        $session.StopRun = $true
        Write-Action $requestId PUT $key $division 'Verbindingsfout'
        throw 'Geen antwoord op PUT. Controleer de actuele btw-stand in Exact.'
    }
    $status = [int]$response.StatusCode
    if ($status -lt 200 -or $status -ge 300) {
        Write-Action $requestId PUT $key $division 'HTTP-fout' $status
        if ($status -in 401,429 -or $status -ge 500) { $session.StopRun = $true }
        if ($status -eq 403) { $Row.Status = 'Schrijven geweigerd (403)' }
        if ($status -eq 412) { $Row.Status = 'Dagboek intussen gewijzigd (412)' }
        throw "Exact HTTP $status bij PUT. De schrijfaanroep wordt niet herhaald."
    }
    Write-Action $requestId PUT $key $division 'Antwoord ontvangen' $status
    $after = @(Read-OData $query)
    if ($after.Count -ne 1 -or (Get-JournalStatus $after[0] $division $id) -cne 'Btw staat al aan') {
        $session.StopRun = $true
        throw 'De btw-wijziging kon bij teruglezing niet worden bevestigd.'
    }
    $Row.BtwNa = 'Aan'
    $Row.Status = 'Btw aangezet en teruggelezen'
}

if ($DryRun -and $Uitvoeren) { throw 'Kies dry-run of uitvoeren.' }
if (([int][bool]$Pilot + [int][bool]$FullRun + [int][bool]$TargetDivision) -gt 1) { throw 'Kies één bereik.' }
if (!$InputCsv) { $InputCsv = (Read-Host 'Pad naar de inventarisatie-CSV met Divisiecode').Trim().Trim('"') }
$selected = @(Read-CsvDivisions $InputCsv)
if (!$selected.Count) { Write-Host 'De CSV bevat geen divisies.'; return }
if (!$Pilot -and !$FullRun -and !$TargetDivision) {
    Write-Host "De CSV bevat $($selected.Count) unieke divisies. 1. Eerste vijf   2. Alle divisies in de CSV   3. Eén divisie uit de CSV"
    $scope = Read-Number 'Welk bereik wil je gebruiken?' 3 1
    $Pilot = $scope -eq 1
    if ($scope -eq 3) { $TargetDivision = Read-Number 'Technische divisiecode uit de CSV' }
}
if ($Pilot) { $selected = @($selected | Select-Object -First 5) }
if ($TargetDivision) {
    $selected = @($selected | Where-Object Code -eq $TargetDivision)
    if (!$selected.Count) { throw 'De opgegeven divisiecode komt niet in de CSV voor.' }
}
if (!$DryRun -and !$Uitvoeren) {
    Write-Host '1. Alleen dry-run   2. Dry-run beoordelen en daarna uitvoeren'
    $Uitvoeren = (Read-Number 'Wat wil je doen?' 2 1) -eq 2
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

$mode = "Dagboek 94 in $($selected.Count) unieke CSV-divisie(s)"
$session.ClientSecret = $ClientSecret
if (!$RapportPad) { $RapportPad = ".\btw-wijziging-$(Get-Date -Format 'yyyyMMdd-HHmmss')-$($runId.ToString('N').Substring(0,8)).csv" }
$provider = $null
$drive = $null
$file = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($RapportPad,[ref]$provider,[ref]$drive)
if ($provider.Name -ne 'FileSystem' -or [IO.Path]::GetExtension($file) -ine '.csv') { throw 'Geef een nieuw .csv-rapportpad op.' }
if (Test-Path -LiteralPath $file) { throw 'Het rapportpad bestaat al. Kies een nieuwe bestandsnaam.' }
$prefix = [IO.Path]::Combine([IO.Path]::GetDirectoryName($file),[IO.Path]::GetFileNameWithoutExtension($file))
$planFile = "$prefix-dry-run.csv"
$columns = (New-PlanRow $null).PSObject.Properties.Name
try {
    $phase = 'Aanmelding'
    $auditWriter = New-CsvWriter "$prefix-acties.csv" @('TijdUTC','RunId','Fase','ActieId','Kantoor','Division','UitvoerendeGebruiker','Referentiegebruiker','Methode','Onderdeel','Status','HTTP')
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
    $phase = 'Dry-run'
    $plan = [Collections.Generic.List[object]]::new()
    $planWriter = New-CsvWriter $planFile $columns
    Write-Host "Dry-runrapport: $planFile"
    try {
        foreach ($division in $selected) {
            $row = New-PlanRow $division
            if ($session.StopRun) {
                $row.Status = 'Overgeslagen na onderbreking'
            } else {
                try { Read-VatPlan $row }
                catch [UnauthorizedAccessException] { $row.Status = 'Lezen geweigerd (403)'; $row.Toelichting = $_.Exception.Message }
                catch { $row.Status = 'Leesfout'; $row.Toelichting = $_.Exception.Message }
            }
            $plan.Add($row)
            Write-CsvRecord $planWriter $row
        }
        $planWriter.Flush()
        $planWriter.BaseStream.Position = 0
        $planHash = (Get-FileHash -InputStream $planWriter.BaseStream -Algorithm SHA256).Hash
    } finally { $planWriter.Dispose() }
    $changes = @($plan | Where-Object GeplandeActie -ceq 'Aanzetten')
    $denied = @($plan | Where-Object Status -ceq 'Lezen geweigerd (403)').Count
    $errorsInPlan = @($plan | Where-Object Status -ceq 'Leesfout').Count
    Write-Host "Divisies: $($plan.Count). Btw aanzetten: $($changes.Count). Lezen geweigerd (403): $denied. Overige leesfouten: $errorsInPlan."
    if ($session.StopRun) { throw 'Dry-run onderbroken. Zie het rapport en het actielog.' }
    if (!$Uitvoeren -or !$changes.Count) {
        Write-Action $runId RUN $mode $null 'Afgerond zonder wijzigingen'
        return
    }

    $phase = 'Beoordeling'
    $planLock = [IO.File]::Open($planFile,'Open','Read','Read')
    if ((Get-FileHash -InputStream $planLock -Algorithm SHA256).Hash -cne $planHash) { throw 'Het dry-runrapport is gewijzigd.' }
    Invoke-Item -LiteralPath $planFile -ErrorAction Stop
    Write-Action $runId REVIEW $planHash $null 'Openen aangevraagd'
    Write-Host "Controleer de $($changes.Count) geplande wijziging(en) in het geopende dry-runrapport."
    $reply = Read-Host 'Typ exact IKBENBEWUST om te bevestigen dat het CSV-rapport correct is en de wijzigingen mogen worden uitgevoerd'
    if (![string]::Equals($reply,'IKBENBEWUST',[StringComparison]::Ordinal)) {
        Write-Action $runId REVIEW $planHash $null 'Geannuleerd'
        throw 'Uitvoering geannuleerd vóór de eerste wijziging.'
    }
    if ((Get-FileHash -LiteralPath $planFile -Algorithm SHA256).Hash -cne $planHash) { throw 'Het beoordeelde dry-runrapport is gewijzigd.' }
    Write-Action $runId REVIEW $planHash $null 'CSV goedgekeurd'
    foreach ($row in $changes) { $approvedTargets.Add($row.Divisiecode,[guid]$row.DagboekID) }

    $phase = 'Uitvoering'
    $csvWriter = New-CsvWriter $file $columns
    Write-Host "Uitvoeringsrapport: $file"
    $failed = 0
    foreach ($row in $plan) {
        if ($row.GeplandeActie -ceq 'Aanzetten') {
            if ($session.StopRun) {
                $row.Status = 'Overgeslagen na onderbreking'
            } else {
                $row.Status = 'Hercontrole mislukt'
                try { Set-PlannedVat $row }
                catch {
                    $row.Toelichting = $_.Exception.Message
                    if ($row.Status -eq 'Wijziging onbevestigd') { $session.StopRun = $true }
                    $failed++
                }
            }
        }
        Write-CsvRecord $csvWriter $row
    }
    $changed = @($plan | Where-Object Status -ceq 'Btw aangezet en teruggelezen').Count
    Write-Host "Btw aangezet en bevestigd: $changed van $($changes.Count) gepland."
    if ($failed -or $session.StopRun) { throw 'Uitvoering onvolledig. Zie het uitvoeringsrapport voordat je een nieuwe run start.' }
    Write-Action $runId RUN $mode $null 'Afgerond'
} catch {
    if ($auditWriter) { Write-Action $runId RUN $mode $null 'Afgebroken' }
    throw
} finally {
    if ($planLock) { $planLock.Dispose() }
    if ($session.Lock) { $session.Lock.Dispose() }
    $session.Clear()
    if ($csvWriter) { $csvWriter.Dispose() }
    if ($auditWriter) { $auditWriter.Dispose() }
}
}
Set-ExactDagboek94Btw
} else { Write-Error 'Open PowerShell 7.2 of hoger en plak de tekst opnieuw.' }