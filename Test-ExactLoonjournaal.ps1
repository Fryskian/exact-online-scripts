#requires -Version 7.2
# Voert het echte script uit met lokale antwoorden op de browser- en HTTP-aanroepen.
# De nummers en gebruikers hieronder zijn uitsluitend testdata.
$ErrorActionPreference = 'Stop'
$sourceProgram = Join-Path $PSScriptRoot 'Invoke-ExactLoonjournaal.ps1'
$owner = [guid]'00000000-0000-4000-8000-000000000001'
$reference = [guid]'00000000-0000-4000-8000-000000000002'
$registration = [guid]'00000000-0000-4000-8000-000000000003'
$testCallback = 'https://kantoor.example.invalid/exact-oauth-callback'
$testSecret = ConvertTo-SecureString 'fictief' -AsPlainText -Force

function Assert-Test($Condition, [string]$Message) {
    if (!$Condition) { throw "Schaaltest mislukt: $Message" }
}
function Reset-Fixture {
    $script:mock = @{
        Divisions=@(10,20) + @(1001..1100); Own=@{}; OwnEndDates=@{}; Inherited=@{}; Journals=@{}; Names=@{}; EndDates=@{}; Changes=@(); Reads=@()
        State=''; ReplyMode='OK'; Current=10; HideReadback=$false; Drift=$false; BadSessionDivision=0
        Answers=[Collections.Generic.Queue[string]]::new(); ConfirmReply='IKBENBEWUST'; ConfirmCount=0
        Opened=@(); HttpCount=0; OpenFails=$false; AfterReview=$null; RetryOnce=$false
        Secret='fictief'; TokenReply='OK'; RefreshOnce=$false; XmlDenied=$false; WrongGrantDate=$false
        Remember='2'; Grants=@(); AcceptedRefresh='test-refresh'; IssuedRefresh='test-refresh'; Browsers=0
    }
    foreach ($n in $mock.Divisions) {
        $mock.Journals[$n] = @{ID=[guid]::NewGuid().ToString(); Division=$n; Code='94'; Description='Loonjournaalposten'; Type=90; IsBlocked=$false; AllowVAT=$false}
        if ($n -le 20 -or $n % 2 -eq 1) { $mock.Own[$n]=$true }
    }
}
function Start-Process([string]$FilePath) {
    $mock.Browsers++
    $mock.State = [Web.HttpUtility]::ParseQueryString(([uri]$FilePath).Query)['state']
}
function Start-Sleep([int]$Seconds) { Assert-Test ($Seconds -eq 1) 'wachttijd na limietmelding' }
function Invoke-Item([string]$LiteralPath,$ErrorAction) {
    Assert-Test (!$mock.Changes.Count -or $mock.ConfirmCount -gt 0) 'plan openen vóór wijzigingen'
    Assert-Test ([IO.File]::Exists($LiteralPath) -and $LiteralPath.EndsWith('-dry-run.csv')) 'bestaand dry-runrapport openen'
    if ($mock.OpenFails) { throw 'Geen CSV-viewer beschikbaar.' }
    $mock.Opened += $LiteralPath
}
function Read-Host([string]$Prompt,[switch]$AsSecureString) {
    if ($Prompt -like 'Wil je de Exact-aanmelding bewaren?*') { return $mock.Remember }
    if ($Prompt -like 'Typ exact IKBENBEWUST*') {
        if ($Prompt -like '*CSV-rapport*') {
            Assert-Test ($mock.Opened.Count -gt 0) 'rapport openen vóór bevestiging'
            if ($mock.AfterReview) { & $mock.AfterReview }
        }
        $mock.ConfirmCount++
        return $mock.ConfirmReply
    }
    if (!$AsSecureString) {
        if (!$mock.Answers.Count) { throw "Onverwachte interactieve vraag: $Prompt" }
        return $mock.Answers.Dequeue()
    }
    if ($Prompt -like 'Client secret*') { return $testSecret }
    $site = $testCallback
    $state = $mock.State
    if ($mock.ReplyMode -eq 'host') { $site = 'https://ander.invalid/exact-oauth-callback' }
    if ($mock.ReplyMode -eq 'state') { $state = 'andere-sessie' }
    ConvertTo-SecureString ("${site}?state=$state&code=test%2Bcode") -AsPlainText -Force
}
function New-Response([string]$Text,[int]$Status=200) { @{StatusCode=$Status; Content=$Text; Headers=@{}} }
function New-JsonResponse($Payload) { New-Response (ConvertTo-Json -InputObject @{d=$Payload} -Compress -Depth 6) }
function Get-TestXml($Query) {
    $filterId = [int]$Query['Params_AdministrationCode']
    $records = @(foreach ($n in $mock.Divisions) {
        if ($filterId -and $n -ne $filterId) { continue }
        foreach ($u in @($reference,$owner)) {
            if ($u -eq $owner -and !$mock.Own[$n]) { continue }
            $name = if ($mock.Names[$n]) { [Security.SecurityElement]::Escape($mock.Names[$n]) } else { "Demo $n" }
            if ($Query['Params_UserName'] -and $Query['Params_UserName'] -ine "demo-$u") { continue }
            $until = if ($u -eq $owner) { $mock.OwnEndDates[$n] } else { $mock.EndDates[$n] }
            $end = if ($until) { '<EndDate>' + $until + '</EndDate>' } else { '' }
            "<UserAdministration><User ID='{$u}' username='demo-$u'><FullName>Demo $u</FullName></User><Administration code='$n' number='1'><Name>$name</Name></Administration>$end</UserAdministration>"
        }
    })
    $offset = if ($Query['TSPaging']) { [Convert]::ToInt32($Query['TSPaging'].Substring(2),16) } else { 0 }
    $part = @($records | Select-Object -Skip $offset -First 41)
    $cursor = '0x{0:X8}' -f ($offset+$part.Count)
    New-Response "<eExact><UserAdministrations>$($part -join '')</UserAdministrations><Topics><Topic code='UserAdministrations' count='$($part.Count)' pagesize='41' ts_d='$cursor'/></Topics><Messages/></eExact>"
}
function Invoke-WebRequest {
    param([uri]$Uri,$Method,$Headers,$TimeoutSec,$MaximumRedirection,$SkipHttpErrorCheck,$Verbose,$Debug,$Body,$ContentType)
    $mock.HttpCount++
    if ($Uri.AbsoluteUri -ceq 'https://start.exactonline.nl/api/oauth2/token') {
        Assert-Test ($Method -ceq 'POST' -and $ContentType -eq 'application/x-www-form-urlencoded' -and $Headers.Accept -eq 'application/json' -and !$Headers.Authorization -and $MaximumRedirection -eq 0) 'tokenverzoek'
        Assert-Test ($Body.client_id -eq $registration.ToString() -and $Body.client_secret -ceq $mock.Secret) 'appgegevens'
        $mock.Grants += $Body.grant_type
        if ($Body.grant_type -eq 'refresh_token') {
            Assert-Test ($Body.refresh_token -ceq $mock.AcceptedRefresh) 'laatst uitgegeven refresh-token'
            if ($mock.RefreshError) { return New-Response ('{"error":"' + $mock.RefreshError + '"}') 400 }
        } else {
            Assert-Test ($Body.grant_type -ceq 'authorization_code' -and $Body.code -ceq 'test+code' -and $Body.redirect_uri -ceq $testCallback) 'autorisatiecode en callback'
        }
        switch ($mock.TokenReply) {
            'invalid_client' { return New-Response '{"error":"invalid_client","error_description":"fictief: test-refresh"}' 401 }
            'invalid_grant'  { return New-Response '{"error":"invalid_grant","error_description":"test-access"}' 400 }
            'onvolledig'     { return New-Response '{"access_token":"test-access"}' }
            'geen JSON'      { return New-Response '<html>test-refresh</html>' 503 }
            'verbinding'     { throw [System.Net.Http.HttpRequestException]::new('test-access') }
        }
        $seconds = if ($mock.RefreshOnce) { $mock.RefreshOnce=$false; '1' } else { '600' }
        return New-Response (ConvertTo-Json -Compress @{access_token='test-access';refresh_token=$mock.IssuedRefresh;expires_in=$seconds})
    }
    Assert-Test ($Uri.Host -ceq 'start.exactonline.nl' -and $Headers.Authorization -ceq 'Bearer test-access') 'bestemming of authenticatie'
    if ($mock.RetryOnce) {
        $mock.RetryOnce=$false
        return @{StatusCode=429;Content='';Headers=@{'Retry-After'='1'}}
    }
    $p=$Uri.AbsolutePath
    $q=[Web.HttpUtility]::ParseQueryString($Uri.Query)
    if ($mock.CsvScope -and $p -ne '/api/v1/current/Me') {
        Assert-Test ($p -match '^/api/v1/(\d+)/financial/Journals' -and [int]$Matches[1] -in $mock.CsvScope) 'CSV-run alleen binnen geselecteerde divisies en dagboeken'
    }
    if ($mock.Inventory -and ($Method -ne 'GET' -or $p -notlike '/api/v1/*')) { throw 'Onverwachte XML- of schrijfactie tijdens inventarisatie' }
    if ($p -eq '/api/v1/current/Me') {
        return New-JsonResponse @{results=@(@{UserID=$owner; UserName='test'; FullName='Demo'; CurrentDivision=$mock.Current})}
    }
    if ($p -eq '/docs/XMLDownload.aspx') {
        Assert-Test ($q['_Division_'] -eq '10' -and $q['Topic'] -ceq 'UserAdministrations') 'verkeerde XML-context'
        if ($mock.XmlDenied) { return New-Response $mock.XmlDenied 403 }
        $response = Get-TestXml $q
        switch ($mock.XmlFormat) {
            'tekst-bom' { $response.Content = [string][char]0xfeff + $response.Content }
            'utf16-bytes' {
                $encoding = [Text.Encoding]::BigEndianUnicode
                $response.Content = [byte[]]($encoding.GetPreamble() + $encoding.GetBytes($response.Content))
            }
            'ruwe-stream' {
                $encoding = [Text.Encoding]::Unicode
                $response.RawContentStream = [IO.MemoryStream]::new([byte[]]($encoding.GetPreamble() + $encoding.GetBytes($response.Content)))
                $response.RawContentStream.Position = $response.RawContentStream.Length
                $response.Content = 'verkeerd gedecodeerde tekst'
            }
            'HTML' { $response.Content = '<!doctype html><html>gevoelige-inhoud</html>'; $response.Headers['Content-Type'] = 'text/html; charset=utf-8' }
            'JSON' { $response.Content = '{"error":"gevoelige-inhoud"}' }
            'leeg antwoord' { $response.Content = ''; $response.StatusCode = 204 }
            'onleesbare XML' { $response.Content = '<eExact>gevoelige-inhoud' }
            'ander XML-document' { $response.Content = '<onverwacht>gevoelige-inhoud</onverwacht>' }
        }
        return $response
    }
    if ($p -eq '/docs/XMLUpload.aspx') {
        $grant = [xml][Text.Encoding]::UTF8.GetString($Body)
        $row = $grant.eExact.UserAdministrations.UserAdministration
        $n=[int]$row.Administration.GetAttribute('code')
        Assert-Test ($Method -ceq 'POST' -and $q['_Division_'] -eq '10' -and [guid]$row.User.GetAttribute('ID') -eq $owner -and $n -in $mock.Divisions) 'verkeerde toewijzing'
        Assert-Test ([string]$row.EndDate -ceq $dateNL) 'einddatum vandaag bij toekenning'
        $mock.Own[$n]=$true
        $mock.OwnEndDates[$n] = if (!$mock.WrongGrantDate) { [string]$row.EndDate }
        $mock.Changes += "Toegang/$n"
        if ($mock.BadUploadResponse) { return New-Response '{"error":"gevoelige-inhoud"}' }
        return New-Response '<eExact><Messages><Message type="2"/></Messages></eExact>'
    }
    if ($mock.Inventory -and $p -eq "/api/v1/$($mock.Current)/system/Divisions") {
        Assert-Test ($q['$select'] -ceq 'Code,Description' -and !$q['$filter']) 'alle zichtbare divisies inclusief de actieve administratie'
        if ($mock.BadList) { return New-JsonResponse @{results=$null} }
        $ids = @($mock.Own.Keys | Sort-Object)
        $part = if ($q['page']) { @($ids | Select-Object -Skip 3) } else { @($ids | Select-Object -First 3) }
        $rows = @(foreach ($id in $part) { @{Code=$id;Description="Administratie $id"} })
        $page = @{results=$rows}
        if (!$q['page'] -and $ids.Count -gt 3) { $page.__next = $Uri.AbsoluteUri + '&page=2' }
        return New-JsonResponse $page
    }
    if ($p -eq '/api/v1/10/system/Divisions') {
        Assert-Test ($Method -ceq 'GET' -and $q['$select'] -ceq 'Code' -and $q['$filter'] -match '^Code eq (\d+)$') 'gerichte controle van effectieve toegang'
        $n=[int]($q['$filter'] -replace '^Code eq ','')
        $rows = @(if ($mock.Inherited[$n] -or ($mock.Own[$n] -and (!$mock.OwnEndDates[$n] -or $mock.OwnEndDates[$n] -ge $dateNL))) { @{Code=$n} })
        return New-JsonResponse @{results=$rows}
    }
    if ($p -notmatch "^/api/v1/(\d+)/financial/Journals(?:\(guid'([0-9a-f-]+)'\))?$") { throw "Onverwachte route $p" }
    $n=[int]$Matches[1]; $key=$Matches[2]; $j=$mock.Journals[$n]
    Assert-Test ($mock.Own[$n] -or $mock.Inherited[$n]) "dagboek opgevraagd zonder recht op $n"
    if (($mock.Inventory -or $mock.CsvScope) -and $n -eq $mock.DeniedDivision) { return New-Response 'Forbidden' 403 }
    if ($mock.Inventory -and $n -eq $mock.BadJournalPage) { return New-JsonResponse @{results=$null} }
    if ($n -eq $mock.BadSessionDivision) { return New-Response '' 401 }
    if ($mock.NamedJournals) {
        $entries = $mock.NamedJournals[$n]
        if (!$key) {
            Assert-Test ($Method -ceq 'GET' -and !$q['$filter']) 'alle dagboekcodes doorzoeken op exacte naam'
            $payload = if ($q['page']) { @{results=@($entries | Select-Object -Skip 2)} } else { @{results=@($entries | Select-Object -First 2)} }
            if (!$q['page'] -and $entries.Count -gt 2) { $payload.__next = $Uri.AbsoluteUri + '&page=2' }
            return New-JsonResponse $payload
        }
        $current = @($entries | Where-Object ID -eq $key)
        if ($current.Count -ne 1) { return New-Response '' 404 }
        if ($Method -ceq 'GET') {
            $response = New-JsonResponse $current[0]
            $response.Headers['ETag'] = '"test-versie"'
            return $response
        }
        Assert-Test ($Method -ceq 'PUT' -and "$n/$key" -in $mock.AllowedIds -and $mock.ConfirmCount -eq 1 -and $mock.Opened.Count -eq 1 -and $Headers['If-Match'] -ceq '"test-versie"') 'alleen beoordeelde divisie en dagboek-ID gewijzigd'
        Assert-Test ([Text.Encoding]::UTF8.GetString($Body) -ceq '{"AllowVAT":true}') 'alleen btw aanzetten'
        $mock.Changes += "$n/$key"
        $current[0].AllowVAT = $true
        return New-Response '' 204
    }
    if ($mock.PayrollJournals) {
        Assert-Test ($Method -ceq 'GET' -and !$key -and $q['$select'] -ceq 'Division,Code,Description,AllowVAT' -and !$q['$filter']) 'alle dagboeken lezen voor de naamcontrole'
        $skip = [int]$q['offset']
        if ($skip -and $n -eq $mock.DeniedNextPage) { return New-Response 'Forbidden' 403 }
        $all = $mock.PayrollJournals[$n]
        $rows = @(foreach ($journal in $all | Select-Object -Skip $skip -First 2) {
            if ($null -ne $journal) { $journal }
        })
        $payload = @{results=$rows}
        if ($skip + 2 -lt $all.Count) { $payload.__next = ($Uri.AbsoluteUri -split '&offset=')[0] + '&offset=' + ($skip + 2) }
        return New-JsonResponse $payload
    }
    if ($Method -eq 'PUT') {
        if ($mock.CsvScope) { Assert-Test ($mock.ConfirmCount -eq 1 -and $mock.Opened.Count -eq 1 -and $Headers['If-Match'] -ceq '"test-versie"') 'alleen goedgekeurd dagboek en ontvangen ETag' }
        Assert-Test ($j -and $key -eq $j.ID -and $j.Code -ceq '94' -and $j.Description -ceq 'Loonjournaalposten' -and $j.Type -eq 90 -and !$j.IsBlocked) 'schrijfactie buiten het juiste dagboek'
        Assert-Test ([Text.Encoding]::UTF8.GetString($Body) -ceq '{"AllowVAT":true}') 'een ander veld is meegestuurd'
        $mock.Changes += "Btw/$n"
        if (!$mock.HideReadback) { $j.AllowVAT=$true }
        return New-Response '' 204
    }
    Assert-Test ($Method -eq 'GET') 'onbekende HTTP-methode'
    $mock.Reads += $n
    if ($key) {
        if ($mock.CsvScope -and $key -ne $j.ID) { return New-Response '' 404 }
        Assert-Test ($key -eq $j.ID) 'teruglezen van ander dagboek'
        if ($mock.Drift) { $j.Description='Artikelen dagboek' }
        $response = New-JsonResponse $j
        if ($mock.CsvScope) { $response.Headers['ETag'] = '"test-versie"' }
        return $response
    }
    Assert-Test ($q['$filter'] -ceq "Code eq '94'") 'serverfilter dagboekcode'
    $rows = if ($j) { @($j) } else { @() }
    return New-JsonResponse @{results=@($rows | Where-Object {$_})}
}
function Invoke-Fixture([bool]$R,[bool]$T,[bool]$F,[switch]$DryRun,[string]$CsvPath) {
    $reportOptions = @{DryRun=$DryRun}
    if ($CsvPath) { $reportOptions.CsvPath=$CsvPath }
    & $program -ClientId $registration -ClientSecret $testSecret -RedirectUri $testCallback -OfficeDivision 10 -TestDivision 20 -ReferenceUserId $reference -ReadOnly:$R -TestOnly:$T -FullRun:$F @reportOptions 6>$null
}

function Test-StandardModes {
    foreach ($test in @($true,$false)) {
        foreach ($full in @($false,$true)) {
            foreach ($ro in @($true,$false)) {
                Reset-Fixture
                $expected = if ($test) { @(20) } elseif ($full) { @(1001..1100) } else { @(1001..1005) }
                $plan = @(Invoke-Fixture $ro $test $full -DryRun)
                Assert-Test (($plan.Division -join ',') -ceq ($expected -join ',') -and !$mock.Changes.Count -and !$mock.ConfirmCount) 'dry-runbereik, bevestiging of schrijfactie'
                foreach ($r in $plan) {
                    Assert-Test ($r.Modus -ceq 'Dry-run') 'dry-run heeft voorrang'
                    if ($mock.Own[[int]$r.Division]) {
                        Assert-Test ($r.GeplandeToegangsactie -ceq 'Geen' -and $r.GeplandeBtwActie -ceq 'Aanzetten' -and $false -eq $r.BtwNa) 'plan voor zichtbaar dagboek'
                    } else {
                        Assert-Test ($r.GeplandeToegangsactie -ceq 'Toevoegen' -and $r.GeplandeBtwActie -ceq 'Voorwaardelijk na toegang' -and $null -eq $r.BtwNa) 'plan zonder toegang'
                    }
                }
                $report = @(Invoke-Fixture $ro $test $full)
                Assert-Test (($report.Division -join ',') -ceq ($expected -join ',')) 'bereik, selectievolgorde of maximum'
                foreach ($target in $mock.Reads) { Assert-Test ($target -in $expected) 'dagboek buiten bereik gelezen' }
                if ($ro) {
                    Assert-Test ($mock.Changes.Count -eq 0 -and !$mock.ConfirmCount) 'schrijfactie of bevestiging in alleen-lezen'
                } else {
                    Assert-Test ($mock.ConfirmCount -eq 1) 'één bevestiging voor de schrijfrun met parameters'
                    Assert-Test (@($report | Where-Object BtwNa -eq $true).Count -eq @($expected).Count) 'btw-eindstand'
                    $count=$mock.Changes.Count
                    $again=@(Invoke-Fixture $ro $test $full)
                    Assert-Test ($mock.Changes.Count -eq $count -and $mock.ConfirmCount -eq 2 -and @($again | Where-Object Status -ne 'Stond al aan').Count -eq 0) 'herhaalbaarheid en nieuwe bevestiging'
                }
                [pscustomobject]@{ReadOnly=$ro; TestOnly=$test; FullRun=$full; Divisies=$report.Count; Wijzigingen=$mock.Changes.Count}
            }
        }
    }
    foreach ($case in @('Artikelen dagboek','loonjournaalposten','Loonjournaalposten ','Loonjournaalpost')) {
        Reset-Fixture; $mock.Journals[20].Description=$case
        $result=@(Invoke-Fixture $false $true $true)
        Assert-Test ($result[0].Status -eq 'Code of naam wijkt af' -and !$mock.Changes.Count) "onjuiste naam [$case]"
    }
    Reset-Fixture; $mock.Journals[20].Code='93'
    $result=@(Invoke-Fixture $false $true $false)
    Assert-Test ($result[0].Status -eq 'Code of naam wijkt af' -and !$mock.Changes.Count) 'andere code'
    Reset-Fixture; $mock.Journals.Remove(20)
    $result=@(Invoke-Fixture $false $true $false)
    Assert-Test ($result[0].Status -eq 'Dagboek 94 ontbreekt' -and !$mock.Changes.Count) 'ontbrekend dagboek'
    foreach ($case in @('state','host','kantoor','type','geblokkeerd','hernoemd','teruglezing')) {
        Reset-Fixture
        switch ($case) {
            'state'       { $mock.ReplyMode='state' }
            'host'        { $mock.ReplyMode='host' }
            'kantoor'     { $mock.Current=999 }
            'type'        { $mock.Journals[20].Type=12 }
            'geblokkeerd' { $mock.Journals[20].IsBlocked=$true }
            'hernoemd'    { $mock.Drift=$true }
            'teruglezing' { $mock.HideReadback=$true }
        }
        $failed=$false
        try { $null=Invoke-Fixture $false $true $false } catch {
            $failed=$true
            if ($case -eq 'kantoor') {
                Assert-Test ($_.Exception.Message -like '*actieve divisie 999*ingestelde kantoor is 10*' -and $mock.HttpCount -eq 2) 'toon beide divisies en stop na OAuth en current/Me'
            }
        }
        Assert-Test $failed "foutgeval niet gedetecteerd: $case"
        if ($case -ne 'teruglezing') { Assert-Test (!$mock.Changes.Count) "schrijfactie bij $case" }
    }
}
function Set-FixtureSessionExpired([string]$Path) {
    $secret = ConvertTo-SecureString ([IO.File]::ReadAllText($Path))
    try { $data = (ConvertFrom-SecureString $secret -AsPlainText) | ConvertFrom-Json -AsHashtable }
    finally { $secret.Dispose() }
    $data.Expires = 1
    $secret = ConvertTo-SecureString ($data | ConvertTo-Json -Compress) -AsPlainText -Force
    try { [IO.File]::WriteAllText($Path,(ConvertFrom-SecureString $secret)) } finally { $secret.Dispose() }
}

function Test-InventoryWorklist {
    Reset-Fixture
    $argsInventory = @{ClientId=$registration; ClientSecret=$testSecret; RedirectUri=$testCallback}
    $mock.Inventory = $true
    $mock.CsvScope = @(1003,10,20)
    $mock.DeniedDivision = 20
    $mock.Journals[10].Description = 'Ander dagboek'
    [IO.File]::WriteAllLines((Join-Path $tempFolder 'werklijst.csv'),@(
        'Divisiecode;Administratie;BtwIngeschakeld;Status'
        '1003;"Naam; uit werklijst";Onbekend;HTTP 403'
        '10;Tweede;Nee;Gecontroleerd'
        '1003;Duplicaat;Ja;Gecontroleerd'
        '20;Derde;Ja;Gecontroleerd'
    ))
    $mock.Answers.Enqueue('1')
    $mock.Answers.Enqueue('werklijst.csv')
    & $exportProgram @argsInventory -Menu -CsvPath 'herinventarisatie.csv' 6>$null 3>$null
    $rows = @(Import-Csv 'herinventarisatie.csv' -Delimiter ';')
    $log = @(Import-Csv 'herinventarisatie-acties.csv' -Delimiter ';')
    $checks = @($log | Where-Object { $_.Status -eq 'Gestart' -and $_.Onderdeel -like '*/financial/Journals' })
    Assert-Test (($checks.Division -join ',') -ceq '1003,10,20' -and ($rows.Divisiecode -join ',') -ceq '1003,10,20') 'alleen unieke divisies uit werklijst in bestandsvolgorde'
    Assert-Test ($rows[0].Administratie -ceq 'Naam; uit werklijst' -and $rows[0].BtwIngeschakeld -ceq 'Nee' -and $rows[0].Status -ceq 'Gecontroleerd' -and $rows[1].NaamIsLoonjournaalposten -ceq 'Nee' -and $rows[2].Status -match '403' -and $rows[2].BtwIngeschakeld -ceq 'Onbekend' -and !$mock.Changes.Count) 'actuele journaalgegevens inclusief herstel en nieuwe weigering'

    $mock.Inventory = $false
    & $vatProgram @argsInventory -InputCsv 'herinventarisatie.csv' -FullRun -Uitvoeren -RapportPad 'werklijst-uitvoering.csv' 6>$null 3>$null
    Assert-Test (($mock.Changes -join ',') -ceq 'Btw/1003' -and $mock.ConfirmCount -eq 1) 'herinventarisatie als invoer voor de beoordeelde btw-wijziging'

    $calls = $mock.HttpCount
    foreach ($invalid in @("Divisiecode`n", "Administratiecode`n10", "Divisiecode`n10`nx","Divisiecode;Divisiecode`n10;10")) {
        [IO.File]::WriteAllText((Join-Path $tempFolder 'ongeldige-werklijst.csv'),$invalid)
        $rejected = $false
        try { & $exportProgram @argsInventory -InputCsv 'ongeldige-werklijst.csv' -CsvPath 'afgewezen.csv' 6>$null } catch { $rejected = $true }
        Assert-Test ($rejected -and $mock.HttpCount -eq $calls -and !(Test-Path 'afgewezen.csv')) 'ongeldige of lege werklijst stopt voor aanmelding'
    }
}

function Test-PayrollJournalSearch([scriptblock]$Command) {
    Reset-Fixture
    $mock.Inventory = $true
    $mock.CsvScope = @(1003,10,20,1001,1005,1007)
    $mock.DeniedDivision = 20
    $mock.DeniedNextPage = 1001
    $mock.PayrollJournals = @{
        1003 = @(
            @{Division=1003; Code='94'; Description='Loonjournaalposten'}
            @{Division=1003; Code='01'; Description='Kas'}
            @{Division=1003; Code='91'; Description='VoorLOON boekingen'; AllowVAT=$false}
            @{Division=1003; Code='S1'; Description='Voorlopige SaLaRiSposten'; AllowVAT=$true}
            @{Division=1003; Code='92'; Description='Loon en salaris'}
        )
        10 = @(@{Division=10; Code='94'; Description='Salaris'},@{Division=10; Code='93'; Description='Bank'})
        1001 = @(
            @{Division=1001; Code='90'; Description='Lonen en salarissen'}
            @{Division=1001; Code='91'; Description='Kas'}
            @{Division=1001; Code='92'; Description='Loon'}
        )
        1007 = @(@{Division=1007; Code='95'})
    }
    Set-Content -LiteralPath 'loon-werklijst.csv' -Value (@('Divisiecode') + $mock.CsvScope + 1003)
    $mock.Answers.Enqueue('')
    $mock.Answers.Enqueue('loon-werklijst.csv')
    & $Command 6>$null 3>$null
    $report = @(Get-ChildItem 'loondagboeken-*.csv' | Where-Object Name -NotLike '*-acties.csv')
    Assert-Test ($report.Count -eq 1 -and $mock.Answers.Count -eq 0) 'plakken, CSV-keuze en resultaatbestand loondagboeken'
    $rows = @(Import-Csv $report[0].FullName -Delimiter ';')
    $found = @($rows | Where-Object Status -CEQ 'Gevonden')
    Assert-Test (($found.Dagboekcode -join ',') -ceq '91,S1,92,90' -and ($found.BtwIngeschakeld -join ',') -ceq 'Nee,Ja,Onbekend,Onbekend') 'deelwoorden, hoofdletters, beide zoekwoorden, code 94 uitsluiten en vervolgpaginering'
    Assert-Test ((@($rows | Where-Object Status -CEQ 'Geen treffer').Divisiecode -join ',') -ceq '10,1005') 'code 94 als enige naammatch en lege dagboeklijst zijn volledig gecontroleerd'
    $unknown = @($rows | Where-Object Status -CEQ 'Onbekend')
    Assert-Test (($unknown.Divisiecode -join ',') -ceq '20,1001,1007' -and $unknown[0].Toelichting -match '403' -and $unknown[1].Toelichting -match '403') 'onbekend bij ontbrekende naam of geweigerde pagina, eerdere treffers blijven behouden'
    $audit = @(Import-Csv (Get-ChildItem 'loondagboeken-*-acties.csv').FullName -Delimiter ';')
    Assert-Test (@($audit | Where-Object { $_.Onderdeel -like '*/financial/Journals' -and $_.Status -eq 'Gestart' }).Count -eq 9 -and !$mock.Changes.Count) 'dagboekaanroepen per pagina gelogd, geen wijzigingen'
}

function New-TestDivisionWorkbook([string]$Path, [string]$LastCodeCell) {
    $ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $package = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $parts = @{
        '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/list.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/other.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>'
        '_rels/.rels' = "<Relationships xmlns='$package'><Relationship Id='rId1' Type='$rel/officeDocument' Target='xl/workbook.xml'/></Relationships>"
        'xl/workbook.xml' = "<workbook xmlns='$ns' xmlns:r='$rel'><sheets><sheet name='Overig' sheetId='1' r:id='r1'/><sheet name='Werklijst' sheetId='2' r:id='r2'/></sheets></workbook>"
        'xl/_rels/workbook.xml.rels' = "<Relationships xmlns='$package'><Relationship Id='r1' Type='$rel/worksheet' Target='worksheets/other.xml'/><Relationship Id='r2' Type='$rel/worksheet' Target='/xl/worksheets/list.xml'/><Relationship Id='r3' Type='$rel/sharedStrings' Target='sharedStrings.xml'/></Relationships>"
        'xl/sharedStrings.xml' = "<sst xmlns='$ns'><si><r><t>Divisie</t></r><r><t>code</t></r></si><si><t>20</t></si></sst>"
        'xl/worksheets/other.xml' = "<worksheet xmlns='$ns'><sheetData/></worksheet>"
        'xl/worksheets/list.xml' = "<worksheet xmlns='$ns'><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>Administratie</t></is></c><c r='C1' t='s'><v>0</v></c></row><row r='2'><c r='A2' t='inlineStr'><is><t>Voorbeeld</t></is></c><c r='C2'><v>10</v></c></row><row r='3' hidden='1'><c r='C3' t='s'><v>1</v></c></row><row r='4'><c r='C4' t='inlineStr'><is><t>10</t></is></c></row><row r='5'><c r='C5'>$LastCodeCell</c></row></sheetData></worksheet>"
    }
    $zip = [IO.Compression.ZipFile]::Open($Path,'Create')
    try {
        foreach ($part in $parts.GetEnumerator()) {
            $writer = [IO.StreamWriter]::new($zip.CreateEntry($part.Key).Open())
            try { $writer.Write($part.Value) } finally { $writer.Dispose() }
        }
    } finally { $zip.Dispose() }
}

function Test-NamedJournalVat([scriptblock]$Command) {
    Reset-Fixture
    $mock.CsvScope = @(10,20,1003)
    $mock.DeniedDivision = 1003
    $mock.NamedJournals = @{10=@(); 20=@()}
    $names = @('Loonjournaalposten','Loonjournaal','Loonjournaalposten Exact','Loonjournaalposten loket.nl','Loonjournaalposten Demo','Salaris memoriaal','Loonjournaal tijdelijk','loonjournaal','Salaris memoriaal ','Afwijkende naam','Loonjournaal','Loonjournaal','Loonjournaal')
    for ($i=0; $i -lt $names.Count; $i++) {
        $mock.NamedJournals[10] += @{ID=[guid]::NewGuid().ToString(); Division=10; Code=([string](85+$i)); Description=$names[$i]; Type=90; IsBlocked=$false; AllowVAT=$false}
    }
    $mock.NamedJournals[10][10].IsBlocked = $true
    $mock.NamedJournals[10][11].Type = 20
    $mock.NamedJournals[10][12].AllowVAT = $true
    $mock.NamedJournals[20] = @(
        @{ID=$mock.NamedJournals[10][0].ID; Division=20; Code='94'; Description='Salaris memoriaal'; Type=90; IsBlocked=$false; AllowVAT=$false}
        @{ID=[guid]::NewGuid().ToString(); Division=20; Code='95'; Description='Loonjournaalpost'; Type=90; IsBlocked=$false; AllowVAT=$false}
        @{ID=[guid]::NewGuid().ToString(); Division=20; Code='96'; Description='loonjournaalpost'; Type=90; IsBlocked=$false; AllowVAT=$false}
    )
    $mock.AllowedIds = @(foreach ($journal in $mock.NamedJournals[10][0..4] + $mock.NamedJournals[20][0..1]) { "$($journal.Division)/$($journal.ID)" })
    New-TestDivisionWorkbook (Join-Path $pasteDir 'lijst.xlsx') '<v>1.003E3</v>'
    New-TestDivisionWorkbook (Join-Path $pasteDir 'formule.xlsx') '<f>5+5</f><v>10</v>'
    foreach ($answer in 'formule.xlsx','2') { $mock.Answers.Enqueue($answer) }
    $rejected = $false
    try { & $Command 6>$null } catch { $rejected = $_.Exception.Message -like '*vaste numerieke Divisiecode*' }
    Assert-Test ($rejected -and $mock.HttpCount -eq 0) 'ongeldige Excel-divisie stopt voor OAuth'
    foreach ($answer in 'lijst.xlsx','2','Demo','2','2') { $mock.Answers.Enqueue($answer) }
    $mock.ConfirmReply = 'annuleer'
    $rejected = $false
    try { & $Command 6>$null } catch { $rejected = $_.Exception.Message -like '*geannuleerd*' }
    Assert-Test ($rejected -and !$mock.Changes.Count -and $mock.Opened.Count -eq 1) 'Excel-plan openen en annuleren zonder wijzigingen'
    $plan = @(Import-Csv $mock.Opened[0] -Delimiter ';')
    $changes = @($plan | Where-Object GeplandeActie -ceq 'Aanzetten')
    Assert-Test (($changes.Dagboeknaam -join '|') -ceq (($names[0..5] + 'Salaris memoriaal' + 'Loonjournaalpost') -join '|') -and $changes[0].AdministratieUitLijst -ceq 'Voorbeeld') 'zeven exacte namen, meerdere GUIDs per divisie, hoofdletters en Excel-tekst'
    Assert-Test ($plan.Count -eq 12 -and $plan[-1].Status -match '403' -and $changes[-1].Divisiecode -eq 20) 'andere typen, geblokkeerd, btw al aan, 403 en zichtbare plus verborgen rijen'
    $mock.ConfirmReply='IKBENBEWUST'; $mock.ConfirmCount=0; $mock.Opened=@()
    $mock.AfterReview = { $mock.NamedJournals[10][5].Description = 'Loonjournaal' }
    foreach ($answer in 'lijst.xlsx','2','Demo','2','2') { $mock.Answers.Enqueue($answer) }
    & $Command 6>$null
    Assert-Test (($mock.AllowedIds -join ',') -ceq ($mock.Changes -join ',') -and $mock.Answers.Count -eq 0) 'alleen goedgekeurde combinaties van divisie en GUID, inclusief code 94 met passende naam'
    $report = @(Import-Csv ($mock.Opened[0] -replace '-dry-run\.csv$','.csv') -Delimiter ';')
    Assert-Test (@($report | Where-Object Status -ceq 'Btw aangezet en teruggelezen').Count -eq 7 -and @($report | Where-Object Status -ceq 'Dagboeknaam wijkt af').Count -eq 1) 'teruglezen en hernoeming naar een andere toegestane naam overslaan'
    foreach ($answer in 'mijn werklijst.csv','Demo','3','10','1') { $mock.Answers.Enqueue($answer) }
    & $Command 6>$null
    Assert-Test ($mock.Changes.Count -eq 7 -and $mock.Opened.Count -eq 1 -and $mock.Answers.Count -eq 0) 'ook gerichte proefrun vanuit CSV zonder schrijven'
}

function Test-PastedCommands {
    $pasteDir = Join-Path $tempFolder 'plakproef'
    $null = [IO.Directory]::CreateDirectory($pasteDir)
    Push-Location -LiteralPath $pasteDir
    try {
        $zip = & (Join-Path $PSScriptRoot 'New-ReleaseArchive.ps1') -Version '0.0.0' -OutputDirectory $pasteDir
        $archive = [IO.Compression.ZipFile]::OpenRead($zip)
        $commands = @{}
        try {
            foreach ($name in 'Inventarisatie-plakken','Btw-wijzigen-plakken') {
                $reader = [IO.StreamReader]::new($archive.GetEntry("$name.txt").Open())
                try { $expected = $reader.ReadToEnd() } finally { $reader.Dispose() }
                $path = "plakken/$name.ps1"
                $content = [IO.File]::ReadAllText((Join-Path $PSScriptRoot $path)).ReplaceLineEndings("`n")
                Assert-Test ($content -ceq $expected) "Werk $path bij met de inhoud van $name.txt uit de release-ZIP."
                Assert-Test ($null -ne $archive.GetEntry($path)) "$path in de release-ZIP"
                $commands[$name] = [scriptblock]::Create($content)
            }
            $reader = [IO.StreamReader]::new($archive.GetEntry('plakken/Zoek-Loondagboeken.ps1').Open())
            try { $searchCommand = [scriptblock]::Create($reader.ReadToEnd()) } finally { $reader.Dispose() }
            $reader = [IO.StreamReader]::new($archive.GetEntry('plakken/Btw-loondagboeken.ps1').Open())
            try { $namedVatCommand = [scriptblock]::Create($reader.ReadToEnd()) } finally { $reader.Dispose() }
        } finally { $archive.Dispose() }

        Reset-Fixture
        $mock.Inventory = $true
        $mock.CsvScope = @(1003,10)
        $mock.Journals[10].Description = 'Ander dagboek'
        [IO.File]::WriteAllLines((Join-Path $pasteDir '.env'),@("EXACT_CLIENT_ID=$registration", "EXACT_CLIENT_SECRET=$($mock.Secret)", "EXACT_REDIRECT_URI=$testCallback"))
        [IO.File]::WriteAllLines((Join-Path $pasteDir 'mijn werklijst.csv'),@('Divisiecode','1003','10','1003'))
        $mock.Answers.Enqueue('')
        $mock.Answers.Enqueue('mijn werklijst.csv')
        & ($commands['Inventarisatie-plakken']) 6>$null
        $report = @(Get-ChildItem 'btw-94-*.csv' | Where-Object Name -NotLike '*-acties.csv')
        Assert-Test ($report.Count -eq 1 -and $mock.Answers.Count -eq 0 -and !$mock.Changes.Count) 'geplakte inventarisatie start direct het werklijstmenu'
        $rows = @(Import-Csv $report[0].FullName -Delimiter ';')
        Assert-Test (($rows.Divisiecode -join ',') -ceq '1003,10' -and $rows[1].NaamIsLoonjournaalposten -ceq 'Nee') 'geplakte inventarisatie leest uitsluitend de werklijst'

        $mock.Inventory = $false
        foreach ($modeChoice in '1','2') {
            foreach ($answer in @($report[0].FullName,'1',$modeChoice)) { $mock.Answers.Enqueue($answer) }
            & ($commands['Btw-wijzigen-plakken']) 6>$null
            Assert-Test ($mock.Answers.Count -eq 0) 'geplakte btw-actie gebruikt de interactieve bestands-, bereik- en moduskeuze'
            if ($modeChoice -eq '1') { Assert-Test (!$mock.ConfirmCount -and !$mock.Changes.Count) 'geplakte dry-run schrijft niets' }
        }
        Assert-Test ($mock.ConfirmCount -eq 1 -and $mock.Opened.Count -eq 1 -and ($mock.Changes -join ',') -ceq 'Btw/1003') 'geplakte btw-actie vereist beoordeling en bevestiging en controleert de dagboeknaam'
        Test-PayrollJournalSearch $searchCommand
        Test-NamedJournalVat $namedVatCommand
    } finally {
        Pop-Location
        foreach ($file in [IO.Directory]::EnumerateFiles($pasteDir)) { [IO.File]::Delete($file) }
        [IO.Directory]::Delete($pasteDir)
    }
}

function Test-CsvVat {
    Reset-Fixture
    $argsCsv = @{ClientId=$registration; ClientSecret=$testSecret; RedirectUri=$testCallback; InputCsv=(Join-Path $tempFolder 'bron.csv')}
    $mock.CsvScope = @(20,1001,1003,1005,1007,1009,1011,1013)
    $mock.DeniedDivision = 1003
    $mock.Journals[1005].Description = 'loonjournaalposten'
    $mock.Journals[1007].AllowVAT = $true
    $mock.Journals[1009].IsBlocked = $true
    $mock.Journals.Remove(1011)
    $mock.Journals[1013].Type = 20
    $lines = @('"Divisiecode";"Administratie";"BtwIngeschakeld";"DagboekID"')
    foreach ($n in $mock.CsvScope + 20) { $lines += "$n;`"Klant; $n`";Ja;onjuiste-id" }
    [IO.File]::WriteAllLines($argsCsv.InputCsv,$lines)
    & $vatProgram @argsCsv -FullRun -DryRun -RapportPad 'csv-proef.csv' 6>$null
    $plan = @(Import-Csv 'csv-proef-dry-run.csv' -Delimiter ';')
    Assert-Test (!$mock.Changes.Count -and !$mock.Opened.Count -and $plan.Count -eq 8 -and @($plan | Where-Object GeplandeActie -eq 'Aanzetten').Count -eq 2) 'dry-run op unieke divisiecodes en actuele btw-gegevens'
    Assert-Test ($plan[2].Status -eq 'Lezen geweigerd (403)' -and $plan[2].BtwVoor -eq 'Onbekend' -and $plan[2].GeplandeActie -eq 'Geen' -and $plan[6].Status -like '*ontbreekt*') '403 blijft onbekend en ontbrekend dagboek wordt overgeslagen'
    $mock.ConfirmReply = 'ikbenbewust'
    $cancelled = $false
    try { & $vatProgram @argsCsv -Uitvoeren -Pilot -RapportPad 'csv-annuleer.csv' 6>$null } catch { $cancelled = $_.Exception.Message -like '*geannuleerd*' }
    Assert-Test ($cancelled -and !$mock.Changes.Count -and @(Import-Csv 'csv-annuleer-dry-run.csv' -Delimiter ';').Count -eq 5) 'pilot maximaal vijf, geen wijzigingen bij onjuiste bevestiging'
    $mock.ConfirmCount = 0; $mock.Opened = @(); $mock.ConfirmReply = 'IKBENBEWUST'
    $mock.AfterReview = { $mock.Journals[1001].Description = 'Ander dagboek' }
    & $vatProgram @argsCsv -Uitvoeren -FullRun -RapportPad 'csv-toepassen.csv' 6>$null
    $result = @(Import-Csv 'csv-toepassen.csv' -Delimiter ';')
    Assert-Test (($mock.Changes -join ',') -ceq 'Btw/20' -and $result[0].BtwNa -eq 'Aan' -and $result[1].Status -eq 'Afwijkende dagboeknaam') 'alleen beoordeeld dagboek, hercontrole en teruglezing'
    $log = @(Import-Csv 'csv-toepassen-acties.csv' -Delimiter ';')
    Assert-Test (@($log | Where-Object { $_.Methode -eq 'PUT' -and $_.Status -eq 'Gestart' }).Count -eq 1 -and @($log | Where-Object Status -eq 'CSV goedgekeurd').Count -eq 1) 'één gelogde PUT na CSV-goedkeuring'
    & $vatProgram @argsCsv -Uitvoeren -TargetDivision 20 -RapportPad 'csv-herhaal.csv' 6>$null
    Assert-Test ($mock.Changes.Count -eq 1 -and $mock.ConfirmCount -eq 1) 'herhaalrun van reeds ingeschakelde divisie'
    $mock.Journals[20].AllowVAT = $false; $mock.AfterReview = $null
    $mock.Opened = @(); $mock.ConfirmCount = 0; $mock.Changes = @(); $mock.HideReadback = $true
    $failed = $false
    try { & $vatProgram @argsCsv -Uitvoeren -TargetDivision 20 -RapportPad 'csv-teruglees.csv' 6>$null } catch { if ($_.Exception.Message -notlike 'Uitvoering onvolledig*') { throw }; $failed = $true }
    $result = Import-Csv 'csv-teruglees.csv' -Delimiter ';'
    Assert-Test ($failed -and $result.Status -eq 'Wijziging onbevestigd' -and $result.BtwNa -eq 'Onbekend') 'mislukte teruglezing wordt geen succesvolle wijziging'
    $calls = $mock.HttpCount
    $invalid = $false
    try { & $vatProgram @argsCsv -DryRun -TargetDivision 999 -RapportPad 'csv-buiten.csv' 6>$null } catch { $invalid = $true }
    Assert-Test ($invalid -and $mock.HttpCount -eq $calls) 'doeldivisie moet in de CSV staan'
    foreach ($badInput in @("Administratiecode`n20","Divisiecode`n20`ngeen-code","Divisiecode;Divisiecode`n20;20")) {
        [IO.File]::WriteAllText($argsCsv.InputCsv,$badInput)
        $invalid = $false
        try { & $vatProgram @argsCsv -Uitvoeren -FullRun -RapportPad 'csv-ongeldig.csv' 6>$null } catch { $invalid = $true }
        Assert-Test ($invalid -and $mock.HttpCount -eq $calls) 'hele CSV valideren vóór de eerste aanroep'
    }
}

function Test-SessionCache {
    Reset-Fixture
    $mock.Remember = '1'
    $mock.RefreshOnce = $true
    $cache = Join-Path $env:LOCALAPPDATA "ExactOnlineScripts/Sessies/$registration.token"
    $null = Invoke-Fixture $true $true $false -CsvPath 'eerste-aanmelding.csv'
    Assert-Test (($mock.Grants -join ',') -ceq 'authorization_code,refresh_token' -and [IO.File]::Exists($cache)) 'eerste login en tussentijdse vernieuwing bewaren'
    $encrypted = [IO.File]::ReadAllText($cache)
    Assert-Test ($encrypted -match '^[0-9a-f]+$' -and $encrypted -notmatch 'test-access|test-refresh|fictief') 'tokenbestand bevat alleen DPAPI-cijfertekst'
    $mock.Own.Clear()
    $mock.Inventory = $true
    $mock.Answers.Enqueue('')
    & $exportProgram -ClientId $registration -CsvPath 'gedeelde-sessie.csv' 6>$null
    Assert-Test ($mock.Browsers -eq 1 -and $mock.Grants.Count -eq 2) 'ander script hergebruikt de geldige sessie zonder callback of tokenaanvraag'

    Set-FixtureSessionExpired $cache
    $mock.IssuedRefresh = 'test-rotated'
    $mock.Answers.Enqueue('1')
    & $exportProgram -ClientId $registration -CsvPath 'vernieuwd.csv' 6>$null
    Set-FixtureSessionExpired $cache
    $mock.AcceptedRefresh = 'test-rotated'
    $mock.Answers.Enqueue('1')
    & $exportProgram -ClientId $registration -CsvPath 'opnieuw-vernieuwd.csv' 6>$null
    Assert-Test ($mock.Browsers -eq 1 -and ($mock.Grants -join ',') -ceq 'authorization_code,refresh_token,refresh_token,refresh_token') 'laatste rotatie overleeft herstarts'

    Set-FixtureSessionExpired $cache
    $before = [IO.File]::ReadAllText($cache)
    $mock.RefreshError = 'invalid_client'
    $mock.Answers.Enqueue('1')
    $message = ''
    try { & $exportProgram -ClientId $registration -CsvPath 'cache-clientfout.csv' 6>$null } catch { $message = $_.Exception.Message }
    Assert-Test ($message -like '*invalid_client*' -and $mock.Browsers -eq 1 -and [IO.File]::ReadAllText($cache) -ceq $before) 'clientfout behoudt cache en opent geen browser'
    $mock.RefreshError = 'invalid_grant'
    $mock.Answers.Enqueue('1')
    $mock.Answers.Enqueue('2')
    $message = ''
    try { & $exportProgram -ClientId $registration -CsvPath 'cache-annuleren.csv' 6>$null 3>$null } catch { $message = $_.Exception.Message }
    Assert-Test ($message -like '*geannuleerd*' -and $mock.Browsers -eq 1) 'geweigerd refresh-token biedt expliciete herstelkeuze'
    $mock.Answers.Enqueue('1')
    $mock.Answers.Enqueue('1')
    & $exportProgram -ClientId $registration -RedirectUri $testCallback -CsvPath 'cache-herstel.csv' 6>$null 3>$null
    Assert-Test ($mock.Browsers -eq 2 -and $mock.Grants[-1] -eq 'authorization_code') 'herstel via nieuwe login in dezelfde run'
    $mock.Answers.Enqueue('2')
    & $exportProgram -ClientId $registration -RedirectUri $testCallback -CsvPath 'andere-gebruiker.csv' 6>$null
    Assert-Test ($mock.Browsers -eq 3 -and !$mock.Answers.Count) 'opnieuw inloggen bij een geldige sessie'

    $otherRun = [IO.File]::Open("$cache.lock",'OpenOrCreate','ReadWrite','None')
    try {
        $message = ''
        try { & $exportProgram -ClientId $registration -CsvPath 'gelijktijdig.csv' 6>$null } catch { $message = $_.Exception.Message }
        Assert-Test ($message -like '*vergrendelen*' -and $mock.Browsers -eq 3) 'gelijktijdige run stopt voor authenticatie'
    } finally { $otherRun.Dispose(); [IO.File]::Delete("$cache.lock") }
    [IO.File]::WriteAllText($cache,'geen-versleutelde-sessie')
    $mock.Answers.Enqueue('1')
    & $exportProgram -ClientId $registration -RedirectUri $testCallback -CsvPath 'onleesbaar.csv' 6>$null 3>$null
    Assert-Test ($mock.Browsers -eq 4 -and [IO.File]::ReadAllText($cache) -cne 'geen-versleutelde-sessie') 'onleesbare cache vervangen na expliciete keuze'
}

$dateNL = [TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([datetime]::UtcNow,'Europe/Amsterdam').ToString('yyyy-MM-dd')
$tempFolder = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$null = [IO.Directory]::CreateDirectory($tempFolder)
$scriptDir = Join-Path $tempFolder 'scripts'
$null = [IO.Directory]::CreateDirectory($scriptDir)
$program = Join-Path $scriptDir 'Invoke-ExactLoonjournaal.ps1'
$localSettings = Join-Path $scriptDir '.env'
[IO.File]::Copy($sourceProgram,$program)
$exportDir = Join-Path $tempFolder 'alleen-inventarisatie'
$null = [IO.Directory]::CreateDirectory($exportDir)
$exportProgram = Join-Path $exportDir 'Export-ExactDagboek94.ps1'
$exportSettings = Join-Path $exportDir '.env'
$vatDir = Join-Path $tempFolder 'alleen-btw'
$null = [IO.Directory]::CreateDirectory($vatDir)
$vatProgram = Join-Path $vatDir 'Set-ExactDagboek94Btw.ps1'
[IO.File]::Copy((Join-Path $PSScriptRoot 'Set-ExactDagboek94Btw.ps1'),$vatProgram)
[IO.File]::Copy((Join-Path $PSScriptRoot 'Export-ExactDagboek94.ps1'),$exportProgram)
$planFile = Join-Path $tempFolder 'plan.csv'
$runFile = Join-Path $tempFolder 'uitvoering.csv'
$failedFile = Join-Path $tempFolder 'fout.csv'
$partialFile = Join-Path $tempFolder 'onvolledig.csv'
$emptyFile = Join-Path $tempFolder 'leeg.csv'
$sessionFile = Join-Path $tempFolder 'sessie.csv'
$menuFile = Join-Path $tempFolder 'menu proef.csv'
$originalAppData = $env:LOCALAPPDATA
Push-Location -LiteralPath $tempFolder
try {
    if ($IsWindows) { $env:LOCALAPPDATA = $tempFolder }
    Test-StandardModes
    Reset-Fixture
    $mock.Inventory = $true
    $mock.Current = 20
    $mock.Journals[10].Description = 'loonjournaalposten'
    $mock.Journals[10].AllowVAT = $true
    $mock.Journals.Remove(20)
    $mock.Journals[1001].IsBlocked = $true
    $mock.DeniedDivision = 1003
    $mock.BadJournalPage = 1005
    $mock.Journals[1007].AllowVAT = $null
    [IO.File]::WriteAllLines($exportSettings,@("EXACT_CLIENT_ID=$registration", "EXACT_CLIENT_SECRET=$($mock.Secret)", "EXACT_REDIRECT_URI=$testCallback", 'EXACT_OFFICE_DIVISION=12345'))
    & $exportProgram -CsvPath 'inventaris.csv' 6>$null 3>$null
    $rows = @(Import-Csv -LiteralPath 'inventaris.csv' -Delimiter ';')
    $byCode = @{}
    foreach ($row in $rows) { $byCode[$row.Divisiecode] = $row }
    Assert-Test ($rows.Count -eq $mock.Own.Count -and $rows.Count -gt 5 -and $byCode.Count -eq $rows.Count) 'export van alle zichtbare administraties over meerdere paginas'
    Assert-Test ($byCode['10'].Dagboek94Bestaat -ceq 'Ja' -and $byCode['10'].NaamIsLoonjournaalposten -ceq 'Nee' -and $byCode['10'].BtwIngeschakeld -ceq 'Ja') 'werkelijke btw ook bij afwijkende naam'
    Assert-Test ($byCode['20'].Dagboek94Bestaat -ceq 'Nee' -and $byCode['20'].BtwIngeschakeld -ceq 'N.v.t.') 'ontbrekend dagboek in actieve administratie'
    Assert-Test ($byCode['1001'].NaamIsLoonjournaalposten -ceq 'Ja' -and $byCode['1001'].BtwIngeschakeld -ceq 'Nee') 'correcte naam en btw uit ook bij geblokkeerd dagboek'
    Assert-Test ($byCode['1003'].Dagboek94Bestaat -ceq 'Onbekend' -and $byCode['1003'].Status -match '403' -and $byCode['1005'].Dagboek94Bestaat -ceq 'Onbekend') '403 en ongeldige pagina worden geen afwezig dagboek'
    Assert-Test ($byCode['1007'].BtwIngeschakeld -ceq 'Onbekend' -and $byCode['1009'].Status -ceq 'Gecontroleerd') 'ontbrekend btw-veld is onbekend en verdere divisies worden gelezen'
    $audit = @(Import-Csv -LiteralPath 'inventaris-acties.csv' -Delimiter ';')
    $started = @($audit | Where-Object { $_.Status -eq 'Gestart' -and $_.Methode -in 'GET','PUT','POST','DELETE' })
    Assert-Test ($started.Count -eq $mock.HttpCount -and !@($started | Where-Object { $_.Methode -ne 'GET' -and $_.Onderdeel -notlike 'OAuth/*' }).Count -and !$mock.ConfirmCount -and !$mock.Changes.Count) 'uitsluitend REST-lezen, elke aanroep gelogd'
    $mock.BadSessionDivision = 1003
    $mock.DeniedDivision = 0
    $failed = $false
    try { & $exportProgram -CsvPath 'onderbroken-inventaris.csv' 6>$null 3>$null } catch { $failed = $true }
    $rows = @(Import-Csv -LiteralPath 'onderbroken-inventaris.csv' -Delimiter ';')
    Assert-Test ($failed -and $rows.Count -eq $mock.Own.Count -and $rows[-1].Status -like 'Overgeslagen*' -and $rows[-1].Dagboek94Bestaat -eq 'Onbekend') 'rapport blijft volledig bij sessiefout'
    $mock.BadList = $true
    $failed = $false
    try { & $exportProgram -CsvPath 'ongeldige-lijst.csv' 6>$null } catch { $failed = $true }
    Assert-Test ($failed -and !(Test-Path -LiteralPath 'ongeldige-lijst.csv') -and (Test-Path -LiteralPath 'ongeldige-lijst-acties.csv')) 'ongeldige administratielijst laat alleen het actielog achter'
    $mock.BadList = $false
    $mock.Own.Clear()
    & $exportProgram -CsvPath 'lege-inventaris.csv' 6>$null
    Assert-Test ([IO.File]::ReadAllLines((Join-Path $tempFolder 'lege-inventaris.csv')).Length -eq 1) 'lege lijst geeft een CSV met kopregel'
    [IO.File]::Delete($exportSettings)
    foreach ($case in @('invalid_client','invalid_grant','onvolledig','geen JSON','verbinding')) {
        Reset-Fixture
        $mock.TokenReply = $case
        $message = ''
        try { $null = Invoke-Fixture $true $true $false -CsvPath (Join-Path $tempFolder "oauth-$case.csv") } catch { $message=$_.Exception.Message }
        $log = [IO.File]::ReadAllText((Join-Path $tempFolder "oauth-$case-acties.csv"))
        Assert-Test ($mock.HttpCount -eq 1 -and $message -like 'OAuth/authorization_code*' -and "$message$log" -notmatch 'test-access|test-refresh|fictief') 'tokenfout zonder geheimen'
        $expected = switch ($case) {
            'invalid_client' { 'HTTP 401.*invalid_client' }
            'invalid_grant' { 'HTTP 400.*invalid_grant' }
            'onvolledig' { 'HTTP 200.*JSON-tokenrespons' }
            'geen JSON' { 'HTTP 503' }
            'verbinding' { 'Geen HTTP-antwoord' }
        }
        Assert-Test ($message -match $expected) "veilige diagnose voor $case"
    }
    Reset-Fixture
    $envFixture = Join-Path $tempFolder 'instellingen.env'
    $mock.Secret = 'fictief+$&=%#'
    [IO.File]::WriteAllLines($envFixture,@("exactdev_client_id=$registration","exactdev_client_secret='$($mock.Secret)'","exactdev_redirect_uri=$testCallback",'exactdev_kantoor_administratie_divisiecode=10','exactdev_webhook_secret=ongebruikt'))
    $mock.RefreshOnce=$true
    $report = @(& $program -EnvFile $envFixture -TestDivision 20 -ReferenceUserId $reference -CsvPath (Join-Path $tempFolder 'instellingen.csv') -WarningAction Stop 6>$null)
    $log = @(Import-Csv -LiteralPath (Join-Path $tempFolder 'instellingen-acties.csv') -Delimiter ';')
    Assert-Test ($report.Count -eq 1 -and $report[0].Modus -eq 'Alleen-lezen' -and @($log | Where-Object { $_.Onderdeel -eq 'OAuth/refresh_token' -and $_.HTTP -eq '200' }).Count -eq 1) 'instellingenbestand, refresh en CSV zonder waarschuwingen'
    Assert-Test ([IO.File]::ReadAllText((Join-Path $tempFolder 'instellingen-acties.csv')) -notmatch 'fictief|ongebruikt') 'geen instellingen of sleutels in het actielog'
    [IO.File]::WriteAllLines($envFixture,@("EXACT_CLIENT_ID=$registration","EXACT_CLIENT_SECRET='$($mock.Secret)'","EXACT_REDIRECT_URI=$testCallback",'EXACT_OFFICE_DIVISION=10'))
    $report = @(& $program -EnvFile $envFixture -TestDivision 20 -ReferenceUserId $reference -CsvPath 'neutrale-instellingen.csv' 6>$null)
    Assert-Test ($report.Count -eq 1 -and $report[0].Kantoor -eq 10) 'generieke instellingen en geregistreerde callback'
    [IO.File]::Copy($envFixture,$localSettings)
    $report = @(& $program -TestDivision 20 -ReferenceUserId $reference -CsvPath 'automatische-instellingen.csv' 6>$null)
    Assert-Test ($report.Count -eq 1 -and $report[0].Kantoor -eq 10) 'automatische .env naast het script vanuit een andere werkmap'
    [IO.File]::WriteAllText($localSettings,'EXACT_REDIRECT_URI=http://onbruikbaar.invalid/')
    $report = @(& $program -EnvFile $envFixture -TestDivision 20 -ReferenceUserId $reference -CsvPath 'expliciet-bestand.csv' 6>$null)
    Assert-Test ($report.Count -eq 1) 'expliciet bestand vervangt de lokale .env'
    Reset-Fixture
    foreach ($invalid in @('http://kantoor.example.invalid/cb','https://naam@kantoor.example.invalid/cb','https://kantoor.example.invalid/cb?code=test','https://kantoor.example.invalid/cb#fragment')) {
        $rejected=$false
        try { $null = & $program -RedirectUri $invalid -TestOnly -ReadOnly 6>$null } catch { $rejected=$_.Exception.Message -like '*geregistreerde HTTPS-callback*' }
        Assert-Test ($rejected -and $mock.HttpCount -eq 0) 'ongeldige callback afwijzen voor OAuth'
    }
    [IO.File]::Copy((Join-Path $PSScriptRoot '.env.example'),$localSettings,$true)
    Reset-Fixture
    $mock.XmlDenied='Forbidden - User division is not within division scope. Detail: fictief'
    $message=''
    try { $null = Invoke-Fixture $true $true $false -CsvPath (Join-Path $tempFolder 'xml-403.csv') } catch { $message=$_.Exception.Message }
    $log=[IO.File]::ReadAllText((Join-Path $tempFolder 'xml-403-acties.csv'))
    Assert-Test ($message -match 'HTTP 403.*UserAdministrations.*buiten appmachtiging' -and $message -match 'Nieuwe appregistraties hebben alleen REST-toegang' -and "$message$log" -notmatch 'Detail: fictief' -and !$mock.Reads.Count -and !$mock.Changes.Count) 'XML-weigering met diagnose voor nieuwe registraties, zonder dagboekaanroep of wijzigingen'
    Reset-Fixture
    $mock.XmlDenied='Forbidden'
    $message=''
    try { $null = Invoke-Fixture $true $true $false -CsvPath (Join-Path $tempFolder 'xml-403-onbekend.csv') } catch { $message=$_.Exception.Message }
    Assert-Test ($message -like '*oorzaak niet gespecificeerd*Lezen van administratietoewijzingen via XML*alleen REST-toegang*' -and !$mock.Reads.Count -and !$mock.Changes.Count) 'algemene 403 geeft de XML-beperking zonder een reden aan Exact toe te schrijven'
    foreach ($format in @('tekst-bom','utf16-bytes','ruwe-stream')) {
        Reset-Fixture
        $mock.XmlFormat = $format
        $mock.Names[20] = 'Cliënt Noord'
        $rows = @(Invoke-Fixture $true $true $false -CsvPath (Join-Path $tempFolder "$format.csv"))
        Assert-Test ($rows.Count -eq 1 -and $rows[0].Administratie -ceq 'Cliënt Noord' -and !$mock.Changes.Count) "XML-invoer $format"
    }
    foreach ($format in @('HTML','JSON','leeg antwoord','onleesbare XML','ander XML-document')) {
        Reset-Fixture
        $mock.XmlFormat = $format
        $message = ''
        try { $null = Invoke-Fixture $true $true $false -CsvPath (Join-Path $tempFolder "$format.csv") } catch { $message = $_.Exception.Message }
        $log = [IO.File]::ReadAllText((Join-Path $tempFolder "$format-acties.csv"))
        Assert-Test ($message -like "*GET*XMLDownload*ontvangen: $format*" -and $log -like "*ontvangen: $format*" -and "$message$log" -notlike '*gevoelige-inhoud*' -and !$mock.Reads.Count -and !$mock.Changes.Count) "XML-diagnose $format"
    }
    Reset-Fixture
    $mock.BadUploadResponse = $true
    $null = $mock.Own.Remove(20)
    $message = ''
    try { $null = Invoke-Fixture $false $true $false -CsvPath (Join-Path $tempFolder 'upload-antwoord.csv') } catch { $message = $_.Exception.Message }
    Assert-Test ($message -like '*POST*XMLUpload*JSON*Controleer de toewijzing*' -and ($mock.Changes -join ',') -ceq 'Toegang/20') 'onbevestigde toegangsaanvraag stopt voor het dagboek, zonder POST te herhalen'
    # Zonder parameters: standaardkeuzes, invoercontrole en genummerde referentiegebruiker.
    Reset-Fixture
    foreach ($answer in @('5','','','','ongeldig',$registration.ToString(),'0','10','20',$testCallback,'','0','2')) { $mock.Answers.Enqueue($answer) }
    $report = @(& $program 6>$null)
    Assert-Test ($report.Count -eq 1 -and $report[0].Division -eq 20 -and $report[0].Modus -ceq 'Alleen-lezen' -and $report[0].Referentiegebruiker -eq $reference -and !$mock.ConfirmCount -and !$mock.Changes.Count -and !$mock.Answers.Count) 'standaardmenu, invoercontrole en gebruikerskeuze'

    $settings = @{ClientId=$registration; ClientSecret=$testSecret; RedirectUri=$testCallback; OfficeDivision=10; TestDivision=20; ReferenceUserId=$reference}
    $chooseUser = $settings.Clone()
    $chooseUser.Remove('ReferenceUserId')
    Reset-Fixture
    $mock.Answers.Enqueue("demo-$reference")
    $typed = @(& $program @chooseUser -Menu -TargetDivision 1001 -ReadOnly -CsvPath 'inlognaam.csv' 6>$null)
    Assert-Test ($typed.Count -eq 1 -and $typed[0].Referentiegebruiker -eq $reference -and $typed[0].Toegang -eq 'Aanwezig' -and !$mock.Answers.Count) 'exacte getypte inlognaam bepaalt het bereik en behoudt bestaande toegang'
    foreach ($userChoice in @('onbekend','demo-*')) {
        $failed=$false
        try { $null = & $program @chooseUser -ReferenceUser $userChoice -TargetDivision 20 -ReadOnly:$false 6>$null } catch { $failed=$_.Exception.Message -like '*geen unieke*' }
        Assert-Test ($failed -and !$mock.ConfirmCount -and !$mock.Changes.Count) 'onbekende of gedeeltelijke inlognaam selecteert niemand'
    }
    Reset-Fixture
    $mock.WrongGrantDate=$true
    $failed=$false
    try { $null = & $program @chooseUser -ReferenceUser "demo-$reference" -TargetDivision 1002 -ReadOnly:$false -CsvPath 'einddatum-geweigerd.csv' 6>$null } catch { $failed=$_.Exception.Message -like '*tijdelijke toekenning*' }
    $badGrant = @(Import-Csv 'einddatum-geweigerd.csv' -Delimiter ';')
    Assert-Test ($failed -and $badGrant[0].Status -ceq 'Fout' -and ($mock.Changes -join ',') -ceq 'Toegang/1002' -and !$mock.Reads.Count) 'ontbrekende einddatum na toekenning stopt voor dagboekcontrole en volgende divisies'
    Reset-Fixture
    $mock.Inherited[1002]=$true
    $viaOtherAccess=@(& $program @settings -TargetDivision 1002 -ReadOnly:$false 6>$null)
    Assert-Test (($mock.Changes -join ',') -ceq 'Btw/1002' -and $viaOtherAccess[0].VerloopToegang -eq 'Bestaande toegang behouden' -and !$viaOtherAccess[0].EinddatumToeTeKennenToegang) 'effectieve toegang via REST blijft behouden zonder XML-toewijzing'
    Reset-Fixture
    $mock.OwnEndDates[1001]='2099-12-30'
    $existing=@(& $program @chooseUser -ReferenceUser $reference.ToString() -TargetDivision 1001 -ReadOnly:$false 6>$null)
    Assert-Test (($mock.Changes -join ',') -ceq 'Btw/1001' -and $existing[0].Referentiegebruiker -eq $reference -and $mock.OwnEndDates[1001] -eq '2099-12-30') 'bestaande einddatum behouden bij getypte GUID'
    Reset-Fixture
    $mock.OwnEndDates[1001]='2000-01-01'
    $renewed=@(& $program @settings -TargetDivision 1001 -ReadOnly:$false 6>$null)
    Assert-Test (($mock.Changes -join ',') -ceq 'Toegang/1001,Btw/1001' -and $renewed[0].EinddatumToeTeKennenToegang -ceq $dateNL -and $mock.OwnEndDates[1001] -ceq $dateNL) 'verstreken toegang opnieuw begrensd tot vandaag'
    Reset-Fixture
    $targetFile = Join-Path $tempFolder 'gerichte-run.csv'
    # Alle XML-rijen hebben administratienummer 1. Alleen de technische divisie bepaalt het doel.
    foreach ($answer in @('4','1098','3',$targetFile)) { $mock.Answers.Enqueue($answer) }
    $report = @(& $program @settings -Menu 6>$null)
    Assert-Test ($report.Count -eq 1 -and $report[0].Division -eq 1098 -and ($mock.Changes -join ',') -ceq 'Toegang/1098,Btw/1098') 'gerichte productieschrijfrun op één unieke technische divisie buiten de eerste vijf'
    $targetPlan = @(Import-Csv -LiteralPath $mock.Opened[0] -Delimiter ';')
    Assert-Test ($mock.ConfirmCount -eq 1 -and $targetPlan.Count -eq 1 -and $targetPlan[0].Division -eq 1098 -and $targetPlan[0].Modus -eq 'Dry-run') 'juiste productieplan geopend en bevestigd'
    $auditFile = Join-Path $tempFolder 'gerichte-run-acties.csv'
    $audit = @(Import-Csv -LiteralPath $auditFile -Delimiter ';')
    $requests = @($audit | Where-Object Methode -in 'GET','PUT','POST')
    Assert-Test ($mock.HttpCount -eq @($requests | Where-Object Status -eq 'Gestart').Count -and $requests.Count -eq (2 * $mock.HttpCount)) 'start en resultaat voor iedere netwerkpoging'
    foreach ($pair in ($requests | Group-Object ActieId)) {
        Assert-Test ($pair.Count -eq 2 -and $pair.Group[0].Status -ceq 'Gestart' -and $pair.Group[1].Status -ne 'Gestart') 'koppeling van poging aan resultaat'
    }
    $approval = @($audit | Where-Object Status -eq 'CSV goedgekeurd')
    Assert-Test ($approval.Count -eq 1 -and $approval[0].Onderdeel -eq (Get-FileHash -LiteralPath $mock.Opened[0]).Hash) 'goedkeuring is gekoppeld aan de beoordeelde bestandsinhoud'
    $writes = @($requests | Where-Object { $_.Methode -in 'POST','PUT' -and $_.Onderdeel -notlike 'OAuth/*' -and $_.Status -eq 'Gestart' })
    Assert-Test ($writes.Count -eq 2 -and $audit.IndexOf($approval[0]) -lt $audit.IndexOf($writes[0]) -and @($writes | Where-Object Fase -ne 'Uitvoering').Count -eq 0) 'eerste schrijfactie na de CSV-goedkeuring'
    Assert-Test ([IO.File]::ReadAllText($auditFile) -notmatch 'test-access|test-refresh|test%2Bcode|fictief|Bearer') 'actielog bevat geen OAuth-geheimen'

    foreach ($case in @('onbekende divisie','kantoor','strijdig testbereik','openen mislukt','plan overschreven','nieuw dagboek','andere einddatum','nieuw recht')) {
        Reset-Fixture
        $extra = @{TargetDivision=1001;ReadOnly=$false}
        switch ($case) {
            'onbekende divisie'     { $extra.TargetDivision=9999 }
            'kantoor'              { $extra.TargetDivision=10 }
            'strijdig testbereik'  { $extra.TestOnly=$true }
            'openen mislukt'       { $mock.OpenFails=$true }
            'plan overschreven'    { $mock.AfterReview={ [IO.File]::WriteAllText($mock.Opened[-1],'ander plan') } }
            'nieuw dagboek'        { $mock.AfterReview={ $mock.Journals[1001].ID=[guid]::NewGuid().ToString() } }
            'andere einddatum'     { $extra.TargetDivision=1002; $mock.AfterReview={ $mock.EndDates[1002]='2098-01-01' } }
            'nieuw recht'          { $mock.AfterReview={ $mock.Own.Remove(1001) } }
        }
        $failed=$false
        try { $null = & $program @settings @extra 6>$null } catch { $failed=$true }
        Assert-Test ($failed -and !$mock.Changes.Count) "productieblokkade bij $case"
        if ($case -eq 'openen mislukt') { Assert-Test (!$mock.ConfirmCount) 'geen akkoordvraag wanneer CSV niet opent' }
    }
    Reset-Fixture
    $mock.RetryOnce=$true
    $report = @(& $program @settings -TargetDivision 20 -ReadOnly:$false -CsvPath (Join-Path $tempFolder 'retry.csv') 6>$null)
    Assert-Test ($report.Count -eq 1 -and $report[0].Division -eq 20 -and !$mock.Opened.Count -and $mock.ConfirmCount -eq 1) 'gerichte testschrijfrun'
    $retryLog = @(Import-Csv -LiteralPath (Join-Path $tempFolder 'retry-acties.csv') -Delimiter ';')
    $me = @($retryLog | Where-Object Onderdeel -eq '/api/v1/current/Me')
    Assert-Test (@($me | Where-Object Status -eq 'Gestart').Count -eq 2 -and ($me.HTTP -join ',') -ceq ',429,,200') 'tijdelijke fout en herhaalde leesactie afzonderlijk gelogd'
    Reset-Fixture
    foreach ($answer in @('2','2',$menuFile)) { $mock.Answers.Enqueue($answer) }
    $report = @(& $program @settings -Menu 6>$null)
    $csv = @(Import-Csv -LiteralPath $menuFile -Delimiter ';')
    Assert-Test ($report.Count -eq 5 -and $csv.Count -eq 5 -and $csv[0].Modus -ceq 'Dry-run' -and !$mock.ConfirmCount -and !$mock.Changes.Count) 'menu voor dry-run op vijf met CSV'
    Reset-Fixture
    foreach ($answer in @('3','1','')) { $mock.Answers.Enqueue($answer) }
    $report = @(& $program @settings -Menu 6>$null)
    $generatedMenuFile = (Get-ChildItem -LiteralPath $tempFolder -Filter "btw-94-*-$($report[0].RunId.ToString('N').Substring(0,8)).csv" -File).FullName
    Assert-Test ($report.Count -eq 100 -and !$mock.ConfirmCount -and [IO.File]::Exists($generatedMenuFile)) 'menu voor volledig bereik en voorgestelde CSV-naam'

    Reset-Fixture
    foreach ($answer in @('1','3','')) { $mock.Answers.Enqueue($answer) }
    $report = @(& $program @settings -Menu 6>$null)
    Assert-Test ($mock.ConfirmCount -eq 1 -and ($mock.Changes -join ',') -ceq 'Btw/20' -and $report[0].Modus -ceq 'Uitvoering') 'bevestigde uitvoering via menu'

    foreach ($reply in @('','ikbenbewust','IKBENBEWUST ','ja')) {
        Reset-Fixture
        $mock.ConfirmReply=$reply
        $aborted=$false
        $cancelFile = Join-Path $tempFolder ("afbreken-" + [guid]::NewGuid() + ".csv")
        try { $null = & $program @settings -Menu -TestOnly:$false -ReadOnly:$false -CsvPath $cancelFile 6>$null } catch { $aborted=$_.Exception.Message -like 'Schrijfrun geannuleerd*' }
        Assert-Test ($aborted -and $mock.ConfirmCount -eq 1 -and !$mock.Changes.Count -and $mock.Opened.Count -eq 1 -and @(Import-Csv $cancelFile -Delimiter ';').Count -eq 0) 'afgebroken na beoordeling en vóór schrijven bij onjuiste bevestiging'
    }

    Reset-Fixture
    $mock.Names[1001] = "Cliënt; `"Noord`"`nBV"
    $mock.Names[1003] = '=voorbeeld'
    $mock.EndDates[1002] = '2099-12-31'
    $mock.Journals[1003].AllowVAT = $true
    $mock.Journals[1004].Description = 'Ander dagboek'
    $mock.Journals.Remove(1005)
    $plan = @(Invoke-Fixture $false $false $false -DryRun -CsvPath $planFile)
    $csv = @(Import-Csv -LiteralPath $planFile -Delimiter ';')
    Assert-Test (!$mock.Changes.Count -and $csv.Count -eq 5) 'vijf CSV-planregels zonder wijzigingen'
    Assert-Test (($csv.Division -join ',') -ceq ($plan.Division -join ',')) 'CSV- en schermselectie'
    Assert-Test ($csv[0].Administratie -ceq $mock.Names[1001] -and $csv[2].Administratie -ceq "'=voorbeeld" -and $plan[2].Administratie -ceq '=voorbeeld') 'CSV-codering, aanhalingstekens, regeleinden en formulebescherming'
    Assert-Test (([IO.File]::ReadAllBytes($planFile)[0..2] -join ',') -eq '239,187,191') 'UTF-8 BOM'
    Assert-Test ($csv[0].BtwNa -eq 'False' -and $csv[1].BtwNa -ceq '' -and $csv[1].EinddatumToeTeKennenToegang -ceq $dateNL -and $csv[1].EinddatumReferentietoegang -ceq '2099-12-31') 'btw-eindstand en tijdelijke einddatum onafhankelijk van de bron'
    Assert-Test ($csv[2].GeplandeBtwActie -ceq 'Geen' -and $csv[4].Status -ceq 'Dagboek 94 ontbreekt') 'bestaand vinkje en ontbrekend dagboek'
    $original = [IO.File]::ReadAllText($planFile)
    $failed = $false
    try { $null=Invoke-Fixture $false $false $false -CsvPath $planFile } catch { $failed=$true }
    Assert-Test ($failed -and !$mock.Changes.Count -and [IO.File]::ReadAllText($planFile) -ceq $original) 'bestaand rapport blijft intact en uitvoering stopt vóór verwerking'

    $run = @(Invoke-Fixture $false $false $false -CsvPath $runFile)
    $liveCsv = @(Import-Csv -LiteralPath $runFile -Delimiter ';')
    Assert-Test (($mock.Changes -join ',') -ceq 'Btw/1001,Toegang/1002,Btw/1002,Toegang/1004') 'werkelijke acties na hetzelfde plan'
    Assert-Test ($liveCsv.Count -eq $plan.Count -and $liveCsv[0].BtwNa -eq 'True' -and $liveCsv[0].Status -ceq $run[0].Status) 'uitvoeringsrapport'
    Assert-Test ($csv[1].GeplandeBtwActie -ceq $csv[3].GeplandeBtwActie -and $liveCsv[1].GeplandeBtwActie -ceq 'Aanzetten' -and $liveCsv[3].GeplandeBtwActie -ceq 'Geen') 'voorwaardelijke btw-acties na toekenning'

    Reset-Fixture
    $mock.Journals[1003].IsBlocked=$true
    $failed=$false
    try { $null=Invoke-Fixture $false $false $false -DryRun -CsvPath $partialFile } catch { $failed=$true }
    $csv = @(Import-Csv -LiteralPath $partialFile -Delimiter ';')
    Assert-Test ($failed -and $csv.Count -eq 5 -and $csv[2].Status -ceq 'Fout' -and $csv[2].Fout -and !$mock.Changes.Count) 'dry-run rapporteert alle divisies en meldt onvolledige controle'
    $failed=$false
    try { $null=Invoke-Fixture $false $false $false -CsvPath $failedFile } catch { $failed=$true }
    $csv = @(Import-Csv -LiteralPath $failedFile -Delimiter ';')
    $failedPlan = @(Import-Csv -LiteralPath (Join-Path $tempFolder 'fout-dry-run.csv') -Delimiter ';')
    Assert-Test ($failed -and !$csv.Count -and !$mock.Changes.Count -and !$mock.Opened.Count -and !$mock.ConfirmCount -and $failedPlan[2].Status -ceq 'Fout') 'onvolledig productieplan blokkeert alle schrijfacties'

    Reset-Fixture
    $mock.BadSessionDivision=1003
    $failed=$false
    try { $null=Invoke-Fixture $false $false $false -DryRun -CsvPath $sessionFile } catch { $failed=$true }
    $csv = @(Import-Csv -LiteralPath $sessionFile -Delimiter ';')
    Assert-Test ($failed -and $csv.Count -eq 3 -and $csv[2].Fout -match '401' -and !$mock.Changes.Count) 'dry-run stopt bij verlopen sessie en bewaart de gerapporteerde rijen'

    Reset-Fixture
    $mock.Drift=$true
    $failed=$false
    try { $null=Invoke-Fixture $false $true $true -DryRun } catch { $failed=$true }
    Assert-Test ($failed -and !$mock.Changes.Count -and $mock.Reads.Count -eq 2) 'dry-run detecteert hernoemen tijdens de tweede dagboekcontrole'

    Reset-Fixture
    $mock.Divisions=@(10,20)
    $empty=@(Invoke-Fixture $true $false $true -CsvPath $emptyFile)
    $lines=[IO.File]::ReadAllLines($emptyFile)
    Assert-Test ($empty.Count -eq 0 -and $lines.Length -eq 1 -and $lines[0] -match '"GeplandeBtwActie"') 'lege selectie heeft een CSV-kopregel'
    Test-CsvVat
    Test-InventoryWorklist
    Test-PastedCommands
    if ($IsWindows) { Test-SessionCache }
} finally {
    if ($IsWindows) {
        $env:LOCALAPPDATA = $originalAppData
        $cacheFolder = Join-Path $tempFolder 'ExactOnlineScripts/Sessies'
        if ([IO.Directory]::Exists($cacheFolder)) {
            [IO.File]::Delete((Join-Path $cacheFolder "$registration.token"))
            [IO.Directory]::Delete($cacheFolder)
            [IO.Directory]::Delete((Join-Path $tempFolder 'ExactOnlineScripts'))
        }
    }
    Pop-Location
    if ($envFixture) { [IO.File]::Delete($envFixture) }
    [IO.File]::Delete($localSettings)
    [IO.File]::Delete($program)
    [IO.File]::Delete($exportProgram)
    [IO.File]::Delete($exportSettings)
    [IO.Directory]::Delete($exportDir)
    [IO.File]::Delete($vatProgram)
    [IO.Directory]::Delete($vatDir)
    [IO.Directory]::Delete($scriptDir)
    foreach ($file in [IO.Directory]::EnumerateFiles($tempFolder,'*.csv')) { [IO.File]::Delete($file) }
    [IO.Directory]::Delete($tempFolder)
}
Write-Host 'Geslaagd: gerichte runs op divisie, actielogs, CSV-beoordeling, keuzemenu, zestien moduscombinaties, 100 fictieve klantadministraties, herhaalruns en foutgevallen.'
if ($IsWindows) { Write-Host 'Ook geslaagd: versleutelde aanmelding, hergebruik, tokenrotatie, gelijktijdige runs en herstel.' }
