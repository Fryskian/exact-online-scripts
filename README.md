# Exact Online loonjournaal

## Rechtstreeks plakken in PowerShell

Open hieronder het gewenste PowerShell-bestand op GitHub. Klik boven de code op **Copy raw file** (het kopieerpictogram naast **Raw**). Plak de code in PowerShell 7.2 of hoger in de map met je werklijst en druk op Enter. Het menu opent vanzelf. Een eventuele `.env` wordt uit de huidige map gelezen. Ontbrekende appgegevens kun je in het venster invullen.

1. **Inventariseren.** Kies **1. Divisies uit een CSV-werklijst** en geef het pad naar je bestaande CSV. Kies **Opnieuw inloggen bij Exact** als de opgeslagen aanmelding van de vorige gebruiker is. PowerShell toont het pad naar de resultaat-CSV. [Inventarisatie-plakken.ps1](plakken/Inventarisatie-plakken.ps1)
2. **Btw aanzetten.** Geef het pad naar de resultaat-CSV. Kies het bereik (eerste vijf, alle divisies of één divisie) en daarna alleen dry-run of uitvoeren. Bij uitvoeren opent eerst het dry-runrapport. Controleer het en typ `IKBENBEWUST` om de geplande wijzigingen vrij te geven. [Btw-wijzigen-plakken.ps1](plakken/Btw-wijzigen-plakken.ps1)

## Btw aanzetten op zeven volledige dagboeknamen

Plak de PowerShell-code en kies een `.xlsx` of een puntkomma-CSV. In de eerste rij staat de kop `Divisiecode`. Bij meerdere zichtbare werkbladen kies je er één. Het script leest alle gegevensrijen op het gekozen blad, ook verborgen of weggefilterde rijen. Gebruik vaste divisiecodes. Dubbele divisies tellen één keer. [Btw-loondagboeken.ps1](plakken/Btw-loondagboeken.ps1)

Vul de eigen kantoortoevoeging in. Het script zoekt in Exact naar `Loonjournaalposten`, `Loonjournaalpost`, `Loonjournaal`, `Loonjournaalposten Exact`, `Loonjournaalposten loket.nl`, `Loonjournaalposten <kantoortoevoeging>` en `Salaris memoriaal`. De volledige naam moet overeenkomen, inclusief hoofdletters en spaties. Alle dagboekcodes komen in aanmerking, ook 94. Als een administratie meerdere passende dagboeken bevat, krijgt elk een eigen regel.

Kies maximaal vijf divisies, de hele lijst of één divisie. Alleen ongeblokkeerde memoriaaldagboeken van type 90 met btw uit krijgen de actie **Aanzetten**. Voor een schrijfrun opent eerst de dry-run-CSV met divisiecode, dagboekcode, naam en Exact-ID. Controleer het rapport en typ `IKBENBEWUST`. Bij uitvoering controleert het script elk goedgekeurd dagboek opnieuw op divisie, ID, code, naam, type, blokkering en btw-stand. Het leest de wijziging terug en schrijft de uitkomst en de API-acties naar CSV.

## Zoek loondagboeken met een andere code dan 94

Plak dit zelfstandige script in PowerShell en kies je CSV-werklijst of alle zichtbare administraties. Het leest de dagboeken via REST. Elke naam met `loon` of `salaris` telt mee, ongeacht hoofdletters en ongeacht de plaats in de naam. Zo vind je bijvoorbeeld `Overlopende loonkosten` en `SALARISBOEKINGEN`. Code `94` wordt overgeslagen. [Zoek-Loondagboeken.ps1](plakken/Zoek-Loondagboeken.ps1)

In de Excel-CSV `loondagboeken-….csv` staat één rij per gevonden dagboek, met divisiecode, administratie, dagboekcode, naam en actuele btw-stand. Filter op **Status = Gevonden** voor de treffers. **Geen treffer** betekent dat de hele administratie is gecontroleerd. **Onbekend** betekent dat de controle onvolledig was, bijvoorbeeld bij HTTP 403. Eerder gelezen treffers blijven zichtbaar. De aanroepen staan in een afzonderlijk actielog. Het script wijzigt niets in Exact.

## Inventariseer dagboek 94 in alle zichtbare administraties

Voor de inventarisatie heb je alleen `Export-ExactDagboek94.ps1` nodig. Sla het bestand op in een eigen map of pak de release-ZIP uit. Open PowerShell 7.2 of hoger in die map en start de export.

```powershell
.\Export-ExactDagboek94.ps1
```

Meld je de eerste keer aan als de Exact-gebruiker van wie je de administraties wilt zien. Het script vraagt om de ontbrekende appgegevens. Plak na het inloggen de volledige terugkeer-URL in de afgeschermde prompt. Op Windows kun je de aanmelding bewaren. Bij je volgende export volstaat dan Enter bij de getoonde gebruiker. Je kunt je appgegevens in de meegeleverde lege `.env` naast het script zetten. Met `-CsvPath` kies je zelf een nieuwe bestandsnaam.

De export gebruikt uitsluitend de REST-API voor de administraties en dagboeken en werkt ook met nieuwe appregistraties. Na `current/Me` leest het script alle pagina’s van `system/Divisions` en per divisie `financial/Journals` voor code 94. Exact bepaalt het zichtbare bereik op basis van de aangemelde gebruiker en de appmachtiging. Het kantoor en de testadministratie tellen mee als ze zichtbaar zijn. [Exact over OAuth en administraties](https://support.exactonline.com/community/s/article/All-All-DNO-Content-oauth-eol-oauth-devstep2?language=en_GB)

Het script toont het pad naar een puntkomma-CSV voor Excel (UTF-8 met BOM) en een afzonderlijk actielog. Elke administratie krijgt één rij met de technische divisiecode, administratienaam, aanwezigheid van dagboek 94, werkelijke dagboeknaam, exacte vergelijking met `Loonjournaalposten`, btw-stand, dagboek-ID en controlestatus. Bij een afwijkende naam staat er wél de werkelijke btw-stand. Bij een ontbrekend dagboek zijn naamcontrole en btw `N.v.t.`. Bij een leesfout is de uitkomst `Onbekend` en staat de reden in `Status`. De export wijzigt geen rechten of dagboeken.

Bij een fout tijdens het aanmelden of het ophalen van de administratielijst blijft alleen het actielog over. De resultaat-CSV wordt aangemaakt zodra alle pagina’s van de administratielijst zijn gelezen.

## Dezelfde werklijst gebruiken met een ander Exact-account

Gebruik de eerdere inventarisatie-CSV als werklijst. Open PowerShell 7.2 of hoger in de map met beide scripts. Kies bij een opgeslagen aanmelding van de vorige gebruiker **2. Opnieuw inloggen bij Exact** en meld je aan met het account dat de dagboeken mag lezen en wijzigen.

```powershell
# Lees dagboek 94 opnieuw voor uitsluitend de divisiecodes uit de eerdere CSV
.\Export-ExactDagboek94.ps1 -InputCsv .\werklijst.csv -CsvPath .\herinventarisatie.csv

# Open en beoordeel het wijzigingsplan voor maximaal vijf divisies
.\Set-ExactDagboek94Btw.ps1 -InputCsv .\herinventarisatie.csv -Pilot -Uitvoeren

# Verwerk dezelfde werklijst volledig, met een nieuw wijzigingsplan
.\Set-ExactDagboek94Btw.ps1 -InputCsv .\herinventarisatie.csv -FullRun -Uitvoeren
```

Met `-Menu` kun je het invoerbestand interactief kiezen. In de werklijst is alleen `Divisiecode` verplicht. Gebruik de puntkomma-CSV uit de eerdere export of een CSV met alleen deze kolom. Ook een rij met een eerdere HTTP 403 wordt opnieuw gelezen. De kolom `Administratie` wordt overgenomen uit de werklijst als die aanwezig is. Het script bepaalt de dagboeknaam en de btw-stand opnieuw in Exact. Dubbele divisiecodes tellen één keer. Voor een kleinere selectie sla je de gewenste rijen op in een aparte CSV. Excel-filters verbergen rijen alleen op het scherm.

Beide scripts werken hier via REST met de bestaande rechten van de aangemelde gebruiker. Controleer bij een aanhoudende 403 op één divisie of je met dit account het dagboek in Exact kunt openen en of de app voor die administratie is gemachtigd.

## Btw aanzetten voor de divisies in een CSV

Download het zelfstandige `Set-ExactDagboek94Btw.ps1`. Het gebruikt dezelfde appinstellingen en opgeslagen aanmelding als het inventarisatiescript. Start het zonder parameters om het bestand, het bereik en de actie te kiezen. De standaardkeuze is een dry-run voor de eerste vijf unieke divisiecodes in bestandsvolgorde.

```powershell
# Leesproef voor alle divisiecodes in het bestand
.\Set-ExactDagboek94Btw.ps1 -InputCsv .\inventaris.csv -FullRun -DryRun

# Een eerste schrijfrun met maximaal vijf divisies
.\Set-ExactDagboek94Btw.ps1 -InputCsv .\inventaris.csv -Pilot -Uitvoeren

# Eén divisie opnieuw controleren, bijvoorbeeld bij een eerdere 403
.\Set-ExactDagboek94Btw.ps1 -InputCsv .\inventaris.csv -TargetDivision 1001 -DryRun
```

Gebruik de inventarisatie-CSV of een puntkomma-CSV met alleen de kolom `Divisiecode`. Voor een subset sla je de gewenste rijen op in een apart bestand. Het script leest ook rijen die in Excel door een filter verborgen zijn. Dubbele codes tellen één keer. Een ongeldige code breekt de run vóór het aanmelden af. Met `-FullRun -Uitvoeren` selecteer je alle unieke codes in het bestand.

Het script bepaalt de dagboek-ID, naam en btw-stand opnieuw in Exact. Alleen een ongeblokkeerd memoriaaldagboek (type 90) met exact code `94`, naam `Loonjournaalposten` en btw uit krijgt de geplande actie `Aanzetten`. Bij HTTP 403 blijft de btw-stand onbekend. Die divisie krijgt een eigen rapportregel en wordt overgeslagen. Het script gebruikt je bestaande toegang.

Elke run maakt een `*-dry-run.csv` en een `*-acties.csv`. Bij een schrijfrun met geplande wijzigingen opent het script het dry-runrapport. Controleer het en typ `IKBENBEWUST` in PowerShell. Het script leest vervolgens hetzelfde dagboek opnieuw, stuurt alleen `AllowVAT=true` en leest de stand terug. Als Exact een ETag meestuurt, gebruikt het script die bij het schrijven. Een verbindingsfout bij het schrijven of een onbevestigde teruglezing onderbreekt de uitvoering. Het uitvoeringsrapport geeft per divisie de uitkomst. Met `-RapportPad` kies je een nieuwe naam voor dat rapport.

## Eerdere workflow voor tijdelijke toegang en btw-wijzigingen

Controleer in meerdere Exact Online-administraties of btw is toegestaan op memoriaaldagboek **94 – Loonjournaalposten**. Het PowerShell-script kan het vinkje aanzetten als code en naam exact overeenkomen, het dagboek ongeblokkeerd is en btw nog uitstaat.

**Compatibiliteit met nieuwe apps.** Exact bevestigde op 2 december 2026 dat nieuwe appregistraties uitsluitend de REST-API kunnen gebruiken. Het oudere script `Invoke-ExactLoonjournaal.ps1` heeft in de modus voor tijdelijke toegang voor de selectie van administraties én voor tijdelijke toegang het XML-onderwerp `UserAdministrations` nodig. Een alleen-lezen run in die modus stopt met een nieuwe app bij de gebruikerskeuze. Voor de REST-inventarisatie hierboven volstaat een nieuwe registratie. Bestaande XML-koppelingen worden vanaf 2027 gefaseerd afgebouwd. [Mededeling van Exact](https://status.exact.com/incidents/k57dpy7yjhkj)

## Probeer de lokale zelftest

Gebruik PowerShell 7.2 of hoger. De zelftest voert het script uit met fictieve HTTP-antwoorden voor onder meer honderd klantadministraties. Je hebt hiervoor geen Exact-account nodig.

```powershell
pwsh -NoProfile -File ./Test-ExactLoonjournaal.ps1
```

## Verbind met Exact Online Nederland

1. Voor een live run is een bestaande interne app met werkende XML-toegang nodig. Gebruik de Client ID en het client secret van de app die voor deze koppeling is bedoeld. Een nieuwe registratie is geschikt voor REST-integraties. [Exact Online Developer](https://www.exact.com/nl/app-store/developer)
2. Registreer een HTTPS-callback op een domein dat je beheert. Het script gebruikt de standaard HTTPS-poort en verwacht een URL zonder query of fragment. Een eigen pad dat een 404 geeft werkt als de volledige terugkeer-URL in de adresbalk blijft staan. De website ontvangt de eenmalige OAuth-code in de querystring. Houd die buiten toegangslogs en analytics. [Exact over OAuth-toestemming](https://support.exactonline.com/community/s/article/All-All-DNO-Content-oauth-eol-oauth-devstep2?language=en_GB)
3. Gebruik een uitvoerende gebruiker die administratietoegang en dagboeken mag bekijken. Een schrijfrun vereist ook de bevoegdheid om eigen administratietoegang toe te kennen en dagboeken te onderhouden. Geef de app toegang tot de gekozen administraties en waar nodig de datascope **Financial generalledgers**. [Exact over dagboeken](https://start.exactonline.nl/docs/HlpRestAPIResourcesDetails.aspx?name=financialJournals)
4. Open je kantooradministratie in Exact. De technische divisiecode staat in de URL achter `_Division_=`. Kies daarnaast een aparte testadministratie. Gebruik voor alle selectie de technische divisiecode.

## Start een alleen-lezen proef

```powershell
.\Invoke-ExactLoonjournaal.ps1 -Menu -ReadOnly -TestOnly
```

PowerShell vraagt de ontbrekende appgegevens en divisiecodes. Meld je in de browser aan als de uitvoerende gebruiker. Kopieer de volledige terugkeer-URL uit de adresbalk en plak die in de afgeschermde prompt. Kies vervolgens de **referentiegebruiker** met diens exacte Exact-inlognaam, UserID of via de getoonde lijst. Zijn of haar administraties bepalen het bereik.

De release-ZIP bevat een lege `.env`. Bij een Git-clone kun je `.env.example` naast het script kopiëren naar `.env`. Het script zoekt daar automatisch, ook als je vanuit een andere werkmap start. Vul de waarden in die je wilt bewaren. Bij een lege `EXACT_REDIRECT_URI` vraagt PowerShell naar de callback-URL van jouw app. Een leeg `EXACT_CLIENT_SECRET` wordt afgeschermd opgevraagd.

```dotenv
EXACT_CLIENT_ID=<client-id>
EXACT_REDIRECT_URI=https://kantoor.example.invalid/exact-oauth-callback
EXACT_OFFICE_DIVISION=<technische-divisiecode-kantoor>
```

```powershell
.\Invoke-ExactLoonjournaal.ps1 -Menu
```

Met `-EnvFile` kies je eventueel een ander bestand voor een tweede omgeving. Dat vervangt de automatische bestandskeuze. Expliciete parameters zoals `-RedirectUri` hebben voorrang op bestandswaarden.

## Je Exact-aanmelding opnieuw gebruiken

Beide scripts delen op Windows één opgeslagen aanmelding per Client ID. Kies bij de eerste start **1. Inloggen en de aanmelding op deze pc bewaren** of **2. Alleen voor deze run inloggen**. Op andere besturingssystemen geldt de aanmelding alleen voor de huidige run.

Bij de volgende start toont het script de opgeslagen Exact-gebruiker en de laatst gelezen divisie. Druk op **Enter** om daarmee door te gaan. Kies **2. Opnieuw inloggen bij Exact** als je van gebruiker wilt wisselen. Een geslaagde nieuwe aanmelding vervangt die van de vorige gebruiker voor dezelfde Client ID. Afzonderlijke appregistraties voor demo en productie hebben elk hun eigen bestand.

Zolang het toegangstoken geldig is, gebruikt het script dit direct. Daarna vraagt het met het refresh-token een nieuw tokenpaar aan en slaat het dat meteen op, ook tijdens een lange run. Als Exact het refresh-token afwijst bij het starten, kun je opnieuw inloggen of stoppen. Vul de Client ID en het client secret in de lokale `.env` in als je die niet handmatig wilt opgeven. [Exact over het vernieuwen van tokens](https://support.exactonline.com/community/s/article/All-All-DNO-Content-oauth-eol-oauth-devstep4?language=en_GB)

Het bestand staat in `%LOCALAPPDATA%\ExactOnlineScripts\Sessies\<client-id>.token`. Windows versleutelt de inhoud voor je eigen Windows-account op deze pc. Sluit beide scripts en verwijder dit bestand om de aanmelding lokaal te vergeten. [Microsoft over Windows-tokenversleuteling in PowerShell](https://learn.microsoft.com/powershell/module/microsoft.powershell.security/convertto-securestring)

## Bereik en wijzigingen

| Keuze | Werking |
|---|---|
| Alleen lezen | Leest toegangsrechten en bereikbare dagboeken. Bij ontbrekende toegang blijft de btw-stand onbekend. |
| Dry-run | Maakt een CSV met geplande acties per divisie. Als toegang ontbreekt, is een mogelijke btw-wijziging voorwaardelijk. |
| Uitvoeren | Controleert de actuele toewijzingen en vraagt om `IKBENBEWUST`. Bij productie wordt eerst het nieuwe dry-runrapport opgeslagen en geopend. De bevestiging geldt voor dat plan. |
| Test, pilot of volledig | Kies één testdivisie, de eerste vijf geselecteerde klantdivisies of alle geselecteerde klantdivisies. Kantoor en testdivisie vallen buiten de productiecollectie. |
| Gerichte run | Met `-TargetDivision` selecteer je één technische divisie binnen de rechten van de referentiegebruiker. |

Het script haalt administratietoewijzingen op via de XML-API en het dagboek via de REST-API. Bij ontbrekende eigen toegang vraagt een schrijfrun toegang aan tot en met de huidige Nederlandse kalenderdag. Vóór de dagboekactie moet Exact de gevraagde einddatum teruggeven. Een bestaand toegangsrecht behoudt zijn looptijd. Het script controleert de dagboekidentiteit opnieuw vóór het schrijven en leest de btw-stand na afloop terug.

Elke run maakt een resultaat-CSV en een apart actielog. Bewaar deze lokaal. Ze kunnen administratienamen, divisiecodes en gebruikers-ID's bevatten. Bij een fout na een toegangsaanvraag laat het actielog zien voor welke divisie en einddatum een toewijzing is aangevraagd.

Bij een XML-leesfout geeft het actielog de methode, het XML-onderwerp, de HTTP-status en het herkende antwoordformaat. Een mislukte `GET` betreft het lezen van de administratietoewijzingen. Bij een onleesbaar antwoord op een `POST` kan de toegangsaanvraag al verwerkt zijn. Controleer in dat geval de eigen toewijzing en einddatum in Exact vóór een nieuwe schrijfrun.

## Teststatus

De zelftest bestrijkt selectie, bevestiging, logging, tijdelijke toegang en foutafhandeling. Een volledige live proef van tijdelijke toegang, btw-wijziging en het latere verlopen van de toegang staat nog open. Valideer deze stappen in een eigen testadministratie vóór productiegebruik.

## Een release maken

Zet het nieuwe versienummer in `VERSION`, bijvoorbeeld `0.1.0-beta.2`, en commit de wijziging op `main`. GitHub Actions draait de Windows-zelftest, bouwt de ZIP en controleert de SHA-256 bij het uploaden. Na een geslaagde controle publiceert GitHub de versie met een tag zoals `v0.1.0-beta.2`. Een versienummer met een achtervoegsel zoals `-beta.2` verschijnt als prerelease.

Bij een bouwfout probeert een correctie op het bouwscript of de releaseworkflow de openstaande versie opnieuw te publiceren. Een gepubliceerde release houdt haar oorspronkelijke ZIP.

Je kunt dezelfde ZIP lokaal bouwen vanuit de projectmap:

```powershell
.\New-ReleaseArchive.ps1 -Version ((Get-Content -LiteralPath VERSION -Raw).Trim())
```

De meegeleverde `.env` komt uit het lege sjabloon. Bewaar bij het installeren van een volgende release je lokale instellingen.
