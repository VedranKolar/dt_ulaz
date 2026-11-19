<#
dt_mail_izvjestaji.ps1 - preuzima najnovije SkyTrack izvjestaje iz poste u mapu DT_ulaz.

  powershell -ExecutionPolicy Bypass -File skripte\dt_mail_izvjestaji.ps1            # preuzmi sto je novije
  powershell -ExecutionPolicy Bypass -File skripte\dt_mail_izvjestaji.ps1 -Proba     # samo pokazi, nista ne spremaj
  powershell -ExecutionPolicy Bypass -File skripte\dt_mail_izvjestaji.ps1 -Dana 30   # gledaj 30 dana unatrag

Sto radi:
  - cita poruke posiljatelja evidencija@digitalni-tahograf.hr (sve mape) preko Microsoft Graph-a
  - server odreduje po oznaci poruke (Message-ID zavrsava na @DTD1 = S1, @DTD2 = S2)
  - za svaki izvjestaj i server uzima NAJNOVIJU poruku; ako je novija od datoteke u mapi,
    privitak sprema pod stalnim nazivom (npr. Pregled_postavki_vozilaS1.xlsx)
  - prethodna verzija ide u arhiva\ (cuva se samo jedna, zadnja prethodna)
  - datoteka dobiva vrijeme primitka poruke, pa se isti mail ne preuzima dvaput

Prijava: prvi put se otvara Microsoftova stranica za prijavu s kodom. Prijava se pamti
(sifrirano za ovog Windows korisnika) u %LOCALAPPDATA%\DT_ulaz\mail_token.txt, izvan OneDrivea.
Skripta samo cita postu (dozvola Mail.Read); nista ne salje, ne brise i ne oznacava.

Napomena: izvorni kod je namjerno bez hrvatskih znakova (Windows PowerShell 5.1 ih krivo cita).
#>
[CmdletBinding()]
param(
    [string]$Mapa = '',
    [int]$Dana = 14,
    [switch]$Proba
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Posiljatelj = 'evidencija@digitalni-tahograf.hr'
$ClientId    = '14d82eec-204b-4c2f-b7e8-296a70dab67e'   # Microsoft Graph Command Line Tools (javni klijent)
$Prijava     = 'https://login.microsoftonline.com/organizations/oauth2/v2.0'
$Scope       = 'https://graph.microsoft.com/Mail.Read offline_access'
$TokenDat    = Join-Path $env:LOCALAPPDATA 'DT_ulaz\mail_token.txt'
$Graph       = 'https://graph.microsoft.com/v1.0'

$sh = [char]0x161   # s s kvacicom
$ch = [char]0x10D   # c s kvacicom

# Predmet poruke (pocetak) -> stalni naziv datoteke; {0} = broj servera
$Izvjestaji = @(
    @{ Uzorak = '^Pregled postavki vozila';                       Naziv = 'Pregled_postavki_vozilaS{0}.xlsx' },
    @{ Uzorak = '^Pregled automatskog izvje.{1,2}tavanja';        Naziv = "Pregled_automatskog_izvje${sh}tavanjaS{0}.xlsx" },
    @{ Uzorak = '^Pregled svojstava voza.{1,2}a';                 Naziv = "Pregled_svojstava_voza${ch}aS{0}.xlsx" },
    @{ Uzorak = '^Gre.{1,2}ke preuzimanja tahograf podataka';     Naziv = 'Greske_preuzimanja_tahograf_podatakaS{0}.xlsx' },
    @{ Uzorak = '^Izvje.{1,2}taj vozila prema tahografu';         Naziv = 'Izvjestaj_vozila_prema_tahografu_S{0}.xlsx' },
    @{ Uzorak = '^Pregled stanja preuzimanja tahograf podataka';  Naziv = 'Pregled_stanja_preuzimanja_tahograf_podatakaS{0}.xlsx' },
    @{ Uzorak = '^Trenutni status SCP konekcija';                 Naziv = 'Trenutni_status_SCP_konekcija_S{0}.xlsx' }
)

function Procitaj-Gresku($err) {
    try { return ($err.ErrorDetails.Message | ConvertFrom-Json) } catch { return $null }
}

function Spremi-Token([string]$rt) {
    $dir = Split-Path -Parent $TokenDat
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
    ConvertTo-SecureString $rt -AsPlainText -Force | ConvertFrom-SecureString | Set-Content -Path $TokenDat -Encoding ascii
}

function Ucitaj-Token {
    if (-not (Test-Path $TokenDat)) { return $null }
    try {
        $ss = (Get-Content $TokenDat -Raw).Trim() | ConvertTo-SecureString
        return (New-Object System.Net.NetworkCredential('', $ss)).Password
    } catch { return $null }
}

function Dohvati-Pristup {
    $rt = Ucitaj-Token
    if ($rt) {
        try {
            $t = Invoke-RestMethod -Method Post -Uri "$Prijava/token" -Body @{
                client_id = $ClientId; grant_type = 'refresh_token'; refresh_token = $rt; scope = $Scope }
            if ($t.refresh_token) { Spremi-Token $t.refresh_token }
            return $t.access_token
        } catch {
            Write-Host 'Spremljena prijava vise ne vrijedi - potrebna je nova prijava.'
        }
    }
    $dc = Invoke-RestMethod -Method Post -Uri "$Prijava/devicecode" -Body @{ client_id = $ClientId; scope = $Scope }
    Write-Host ''
    Write-Host "PRIJAVA: otvorite $($dc.verification_uri) i upisite kod:  $($dc.user_code)"
    try { Set-Clipboard -Value $dc.user_code; Write-Host '(kod je kopiran u meduspremnik - zalijepite ga s Ctrl+V)' } catch {}
    try { Start-Process $dc.verification_uri } catch {}
    Write-Host 'Cekam da dovrsite prijavu...'
    $kraj = (Get-Date).AddSeconds([Math]::Min([int]$dc.expires_in, 540))
    $cek = [int]$dc.interval; if ($cek -lt 5) { $cek = 5 }
    while ((Get-Date) -lt $kraj) {
        Start-Sleep -Seconds $cek
        try {
            $t = Invoke-RestMethod -Method Post -Uri "$Prijava/token" -Body @{
                client_id = $ClientId; grant_type = 'urn:ietf:params:oauth:grant-type:device_code'; device_code = $dc.device_code }
            if ($t.refresh_token) { Spremi-Token $t.refresh_token }
            Write-Host 'Prijava uspjela.'
            return $t.access_token
        } catch {
            $g = Procitaj-Gresku $_
            if ($g -and $g.error -eq 'authorization_pending') { continue }
            if ($g -and $g.error -eq 'slow_down') { $cek += 5; continue }
            if ($g) { throw "Prijava nije uspjela: $($g.error) - $($g.error_description)" }
            throw
        }
    }
    throw 'Prijava nije dovrsena na vrijeme. Pokrenite skriptu ponovno.'
}

function U-Lokalno($v) {
    if ($v -is [datetime]) { return $v.ToLocalTime() }
    $st = [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal
    return [datetime]::Parse([string]$v, [Globalization.CultureInfo]::InvariantCulture, $st).ToLocalTime()
}

# ---------------------------------------------------------------------------
if (-not $Mapa) { $Mapa = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path) }   # mapa iznad skripte\
if (-not (Test-Path $Mapa)) { throw "Mapa ne postoji: $Mapa" }
Write-Host "Mapa: $Mapa"
Write-Host "Gledam postu zadnjih $Dana dana, posiljatelj $Posiljatelj"

$token = Dohvati-Pristup
$zag = @{ Authorization = "Bearer $token" }

$od = (Get-Date).ToUniversalTime().AddDays(-$Dana).ToString('yyyy-MM-ddTHH:mm:ssZ')
$filter = "receivedDateTime ge $od and from/emailAddress/address eq '$Posiljatelj'"
$uri = "$Graph/me/messages?`$select=id,subject,receivedDateTime,internetMessageId,hasAttachments" +
       "&`$orderby=receivedDateTime desc&`$top=100&`$filter=" + [uri]::EscapeDataString($filter)

$poruke = @()
while ($uri) {
    $r = Invoke-RestMethod -Uri $uri -Headers $zag
    $poruke += $r.value
    $uri = $r.'@odata.nextLink'
}
Write-Host "Poruka u razdoblju: $($poruke.Count)"

# najnovija poruka po (izvjestaj, server); popis je vec poredan od najnovije
$najnovije = [ordered]@{}
$bezServera = 0
foreach ($p in $poruke) {
    if (-not $p.hasAttachments) { continue }
    $def = $Izvjestaji | Where-Object { $p.subject -match $_.Uzorak } | Select-Object -First 1
    if (-not $def) { continue }
    if ($p.internetMessageId -notmatch '@DTD([12])>?\s*$') { $bezServera++; continue }
    $naziv = $def.Naziv -f $Matches[1]
    if (-not $najnovije.Contains($naziv)) {
        $najnovije[$naziv] = [pscustomobject]@{ Id = $p.id; Predmet = $p.subject; Primljeno = (U-Lokalno $p.receivedDateTime) }
    }
}
if ($bezServera) { Write-Host "Upozorenje: $bezServera poruka bez oznake servera (DTD1/DTD2) - preskoceno." }

$rez = @()
foreach ($naziv in ($najnovije.Keys | Sort-Object)) {
    $p = $najnovije[$naziv]
    $cilj = Join-Path $Mapa $naziv
    $lok = $null
    if (Test-Path $cilj) { $lok = (Get-Item $cilj).LastWriteTime }
    $red = [pscustomobject]@{ Datoteka = $naziv; 'U mapi' = $(if ($lok) { $lok.ToString('dd.MM. HH:mm') } else { '-' });
                              'Na mailu' = $p.Primljeno.ToString('dd.MM. HH:mm'); Status = '' }

    if ($lok -and $lok -ge $p.Primljeno.AddSeconds(-2)) { $red.Status = 'aktualno'; $rez += $red; continue }
    if ($Proba) { $red.Status = 'NOVIJE (proba - nije preuzeto)'; $rez += $red; continue }

    $tmp = $null
    try {
        $pr = (Invoke-RestMethod -Uri "$Graph/me/messages/$($p.Id)/attachments?`$select=id,name,size,isInline" -Headers $zag).value |
              Where-Object { -not $_.isInline -and $_.name -like '*.xlsx' } | Select-Object -First 1
        if (-not $pr) { throw 'poruka nema .xlsx privitak' }

        $tmp = Join-Path $env:TEMP ('dt_mail_' + [guid]::NewGuid().ToString('N') + '.xlsx')
        Invoke-WebRequest -Uri "$Graph/me/messages/$($p.Id)/attachments/$($pr.id)/`$value" -Headers $zag -OutFile $tmp -UseBasicParsing

        $fs = [IO.File]::OpenRead($tmp)
        try { $b = New-Object byte[] 2; [void]$fs.Read($b, 0, 2); $vel = $fs.Length } finally { $fs.Close() }
        if ($vel -lt 1000 -or $b[0] -ne 0x50 -or $b[1] -ne 0x4B) { throw 'preuzeta datoteka nije ispravan .xlsx' }

        if ($lok) {
            $arh = Join-Path $Mapa 'arhiva'
            if (-not (Test-Path $arh)) { New-Item -ItemType Directory -Force $arh | Out-Null }
            Copy-Item -LiteralPath $cilj -Destination (Join-Path $arh $naziv) -Force
        }
        Move-Item -LiteralPath $tmp -Destination $cilj -Force
        (Get-Item -LiteralPath $cilj).LastWriteTime = $p.Primljeno
        $red.Status = 'PREUZETO (' + [Math]::Round($vel / 1KB) + ' kB)'
    } catch {
        $red.Status = 'GRESKA: ' + $_.Exception.Message
        if ($tmp -and (Test-Path $tmp)) { Remove-Item -LiteralPath $tmp -Force }
    }
    $rez += $red
}

Write-Host ''
if ($rez.Count -eq 0) { Write-Host 'U razdoblju nema nijednog izvjestaja s privitkom.' }
else { $rez | Format-Table -AutoSize | Out-String -Width 200 | Write-Host }
if (@($rez | Where-Object { $_.Status -like 'GRESKA*' }).Count -gt 0) { exit 1 }
