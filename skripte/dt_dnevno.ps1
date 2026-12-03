<#
dt_dnevno.ps1 - dnevni niz: posta -> priprema -> Excel -> dashboard -> poruka koliko je nespojeno.

  powershell -ExecutionPolicy Bypass -File skripte\dt_dnevno.ps1            # sve redom + poruka na ekranu
  powershell -ExecutionPolicy Bypass -File skripte\dt_dnevno.ps1 -BezPoruke # bez prozora s porukom

Pokrece ga zakazani zadatak "DT dnevno" svaki dan u 7:45 (ako je racunalo tada ugaseno, cim se upali).

Izlazi:
  DT_ulaz\DT_spojeno_GGGG-MM-DD.xlsx      Excel; starije DT_spojeno_*.xlsx idu u arhiva\
  %LOCALAPPDATA%\DT_ulaz\dt_podaci.json   medurezultat
  %LOCALAPPDATA%\DT_ulaz\index.html       dashboard
  DT_ulaz\index.html                      ista stranica, kopija za objavu (na claude.ai je objavljuje Claude zakazani zadatak oko 8:10)
  %LOCALAPPDATA%\DT_ulaz\dt_dnevno.log    zapis zadnjeg pokretanja

Napomena: izvorni kod je namjerno bez hrvatskih znakova (Windows PowerShell 5.1 ih krivo cita).
#>
[CmdletBinding()]
param([switch]$BezPoruke)

$ErrorActionPreference = 'Continue'
$env:PYTHONIOENCODING = 'utf-8'
$Skripte = Split-Path -Parent $MyInvocation.MyCommand.Path
$Mapa    = Split-Path -Parent $Skripte
$Rad     = Join-Path $env:LOCALAPPDATA 'DT_ulaz'
if (-not (Test-Path $Rad)) { New-Item -ItemType Directory -Force $Rad | Out-Null }
$Json  = Join-Path $Rad 'dt_podaci.json'
$Index = Join-Path $Rad 'index.html'
$Objava = Join-Path $Mapa 'index.html'
$Log   = Join-Path $Rad 'dt_dnevno.log'
$Danas = Get-Date -Format 'yyyy-MM-dd'
$Excel = Join-Path $Mapa "DT_spojeno_$Danas.xlsx"

$zapis = New-Object System.Collections.Generic.List[string]
$greske = New-Object System.Collections.Generic.List[string]
function Korak([string]$naziv, [scriptblock]$sto) {
    $zapis.Add("=== $naziv  " + (Get-Date -Format 'HH:mm:ss'))
    $global:LASTEXITCODE = 0
    try { $izlaz = & $sto 2>&1 | Out-String } catch { $izlaz = $_.Exception.Message; $global:LASTEXITCODE = 1 }
    $zapis.Add($izlaz.TrimEnd())
    if ($LASTEXITCODE -ne 0) { $greske.Add($naziv); return $false }
    return $true
}

$py = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $py) { $py = Join-Path $env:LOCALAPPDATA 'Programs\Python\Python313\python.exe' }

[void](Korak 'Posta' { & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $Skripte 'dt_mail_izvjestaji.ps1') })
$ok = Korak 'Priprema' { & $py (Join-Path $Skripte 'dt_priprema.py') $Mapa -o $Json }
if ($ok) {
    # starije verzije Excela idu u arhivu (nista se ne brise)
    $arh = Join-Path $Mapa 'arhiva'
    if (-not (Test-Path $arh)) { New-Item -ItemType Directory -Force $arh | Out-Null }
    Get-ChildItem -LiteralPath $Mapa -Filter 'DT_spojeno_*.xlsx' | Where-Object { $_.FullName -ne $Excel } |
        ForEach-Object { Move-Item -LiteralPath $_.FullName -Destination $arh -Force }
    [void](Korak 'Excel' { & $py (Join-Path $Skripte 'dt_tablica.py') $Json $Excel })
    $dash = Korak 'Dashboard' { & $py (Join-Path $Skripte 'dt_dashboard.py') $Json (Join-Path $Skripte 'dt_predlozak.html') $Index }
    # kopija za objavu: alat za objavu artefakta smije priloziti samo datoteke iz radne mape
    if ($dash) { [void](Korak 'Kopija' { Copy-Item -LiteralPath $Index -Destination $Objava -Force -ErrorAction Stop; "index.html -> $Objava" }) }
}

# sazetak nespojenog iz dt_podaci.json
$poruka = ''
if ($ok) {
    $kod = "import json,sys,collections`nD=json.load(open(sys.argv[1],encoding='utf-8'))`nI=D['izvori']`nprint(len(D['nespojeno']))`nprint(I['Pregled automatike'].get('nespojeno',0))`nprint(I['Svojstva voza" + [char]0x10D + "a'].get('nespojeno',0))`nfor k,n in collections.Counter(x.get('izvor','') for x in D['nespojeno']).most_common(): print(str(n)+'  '+k)"
    $kodDat = Join-Path $Rad 'dt_sazetak.py'
    [IO.File]::WriteAllText($kodDat, $kod, (New-Object System.Text.UTF8Encoding($false)))
    $r = @(& $py $kodDat $Json)
    if ($LASTEXITCODE -eq 0 -and $r.Count -ge 3) {
        $poruka = "NESPOJENO: $($r[0]) stavki (list Nespojeno u Excelu)`n" +
                  "  - rasporeda automatike: $($r[1])`n  - vozaca: $($r[2])`n"
        if ($r.Count -gt 3) { $poruka += "`nPo izvoru:`n  " + (($r | Select-Object -Skip 3) -join "`n  ") + "`n" }
        $poruka += "`nExcel: DT_spojeno_$Danas.xlsx`nIspravci: ulazni podaci ili DT_nazivi_tvrtki_*.xlsx"
    } else { $greske.Add('Sazetak') }
}
if ($greske.Count) { $poruka = "GRESKA u koraku: " + ($greske -join ', ') + "`nDetalji: $Log`n`n" + $poruka }

$zapis.Add("=== Sazetak  " + (Get-Date -Format 'HH:mm:ss'))
$zapis.Add($poruka)
[IO.File]::WriteAllLines($Log, $zapis, (New-Object System.Text.UTF8Encoding($true)))
Write-Host $poruka

if (-not $BezPoruke) {
    $ikona = 64; if ($greske.Count) { $ikona = 48 }
    [void](New-Object -ComObject WScript.Shell).Popup($poruka, 0, "DT dnevno - $(Get-Date -Format 'dd.MM.yyyy HH:mm')", $ikona)
}
if ($greske.Count) { exit 1 }
