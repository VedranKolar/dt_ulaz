# Premješta git repozitorij DT_ulaz (.git) iz OneDrivea u C:\git\DT_ulaz.git
# Radne datoteke (skripte, CLAUDE.md, izvještaji) OSTAJU u OneDrive\DT_ulaz,
# pa dt_dnevno.ps1, zakazani zadaci i flow "DT ulaz" rade kao i prije.
# U DT_ulaz ostaje samo mala tekstualna datoteka ".git" koja pokazuje na novo mjesto.
#
# PRIJE POKRETANJA:
#   1. OneDrive ikona na traci -> postavke (kotačić) -> Pauziraj sinkronizaciju -> 2 sata
#   2. Zatvorite Claude desktop sesije i VS Code koji imaju otvoren DT_ulaz
# Pokretanje (PowerShell):  powershell -ExecutionPolicy Bypass -File .\premjesti_git_iz_OneDrive.ps1
# Bez parametra samo PROVJERAVA. Za stvarno premještanje dodajte:  -Premjesti

param([switch]$Premjesti)
$ErrorActionPreference = 'Stop'

$radna = Join-Path $env:OneDrive 'DT_ulaz'
$cilj  = 'C:\git\DT_ulaz.git'

if (-not (Test-Path (Join-Path $radna '.git') -PathType Container)) {
    throw "U $radna nema .git foldera (možda je već premješten?). Prekidam."
}
if (Test-Path $cilj) { throw "$cilj već postoji. Prekidam da ništa ne prepišem." }

Set-Location $radna
Write-Host "`n== Stanje repozitorija ==" -ForegroundColor Cyan
git status --short --branch
Write-Host "`n== Lokalni commitovi koji NISU na GitHubu (treba biti prazno) ==" -ForegroundColor Cyan
$nepushano = git log --branches --not --remotes --oneline
$nepushano
Write-Host "`n== Worktreeji ==" -ForegroundColor Cyan
git worktree list
Write-Host "`n== Stash ==" -ForegroundColor Cyan
git stash list

$problemi = @()
if ($nepushano) { $problemi += "Postoje lokalni commitovi koji nisu na GitHubu: pokrenite 'git push --all origin'." }
$wt = git worktree list --porcelain | Select-String '^worktree ' | ForEach-Object { $_.ToString().Substring(9) } |
      Where-Object { (Resolve-Path $_ -ErrorAction SilentlyContinue).Path -ne (Resolve-Path $radna).Path }
foreach ($w in $wt) {
    if (Test-Path $w) {
        $s = git -C $w status --porcelain
        if ($s) { $problemi += "Worktree $w ima nespremljene izmjene - pregledajte ga prije uklanjanja." }
        else    { $problemi += "Worktree $w je čist - uklonite ga:  git worktree remove `"$w`"" }
    }
}
git worktree prune

if ($problemi) {
    Write-Host "`n== Prije premještanja riješite: ==" -ForegroundColor Yellow
    $problemi | ForEach-Object { Write-Host " - $_" -ForegroundColor Yellow }
    Write-Host "Zatim pokrenite skriptu ponovno." -ForegroundColor Yellow
    return
}

if (-not $Premjesti) {
    Write-Host "`nSve je spremno. Za premještanje pokrenite ponovno s parametrom -Premjesti" -ForegroundColor Green
    return
}

New-Item -ItemType Directory -Path (Split-Path $cilj) -Force | Out-Null
# git sam premješta postojeći repozitorij i u DT_ulaz ostavlja datoteku .git s putanjom
git init --separate-git-dir="$cilj"

Write-Host "`n== Provjera ==" -ForegroundColor Cyan
Get-Content (Join-Path $radna '.git')
git status --short --branch
git remote -v
git fetch origin
Write-Host "`nGotovo. Repozitorij je u $cilj. Uključite ponovno OneDrive sinkronizaciju." -ForegroundColor Green
