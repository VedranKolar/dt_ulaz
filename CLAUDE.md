# DT_ulaz – radna mapa (Digitalni tahograf d.o.o.)

Ovo je jedina radna mapa za Claude sesije. Sesije se uvijek pokreću odavde, da memorija i ove upute vrijede svaki put.
Jezik rada: hrvatski.

## Pravila
- Ulazne datoteke se ne mijenjaju ni ne prepisuju. Jedina iznimka: `dt_mail_izvjestaji.ps1` i Power Automate flow „DT ulaz” smiju zamijeniti S1/S2 izvještaj novijim (prethodna verzija ide u `arhiva/`).
- Iz `ARTRONIC_BAZA PODATAKA.xlsx` čita se samo list `SkyTrack_Korisnici`, BEZ stupaca USERNAME i PASSWORD. Ti se podaci ne ispisuju i ne šalju nikamo.
- Izlazi nose datum u nazivu (`_GGGG-MM-DD`). Nova verzija istog dana zamjenjuje staru; ne raditi `_v2`, `_v3`, „kopija”, „backup”.
- Ništa se ne briše bez izričite potvrde; staro ide u `arhiva/`.
- Excel izlazi u stilu tvrtke (skill `dt-excel-brand`: navy 172C56, crvena C12737).
- Izvan ove mape se ništa ne dira. Posebno: dijeljene mape `DT Razine - …` su timske, a „PPV Dashboard S1+S2” (mapa `..\PPV_ulaz`, njegov artefakt i zakazani zadatak) koriste i kolege (Ozren, Josipa).

## Git
- **Commit i PR bez pitanja** (Vedran, 3. 12. 2026.): kad je izmjena skripti ili uputa gotova i isprobana, Claude je commita na novoj grani (ne izravno na `main`), pusha i otvara pull request – bez traženja potvrde.
- U commit idu samo datoteke koje je Claude u tom poslu mijenjao. Nepraćene datoteke koje su već u mapi (izvozi, podaci, tuđe skripte) ne dodaju se bez izričitog zahtjeva.
- Spajanje PR-a u `main` radi Vedran.

## Pojmovi
- **S1 / S2** – dva SkyTrack/ChaSK servera (chask.dtgps.hr = S1, chask2.dtgps.hr = S2). Svaki izvještaj postoji po serveru, sufiks `S1` / `S2` u nazivu datoteke.
- **Tvrtka** = OIB + server. Ista tvrtka može biti na oba servera.
- **Paketi vozila** (iz stupca Opis): DTD, DTD LIVE, Basic, Basic + Tacho, Professional, Professional + Tacho, Trailer.
- **Obavezni izvještaji po paketu** (definirano u `skripte/dt_priprema.py`, rječnik `OBAVEZNI`):

  | Paket | Greške | Tjedni | Rokovi | Napredna | Analiza |
  |---|:-:|:-:|:-:|:-:|:-:|
  | DTD | ✓ | ✓ | | | |
  | DTD LIVE | ✓ | ✓ | ✓ | | |
  | Basic | | | ✓ | ✓ | |
  | Basic + Tacho | ✓ | ✓ | ✓ | ✓ | |
  | Professional | | | ✓ | ✓ | ✓ |
  | Professional + Tacho | ✓ | ✓ | ✓ | ✓ | ✓ |
  | Trailer | | | ✓ | ✓ | |

- **Datum izvještaja** = kad je stigao na mail (vrijeme datoteke), bez obzira na datum u naslovu Excela.
- **Naziv vozila** upisujemo mi u SkyTrack; **Registracija** i VIN u „Izvještaju vozila prema tahografu” su ono što je upisano u tahograf pri baždarenju. Uspoređuju se bez razmaka, kvačica i napomena.
- **Datum ugradnje** = prvi datum u Opisu vozila. Datum iza „isp.” / „ispr.” je ispravak stare ugradnje, ne ugradnja; ako prije njega nema datuma, vozilo je stara ugradnja bez datuma.
- **Za skidanje / privremeni prekid** – vozilo kojem je Grupa vozila pravi klijent, a u stupcu Tvrtka piše `AA_TREBA SKINUTI UREĐAJE` ili `AA_PRIVREMENI PREKID`. Ostaje uz tvrtku (po grupi vozila) s tom oznakom, ne broji se u aktivna vozila ni u brojače problema i nema paket. Tvrtka koja ima samo takva vozila vidi se na dashboardu samo pod filterom „Za skidanje / privremeni prekid” i „Sve grupe”. Ostale `AA_` oznake u Tvrtki (testiranje, arhiva) i čiste `AA_` grupe se ne prikazuju, osim `AA_STANJE` i `AA_…_IOS_…`.
- **PPV** = Pregled postavki vozila. **SCP** = konekcije kartica tvrtke (Card Hotel). **PAD** = Power Automate Desktop. **NRCP** = registar licencija prijevoznika.

## Što je u mapi

### Ulaz (korijen mape, samo se čita, nazivi su stalni)
- Izvještaji po serveru (S1 i S2):
  `Pregled_postavki_vozila`, `Pregled_automatskog_izvještavanja`, `Pregled_svojstava_vozača`,
  `Greske_preuzimanja_tahograf_podataka`, `Pregled_stanja_preuzimanja_tahograf_podataka`,
  `Izvjestaj_vozila_prema_tahografu_`, `Trenutni_status_SCP_konekcija_`.
- **Nova kolona „Najnoviji Live podatak”** (Vedran, 3. 12. 2026.): u izvještaju „Tahograf opći podaci” (datoteka `Izvjestaj_vozila_prema_tahografu_S1.xlsx`, list Pregled, zaglavlje u 3. retku). Zasad je ima samo S1; trebat će za daljnji rad. Skripte je još ne čitaju.
- Ostali izvori: `Sifrarnik_poslovnih_partnera.xlsx`, `TABLICA CARD HOTEL_automatsko.xlsx`, `ARTRONIC_BAZA PODATAKA.xlsx`, `Komercijalisti.xls`, `Live_Taho_PAD.xlsx`.
- `DT_nazivi_tvrtki_*.xlsx` – referentna tablica naziva; `dt_priprema.py` iz nje čita ručne ispravke i isključenja. Važeća je najnovija.

### Kako izvještaji stižu
- Power Automate cloud flow „DT ulaz” (objavljen 16. 11. 2026.) – čim mail s izvještajem stigne u Outlook mapu `DT_flow`, sprema privitak ovamo pod stalnim nazivom, a prethodnu verziju kopira u `arhiva/` (samo zadnja). Radi bez upaljenog laptopa.
- `skripte/dt_mail_izvjestaji.ps1` (`-Proba`, `-Dana N`) – isto to s laptopa: iz pošte (evidencija@…, Microsoft Graph) preuzima najnovije S1/S2 izvještaje.

### Skripte (`skripte/`)
- `dt_priprema.py <mapa DT_ulaz> -o dt_podaci.json` – spaja sve izvore po tvrtki (OIB). SCP konekcije čita izravno s ChaSK admin portala (Taho → Kartični hoteli, samo čitanje; prijava šifrirano u `%LOCALAPPDATA%\DT_ulaz\chask_prijava.xml`), OIB uzima iz izvještaja po nazivu tvrtke; ako portal nije dostupan, čita izvještaj `Trenutni_status_SCP_konekcija_`.
- `dt_nazivi.py <mapa DT_ulaz> -o DT_nazivi_tvrtki_GGGG-MM-DD.xlsx` – referentna tablica naziva + ručni ispravci.
- `dt_tablica.py dt_podaci.json DT_spojeno.xlsx` – Excel: Sažetak, Tvrtke, Nedostaje izvještaj, Nespojeno.
- `dt_dashboard.py dt_podaci.json dt_predlozak.html index.html` – HTML dashboard „DT pregled tvrtki”.
- `dt_dnevno.ps1` (`-BezPoruke`) – cijeli niz redom (pošta → priprema → tablica → dashboard) i prozor s porukom koliko je nespojeno.
- `dt_objava_provjera.py` (`--objavljeno`) – provjera prije objave artefakta: log od danas i bez greške, `index.html` jednak predlošku s podacima, brojke nisu pale ispod 80 % zadnje objave; ispisuje datume izvještaja i označava stare.

ChaSK portal (prijava iz `%LOCALAPPDATA%\DT_ulaz\chask_prijava.xml`; zajednički API klijent je u `dt_chask_korisnici.py`):
- Samo čitaju: `dt_chask_popis.py` (tvrtke i korisnici → `ChaSK_tvrtke_korisnici_S?_GGGG-MM-DD.xlsx`), `dt_chask_grupe.py` (grupe vozila/vozača po tvrtki → `ChaSK_grupe_S?_*.json`), `dt_chask_sve_grupe.py` (sve grupe koje ChaSK vidi → `ChaSK_sve_grupe_S?_*.json`).
- **Mijenjaju ChaSK** (prvo `--proba` / bez `--primijeni`, upis tek nakon pregleda): `dt_chask_korisnici.py` (uključuje tvrtke i otvara ADMIN + SUPERVISOR korisnike prema `SkyTrack_nove_grupe_PAD_*.xlsx`, `--server`, `--tablica`, `--max`, `--samo`), `dt_chask_grupe_ispravak.py` (ispravak krive grupe vozača ADRIA TRANS na S1, `--primijeni`).
- **Šalje mailove strankama**: `dt_chask_mail_pristup.ps1` – pristupni podaci iz kontrolne tablice (redovi „Šalje se” = DA, „Poslano” prazno), preko Microsoft Graph-a; predložak maila `predlosci\chask_pristup_mail.html`, uputa `predlosci\ChaSK_upute_administrator.pdf`.
- `chask_kontrola\` – kontrolna tablica `ChaSK_S1_S2_tvrtke_korisnici_kontrola_*.xlsx` (`izvoz_chask.py` za sirovi izvoz, `izradi.py` za tablicu; postupak u skillu `chask-kontrola-tablica`).
- `.bat` datoteke pokreću te skripte dvoklikom: `*_PROBA.bat` samo pregled, `*_UPIS.bat` upisuje. `dt_chask_novi_S1/S2_*.bat` imaju naziv PAD tablice upisan u sebi – prije pokretanja provjeriti da je to prava tablica.

Povijest izvještaja iz pošte (samo čitanje, ista prijava kao `dt_mail_izvjestaji.ps1`):
- `dt_scp_povijest.ps1` (`-Dana`, zadano 15) → `scp_povijest\`; `dt_tahograf_povijest.ps1` (`-Dana`, zadano 30) → `tahograf_povijest\`. `dt_grupe_podaci.bat` = SCP povijest + `dt_chask_popis.py`.
- `dt_skytrack_uia_proba.ps1` – proba: čita strukturu otvorenog SkyTrack prozora „Grupe korisnika” u `SkyTrack_uia_proba.txt`, ništa ne klika.

### Dnevni rad
- 7:45 – Windows zakazani zadatak „DT dnevno” pokreće `dt_dnevno.ps1` i pokazuje prozor koliko je nespojeno.
- oko 8:10 – Claude zakazani zadatak „DT pregled tvrtki – jutarnje osvježavanje” (`dt-pregled-tvrtki-osvjezavanje`, u aplikaciji pod Scheduled) ponovno pokreće niz, radi provjeru i objavljuje `index.html` na artefakt „DT pregled tvrtki”. Radi samo dok je laptop upaljen i Claude aplikacija otvorena; inače se pokrene čim se aplikacija otvori.
- `dt_podaci.json`, `index.html`, `dt_dnevno.log` i `dt_objava.json` (brojke zadnje objave) nastaju u `%LOCALAPPDATA%\DT_ulaz`; `DT_spojeno_GGGG-MM-DD.xlsx` u ovoj mapi, a starije se premještaju u `arhiva/`.
- **Objava je trajno odobrena** (Vedran, 20. 11. 2026.): kad god su podaci osvježeni i `dt_objava_provjera.py` završi sa „SMIJE SE OBJAVITI”, `index.html` se objavljuje na postojeći artefakt „DT pregled tvrtki” (https://claude.ai/artifact/8iqSjHzo4kS7KuuAjjEYYm) bez traženja potvrde – i u zakazanom zadatku i ručno. Artefakt je dijeljen samo unutar organizacije (vlasnik je Vedran); to je namjerno i ne prijavljuje se kao upozorenje. Ne vrijedi za novi artefakt ni za promjenu dijeljenja (javni link, osobe izvan organizacije).
- **Tko je unutar organizacije** (Vedran, 2. 12. 2026.): svi s adresom na domeni `@digitalni-tahograf.hr`. Na artefakt su e-mailom pozvani kolege (Josipa, Mario, Ozren), opći pristup je „Only people invited”. Ako alat za objavu to opiše kao „pozvane osobe izvan organizacije”, objava se ponavlja i ne staje se. Staje se samo ako se vidi javni link („anyone with the link”) ili adresa s druge domene.
- **Objavljuje se kopija iz ove mape** (Vedran, 3. 12. 2026.): alat za objavu smije priložiti samo datoteke iz radne mape, pa `dt_dnevno.ps1` nakon dashboarda sam kopira `%LOCALAPPDATA%\DT_ulaz\index.html` u `index.html` u korijenu ove mape (zamjenjuje prethodnu kopiju, nije u gitu). `dt_objava_provjera.py` ne dopušta objavu ako kopija nije bajt po bajt ista kao provjerena stranica.
- Ručna objava artefakta: `dt_dnevno.ps1 -BezPoruke` → `dt_objava_provjera.py` → Artifact publish `index.html` iz ove mape na postojeći URL → `dt_objava_provjera.py --objavljeno`.
