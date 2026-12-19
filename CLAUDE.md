# DT_ulaz – radna mapa (Digitalni tahograf d.o.o.)

Ovo je glavna radna mapa za Claude sesije: dnevni niz, skripte, git i objava artefakta rade se odavde. Pomoćna mapa za jednokratne Excel tablice i analize je `..\Claude Desktop Folder` (svoj CLAUDE.md i memorija; tamo se smije prepisivati bez pitanja). Ostale stare mape se ne koriste.
Jezik rada: hrvatski.

## Pravila
- Ulazne datoteke se ne mijenjaju ni ne prepisuju. Jedina iznimka: `dt_mail_izvjestaji.ps1` i Power Automate flow „DT ulaz” smiju zamijeniti S1/S2 izvještaj novijim (prethodna verzija ide u `arhiva/`).
- Iz `ARTRONIC_BAZA PODATAKA.xlsx` čita se samo list `SkyTrack_Korisnici`, BEZ stupaca USERNAME i PASSWORD. Ti se podaci ne ispisuju i ne šalju nikamo.
- Izlazi nose datum u nazivu (`_GGGG-MM-DD`). Nova verzija istog dana zamjenjuje staru; ne raditi `_v2`, `_v3`, „kopija”, „backup”.
- **S1 i S2 se nikad ne spajaju** (Vedran, 8. 12. 2026.): stavka s jednog servera (vozila, vozači, grupe, izvještaji) ne pribraja se tvrtki na drugom serveru, ni po istom nazivu ni po OIB-u. Tvrtka na oba servera je privremeno stanje (selidba). Što ima par samo na drugom serveru ide na popis „Ostaci na drugom serveru” za čišćenje u SkyTracku, ne u spojeno. Izvori koji nisu vezani uz server (Card Hotel, Artronic, šifrarnik) i dalje se po OIB-u vide na stavkama oba servera.
- Ništa se ne briše bez izričite potvrde; staro ide u `arhiva/`.
- Excel izlazi u stilu tvrtke (navy 172C56, crvena C12737; postojeći modul `skripte/chask_kontrola/dt_brand.py`). Skill `dt-excel-brand` je obrisan 8. 12. 2026.; novi brand skill je u izradi.
- Izvan ove mape se ništa ne dira. Posebno: dijeljene mape `DT Razine - …` su timske, a „PPV Dashboard S1+S2” (mapa `..\PPV_ulaz`, njegov artefakt i zakazani zadatak) koriste i kolege (Ozren, Josipa).

## Git
- **Commit i PR bez pitanja** (Vedran, 3. 12. 2026.): kad je izmjena skripti ili uputa gotova i isprobana, Claude je commita na novoj grani (ne izravno na `main`), pusha i otvara pull request – bez traženja potvrde.
- U commit idu samo datoteke koje je Claude u tom poslu mijenjao. Nepraćene datoteke koje su već u mapi (izvozi, podaci, tuđe skripte) ne dodaju se bez izričitog zahtjeva.
- Spajanje PR-a u `main` radi Vedran.

## Pojmovi
- **S1 / S2** – dva SkyTrack/ChaSK servera (chask.dtgps.hr = S1, chask2.dtgps.hr = S2). Svaki izvještaj postoji po serveru, sufiks `S1` / `S2` u nazivu datoteke.
- **Tvrtka** = OIB + server. Ista tvrtka može biti na oba servera; to su dvije stavke i ne spajaju se (vidi Pravila).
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

- **Grupe vozača po tvrtki** (Vedran, 14. 12. 2026.): `dt_priprema.py` uz tvrtku sprema `gvz` (naziv grupe vozača, broj vozača, način spajanja, uparena grupa vozila). Dashboard ih prikazuje u kartici „Grupe vozila i grupe vozača”, a filter Pozornost „Bez grupe vozača” (`bezgv`) daje tvrtke bez ijedne spojene grupe vozača (bez čistih IOS grupa, stanja i tvrtki za skidanje). U `DT_spojeno.xlsx` je to zadnji stupac lista Tvrtke.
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
- **Kolona „Najnoviji Live podatak”** (Vedran, 3. 12. 2026.): u izvještaju „Tahograf opći podaci” (datoteke `Izvjestaj_vozila_prema_tahografu_S1.xlsx` i `…_S2.xlsx`, list Pregled, zaglavlje u 3. retku). Imaju je oba servera (Vedran, 6. 12. 2026.). `dt_priprema.py` je čita i sprema u `dt_podaci.json` kao zadnje polje vozila (`najnoviji_live`, oblik `GGGG-MM-DD SS:MM`). Prikazuje se kao stupac po vozilu: u `DT_spojeno.xlsx` na listu Vozila i na dashboardu u tablici vozila tvrtke. **Brojač „vozila bez Live podatka”** na dashboardu (pločica, filter Pozornost, kvačica u tablici vozila): aktivno vozilo koje nije za skidanje / u prekidu, nalazi se u tom izvještaju, a kolona mu je prazna (`nbl` po tvrtki, `bez_live` po vozilu).
- Ostali izvori: `Sifrarnik_poslovnih_partnera.xlsx`, `TABLICA CARD HOTEL_automatsko.xlsx`, `ARTRONIC_BAZA PODATAKA.xlsx`, `Komercijalisti.xls`, `Live_Taho_PAD.xlsx`.
- `DT_nazivi_tvrtki_*.xlsx` – referentna tablica naziva; `dt_priprema.py` iz nje čita ručne ispravke i isključenja. Važeća je najnovija.

### Kako izvještaji stižu
- Power Automate cloud flow „DT ulaz” (objavljen 16. 11. 2026.) – čim mail s izvještajem stigne u Outlook mapu `DT_flow`, sprema privitak ovamo pod stalnim nazivom, a prethodnu verziju kopira u `arhiva/` (samo zadnja). Radi bez upaljenog laptopa.
- `skripte/dt_mail_izvjestaji.ps1` (`-Proba`, `-Dana N`) – isto to s laptopa: iz pošte (evidencija@…, Microsoft Graph) preuzima najnovije S1/S2 izvještaje.

### Skripte (`skripte/`)
- `dt_priprema.py <mapa DT_ulaz> -o dt_podaci.json` – spaja sve izvore po tvrtki (OIB). SCP konekcije čita izravno s ChaSK admin portala (Taho → Kartični hoteli, samo čitanje; prijava šifrirano u `%LOCALAPPDATA%\DT_ulaz\chask_prijava.xml`), OIB uzima iz izvještaja po nazivu tvrtke; ako portal nije dostupan, čita izvještaj `Trenutni_status_SCP_konekcija_`.
  Pravila spajanja naziva (Vedran, 11. 12. 2026.): uz točan naziv, bez interpunkcije, bez pravnog oblika, e-mail i ručni ispravak još podgrupa tvrtke (dio prije „_”, bez „- B”) i naziv bez vlasnika („vl. …” samo s jedne strane; različiti vlasnici se ne spajaju). Nema automatskog spajanja po sličnosti naziva. Skladište (grupa `AA_STANJE…`) je uvijek zasebna stavka stanja, i kad neki uređaj na stanju ima upisanu tvrtku i OIB klijenta (Vedran, 19. 12. 2026.; prije je cijelo skladište Lučko S1 pripalo jednoj tvrtki). Grupe vozača partnera iz šifrarnika bez ijednog vozila idu u list „Bez vozila u SkyTracku”, Artronic bez vozila u „Artronic bez vozila”, a testne / neaktivne / AA_ grupe same u Isključeno. OIB u Pregledu svojstava vozača je osobni OIB vozača i ne koristi se.
- `dt_nazivi.py <mapa DT_ulaz> -o DT_nazivi_tvrtki_GGGG-MM-DD.xlsx` – referentna tablica naziva + ručni ispravci.
- `dt_automatika_usporedba.py <mapa DT_ulaz> dt_podaci.json <izlazna mapa> --skripte skripte` – tjedna usporedba Pregleda automatskog izvještavanja s Pregledom postavki vozila (S1 + S2): `Automatika_usporedba_S1_S2_<datum>.xlsx` (listovi Sažetak, Nedostaje, Višak – bez vozila, Višak – izvan paketa, IOS, Usporedba sve) i `Dupli_uredjaji_IMEI_S1_S2_<datum>.xlsx` (isti IMEI po prvih 15 znamenki, oba zapisa aktivna). Pokreće se nakon `dt_priprema.py`; koristi njezino spajanje naziva. Ručni rasporedi (M:) kod tvrtki koje nisu IOS ostaju u posebnom stupcu (Vedran, 15. 12. 2026.). Svaki ponedjeljak u 7:25 pokreće je zakazani zadatak „Automatika usporedba i dupli IMEI” (u oblaku, bez laptopa), koji tablice sprema i u DT_ulaz.
- `dt_tablica.py dt_podaci.json DT_spojeno.xlsx` – Excel: Sažetak, Tvrtke, Nedostaje izvještaj, Vozila (red po vozilu), Nespojeno i izdvojeni popisi (kartice bez vozila, ostaci na drugom serveru, bez vozila u SkyTracku, Artronic bez vozila, uređaji na oba servera).
- `dt_dashboard.py dt_podaci.json dt_predlozak.html index.html` – HTML dashboard „DT pregled tvrtki”.
- `dt_dnevno.ps1` (`-BezPoruke`) – cijeli niz redom (pošta → priprema → tablica → dashboard) i prozor s porukom koliko je nespojeno.
- `dt_chask_export.py [S1|S2] [izlaz.xlsx]` (`--provjera`) – sirovi izvoz s ChaSK admin portala u Excel (Tvrtke, Korisnici, Vozači, Uređaji; samo čitanje, ista spremljena prijava). Bez argumenata radi oba servera u `ChaSK_export_S1/S2_GGGG-MM-DD.xlsx` (oko 2 min). Zamjena za skriptu koje u skillu `chask-export` od 8. 12. 2026. nema.
- `dt_chask_prijave.py [--dana 5 | --od GGGG-MM-DD | --sve] [izlaz.xlsx]` – prijave po tvrtki s ChaSK admin portala (Logovi → Login logovi i Aktivne sesije; samo čitanje, ista prijava): `ChaSK_prijave_S1_S2_GGGG-MM-DD.xlsx`. Čita cijeli login log tvrtku po tvrtku (portal čuva zadnjih 90 dana, najstariji dan se svaki dan briše; oko 8 min), pa uz razdoblje `--dana N` daje i **nove tvrtke / nove korisnike** (prva uspješna prijava u cijelom logu pada u razdoblje, tj. nema je u prethodnih 90 dana; Vedran, 18. 12. 2026.), usporedbu s prethodnim jednako dugim razdobljem, tvrtke koje su se prestale prijavljivati i aktivne tvrtke bez ijedne prijave. Listovi: Sažetak, Tvrtke, Nove tvrtke, Novi korisnici, Korisnici (s rolom), Prestale, Nikad prijavljene, Po danima, IP – više tvrtki, Samo odbijene, Prijave, Aktivne sesije. Zapisi korisnika izvan aktivnih tvrtki ostaju „bez tvrtke”. Način rada (Vedran, 19. 12. 2026.): prvi put `--sve` (puna slika iz cijelog loga, izlaz `ChaSK_prijave_S1_S2_sve_GGGG-MM-DD.xlsx`), zatim `--od GGGG-MM-DD` s datumom zadnjeg pregleda za nove prijave. Uz `--podaci dt_podaci.json` svaka tvrtka s portala dobiva paket i broj aktivnih vozila (isti server; prvo po OIB-u tvrtke s portala, zatim po jednoznačnom nazivu; S1 i S2 se ne spajaju; uređaji u grupi AA_STANJE se ne broje). **Dokaz broja vozila** (Vedran, 19. 12. 2026.): skripta s portala čita i broj vozila tvrtke (Vozila → sve grupe), ispisuje redak `KONTROLA VOZILA` i sve razlike stavlja na list „Kontrola vozila”; dashboard kao broj vozila prikazuje onaj s portala, s oznakom ≠ gdje se Pregled postavki vozila razlikuje. **Grupe po tvrtki** (Vedran, 19. 12. 2026.): tvrtka na portalu (grupa korisnika) može imati više grupa vozila, i onih koje pripadaju drugoj tvrtki; skripta zato s portala čita grupe vozila i grupe vozača svake tvrtke s brojem vozila / vozača (list „Grupe”, u dashboardu u detaljima tvrtke), svakoj grupi vozila pridružuje tvrtku i pakete iz SkyTracka po točnom nazivu grupe na istom serveru, a paket i broj vozila tvrtke su zbroj po njezinim grupama (spajanje po OIB-u i nazivu ostaje samo kad nijedna grupa nije nađena), a `--json prijave.json` sprema podatke za dashboard (prijave po korisniku i danu za cijeli log, bez IP adresa).
- `dt_prijave_dashboard.py prijave.json dt_prijave_predlozak.html chask_prijave.html` – HTML dashboard „ChaSK prijave” (Vedran, 19. 12. 2026.): filteri razdoblje, server (S1 / S2 / oba, redci ostaju odvojeni), paket, status tvrtke i tražilica po tvrtki, korisniku i e-mailu; kartice Pregled (pločice i grafovi), Tvrtke, Korisnici, Pozornost (tvrtke s vozilima koje se nikad nisu prijavile ili su prestale). Bez komercijalista; IP adrese su samo u Excelu. Skripta prije zapisa provjerava podatke (oba servera, broj korisnika i prijava) i staje s „NE OBJAVLJIVATI” ako ne valjaju. Artefakt: https://claude.ai/artifact/5ym5BRAfZcj8ronsnHLPjc (vlasnik Vedran; dijeljenje samo unutar organizacije radi Vedran). Svaki ponedjeljak u 7:40 zakazani zadatak „ChaSK prijave – tjedni pregled” (u oblaku, bez laptopa) čita log, osvježava taj artefakt i sprema `ChaSK_prijave_S1_S2_<datum>.xlsx` (zadnjih 7 dana) u DT_ulaz; objava na taj postojeći artefakt je odobrena, promjena dijeljenja nije.
- `dt_objava_provjera.py` (`--objavljeno`) – provjera prije objave artefakta: log od danas i bez greške, `index.html` jednak predlošku s podacima, brojke nisu pale ispod 80 % zadnje objave; ispisuje datume izvještaja i označava stare.
- `dt_demontaze_pad.py [demontaze.xlsx]` (`--mapa`, `-o`) – iz tablice demontaža i Pregleda postavki vozila S1/S2 radi `demontaze_SkyTrack_GGGG-MM-DD.xlsx` za PAD flow „UredajiSkYT dodavanje” (list IMEI&SIM sa SIM-om, TipVozila, Grupa = AA_STANJE + poslovnica, Server; list Demontaže s napomenom što ne ide u unos). Bez argumenta uzima najnoviju `demontaze-*.xlsx` iz mape `Dodavanje uređaja PAD - SkyTrack`.

- `premjesti_git_iz_OneDrive.ps1` (`-Premjesti`) – jednokratno premješta `.git` iz OneDrivea u `C:\git\DT_ulaz.git` (radne datoteke ostaju ovdje). Bez parametra samo provjerava; prije premještanja pauzirati OneDrive i zatvoriti Claude sesije i VS Code.

### Dnevni rad
- **Jedan jutarnji zadatak** (Vedran, 9. 12. 2026.): oko 8:10 Claude zakazani zadatak „DT pregled tvrtki – jutarnje osvježavanje” (`dt-pregled-tvrtki-osvjezavanje`, u aplikaciji pod Scheduled) pokreće cijeli niz, radi provjeru i objavljuje `index.html` na artefakt „DT pregled tvrtki”. Radi samo dok je laptop budan i Claude aplikacija otvorena; ako laptop spava, pokrene se čim se probudi.
- Windows zakazani zadatak „DT dnevno” (7:45, prozor s porukom koliko je nespojeno) je isključen 9. 12. 2026. jer je radio isti niz; nije obrisan i ne uključuje se bez Vedranovog zahtjeva.
- `dt_podaci.json`, `index.html`, `dt_dnevno.log` i `dt_objava.json` (brojke zadnje objave) nastaju u `%LOCALAPPDATA%\DT_ulaz`; `DT_spojeno_GGGG-MM-DD.xlsx` u ovoj mapi, a starije se premještaju u `arhiva/`.
- **Objava je trajno odobrena** (Vedran, 20. 11. 2026.): kad god su podaci osvježeni i `dt_objava_provjera.py` završi sa „SMIJE SE OBJAVITI”, `index.html` se objavljuje na postojeći artefakt „DT pregled tvrtki” (https://claude.ai/artifact/8iqSjHzo4kS7KuuAjjEYYm) bez traženja potvrde – i u zakazanom zadatku i ručno. Artefakt je dijeljen samo unutar organizacije (vlasnik je Vedran); to je namjerno i ne prijavljuje se kao upozorenje. Ne vrijedi za novi artefakt ni za promjenu dijeljenja (javni link, osobe izvan organizacije).
- **Tko je unutar organizacije** (Vedran, 2. 12. 2026.): svi s adresom na domeni `@digitalni-tahograf.hr`. Na artefakt su e-mailom pozvani kolege (Josipa, Mario, Ozren), opći pristup je „Only people invited”. Ako alat za objavu to opiše kao „pozvane osobe izvan organizacije”, objava se ponavlja i ne staje se. Staje se samo ako se vidi javni link („anyone with the link”) ili adresa s druge domene.
- **Objavljuje se kopija iz ove mape** (Vedran, 3. 12. 2026.): alat za objavu smije priložiti samo datoteke iz radne mape, pa `dt_dnevno.ps1` nakon dashboarda sam kopira `%LOCALAPPDATA%\DT_ulaz\index.html` u `index.html` u korijenu ove mape (zamjenjuje prethodnu kopiju, nije u gitu). `dt_objava_provjera.py` ne dopušta objavu ako kopija nije bajt po bajt ista kao provjerena stranica.
- Ručna objava artefakta: `dt_dnevno.ps1 -BezPoruke` → `dt_objava_provjera.py` → Artifact publish `index.html` iz ove mape na postojeći URL → `dt_objava_provjera.py --objavljeno`.
