# -*- coding: utf-8 -*-
"""
DT priprema - spaja sve izvore iz mape DT_ulaz po tvrtki (OIB) u jedan JSON za dashboard.
Verzija 2026-11-15 (komercijalist imenom iz Komercijalisti.xls, datum ugradnje iz Opisa, tvrtka = OIB + server, OIB s vodećom nulom, čita DT_nazivi_tvrtki*.xlsx: ispravci i isključenja;
kartica i naziv poduzeća iz tahografa po vozilu, izvještaji koji stižu na e-mail tvrtke pod drugim nazivom (izvm), spajanje naziva bez kvačica i bez pravnog oblika,
prikaz naziva bez navodnika; datum izvještaja = kad je stigao na mail (vrijeme datoteke), ne datum iz naslova;
po vozilu registracija, VIN i marka/model iz tahografa, marka po VIN-u i oznaka kad se registracija razlikuje od naziva vozila;
grupe vozača spajaju se i bez oznake LIVE/GPS; vozilo ugrađeno nakon zadnjeg preuzimanja nema podatke iz tahografa jer su od prethodnog vozila;
oznaka greške očitanja od 90 i više dana; datum ugradnje u Opisu prepoznaje se i kad je mjesec napisan riječima, a datum iza "isp."/"ispr." je ispravak stare ugradnje i ne računa se). Ulazne datoteke se samo čitaju.
Redoslijed spajanja naziva: točan naziv -> bez interpunkcije i kvačica -> bez pravnog oblika -> e-mail jedne tvrtke -> ručni ispravak
-> podgrupa tvrtke (dio prije "_", bez "- B") -> naziv bez vlasnika ("vl. ..." samo s jedne strane). Bez automatskog spajanja po sličnosti naziva.
Nespojeni nazivi koji nisu za ručno spajanje idu u izdvojene popise: ostaci na drugom serveru, kartice bez vozila, partneri iz šifrarnika bez vozila
(Bez vozila u SkyTracku), Artronic bez vozila; testne / neaktivne / AA_ grupe idu automatski u Isključeno (2026-12-11).

Upotreba:  python dt_priprema.py <mapa DT_ulaz> -o dt_podaci.json

SCP konekcije se čitaju izravno s ChaSK admin portala (Taho -> Kartični hoteli, samo čitanje); prijava je u
%LOCALAPPDATA%/DT_ulaz/chask_prijava.xml ili u varijablama CHASK_USER / CHASK_PASSWORD. Ako portal nije dostupan, čita se
izvještaj "Trenutni status SCP konekcija". Varijabla DT_SCP_BEZ_PORTALA=1 preskače portal.

Izvori (S1 i S2 gdje postoje): Pregled postavki vozila, Greške preuzimanja, Izvještaj vozila prema
tahografu, Pregled automatskog izvještavanja, Pregled svojstava vozača, Trenutni status SCP konekcija,
Pregled stanja preuzimanja, Šifrarnik poslovnih partnera, TABLICA CARD HOTEL, ARTRONIC (samo list
SkyTrack_Korisnici, BEZ stupaca USERNAME i PASSWORD).
"""
import argparse, collections, datetime as dt, glob, json, os, re, sys, warnings
import openpyxl
warnings.simplefilter("ignore")

PAKETI = [("Professional + Tacho", r"prof\w*\s*\+\s*tacho"), ("Basic + Tacho", r"basic\s*\+\s*tacho"),
          ("Professional", r"\bprofessional\b"), ("Basic", r"\bbasic\b"), ("Trailer", r"\btrailer\b"), ("DTD", r"\bDTD\b")]
PARTNERI = [("TachoData", r"tacho\s*data"), ("TAHO AGRAM", r"taho\s*agram"), ("CASA DI BOSCO", r"casa\s*di\s*bosco")]
RE_IOS = re.compile(r"^AAA?_.*_IOS_.*\d{1,2}\.\d{1,2}\.\d{4}\.?\s*$", re.I)
# obavezni izvještaji po paketu
G, T, R, N, A = "Greške", "Tjedni", "Rokovi", "Napredna", "Analiza"
OBAVEZNI = {"DTD": [G, T], "DTD LIVE": [G, T, R], "Professional + Tacho": [G, T, R, N, A], "Basic + Tacho": [G, T, R, N],
            "Basic": [R, N], "Professional": [R, N, A], "Trailer": [R, N]}
IZVJ = {"Greške preuzimanja tahograf podataka": G, "Tahograf - Tjedni protokol aktivnosti vozača": T,
        "Traženje rokova DT": R, "Napredna aktivnost vozila": N, "Analiza pada nivoa goriva u rezervoaru": A}

norm = lambda s: re.sub(r"\s+", " ", str(s or "")).strip().upper()
def oib_ok(o):   # hrvatski OIB (11 znamenki) ili strani porezni broj sa slovima (SI82859671, HU32902640, M01307004V...)
    o = (o or "").strip().upper()
    if re.fullmatch(r"(\d)\1{10}", o): return False        # testni OIB (11111111111)
    return bool(re.fullmatch(r"\d{11}", o)) or bool(re.fullmatch(r"(?=.*[A-Z])(?=.*\d)[A-Z0-9]{8,14}", o))
def oib_cisti(o):   # Excel zna odrezati vodeću nulu: 10 znamenki -> dopuni na 11
    o = re.sub(r"\s+", "", str(o or "")).upper().split(".")[0]
    return o.zfill(11) if re.fullmatch(r"\d{10}", o) else o
_KVACICE = str.maketrans("ČĆĐŠŽ", "CCDSZ")
bez_kvacica = lambda s: str(s or "").upper().translate(_KVACICE)
norm2 = lambda s: re.sub(r"[^0-9A-Z]", "", bez_kvacica(s))      # naziv bez razmaka, interpunkcije i kvačica
_PRIJE, _POSLIJE = r"(?<![^\W_])", r"(?![^\W_])"
RE_OBLIK = re.compile(_PRIJE + r"(?:J\s*\.?\s*)?D\s*\.?\s*O\s*\.?\s*O" + _POSLIJE + r"\.?|" + _PRIJE + r"D\s*\.?\s*D" + _POSLIJE + r"\.?\s*$")
norm3 = lambda s: re.sub(r"[^0-9A-Z]", "", RE_OBLIK.sub(" ", bez_kvacica(s).strip()))   # naziv bez pravnog oblika (d.o.o., j.d.o.o., d.d.)
RE_OZNAKA = re.compile(r"(?:\s*-\s*|\s*_+\s*)(?:LIVE|GPS)\s*$")
def bez_oznake(s):   # naziv bez oznake LIVE / GPS na kraju ("X d.o.o. - LIVE", "X_GPS")
    x = bez_kvacica(s).strip()
    while RE_OZNAKA.search(x): x = RE_OZNAKA.sub("", x).strip()
    return x
norm4 = lambda s: norm3(bez_oznake(s))      # koristi se samo za grupe vozača
RE_VL = re.compile(r",?\s*\bVL(?:ASNIK|ASNICA)?\b\.?.*$")       # ", vl. Ime Prezime" do kraja naziva
RE_VL_RIJEC = re.compile(r"\bVL\b\.?")
bez_vl = lambda s: RE_VL.sub("", bez_kvacica(s)).strip()          # naziv bez vlasnika ("X, vl. Ime Prezime" -> "X")
norm6 = lambda s: norm3(RE_VL_RIJEC.sub(" ", bez_kvacica(s)))    # naziv bez same riječi "VL." ("ISKOPI MS, MIROSLAV Š." = "ISKOPI MS, vl. Miroslav Š.")
RE_PODGRUPA = re.compile(r"\s*[-_]\s*(?:[A-Z0-9]|STRANI RADNICI)\s*$", re.I)   # "X - B", "X_STRANI RADNICI"
RE_TESTNA = re.compile(r"(?:[-_\s]\s*(?:TEST|NEAKTIVNI)\s*$)|^STONERIDGE", re.I)
def podgrupe(ime):
    """P2: nazivi pod kojima podgrupa može pripadati tvrtki: bez prefiksa "Pregled postavki vozila_", dio prije "_" (RICARDO d.o.o._Tomic Filip),
    bez završne oznake "- B" / "_STRANI RADNICI"."""
    x = re.sub(r"^\s*PREGLED POSTAVKI VOZILA\s*_\s*", "", str(ime or ""), flags=re.I)
    out = [x, x.split("_")[0], RE_PODGRUPA.sub("", x)]
    return [y.strip() for y in dict.fromkeys(out) if y.strip() and norm(y) != norm(ime)]
alnum = lambda s: re.sub(r"[^0-9A-Z]", "", bez_kvacica(s))     # samo slova i znamenke, bez kvačica (usporedba registracija)
def stiglo(put):   # datum izvještaja = kad je stigao na mail (vrijeme datoteke; dt_mail_izvjestaji.ps1 ga postavlja na vrijeme primitka)
    return dt.datetime.fromtimestamp(os.path.getmtime(put)).strftime("%d.%m.%Y %H:%M")
# prva tri znaka VIN-a (WMI) -> proizvođač. Model se iz VIN-a ne može pouzdano odrediti.
WMI = {"WMA": "MAN", "WDB": "Mercedes-Benz", "W1T": "Mercedes-Benz", "W1V": "Mercedes-Benz", "WDF": "Mercedes-Benz", "WDC": "Mercedes-Benz", "NMB": "Mercedes-Benz",
       "WEB": "Mercedes-Benz (EvoBus)", "WKK": "Setra", "WAG": "Neoplan", "YV2": "Volvo", "YV3": "Volvo (autobus)", "YS2": "Scania", "XLE": "Scania", "VLU": "Scania",
       "XLR": "DAF", "ZCF": "Iveco", "WJM": "Iveco", "VNE": "Iveco Bus", "VF6": "Renault Trucks", "VF1": "Renault", "NM0": "Ford", "WF0": "Ford", "TYB": "Mitsubishi Fuso",
       "ZFA": "Fiat", "WV1": "Volkswagen", "WV2": "Volkswagen", "WV3": "Volkswagen", "WVG": "Volkswagen", "VF3": "Peugeot", "VF7": "Citroën", "JAA": "Isuzu",
       "VXE": "Opel", "W0V": "Opel", "XNL": "VDL", "YAR": "Toyota", "AHT": "Toyota", "WAU": "Audi", "WBA": "BMW", "VWA": "Nissan", "YE2": "Van Hool", "WLF": "Liebherr"}
def marka_po_vinu(vin):
    v = alnum(vin)
    return WMI.get(v[:3], "") if len(v) == 17 else ""
BEZ_MODELA = {"MODEL OBRISAN IZ BAZE", "NEGRUPIRANO"}
cisti_naziv = lambda s: re.sub(r"\s+", " ", str(s or "").replace('"', "")).strip()   # prikaz: bez navodnika i dvostrukih razmaka
DT_MAIL = "digitalni-tahograf.hr"
def mailovi(*polja):
    return [x.lower() for x in re.split(r"[;,\s]+", " ".join(str(p or "") for p in polja)) if "@" in x and DT_MAIL not in x.lower()]
def d10(v):
    if isinstance(v, (dt.datetime, dt.date)): return v.strftime("%Y-%m-%d")
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", str(v or "")); return m.group(0) if m else ""
def d16(v):
    if isinstance(v, dt.datetime): return v.strftime("%Y-%m-%d %H:%M")
    m = re.match(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}", str(v or "")); return m.group(0) if m else ""
def d16hr(v):   # kao d16, ali prima i hrvatski zapis "06.12.2026. 07:15" (i samo datum)
    x = d16(v)
    if x: return x
    m = re.match(r"\s*(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})\.?(?:\s+(\d{1,2}):(\d{2}))?", str(v or ""))
    if not m: return d10(v)
    return "%s-%02d-%02d" % (m.group(3), int(m.group(2)), int(m.group(1))) + (" %02d:%s" % (int(m.group(4)), m.group(5)) if m.group(4) else "")

def listovi(put, list_=0, sirovo=False):
    wb = openpyxl.load_workbook(put, read_only=True, data_only=True)
    ws = wb.worksheets[list_] if isinstance(list_, int) else wb[list_]
    ws.reset_dimensions()
    for r in ws.iter_rows(values_only=True):
        yield list(r) if sirovo else ["" if c is None else str(c).strip() for c in r]

def tablica(put, kljuc, list_=0, sirovo=False):
    """vrati (naslov, [dict po redu]) - red sa zaglavljem je prvi koji sadrži `kljuc`"""
    naslov, zag, out = "", None, []
    for i, r in enumerate(listovi(put, list_, sirovo)):
        s = ["" if c is None else str(c).strip() for c in r]
        if zag is None:
            if i == 0: naslov = s[0]
            if kljuc in s: zag = s
            continue
        if not any(s) or s[0].startswith("www.") or s[0] == "UKUPNO": continue
        out.append(dict(zip(zag, r if sirovo else s)))
    return naslov, out

# ---------- Kartični hoteli izravno s ChaSK admin portala (svježije od izvještaja "Trenutni status SCP konekcija"; samo čitanje)
CHASK = {"S1": "https://chask.dtgps.hr", "S2": "https://chask2.dtgps.hr"}
def _chask_prijava():
    """(korisnik, lozinka) iz varijabli okruženja CHASK_USER / CHASK_PASSWORD ili iz %LOCALAPPDATA%/DT_ulaz/chask_prijava.xml
    (PowerShell Export-Clixml, lozinka šifrirana za ovog Windows korisnika). Lozinka se nigdje ne ispisuje."""
    if os.environ.get("CHASK_USER") and os.environ.get("CHASK_PASSWORD"): return os.environ["CHASK_USER"], os.environ["CHASK_PASSWORD"]
    import ctypes, ctypes.wintypes as w
    b = open(os.path.join(os.environ["LOCALAPPDATA"], "DT_ulaz", "chask_prijava.xml"), "rb").read()
    x = b.decode("utf-16") if b[:2] in (bytes([255, 254]), bytes([254, 255])) else b.decode("utf-8-sig")
    kor = re.search(r'<S N="UserName">(.*?)</S>', x).group(1); raw = bytes.fromhex(re.search(r'<SS N="Password">([0-9a-fA-F]+)</SS>', x).group(1))
    class Blob(ctypes.Structure): _fields_ = [("n", w.DWORD), ("p", ctypes.POINTER(ctypes.c_char))]
    ul, iz = Blob(len(raw), ctypes.create_string_buffer(raw, len(raw))), Blob()
    if not ctypes.windll.crypt32.CryptUnprotectData(ctypes.byref(ul), None, None, None, None, 0, ctypes.byref(iz)): raise OSError("prijava se ne može dešifrirati")
    try: return kor, ctypes.string_at(iz.p, iz.n).decode("utf-16-le")
    finally: ctypes.windll.kernel32.LocalFree(iz.p)
def chask_hoteli(s):
    """[(tvrtka, hotel, utor)] s portala za server s; None ako portal nije dostupan (tada se čita izvještaj)."""
    import urllib.request
    try:
        kor, loz = _chask_prijava()
        def zovi(put, tijelo=None, token=None):
            z = urllib.request.Request(CHASK[s] + "/api/v1" + put, data=json.dumps(tijelo).encode() if tijelo else None,
                                       headers={"Content-Type": "application/json", **({"Authorization": "Bearer " + token} if token else {})})
            return json.load(urllib.request.urlopen(z, timeout=30))["data"]
        d = zovi("/admin/tacho/hotels", token=zovi("/auth/admin/login", {"username": kor, "password": loz})["session_token"])
        out = [(str((x.get("company") or {}).get("name") or "").strip(), str(h.get("place") or "").strip(), str(x.get("slot"))) for h in d["hotels"] for x in h.get("slots") or []]
        return out or None
    except Exception as e:
        print(f"SCP {s}: portal nije dostupan ({type(e).__name__}), čitam izvještaj", file=sys.stderr); return None

def par(mapa, uzorak):
    out = {}
    for f in glob.glob(os.path.join(mapa, uzorak)):
        m = re.search(r"S([12])(?!.*S[12])", os.path.splitext(os.path.basename(f))[0], re.I)
        if m: out["S" + m.group(1)] = f
    return out

def kategorija(g):
    Gg = g.upper()
    if Gg.startswith("AA_STANJE"): return "Skladište"
    if RE_IOS.match(g): return "IOS"
    if re.match(r"^AAA?_", Gg) or Gg.startswith("STONERIDGE"): return "Interno"
    return "Klijent"
def paket(opis, vrsta, tip, grupa, tvrtka):
    for naziv, rx in PAKETI:
        if re.search(rx, opis, re.I):
            return "DTD LIVE" if naziv == "DTD" and "LIVE" in (grupa + " " + tvrtka).upper() else naziv
    if vrsta.upper().startswith("DTD") or tip.upper().startswith("DTD"):
        return "DTD LIVE" if "LIVE" in (grupa + " " + tvrtka).upper() else "DTD"
    return "Nepoznat"
def partner(opis):
    for naziv, rx in PARTNERI:
        if re.search(rx, opis, re.I): return naziv
    return ""
MJESECI = ["sije[cč]", "velja[cč]", "o[zž]uj", "trav", "svib", "lip", "srp", "kolovoz", "ruj", "listopad", "studen", "prosin"]   # siječanj/siječnja ... prosinac/prosinca
# datum brojkama (16.10.2026) ili s mjesecom riječima (16. listopada 2026., 18.prosinac 2025.)
RE_DATUM = re.compile(r"(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})|(\d{1,2})\.?\s*(" + "|".join(m + r"\w*" for m in MJESECI) + r")\.?\s*(\d{4})", re.I)
RE_ISPRAVAK = re.compile(r"\bispr?(?:avak|avljen\w*)?\.?\s*$", re.I)     # "isp.", "ispr.", "isp", "ispravak" neposredno ispred datuma
def _mjesec(rijec):
    return next(i for i, m in enumerate(MJESECI, 1) if re.match(m, rijec, re.I))
PRESKOCI_DATUM = re.compile(r"na stanju|poslan|import", re.I)
def datum_ugradnje(opis):
    """prvi stvarni datum u Opisu vozila (dijelovi s 'na stanju', 'poslano', 'import' se preskaču); nepostojeći datum ili bez datuma -> ''.
    Datum iza 'isp.' / 'ispr.' ("ispr. 16. listopada 2026.") je ispravak stare ugradnje, a ne ugradnja: preskače se. Ako prije njega nema drugog datuma,
    vozilo ostaje bez datuma ugradnje (stara ugradnja)."""
    for dio in re.split(r"[,;\n]", opis or ""):
        if PRESKOCI_DATUM.search(dio): continue
        for m in RE_DATUM.finditer(dio):
            if RE_ISPRAVAK.search(dio[:m.start()]): continue
            if m.group(1): d, mj, g = int(m.group(1)), int(m.group(2)), int(m.group(3))
            else: d, mj, g = int(m.group(4)), _mjesec(m.group(5)), int(m.group(6))
            try: return dt.date(g, mj, d).isoformat() if 2010 <= g <= 2035 else ""
            except ValueError: return ""
    return ""
def sati(v):
    if isinstance(v, dt.timedelta): return round(v.total_seconds() / 3600, 1)
    if isinstance(v, dt.time): return round(v.hour + v.minute / 60, 1)
    if isinstance(v, (int, float)): return round(v * 24, 1)
    m = re.match(r"(?:(\d+) days?, )?(\d+):(\d+)", str(v or "")); 
    return round(int(m.group(1) or 0) * 24 + int(m.group(2)) + int(m.group(3)) / 60, 1) if m else 0

RE_ODLAZI = re.compile(r"^AAA?_\s*(TREBA SKINUTI|PRIVREMENI PREKID)", re.I)   # oznaka u stupcu Tvrtka: klijent odlazi ili je u prekidu
RE_ISKLJ = re.compile(r"nema ure[đd]aja|makni|interna tvrtka", re.I)
RE_OIB = re.compile(r"\b(?:[A-Z]{2})?\d{8,11}\b")
VRSTA = {"Automatski izvještaji (Opis)": "A", "Vozači (grupa vozača)": "V", "Card Hotel": "C", "Artronic": "R"}
IZVOR = {v: k for k, v in VRSTA.items()}

def ucitaj_komercijaliste(mapa):
    """Šifra -> ime i prezime iz Komercijalisti.xls / .xlsx (stari .xls format čita xlrd, pravi .xlsx openpyxl)."""
    for ime in ("Komercijalisti.xls", "Komercijalisti.xlsx"):
        put = os.path.join(mapa, ime)
        if not os.path.exists(put):
            continue
        redovi = []
        try:
            import xlrd
            sh = xlrd.open_workbook(put).sheet_by_index(0)
            redovi = [sh.row_values(i) for i in range(sh.nrows)]
        except Exception:
            try:
                import openpyxl
                ws = openpyxl.load_workbook(put, read_only=True, data_only=True).worksheets[0]
                ws.reset_dimensions()
                redovi = [list(r) for r in ws.iter_rows(values_only=True)]
            except Exception:
                continue
        if not redovi:
            continue
        z = [str(x or "").strip() for x in redovi[0]]
        if "Šifra" not in z or "Ime korisnika" not in z:
            continue
        a, b = z.index("Šifra"), z.index("Ime korisnika")
        m = {}
        for r in redovi[1:]:
            s = r[a]
            if isinstance(s, float):
                s = str(int(s))
            s = str(s or "").strip()
            n = str(r[b] or "").strip()
            if s and n:
                m[s.zfill(4)] = n
        if m:
            return m
    return {}


def ucitaj_nazive(mapa):
    """Čita DT_nazivi_tvrtki*.xlsx iz mape: ručne ispravke (listovi Nespojeno i Ručni ispravci), isključenja (Isključeno) i ispravne nazive (Nazivi).
    Čita se datoteka čije je ime zadnje po abecedi. Ako ona još nema list 'Ručni ispravci' (starija verzija tablice), čitaju se sve, starije prve."""
    out = {"datoteka": "", "isp": {}, "isklj": {}, "alias": {}, "nazivi_upis": {}, "pomaknuto": 0}
    dat = sorted(glob.glob(os.path.join(mapa, "DT_nazivi_tvrtki*.xlsx")))
    if not dat: return out
    out["datoteka"] = os.path.basename(dat[-1])
    if "Ručni ispravci" in openpyxl.load_workbook(dat[-1], read_only=True).sheetnames: dat = dat[-1:]
    stup = "Ispravna tvrtka ili OIB (upiši)"
    for put in dat:
        wb = openpyxl.load_workbook(put, read_only=True, data_only=True)
        def redovi(ime):
            if ime not in wb.sheetnames: return []
            R = [["" if c is None else str(c).strip() for c in r] for r in wb[ime].iter_rows(values_only=True)]
            return [dict(zip(R[0], r)) for r in R[1:] if any(r)] if R else []
        isklj_tu = set()
        for list_ in ("Ručni ispravci", "Nespojeno"):
            N = redovi(list_)
            # unos koji je skliznuo za koji red: upisani naziv jednak je nazivu u izvoru nekog drugog reda grupa vozača
            poz = {norm(r["Naziv u izvoru"]): i for i, r in enumerate(N) if VRSTA.get(r["Izvor"]) == "V"}
            upis = [r.get(stup, "") for r in N]; novi = list(upis)
            for i, r in enumerate(N):
                if VRSTA.get(r["Izvor"]) != "V" or not upis[i] or norm(upis[i]) == norm(r["Naziv u izvoru"]): continue
                k = poz.get(norm(upis[i]))
                if k is None or k == i: continue
                if novi[i] == upis[i]: novi[i] = ""
                novi[k] = upis[i]; out["pomaknuto"] += 1
            for r, u in zip(N, novi):
                v = VRSTA.get(r["Izvor"]); nap = r.get("Napomena (upiši)", "")
                if not v: continue
                kl = (v, r["Server / OIB u izvoru"] if v in "AV" else oib_cisti(r["Server / OIB u izvoru"]), norm(r["Naziv u izvoru"]))
                out["isp"].pop(kl, None); out["isklj"].pop(kl, None)
                if RE_ISKLJ.search(nap): out["isklj"][kl] = nap; isklj_tu.add(kl); continue
                o = oib_cisti(u) if oib_ok(oib_cisti(u)) else next((oib_cisti(x) for x in RE_OIB.findall(nap.upper()) if oib_ok(oib_cisti(x))), "")
                if u or nap or o: out["isp"][kl] = {"upis": u, "nap": nap, "oib": o}
        if "Isključeno" in wb.sheetnames:   # list Isključeno je mjerodavan: red obrisan iz njega više nije isključen
            tu = {}
            for r in redovi("Isključeno"):
                v = VRSTA.get(r.get("Izvor", ""))
                if v: tu[(v, r["Server / OIB u izvoru"] if v in "AV" else oib_cisti(r["Server / OIB u izvoru"]), norm(r["Naziv u izvoru"]))] = r.get("Razlog", "") or "isključeno"
            out["isklj"] = {k: v for k, v in out["isklj"].items() if k in tu or k in isklj_tu}; out["isklj"].update(tu)
        for r in redovi("Nazivi"):
            o = oib_cisti(r.get("OIB", "")); u = r.get("Ispravan naziv (upiši)", ""); nap = r.get("Napomena (upiši)", "")
            if u.startswith("="): u = r.get("Prijedlog naziva", "")      # formula bez spremljene vrijednosti
            auto = nap.startswith("Izvještaj spojen po e-mailu")
            if o and (u or (nap and not auto)):
                out["nazivi_upis"][o] = (u, "" if auto else nap)
                if u: out["alias"][o] = u
    return out

def glavno(mapa, danas):
    izvori = {}
    RU = ucitaj_nazive(mapa)
    # ---------- šifrarnik
    _, sif = tablica(os.path.join(mapa, "Sifrarnik_poslovnih_partnera.xlsx"), "Šifra")
    sifr = {}
    for r in sif:
        o = oib_cisti(str(r.get("Oib", "") or "").strip().lstrip("*"))   # strane tvrtke u šifrarniku imaju * ispred poreznog broja (*SI82730679)
        if not oib_ok(o) or r.get("Status", "").upper() == "NEAKTIVAN": continue
        if o not in sifr or r["Šifra"] > sifr[o]["Šifra"]: sifr[o] = r
    izvori["Šifrarnik"] = {"redova": len(sif)}
    KOM = ucitaj_komercijaliste(mapa)
    izvori["Komercijalisti"] = {"redova": len(KOM)}
    def kom_ime(x):
        x = str(x or "").strip()
        return KOM.get(x.zfill(4), x) if x else ""
    sif_naziv = lambda o: (sifr[o]["Naziv"] + (" " + sifr[o]["Naziv2"] if sifr[o].get("Naziv2") else "")) if o in sifr else ""
    sif_po_nazivu, sif_svi = collections.defaultdict(set), {}   # P1: naziv partnera (i bez vlasnika) -> OIB-i iz šifrarnika, i NEAKTIVNI (bivši partneri)
    for r in sif:
        o = oib_cisti(str(r.get("Oib", "") or "").strip().lstrip("*"))
        if not oib_ok(o): continue
        nm = r["Naziv"] + (" " + r["Naziv2"] if r.get("Naziv2") else "")
        sif_svi.setdefault(o, nm + (" [NEAKTIVAN]" if r.get("Status", "").upper() == "NEAKTIVAN" else ""))
        for x in {norm3(nm), norm3(bez_vl(nm))} - {""}: sif_po_nazivu[x].add(o)
    # ---------- pregled postavki
    voz, vidx, grp_oib = [], {}, collections.defaultdict(collections.Counter)
    for s, f in sorted(par(mapa, "Pregled_postavki_vozila*.xlsx").items()):
        zag = None
        for r in listovi(f):
            if zag is None:
                if "Grupa vozila" in r: zag = ["Vozilo"] + r[1:]
                continue
            d = dict(zip(zag, r))
            if not d.get("IMEI"): continue
            g, o = d["Grupa vozila"], oib_cisti(d["OIB tvrtke"])
            kat = kategorija(g)
            ozn = ""
            if kat == "Klijent" and re.match(r"^AAA?_", d["Tvrtka"].upper()):
                # grupa je pravi klijent, a u Tvrtki je AA_ oznaka. "Treba skinuti uređaje" i "privremeni prekid" ostaju uz tvrtku (po grupi vozila)
                # s oznakom; ne broje se u aktivna vozila i nemaju paket. Ostale AA_ oznake (testiranje, arhiva) se ne prikazuju.
                if RE_ODLAZI.match(d["Tvrtka"]): kat, ozn = "Odlazi", re.sub(r"^AAA?_\s*", "", d["Tvrtka"]).strip().lower()
                else: kat = "Interno"
            v = {"s": s, "g": g, "v": d["Vozilo"], "t": "" if kat == "Odlazi" else d["Tvrtka"], "oib": o if oib_ok(o) else "", "kat": kat, "ozn": ozn,
                 "p": "-" if kat in ("Skladište", "Interno", "Odlazi") else paket(d["Opis vozila"], d["Vrsta uređaja"], d["Tip vozila"], g, d["Tvrtka"]),
                 "u": d["Vrsta uređaja"] or "NIJE SE JAVIO", "st": "Demontirano" if d["IMEI"].upper().endswith("X") else ("Aktivno" if d["Aktivno"] == "Da" else "Neaktivno"),
                 "par": partner(d["Opis vozila"]), "op": d["Opis vozila"].replace("\n", "; ")[:110], "du": datum_ugradnje(d["Opis vozila"]),
                 "mail": mailovi(d.get("E-Mail tvrtke"), d.get("Adresa tvrtke")),      # pravi mail je u stupcu pored; dtd@ u "E-Mail tvrtke" znači uslugu SoTah
                 "sotah": "dtd@" + DT_MAIL in d.get("E-Mail tvrtke", "").lower(),
                 "imei": str(d["IMEI"] or "").strip(), "sim": str(d.get("Data broj (CSD)") or "").strip(),      # SIM = stupac "Data broj (CSD)"
                 # uređaj se prepoznaje po početnim znamenkama IMEI-ja i vanjske šifre (bez X, crtica i dodataka na kraju)
                 "ur_id": {m.group(0) for x in (d["IMEI"], d.get("Vanjska šifra", "")) for m in [re.match(r"\d{14,}", str(x or "").strip())] if m}}
            voz.append(v); vidx.setdefault((s, norm(g), norm(d["Vozilo"])), v)
            if v["oib"]: grp_oib[(s, norm(g))][v["oib"]] += 1
    izvori["Pregled postavki"] = {"redova": len(voz)}
    # ---------- isti uređaj aktivan na oba servera (kod klijenta ili na stanju). Arhiva, testiranje, neaktivni i demontirani (X) se ne gledaju.
    ur_akt = collections.defaultdict(lambda: collections.defaultdict(list))
    for v in voz:
        if v["st"] == "Aktivno" and v["kat"] != "Interno":
            for i in v["ur_id"]: ur_akt[i][v["s"]].append(v)
    dupli, vec = [], set()
    for i, x in sorted(ur_akt.items()):
        if len(x) < 2: continue
        kl = tuple(sorted((s, v["g"], v["v"]) for s, vv in x.items() for v in vv))
        if kl in vec: continue
        vec.add(kl)
        dupli.append({"uredjaj": i, "vozila": [{"s": s, "g": v["g"], "v": v["v"], "t": v["t"], "kat": v["kat"], "op": v["op"]} for s, vv in sorted(x.items()) for v in vv]})
    for v in voz:   # tvrtka = OIB + server (ista tvrtka na S1 i S2 su dvije stavke); bez OIB-a: OIB grupe ili sama grupa
        c = grp_oib.get((v["s"], norm(v["g"])))
        o = v["oib"] or (c.most_common(1)[0][0] if c else "")
        # skladište (AA_STANJE) nikad nije dio tvrtke klijenta: jedan uređaj na stanju s upisanom tvrtkom inače cijelo skladište veže uz nju
        if v["kat"] == "Skladište": o = ""
        v["o"] = o; v["k"] = f"{o}|{v['s']}" if o else f"G:{v['s']}:{norm(v['g'])}"
    # ---------- greške
    n = 0
    for s, f in par(mapa, "Greske_preuzimanja*.xlsx").items():
        nas, rows = tablica(f, "Grupa", sirovo=True)
        izvori.setdefault("Greške preuzimanja", {"redova": 0, "datum": {}})["datum"][s] = stiglo(f)
        for r in rows:
            v = vidx.get((s, norm(r["Grupa"]), norm(r["Vozilo"]))); n += 1
            if v: v["gr"] = {"kod": "" if r.get("Najčešća greška autorizacije") in (None, "") else str(r.get("Najčešća greška autorizacije")).split(".")[0], "pn": d16(r.get("Primitak naredbe")), "h": sati(r.get("Vrijeme pod kontaktom"))}
    izvori["Greške preuzimanja"]["redova"] = n
    # ---------- tahograf
    n = 0
    for s, f in par(mapa, "Izvjestaj_vozila_prema_tahografu*.xlsx").items():
        nas, rows = tablica(f, "Grupa", sirovo=True)
        izvori.setdefault("Izvještaj prema tahografu", {"redova": 0, "datum": {}})["datum"][s] = stiglo(f)
        for r in rows:
            v = vidx.get((s, norm(r["Grupa"]), norm(r["Naziv vozila"]))); n += 1
            if v: v["th"] = {"zp": d10(r.get("Zadnje preuzimanje")), "ib": d10(r.get("Istek baždarenja")), "bez": "Nema očitanja" in str(r.get("Marka tahografa") or ""),
                             "kp": str(r.get("Kartica poduzeća") or "").strip(), "np": str(r.get("Naziv poduzeća") or "").strip(),   # kartica poduzeća očitana iz tahografa
                             "rg": str(r.get("Registracija") or "").strip(), "vin": str(r.get("Broj šasije") or "").strip(),          # registracija i VIN upisani u tahograf pri baždarenju
                             "mm": "" if str(r.get("Marka i model vozila") or "").strip().upper() in BEZ_MODELA else str(r.get("Marka i model vozila") or "").strip(),
                             "mt": "" if "Nema očitanja" in str(r.get("Marka tahografa") or "") else " ".join((str(r.get("Marka tahografa") or "") + " " + str(r.get("Verzija tahografa") or "")).split()),   # model tahografa = marka + verzija
                             "live": d16hr(next((x for k, x in r.items() if k.strip().lower() == "najnoviji live podatak"), None))}   # kolona "Najnoviji Live podatak" (S1 i S2)
    izvori["Izvještaj prema tahografu"]["redova"] = n
    # ---------- stanje preuzimanja
    n = 0
    for s, f in par(mapa, "Pregled_stanja_preuzimanja*.xlsx").items():
        zag, g, vz, nas = None, "", "", ""
        for i, r in enumerate(listovi(f, sirovo=True)):
            if zag is None:
                if i == 0: nas = str(r[0] or "")
                if r and r[0] == "Grupa": zag = True
                continue
            r = list(r) + [None] * (13 - len(r))          # read_only način reže prazne ćelije na kraju reda
            if str(r[0] or "").startswith("www"): continue
            if not str(r[5] or "").strip(): continue      # red sa zbrojem po vozilu
            if str(r[0] or "").strip(): g = str(r[0])
            if str(r[1] or "").strip(): vz = str(r[1])
            n += 1
            v = vidx.get((s, norm(g), norm(vz)))
            if not v: continue
            x = v.setdefault("sp", {"z": 0, "ok": 0, "zad": ""})
            x["z"] += 1
            if d10(r[11]): x["ok"] += 1; x["zad"] = max(x["zad"], d10(r[11]))
        x = izvori.setdefault("Stanje preuzimanja", {"redova": 0, "datum": {}, "razdoblje": {}})
        x["datum"][s] = stiglo(f); x["razdoblje"][s] = " – ".join(re.findall(r"\d{2}\.\d{2}\.\d{4}", nas)[:2])   # razdoblje koje izvještaj pokriva (iz naslova)
    izvori["Stanje preuzimanja"]["redova"] = n
    # ---------- tvrtke
    T_, po_oibu = {}, collections.defaultdict(list)
    for v in voz:
        if v["kat"] not in ("Klijent", "IOS", "Skladište", "Odlazi"): continue      # ostale AA_ grupe se ne prikazuju
        if v["k"] not in T_:
            T_[v["k"]] = {"k": v["k"], "oib": v["o"], "s": v["s"], "naz": collections.Counter(), "grupe": set(), "v": [], "izv": set(), "izvm": set(), "rucni": 0, "voz": [], "kart": [], "scp": [],
                          "mail": set(), "sotah": False, "n_gvz": set(), "gvz": {}, "n_izv": {}, "n_ch": set(), "n_art": set()}
            if v["o"]: po_oibu[v["o"]].append(v["k"])
        t = T_[v["k"]]
        t["naz"][v["t"] or v["g"]] += 1; t["grupe"].add(v["g"]); t["v"].append(v)
        t["mail"].update(v["mail"]); t["sotah"] = t["sotah"] or v["sotah"]
    naziv_k, naziv_n, naziv2, naziv3, mail_k = {}, {}, collections.defaultdict(set), collections.defaultdict(set), collections.defaultdict(set)
    naziv4 = collections.defaultdict(set)
    naziv5, naziv6 = collections.defaultdict(set), collections.defaultdict(set)   # P3: naziv bez vlasnika -> {(tvrtka, ima vlasnika)}; naziv bez riječi VL. -> {tvrtka}
    for t in T_.values():
        s = t["s"]
        imena = {x for v in t["v"] for x in (v["g"], v["t"]) if x}
        if all(v["kat"] != "Skladište" for v in t["v"]): imena |= {sif_naziv(t["oib"]), RU["alias"].get(t["oib"], "")} - {""}   # naziv iz šifrarnika i ručno upisani ispravan naziv
        broj = collections.Counter(x for v in t["v"] for x in {norm(v["g"]), norm(v["t"])} if x)   # koliko vozila tvrtke nosi taj naziv
        for ime in imena:
            # isti naziv kod dvije tvrtke na istom serveru (npr. grupa jedne nosi ime druge): pripada onoj s više vozila pod tim nazivom
            if broj[norm(ime)] > naziv_n.get((s, norm(ime)), -1): naziv_k[(s, norm(ime))] = t["k"]; naziv_n[(s, norm(ime))] = broj[norm(ime)]
            naziv2[(s, norm2(ime))].add(t["k"]); naziv3[(s, norm3(ime))].add(t["k"]); naziv4[(s, norm4(ime))].add(t["k"])
            j = norm3(bez_vl(ime))
            if j: naziv5[(s, j)].add((t["k"], j != norm3(ime)))
            if norm6(ime): naziv6[(s, norm6(ime))].add(t["k"])
        for v in t["v"]:
            if v["kat"] != "Skladište":
                for ml in v["mail"]: mail_k[(s, ml)].add(t["k"])
    def po_nazivu(s, ime):
        k = naziv_k.get((s, norm(ime)))
        if k: return k, "naziv"
        c = naziv2.get((s, norm2(ime)))
        if c and len(c) == 1: return next(iter(c)), "naziv bez interpunkcije"
        c = naziv3.get((s, norm3(ime))) if norm3(ime) else None
        return (next(iter(c)), "naziv bez pravnog oblika") if c and len(c) == 1 else (None, "")
    def po_nazivu_sire(s, ime):
        """Kad po_nazivu ne nađe: P2 podgrupa iste tvrtke, P3 vlasnik ("vl. ...") napisan samo s jedne strane.
        Uvijek samo jedna tvrtka na istom serveru; ako obje strane imaju vlasnika (a nazivi se razlikuju), ne spaja se."""
        for x in podgrupe(ime):
            k, _ = po_nazivu(s, x)
            if k: return k, "podgrupa tvrtke"
        j = norm3(bez_vl(ime)); ima = j != norm3(ime)
        if j:
            c = {k for k, iv in naziv5.get((s, j), ()) if not (ima and iv)}
            if len(c) == 1: return next(iter(c)), "naziv bez vlasnika"
        c = naziv6.get((s, norm6(ime))) if norm6(ime) else None
        if c and len(c) == 1: return next(iter(c)), "naziv bez oznake VL."
        return None, ""
    # P4: nazivi tvrtki koje su samo u AA_ testiranju / arhivi (grupa klijenta s AA_ oznakom u Tvrtki ili AA_ grupa bez prefiksa)
    aa_naz = {(v["s"], norm3(x)) for v in voz if v["kat"] == "Interno"
              for x in {v["g"], re.sub(r"^AAA?_(?:ARHIVA|TESTIRANJE|TEST)?\s*[-_]?\s*", "", v["g"], flags=re.I)} if norm3(x)}
    nesp, isklj, rucno = collections.OrderedDict(), collections.OrderedDict(), collections.OrderedDict()
    def zapamti(kl, vrsta, kljuc, ime, r, k):   # ručni ispravak koji je uspio: čuva se u listu 'Ručni ispravci'
        e = rucno.setdefault(kl, {"izvor": IZVOR[vrsta], "kljuc": kljuc, "ime": ime, "upis": r.get("upis", ""), "nap": r.get("nap", ""), "na": k, "n": 0}); e["n"] += 1
    def nadji(vrsta, s, ime, mail=""):
        """naziv grupe/tvrtke -> naziv bez interpunkcije -> e-mail jedne tvrtke -> ručni ispravak iz DT_nazivi_tvrtki.
        Vraća (ključ tvrtke | None, način). Ne spaja preko servera."""
        k, kako = po_nazivu(s, ime)
        if k: return k, kako
        kand = set()
        for ml in mailovi(mail):
            c = mail_k.get((s, ml))
            if c and len(c) == 1: kand |= c
        if len(kand) == 1: return next(iter(kand)), "e-mail"
        kl = (vrsta, s, norm(ime))
        if kl in RU["isklj"]:
            e = isklj.setdefault(kl, {"izvor": IZVOR[vrsta], "kljuc": s, "ime": ime, "n": 0, "razlog": RU["isklj"][kl]}); e["n"] += 1
            return None, "isključeno"
        r = RU["isp"].get(kl, {}); stanje = ""
        if r.get("oib"):
            if f"{r['oib']}|{s}" in T_: zapamti(kl, vrsta, s, ime, r, f"{r['oib']}|{s}"); return f"{r['oib']}|{s}", "ručno (OIB)"
            stanje = "OIB upisan, ali te tvrtke nema na " + s + (" (ima je na drugom serveru)" if r["oib"] in po_oibu else " ni u Pregledu postavki")
        elif r.get("upis"):
            k, _ = po_nazivu(s, r["upis"])
            if k: zapamti(kl, vrsta, s, ime, r, k); return k, "ručno (naziv)"
            stanje = "naziv upisan, tvrtke nema u Pregledu postavki" + (" na " + s if po_nazivu("S2" if s == "S1" else "S1", r["upis"])[0] else "")
        else:
            k, kako = po_nazivu_sire(s, ime)     # P2 / P3 (samo kad nema ručnog unosa)
            if k: return k, kako
            d = "S2" if s == "S1" else "S1"
            if po_nazivu(d, ime)[0] or po_nazivu_sire(d, ime)[0]: stanje = "isti naziv postoji na drugom serveru"   # P5
        if vrsta == "V" and norm4(ime):   # grupa vozača: zadnji pokušaj bez oznake LIVE / GPS (npr. "X d.o.o. - LIVE" -> "X d.o.o.")
            c = naziv4.get((s, norm4(ime)))
            if c and len(c) == 1: return next(iter(c)), "naziv bez oznake LIVE/GPS"
        sif_o = ""
        if not r and not stanje:
            # P4: testna / neaktivna grupa ili tvrtka koja je samo u AA_ testiranju / arhivi -> Isključeno, bez ručnog unosa
            if RE_TESTNA.search(ime) or (s, norm3(ime)) in aa_naz:
                e = isklj.setdefault(kl, {"izvor": IZVOR[vrsta], "kljuc": s, "ime": ime, "n": 0, "razlog": "automatski: testna, neaktivna ili AA_ grupa"}); e["n"] += 1
                return None, "isključeno"
            # P1: partner iz šifrarnika čiji OIB nema nijedno vozilo ni na S1 ni na S2 -> izdvojeni popis "Bez vozila u SkyTracku"
            oo = set().union(*(sif_po_nazivu.get(x, set()) for x in {norm3(ime), norm3(bez_vl(ime)), norm4(ime), norm3(bez_vl(bez_oznake(ime)))} - {""}))
            if oo and not oo & set(po_oibu): sif_o = ", ".join(sorted(oo))
        e = nesp.setdefault(kl, {"izvor": IZVOR[vrsta], "kljuc": s, "ime": ime, "mail": mail, "n": 0, "upis": r.get("upis", ""), "nap": r.get("nap", ""), "stanje": stanje}); e["n"] += 1
        if sif_o: e["sif_oib"] = sif_o; e["sif_naz"] = " | ".join(cisti_naziv(sif_naziv(o) or sif_svi.get(o, "")) for o in sif_o.split(", "))
        return None, ""
    # ---------- automatika
    n, nacin = 0, collections.Counter()
    for s, f in par(mapa, "Pregled_automatskog_izvje*.xlsx").items():
        nas, rows = tablica(f, "Naziv")
        izvori.setdefault("Pregled automatike", {"redova": 0, "datum": {}})["datum"][s] = stiglo(f)
        for r in rows:
            n += 1
            if r["Opis"].upper().startswith("AA") and not po_nazivu(s, r["Opis"])[0]: continue
            k, kako = nadji("A", s, r["Opis"], r["E-mail"])
            if not r["Raspored"].startswith("M"):
                # isti izvještaj stiže i na e-mail drugih tvrtki, pod tuđim nazivom: kod njih se vodi kao "Izvještaji preko e-maila"
                for ml in mailovi(r["E-mail"]):
                    for k2 in mail_k.get((s, ml), ()):
                        if k2 != k: T_[k2]["izvm"].add(IZVJ.get(r["Naziv"], r["Naziv"]))
            if not k: continue
            nacin[kako] += 1; T_[k]["n_izv"].setdefault(r["Opis"], kako)
            if r["Raspored"].startswith("M"): T_[k]["rucni"] += 1; continue
            T_[k]["izv"].add(IZVJ.get(r["Naziv"], r["Naziv"]))
    izvori["Pregled automatike"].update(redova=n, nacin=dict(nacin))
    # ---------- vozači
    n = arh = n_ozn = 0
    for s, f in par(mapa, "Pregled_svojstava_voza*.xlsx").items():
        _, rows = tablica(f, "Ime i prezime", sirovo=True)
        for r in rows:
            n += 1; g = str(r["Grupa"] or "").strip()
            if g.upper().startswith("AA") and not po_nazivu(s, g)[0]: arh += 1; continue
            k, kako = nadji("V", s, g)
            if not k: continue
            if kako == "naziv bez oznake LIVE/GPS": n_ozn += 1
            T_[k]["voz"].append([str(r["Ime i prezime"] or "").strip(), d10(r.get("Istek kartice")), g]); T_[k]["n_gvz"].add(g)
            e = T_[k]["gvz"].setdefault(g, [0, kako]); e[0] += 1
    izvori["Svojstva vozača"] = {"redova": n, "arhiva": arh, "bez_oznake": n_ozn}
    # ---------- SCP: kartični hoteli izravno s ChaSK portala; ako portal nije dostupan, iz izvještaja "Trenutni status SCP konekcija".
    # Portal nema OIB, pa se OIB uzima iz izvještaja po nazivu tvrtke, a tvrtka koje u izvještaju još nema spaja se po nazivu.
    # Konekcija ide na stavku istog servera, ako postoji.
    n = 0; scp_dat = par(mapa, "Trenutni_status_SCP*.xlsx"); izvori["SCP konekcije"] = {"redova": 0, "datum": {}, "izvor": {}, "bez_tvrtke": 0}
    for s in sorted(set(scp_dat) | set(CHASK)):
        rows = tablica(scp_dat[s], "Tvrtka")[1] if s in scp_dat else []
        oib_naz = {norm(r["Tvrtka"]): oib_cisti(r["OIB"]) for r in rows}
        portal = None if os.environ.get("DT_SCP_BEZ_PORTALA") else chask_hoteli(s)
        if portal is not None:
            red = [(ime, oib_naz.get(norm(ime), ""), hotel, slot) for ime, hotel, slot in portal]
            izvori["SCP konekcije"]["datum"][s] = dt.datetime.now().strftime("%d.%m.%Y %H:%M"); izvori["SCP konekcije"]["izvor"][s] = "portal"
        elif rows:
            red = [(r["Tvrtka"], oib_cisti(r["OIB"]), r["Korisnik"], r["Slot"]) for r in rows]
            izvori["SCP konekcije"]["datum"][s] = stiglo(scp_dat[s]); izvori["SCP konekcije"]["izvor"][s] = "izvještaj"
        else: continue
        for ime, o, hotel, slot in red:
            n += 1
            kljucevi = ([f"{o}|{s}"] if f"{o}|{s}" in T_ else po_oibu.get(o, [])) if o else []
            if not kljucevi and portal is not None and norm(ime) not in oib_naz:   # samo tvrtka koje u izvještaju još nema
                k = po_nazivu(s, ime)[0]; kljucevi = [k] if k else []
                if not kljucevi: izvori["SCP konekcije"]["bez_tvrtke"] += 1
            for k in kljucevi: T_[k]["scp"].append([s, hotel, slot])
    izvori["SCP konekcije"]["redova"] = n
    # ---------- Card Hotel i Artronic (po OIB-u; vide se na stavkama oba servera). Artronic: bez korisničkih imena i lozinki.
    def po_oib_izvoru(vrsta, o, ime):
        if o in po_oibu: return po_oibu[o]
        kl = (vrsta, o, norm(ime))
        if kl in RU["isklj"]:
            e = isklj.setdefault(kl, {"izvor": IZVOR[vrsta], "kljuc": o, "ime": ime, "n": 0, "razlog": RU["isklj"][kl]}); e["n"] += 1
            return []
        r = RU["isp"].get(kl, {}); stanje = ""
        if not r:   # OIB-a nema u Pregledu postavki: isti naziv kod točno jedne tvrtke kojoj u SkyTracku nije upisan OIB
            kk = {k for s in ("S1", "S2") for k in [po_nazivu(s, ime)[0]] if k and not T_[k]["oib"]}
            if len(kk) == 1: return list(kk)
        if r.get("oib"):
            if r["oib"] in po_oibu: zapamti(kl, vrsta, o, ime, r, po_oibu[r["oib"]][0]); return po_oibu[r["oib"]]
            stanje = "OIB upisan, ali te tvrtke nema u Pregledu postavki"
        elif r.get("upis"):
            kk = {k for s in ("S1", "S2") for k in [po_nazivu(s, r["upis"])[0]] if k}
            oo = {T_[k]["oib"] for k in kk}
            if len(oo) == 1 and "" not in oo: zapamti(kl, vrsta, o, ime, r, po_oibu[next(iter(oo))][0]); return po_oibu[next(iter(oo))]
            if len(kk) == 1: zapamti(kl, vrsta, o, ime, r, next(iter(kk))); return list(kk)
            stanje = "naziv upisan, tvrtke nema u Pregledu postavki"
        e = nesp.setdefault(kl, {"izvor": IZVOR[vrsta], "kljuc": o, "ime": ime, "mail": "", "n": 0, "upis": r.get("upis", ""), "nap": r.get("nap", ""), "stanje": stanje}); e["n"] += 1
        return []
    f = os.path.join(mapa, "TABLICA CARD HOTEL_automatsko.xlsx"); n = 0; ch_po_oib = collections.defaultdict(list)
    if os.path.exists(f):
        _, rows = tablica(f, "BROJ KARTICE", sirovo=True)
        for r in rows:
            o = oib_cisti(r.get("OIB")); ime = str(r.get("TVRTKA") or "").strip(); n += 1
            if not ime: continue
            dat = d10(r.get("DATUM")); dana = ""
            if dat: dana = (dt.date.fromisoformat(dat) - danas).days
            kart = [str(r.get("LOKACIJA") or ""), str(r.get("SLOT") or "").split(".")[0], dat, dana, str(r.get("STATUS") or ""), str(r.get("BROJ KARTICE") or "")]
            ch_po_oib[o].append(kart)
            kk = po_oib_izvoru("C", o, ime)
            for k in kk: T_[k]["kart"].append(kart); T_[k]["n_ch"].add(ime)
            if not kk and ("C", o, norm(ime)) in nesp: nesp[("C", o, norm(ime))].setdefault("kart", []).append(kart + [str(r.get("NAPOMENA") or "").strip()])
        izvori["Card Hotel"] = {"redova": n}
    f = os.path.join(mapa, "ARTRONIC_BAZA PODATAKA.xlsx"); n = 0
    if os.path.exists(f):
        _, rows = tablica(f, "TVRTKA", list_="SkyTrack_Korisnici")
        for r in rows:
            o = oib_cisti(r.get("OIB", "")); ime = r.get("TVRTKA", ""); n += 1
            if not ime: continue
            for k in po_oib_izvoru("R", o, ime):
                T_[k]["n_art"].add(ime)
                if "art" not in T_[k]:
                    T_[k]["art"] = {x: r.get(y, "") for x, y in (("paket", "Paket"), ("vrsta", "LIVE/DTGPS"), ("poc", "Početak"), ("kraj", "Kraj"),
                                                                 ("ob", "Obnova"), ("ob2", "Obnova 2"), ("chask", "ChaSK usluge"), ("nap", "NAPOMENA"))}
        izvori["Artronic"] = {"redova": n}
    # ---------- izdvojeni popisi: nisu za ručno spajanje, pa se ne broje u nespojeno (red s ručnim unosom ostaje u nespojenom)
    #   - isti naziv postoji samo na drugom serveru: S1 i S2 se nikad ne spajaju, to je ostatak za čišćenje u SkyTracku
    #   - kartica tvrtke koja nema vozila u Pregledu postavki: u ladici (ne mora se spajati) ili još u slotu hotela (za provjeru)
    izdvojeno = []
    for kl, e in list(nesp.items()):
        if e["upis"] or e["nap"]: continue
        if e["stanje"] == "isti naziv postoji na drugom serveru": e["popis"] = "Ostaci na drugom serveru"
        elif kl[0] == "C" and e.get("kart"):
            ladica = all("LADICA" in (k[0] + " " + k[4]).upper() for k in e["kart"])
            e["popis"] = "Kartice u ladici" if ladica else "Kartice u hotelu bez vozila"
        elif e.get("sif_oib"): e["popis"] = "Bez vozila u SkyTracku"; e["kart"] = [k for o in e["sif_oib"].split(", ") for k in ch_po_oib.get(o, [])]   # P1
        elif kl[0] == "R": e["popis"] = "Artronic bez vozila"   # P6: OIB iz Artronica nema vozila u Pregledu postavki
        else: continue
        izdvojeno.append(e); del nesp[kl]
    izvori["Pregled automatike"]["nespojeno"] = sum(e["n"] for e in nesp.values() if e["izvor"] == IZVOR["A"])
    izvori["Svojstva vozača"]["nespojeno"] = sum(e["n"] for e in nesp.values() if e["izvor"] == IZVOR["V"])
    izvori["Svojstva vozača"]["iskljuceno"] = sum(e["n"] for e in isklj.values() if e["izvor"] == IZVOR["V"])
    izvori["Ručni ispravci"] = {"datoteka": RU["datoteka"], "ispravaka": len(RU["isp"]), "iskljucenja": len(RU["isklj"]), "pomaknuto": RU.get("pomaknuto", 0)}
    # ---------- sažetak po tvrtki
    out, nazivi, VC = [], {}, ["s", "g", "v", "p", "u", "st", "op"]
    za90 = (danas + dt.timedelta(days=90)).isoformat(); dn = danas.isoformat()
    def bez_live(v):
        """1 ako je vozilo aktivno, nije za skidanje / u prekidu, nalazi se u Izvještaju vozila prema tahografu, a kolona 'Najnoviji Live podatak' mu je prazna."""
        return 1 if v["st"] == "Aktivno" and v["kat"] != "Odlazi" and "th" in v and not v["th"].get("live") else 0
    def reg_razlicita(v):
        """1 ako se registracija iz tahografa ne nalazi u nazivu vozila iz SkyTracka. Uspoređuju se samo slova i znamenke (bez razmaka, crtica i kvačica),
        pa napomena iza registracije u nazivu ("ZG 1234 AB - stoji_14.10.") ne smeta. Nečitljiva registracija (?????) se ne označava."""
        rg = alnum(v.get("th", {}).get("rg", ""))
        return 1 if rg and rg not in alnum(v["v"]) else 0
    def par_grupe(t, g):
        """Grupa vozila iste tvrtke s kojom je grupa vozača uparena po nazivu (točan naziv -> bez interpunkcije -> bez pravnog oblika -> bez oznake LIVE/GPS).
        Tvrtka s jednom grupom vozila: ta grupa. Prazno = uparena samo na razini tvrtke (e-mail, ručni ispravak, naziv tvrtke)."""
        if len(t["grupe"]) == 1: return next(iter(t["grupe"]))
        for f in (norm, norm2, norm3, norm4):
            c = [x for x in t["grupe"] if f(x) and f(x) == f(g)]
            if len(c) == 1: return c[0]
        return ""
    for t in T_.values():
        akt = [v for v in t["v"] if v["st"] == "Aktivno" and v["kat"] != "Odlazi"]
        odl = all(v["kat"] == "Odlazi" for v in t["v"])   # tvrtka ima samo vozila za skidanje / u prekidu
        vk = [v for v in t["v"] if v["kat"] != "Odlazi"]   # vozila za skidanje / u prekidu ne ulaze u brojače problema
        pk = collections.Counter(v["p"] for v in akt)
        treba = sorted({x for p in pk for x in OBAVEZNI.get(p, [])}, key=[G, T, R, N, A].index)
        samo_ios = all(v["kat"] == "IOS" for v in t["v"]); stanje = all(v["kat"] == "Skladište" for v in t["v"])
        s_ = sifr.get(t["oib"])
        naziv = cisti_naziv(sif_naziv(t["oib"]) or t["naz"].most_common(1)[0][0])
        for v in t["v"]:
            th = v.get("th", {})
            # ugradnja nakon zadnjeg preuzimanja: s tahografa se još ništa nije skinulo, pa su registracija, VIN, marka/model, model tahografa, istek baždarenja
            # i kartica poduzeća od nekog drugog vozila na kojem je taj uređaj bio prije -> ne prikazuju se i ne uspoređuju
            v["pu"] = 1 if v["du"] and th.get("zp") and v["du"] > th["zp"] else 0
            if v["pu"]: th.update(kp="", np="", rg="", vin="", mm="", ib="", mt="")
            # greška očitanja 90 i više dana: vozilo je u izvještaju grešaka, a zadnje preuzimanje (ili ugradnja, ako preuzimanja nakon nje nema) je prije 90+ dana;
            # bez ijednog preuzimanja i bez datuma ugradnje = stara ugradnja, također se označava (dana = "")
            v["gd"], v["g90"] = "", 0
            if "gr" in v:
                ref = th.get("zp") if th.get("zp") and not v["pu"] else v["du"]
                if ref: v["gd"] = (danas - dt.date.fromisoformat(ref)).days
                v["g90"] = 1 if v["gd"] == "" or v["gd"] >= 90 else 0
        izvm = [] if samo_ios or stanje else [x for x in treba if x in t["izvm"] and x not in t["izv"]]   # samo obavezni koji inače nedostaju
        ak_k = [k for k in t["kart"] if k[4].upper().startswith("AKTIV") and k[3] != ""]
        vz = sorted(t["voz"], key=lambda x: x[1] or "9")
        nazivi[t["k"]] = {"gv": sorted(t["grupe"]), "tp": sorted({v["t"] for v in t["v"] if v["t"]}), "gvz": sorted(t["n_gvz"]), "izv": t["n_izv"], "ch": sorted(t["n_ch"]), "art": sorted(t["n_art"]),
                          "upis": RU["nazivi_upis"].get(t["oib"], ("", ""))}
        out.append({
            "k": t["k"], "oib": t["oib"], "naz": naziv, "naz2": cisti_naziv(t["naz"].most_common(1)[0][0]), "srv": [t["s"]], "oba": len(po_oibu.get(t["oib"], [])) > 1, "grupe": sorted(t["grupe"]),
            "mail": ", ".join(sorted(t["mail"])), "sotah": t["sotah"],
            "sif": {"sifra": s_["Šifra"], "status": s_["Status"], "grad": s_.get("Naziv grada", ""), "kom": kom_ime(s_.get("Komerc.", "")), "tip": s_.get("Tip partnera", "")} if s_ else None,
            "pu": "" if stanje or any(not v["du"] for v in t["v"]) else min(v["du"] for v in t["v"]), "nbd": sum(1 for v in t["v"] if not v["du"]),
            "nv": len(akt), "nuk": len(t["v"]), "pak": dict(pk), "ur": dict(collections.Counter(v["u"] for v in akt)),
            "par": sorted({v["par"] for v in t["v"] if v["par"]}), "ios": any(v["kat"] == "IOS" for v in t["v"]), "sios": samo_ios, "stanje": stanje,
            "odl": odl, "nod": sum(1 for v in t["v"] if v["kat"] == "Odlazi"),
            "ngr": sum("gr" in v for v in vk), "nbp": sum(1 for v in vk if "sp" in v and v["sp"]["ok"] == 0), "nbo": sum(1 for v in vk if v.get("th", {}).get("bez")),
            "izv": sorted(t["izv"]), "izvm": izvm, "ned": [] if samo_ios or stanje else [x for x in treba if x not in t["izv"] and x not in izvm], "rucni": t["rucni"],
            "kart": t["kart"], "kmin": min((k[3] for k in ak_k), default=None), "scp": t["scp"],
            "art": t.get("art"), "nvz": len(vz), "vz90": sum(1 for x in vz if x[1] and x[1] <= za90), "vzi": sum(1 for x in vz if x[1] and x[1] < dn), "voz": vz,
            "gvz": [[g, n_, kako, par_grupe(t, g)] for g, (n_, kako) in sorted(t["gvz"].items())],   # grupe vozača: naziv, broj vozača, način spajanja, uparena grupa vozila
            "v": [[v[c] for c in VC] + [v.get("gr", {}).get("kod", None) if "gr" in v else None, v.get("gr", {}).get("pn", ""), v.get("gr", {}).get("h", ""),
                                         v.get("th", {}).get("zp", ""), v.get("th", {}).get("ib", ""), 1 if v.get("th", {}).get("bez") else 0,
                                         v.get("sp", {}).get("z", ""), v.get("sp", {}).get("ok", ""), v.get("sp", {}).get("zad", ""), v["du"],
                                         v.get("th", {}).get("kp", ""), v.get("th", {}).get("np", ""),
                                         v.get("th", {}).get("rg", ""), v.get("th", {}).get("vin", ""), v.get("th", {}).get("mm", ""), marka_po_vinu(v.get("th", {}).get("vin", "")),
                                         reg_razlicita(v), v["pu"], v["gd"], v["g90"], v["ozn"], v.get("th", {}).get("live", ""), bez_live(v), v.get("imei", ""), v.get("sim", ""), v.get("th", {}).get("mt", "")] for v in t["v"]],   # novo polje ide na kraj: postojeći indeksi ostaju isti
            "nbl": sum(bez_live(v) for v in vk), "nrr": sum(reg_razlicita(v) for v in vk), "ng90": sum(v["g90"] for v in vk), "npu": sum(v["pu"] for v in vk),
        })
    # novi klijent se gleda po OIB-u preko oba servera: prva ugradnja je najraniji datum, a prazna je ako ijedno vozilo nema datum
    pu = {}
    for t in out:
        if t["oib"]: pu.setdefault(t["oib"], []).append(t["pu"])
    for t in out:
        if t["oib"]: t["pu"] = "" if "" in pu[t["oib"]] else min(pu[t["oib"]])
    for e in rucno.values(): e["na"] = next((t["naz"] + " (" + t["srv"][0] + ")" for t in out if t["k"] == e["na"]), e["na"])
    out.sort(key=lambda t: (t["naz"].upper(), t["srv"]))
    return {"danas": dn, "vrijeme": dt.datetime.now().strftime("%H:%M"), "izvori": izvori, "tvrtke": out, "nazivi": nazivi, "nespojeno": list(nesp.values()), "izdvojeno": izdvojeno, "dupli": dupli, "iskljuceno": list(isklj.values()), "rucno": list(rucno.values()),
            "vstupci": VC + ["kod", "primitak", "kontakt_h", "zadnje_preuz", "istek_bazd", "bez_ocitanja", "zahtjeva", "procesirano", "zadnje_proc", "datum_ugradnje", "kartica_poduzeca", "naziv_poduzeca",
                        "registracija", "vin", "marka_model", "marka_po_vinu", "reg_razlicita",
                        "preuzimanje_prije_ugradnje", "greska_dana", "greska_90", "oznaka", "najnoviji_live", "bez_live", "imei", "sim", "model_tahografa"]}

if __name__ == "__main__":
    ap = argparse.ArgumentParser(); ap.add_argument("mapa"); ap.add_argument("-o", "--izlaz", default="dt_podaci.json"); ap.add_argument("--danas", default="")
    a = ap.parse_args()
    D = glavno(a.mapa, dt.date.fromisoformat(a.danas) if a.danas else dt.date.today())
    json.dump(D, open(a.izlaz, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    T_ = [t for t in D["tvrtke"] if not t["stanje"] and not t["odl"]]
    print("stavki (klijenti+IOS)", len(T_), "| na oba servera", sum(t["oba"] for t in T_), "| stanje grupa", sum(t["stanje"] for t in D["tvrtke"]), "| aktivnih vozila", sum(t["nv"] for t in T_))
    print("za skidanje / prekid: vozila", sum(t["nod"] for t in D["tvrtke"]), "| tvrtki", sum(1 for t in D["tvrtke"] if t["nod"]), "| od toga samo s takvim vozilima", sum(t["odl"] for t in D["tvrtke"]))
    print("u greškama", sum(t["ngr"] for t in T_), "| bez procesiranog", sum(t["nbp"] for t in T_), "| bez obaveznog izvj.", sum(bool(t["ned"]) for t in T_),
          "| vozača", sum(t["nvz"] for t in T_), "| vozačke kartice <=90", sum(t["vz90"] for t in T_))
    print("kartice tvrtki: istekle", sum(1 for t in T_ if t["kmin"] is not None and t["kmin"] < 0), "<=30", sum(1 for t in T_ if t["kmin"] is not None and 0 <= t["kmin"] <= 30),
          "| nespojeno", len(D["nespojeno"]), "| izdvojeno", dict(collections.Counter(e["popis"] for e in D["izdvojeno"])), "| uređaja aktivnih na oba servera", len(D["dupli"]), "| isključeno", len(D["iskljuceno"]), "| ručno spojeno", len(D["rucno"]))
    print(json.dumps(D["izvori"], ensure_ascii=False))
