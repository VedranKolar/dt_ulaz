# -*- coding: utf-8 -*-
"""Provjera prije objave artefakta „DT pregled tvrtki”.

  python dt_objava_provjera.py                 # provjeri index.html; izlaz 0 = smije se objaviti
  python dt_objava_provjera.py --objavljeno    # nakon uspješne objave: zapamti brojke za iduću usporedbu

Provjerava:
  - dt_dnevno.log je od danas i bez greške u koracima Priprema / Excel / Dashboard
  - index.html je točno dt_predlozak.html s ubačenim podacima (ništa drugo nije u stranici)
  - index.html u radnoj mapi (kopija koja se objavljuje) je bajt po bajt ista ta stranica
  - broj tvrtki i aktivnih vozila nije pao ispod 80 % zadnje objavljenog
Ispisuje i datume izvještaja; upozorava na one starije od jučer (ne zaustavlja objavu).
Stanje zadnje objave: %LOCALAPPDATA%\\DT_ulaz\\dt_objava.json
"""
import sys, os, json, datetime, re

RAD = os.path.join(os.environ["LOCALAPPDATA"], "DT_ulaz")
INDEX = os.path.join(RAD, "index.html")
LOG = os.path.join(RAD, "dt_dnevno.log")
STANJE = os.path.join(RAD, "dt_objava.json")
SKRIPTE = os.path.dirname(os.path.abspath(__file__))
PRED = os.path.join(SKRIPTE, "dt_predlozak.html")
KOPIJA = os.path.join(os.path.dirname(SKRIPTE), "index.html")   # objavljuje se ova datoteka (radna mapa)
try: sys.stdout.reconfigure(encoding="utf-8")
except Exception: pass

danas = datetime.date.today()
greske, upozorenja = [], []

# --- log dnevnog niza
if not os.path.exists(LOG):
    greske.append("nema dt_dnevno.log")
else:
    if datetime.date.fromtimestamp(os.path.getmtime(LOG)) != danas:
        greske.append("dt_dnevno.log nije od danas")
    log = open(LOG, encoding="utf-8-sig").read()
    m = re.search(r"GRESKA u koraku: (.+)", log)
    if m:
        koraci = [k.strip() for k in m.group(1).split(",")]
        if [k for k in koraci if k != "Posta"]: greske.append("greška u koraku: " + ", ".join(koraci))
        else: upozorenja.append("korak Posta nije uspio (izvještaje ionako sprema flow „DT ulaz”)")

# --- index.html = predložak + podaci
novi = open(INDEX, encoding="utf-8").read()
pre, post = open(PRED, encoding="utf-8").read().split("__PODACI__")
D = None
if not (novi.startswith(pre) and novi.endswith(post)):
    greske.append("index.html nije jednak predlošku s ubačenim podacima")
else:
    D = json.loads(novi[len(pre):len(novi) - len(post)].replace("<\\/", "</"))
    if D.get("danas") != danas.isoformat(): greske.append("podaci nisu od danas (danas = %s)" % D.get("danas"))

# --- kopija za objavu u radnoj mapi mora biti ista kao provjerena stranica
if not os.path.exists(KOPIJA):
    greske.append("nema kopije za objavu: " + KOPIJA)
elif open(KOPIJA, "rb").read() != open(INDEX, "rb").read():
    greske.append("kopija za objavu (index.html u radnoj mapi) nije ista kao provjerena stranica")

if D:
    brojke = {"tvrtki": len(D["tvrtke"]), "aktivnih_vozila": sum(t.get("nv", 0) for t in D["tvrtke"])}
    print("Podaci od %s | stavki %d | aktivnih vozila %d | index.html %.1f MB" %
          (D["danas"], brojke["tvrtki"], brojke["aktivnih_vozila"], len(novi.encode("utf-8")) / 1e6))
    prije = json.load(open(STANJE, encoding="utf-8")) if os.path.exists(STANJE) else None
    if prije:
        print("Zadnja objava %s | stavki %d | aktivnih vozila %d" % (prije["objavljeno"], prije["tvrtki"], prije["aktivnih_vozila"]))
        for k in brojke:
            if brojke[k] < 0.8 * prije[k]: greske.append("%s: %d je manje od 80 %% prethodnog (%d)" % (k, brojke[k], prije[k]))
    print("Datumi izvještaja:")
    for naziv, izv in D["izvori"].items():
        for srv, d in sorted((izv.get("datum") or {}).items()) if isinstance(izv, dict) else []:
            dd = datetime.datetime.strptime(d[:10], "%d.%m.%Y").date()
            star = (danas - dd).days > 1
            print("  %-28s %s  %s%s" % (naziv, srv, d, "   <-- STARO" if star else ""))
            if star: upozorenja.append("%s %s je od %s" % (naziv, srv, d))
    if "--objavljeno" in sys.argv and not greske:
        brojke["objavljeno"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
        json.dump(brojke, open(STANJE, "w", encoding="utf-8"), ensure_ascii=False)
        print("Zapamćeno kao zadnja objava.")

for u in upozorenja: print("UPOZORENJE:", u)
for g in greske: print("GREŠKA:", g)
print("REZULTAT:", "NE OBJAVLJIVATI" if greske else "SMIJE SE OBJAVITI")
sys.exit(1 if greske else 0)
