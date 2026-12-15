# -*- coding: utf-8 -*-
"""dt_automatika_usporedba.py - tjedna usporedba: Pregled automatskog izvjestavanja x Pregled postavki vozila (S1+S2) i dupli uredjaji po IMEI.
  python dt_automatika_usporedba.py <mapa s ulaznim xlsx> <dt_podaci.json iz dt_priprema.py> <izlazna mapa> --skripte <mapa skripte iz repozitorija dt_ulaz>
Izlaz: Automatika_usporedba_S1_S2_<datum>.xlsx i Dupli_uredjaji_IMEI_S1_S2_<datum>.xlsx. Ulaz se samo cita."""
import sys, os, json, collections, warnings, re, datetime as dt
warnings.simplefilter("ignore")
ap = __import__("argparse").ArgumentParser(description="Automatika x Pregled postavki (S1+S2) i dupli IMEI")
ap.add_argument("ulaz"); ap.add_argument("podaci"); ap.add_argument("izlaz"); ap.add_argument("--skripte", required=True)
ARG = ap.parse_args(); DANAS = dt.date.today().isoformat(); os.makedirs(ARG.izlaz, exist_ok=True)
sys.path.insert(0, ARG.skripte)
import dt_priprema as P
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
PPV_DAT = " / ".join(s_ + " " + P.stiglo(f_) for s_, f_ in sorted(P.par(ARG.ulaz, "Pregled_postavki_vozila*.xlsx").items()))
D = json.load(open(ARG.podaci, encoding="utf-8"))
T = {t["k"]: t for t in D["tvrtke"]}
srv = lambda t: t["srv"][0]
RED = ["Greške", "Tjedni", "Rokovi", "Napredna", "Analiza"]
POSEBNI = re.compile(r"^\s*(LEDO|MLINAR PEKARSKA|RICARDO|PARON|TEHNIKAGRADNJA)", re.I)
# Opis rasporeda -> tvrtka (kako ih je spojila dt_priprema.py)
opis_k = {}
for k, n in D["nazivi"].items():
    if k in T:
        for o in n.get("izv", {}): opis_k[(srv(T[k]), P.norm(o))] = k
razlog = {}
for e in D["nespojeno"]:
    if e["izvor"].startswith("Automatski"): razlog[(e["kljuc"], P.norm(e["ime"]))] = "Nespojeno – naziv ne odgovara nijednoj grupi vozila" + (" (" + e["stanje"] + ")" if e.get("stanje") else "")
for e in D["izdvojeno"]:
    if e["izvor"].startswith("Automatski"): razlog[(e["kljuc"], P.norm(e["ime"]))] = {"Ostaci na drugom serveru": "Vozila su na drugom serveru", "Bez vozila u SkyTracku": "Partner iz šifrarnika bez vozila u SkyTracku"}.get(e["popis"], e["popis"])
for e in D["iskljuceno"]:
    if e["izvor"].startswith("Automatski"): razlog[(e["kljuc"], P.norm(e["ime"]))] = "Isključeno: " + e["razlog"]
A = collections.defaultdict(lambda: {"A": collections.Counter(), "M": collections.Counter(), "ostalo": set(), "opisi": set()})   # po tvrtki
N = collections.OrderedDict()   # rasporedi bez tvrtke: (server, opis)
aa = 0; datum = {}
for s, f in sorted(P.par(ARG.ulaz, "Pregled_automatskog_izvje*.xlsx").items()):
    _, rows = P.tablica(f, "Naziv"); datum[s] = P.stiglo(f)
    for r in rows:
        tip = P.IZVJ.get(r["Naziv"]); m = r["Raspored"].startswith("M")
        k = opis_k.get((s, P.norm(r["Opis"])))
        if k:
            a = A[k]; a["opisi"].add(r["Opis"])
            if tip: a["M" if m else "A"][tip] += 1
            else: a["ostalo"].add(r["Naziv"] + (" (M:)" if m else ""))
            continue
        if r["Opis"].upper().startswith("AA"): aa += 1; continue
        e = N.setdefault((s, P.norm(r["Opis"])), {"s": s, "opis": r["Opis"], "A": [], "M": [], "mail": set(), "zad": "", "n": 0})
        e["n"] += 1; e["M" if m else "A"].append(tip or r["Naziv"]); e["mail"].update(x.strip() for x in r["E-mail"].split(",") if x.strip()); e["zad"] = max(e["zad"], r["Zadnje izvođenje"] or "")
def lista(c): return ", ".join(x for x in RED if x in c) + ("".join(", " + x for x in sorted(set(c) - set(RED))) if set(c) - set(RED) else "")
uspo, ned, visak_pak, ios, bezakt = [], [], [], [], []
for t in sorted(T.values(), key=lambda t: (srv(t), t["naz"].upper())):
    if t["stanje"]: continue
    a = A.get(t["k"], {"A": {}, "M": {}, "ostalo": set(), "opisi": set()})
    treba = [x for x in RED if any(x in P.OBAVEZNI.get(p, []) for p in t["pak"])]
    pos = bool(POSEBNI.match(t["naz"]) or POSEBNI.match(t["naz2"]))
    stat = {}
    for x in RED:
        if x in a["A"]: stat[x] = "ima" if x in treba else "ima (izvan paketa)"
        elif x in a["M"]: stat[x] = "M:" if x in treba else "M: (izvan paketa)"
        elif x in t["izvm"]: stat[x] = "preko e-maila" if x in treba else ""
        else: stat[x] = "NEDOSTAJE" if x in treba else ""
    nd = [x for x in RED if stat[x] == "NEDOSTAJE"]; mm = [x for x in RED if stat[x] == "M:"]; vp = [x for x in RED if stat[x] == "ima (izvan paketa)"]
    pak = ", ".join(f"{p} ({n})" for p, n in t["pak"].items() if p != "-")
    gv = "Da" if t["gvz"] else "Ne"
    vrsta = "IOS" if t["sios"] else ("Za skidanje / prekid" if t["odl"] else ("Klijent + IOS grupa" if t["ios"] else "Klijent"))
    osn = [srv(t), t["oib"], t["naz"], "; ".join(t["grupe"]), vrsta, pak, t["nv"], gv]
    red = osn + [stat[x] for x in RED] + [lista(nd), lista(mm), lista(vp), "; ".join(sorted(a["ostalo"])), "; ".join(sorted(a["opisi"])), t["mail"], "Da" if pos else ""]
    uspo.append(red)
    if t["ios"]:
        nije_m = [x for x in RED if x in a["A"]]; fali = [x for x in treba if x not in a["M"] and x not in a["A"]]
        st = []
        if nije_m: st.append("automatski (A:) umjesto ručno: " + lista(nije_m))
        if fali: st.append("nema ni ručnog (M:): " + lista(fali))
        if not t["sios"]: st.append("tvrtka ima i redovnu grupu vozila – provjeriti ručno")
        ios.append([srv(t), t["oib"], t["naz"], "; ".join(g for g in t["grupe"] if P.RE_IOS.match(g)), pak, t["nv"], lista(treba), lista(a["M"]), lista(nije_m), lista(fali), "; ".join(sorted(a["ostalo"])), "; ".join(st) or "u redu"])
        if t["sios"]: continue
    if t["nv"] == 0 or t["odl"]:
        if a["A"] or a["M"] or a["ostalo"]:
            bezakt.append([srv(t), t["naz"] , "Tvrtka ima samo vozila za skidanje / u prekidu" if t["odl"] else "Tvrtka nema aktivnih vozila", lista(a["A"]), lista(a["M"]), "; ".join(sorted(a["ostalo"])), sum(a["A"].values()) + sum(a["M"].values()) + len(a["ostalo"]), t["mail"], "", "; ".join(t["grupe"])])
        continue
    if pos: continue
    if nd or mm:
        nap = []
        if gv == "Ne" and any(x in ("Tjedni", "Rokovi") for x in nd): nap.append("nema grupu vozača – Tjedni/Rokovi tek kad se otvori")
        ned.append(osn + [lista(nd), lista([x for x in nd if not (gv == "Ne" and x in ("Tjedni", "Rokovi"))]), lista(mm), lista([x for x in RED if stat[x] in ("ima", "preko e-maila")]), t["mail"], "; ".join(nap)])
    if vp: visak_pak.append(osn + [lista(vp), lista(treba), lista(a["A"]), t["mail"]])
nevoz = []
for e in N.values():
    if POSEBNI.match(e["opis"]): continue
    nevoz.append([e["s"], e["opis"], razlog.get((e["s"], P.norm(e["opis"])), "Nema grupe vozila s tim nazivom"), lista(e["A"]), lista(e["M"]), "", e["n"], ", ".join(sorted(e["mail"])), e["zad"], ""])
nevoz = sorted(nevoz + bezakt, key=lambda r: (r[0], r[1].upper()))
SAZ = {"datum": datum, "aa": aa, "ned": len(ned), "ned_bez": sum(1 for r in ned if r[9]), "samoM": sum(1 for r in ned if r[10] and not r[8]), "vp": len(visak_pak), "nevoz": len(nevoz), "ios": len(ios), "ios_prob": sum(1 for r in ios if r[-1] != "u redu"),
           "poS": {s: [sum(1 for r in ned if r[0] == s and r[9]), sum(1 for r in nevoz if r[0] == s), sum(1 for r in visak_pak if r[0] == s)] for s in ("S1", "S2")}}
SAZ["za_sada"] = [[r[0], r[2], r[9]] for r in ned if r[9]]; SAZ["samo_M"] = [[r[0], r[2], r[10]] for r in ned if r[10]]; SAZ["ios_prob_popis"] = [[r[0], r[2], r[11]] for r in ios if r[11] != "u redu"]; SAZ["visak_bez_vozila"] = [[r[0], r[1], r[2]] for r in nevoz]
# ---------- Excel
NAVY, RED_ = "172C56", "C12737"
hf = Font(name="Arial", bold=True, color="FFFFFF", size=10); bf = Font(name="Arial", size=10)
tanka = Border(bottom=Side(style="thin", color="D9DCE3"))
def list_(wb, ime, zag, redovi, sir, crveno=()):
    ws = wb.create_sheet(ime); ws.append(zag)
    for r in redovi: ws.append(r)
    for c in range(1, len(zag) + 1):
        x = ws.cell(1, c); x.font = hf; x.fill = PatternFill("solid", fgColor=NAVY); x.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[L(c)].width = sir[c - 1]
    ws.row_dimensions[1].height = 32
    for row in ws.iter_rows(min_row=2):
        for x in row:
            x.font = bf; x.border = tanka; x.alignment = Alignment(vertical="top", wrap_text=False)
            if x.column in crveno and x.value: x.font = Font(name="Arial", size=10, bold=True, color=RED_)
            if x.value == "NEDOSTAJE": x.font = Font(name="Arial", size=10, bold=True, color=RED_)
    ws.freeze_panes = "D2" if len(zag) > 6 else "A2"; ws.auto_filter.ref = f"A1:{L(len(zag))}{max(2, len(redovi) + 1)}"; ws.sheet_view.showGridLines = False
    return ws
wb = openpyxl.Workbook(); sz = wb.active; sz.title = "Sažetak"
Z = ["Server", "OIB", "Tvrtka", "Grupe vozila", "Vrsta", "Paketi (aktivna vozila)", "Aktivnih vozila", "Ima grupu vozača"]
list_(wb, "Nedostaje", Z + ["Nedostaje (po paketu)", "Nedostaje – za postaviti sada", "Postoji samo ručno (M:)", "Postavljeno", "E-mail tvrtke", "Napomena"], ned, [7, 14, 38, 34, 12, 26, 10, 10, 30, 30, 22, 28, 34, 44], crveno=(9, 10))
list_(wb, "Višak – bez vozila", ["Server", "Naziv u izvještajima (Opis)", "Razlog", "Izvještaji automatski (A:)", "Izvještaji ručno (M:)", "Ostali izvještaji", "Broj rasporeda", "E-mail primatelja", "Zadnje izvođenje", "Grupe vozila"], nevoz, [7, 44, 52, 34, 24, 30, 10, 44, 19, 34], crveno=(4,))
list_(wb, "Višak – izvan paketa", Z + ["Izvještaji izvan paketa", "Obavezni po paketu", "Postavljeni (A:)", "E-mail tvrtke"], visak_pak, [7, 14, 38, 34, 12, 26, 10, 10, 28, 30, 34, 34], crveno=(9,))
list_(wb, "IOS", ["Server", "OIB", "Tvrtka", "IOS grupa", "Paketi", "Aktivnih vozila", "Treba po paketu", "Ručno (M:)", "Automatski (A:) – nije M", "Nema ni ručnog", "Ostali izvještaji", "Provjera"], ios, [7, 14, 34, 48, 22, 10, 28, 26, 26, 24, 26, 60], crveno=(9, 10))
list_(wb, "Usporedba sve", Z + RED + ["Nedostaje", "Samo ručno (M:)", "Izvan paketa", "Ostali izvještaji", "Naziv u izvještajima (Opis)", "E-mail tvrtke", "Posebni klijent (OK)"], uspo, [7, 14, 38, 34, 12, 26, 10, 10, 17, 17, 17, 17, 17, 26, 20, 22, 30, 36, 34, 10])
# sažetak (brojke formulama iz listova)
sz.sheet_view.showGridLines = False; sz.column_dimensions["A"].width = 62; sz.column_dimensions["B"].width = 12; sz.column_dimensions["C"].width = 10; sz.column_dimensions["D"].width = 10; sz.column_dimensions["E"].width = 70
sz["A1"] = "Automatski izvještaji × Pregled postavki vozila – usporedba S1 + S2"; sz["A1"].font = Font(name="Arial", bold=True, size=14, color=NAVY)
sz["A2"] = f"Pregled automatskog izvještavanja: S1 {datum['S1']}, S2 {datum['S2']} · Pregled postavki vozila: {PPV_DAT} (vrijeme dolaska na mail)"; sz["A2"].font = Font(name="Arial", size=10, color="555555")
red = [("Pokazatelj", "Ukupno", "S1", "S2", "Gdje / napomena"),
 ("Tvrtki kojima nedostaje obavezni izvještaj", "=COUNTA(Nedostaje!C:C)-1", '=COUNTIF(Nedostaje!A:A,"S1")', '=COUNTIF(Nedostaje!A:A,"S2")', "List Nedostaje (posebni klijenti LEDO, MLINAR, RICARDO, PARON, TEHNIKAGRADNJA nisu na popisu)"),
 ("  od toga za postaviti sada (bez Tjedni/Rokovi kad nema grupe vozača)", '=COUNTIF(Nedostaje!J:J,"?*")-1', '=COUNTIFS(Nedostaje!A:A,"S1",Nedostaje!J:J,"?*")', '=COUNTIFS(Nedostaje!A:A,"S2",Nedostaje!J:J,"?*")', "Stupac „Nedostaje – za postaviti sada”"),
 ("  od toga obavezni izvještaj postoji samo ručno (M:)", '=COUNTIF(Nedostaje!K:K,"?*")-1', '=COUNTIFS(Nedostaje!A:A,"S1",Nedostaje!K:K,"?*")', '=COUNTIFS(Nedostaje!A:A,"S2",Nedostaje!K:K,"?*")', "Klijent nije IOS, a izvještaj je na M:"),
 ("Višak: izvještaji bez vozila (naziv bez grupe vozila ili bez aktivnih vozila)", "=COUNTA('Višak – bez vozila'!B:B)-1", "=COUNTIF('Višak – bez vozila'!A:A,\"S1\")", "=COUNTIF('Višak – bez vozila'!A:A,\"S2\")", "List Višak – bez vozila, stupac Razlog"),
 ("Višak: izvještaj izvan paketa tvrtke", "=COUNTA('Višak – izvan paketa'!C:C)-1", "=COUNTIF('Višak – izvan paketa'!A:A,\"S1\")", "=COUNTIF('Višak – izvan paketa'!A:A,\"S2\")", "Tvrtka ima automatski izvještaj koji njezin paket ne traži"),
 ("IOS tvrtki", "=COUNTA(IOS!C:C)-1", '=COUNTIF(IOS!A:A,"S1")', '=COUNTIF(IOS!A:A,"S2")', "Izvještaji IOS grupa moraju biti ručni (M:)"),
 ("  od toga s nepravilnošću (A: umjesto M: ili nema ručnog)", '=COUNTA(IOS!L:L)-1-COUNTIF(IOS!L:L,"u redu")', '=COUNTIF(IOS!A:A,"S1")-COUNTIFS(IOS!A:A,"S1",IOS!L:L,"u redu")', '=COUNTIF(IOS!A:A,"S2")-COUNTIFS(IOS!A:A,"S2",IOS!L:L,"u redu")', "List IOS, stupac Provjera"),
 ("Rasporeda s nazivom AA_ (interno) – ne gledaju se", aa, "", "", "Po pravilu: izvještaji s AA_ u nazivu se zanemaruju")]
for i, r in enumerate(red, start=4):
    for c, v in enumerate(r, start=1):
        x = sz.cell(i, c, v); x.font = bf; x.border = tanka
        if i == 4: x.font = hf; x.fill = PatternFill("solid", fgColor=NAVY)
        elif c in (2, 3, 4): x.alignment = Alignment(horizontal="right")
pr = ["Pravila usporedbe:", "• Obavezni izvještaji po paketu: DTD = Greške, Tjedni · DTD LIVE = + Rokovi · Basic/Trailer = Rokovi, Napredna · Basic + Tacho = Greške, Tjedni, Rokovi, Napredna · Professional = Rokovi, Napredna, Analiza · Professional + Tacho = svih pet.",
      "• Paket se čita iz Opisa vozila, samo za aktivna vozila; vozila za skidanje / u prekidu i AA_STANJE se ne broje.",
      "• Izvještaj se pripisuje tvrtki po nazivu u stupcu Opis (isti postupak kao DT pregled tvrtki: naziv, bez interpunkcije, bez pravnog oblika, e-mail, ručni ispravci). S1 i S2 se ne spajaju.",
      "• „preko e-maila” = izvještaj stiže na e-mail tvrtke pod drugim nazivom, pa se ne vodi kao da nedostaje.",
      "• Ručni raspored (M:) kod tvrtke koja nije IOS izdvojen je u stupac „Postoji samo ručno (M:)”.",
      "• IOS = grupa AA_…_IOS_<datum>: izvještaji moraju biti ručni (M:)."]
for i, t in enumerate(pr, start=15):
    sz.cell(i, 1, t).font = Font(name="Arial", size=10, bold=(i == 15)); sz.merge_cells(start_row=i, start_column=1, end_row=i, end_column=5); sz.cell(i, 1).alignment = Alignment(wrap_text=True, vertical="top"); sz.row_dimensions[i].height = 28 if i > 15 else 16
wb.save(os.path.join(ARG.izlaz, f"Automatika_usporedba_S1_S2_{DANAS}.xlsx"))
print("SAZETAK", json.dumps(SAZ, ensure_ascii=False))
# ---------- dupli uređaji po IMEI (nova tablica)
voz = []
for s, f in sorted(P.par(ARG.ulaz, "Pregled_postavki_vozila*.xlsx").items()):
    zag = None
    for r in P.listovi(f):
        if zag is None:
            if "Grupa vozila" in r: zag = ["Vozilo"] + r[1:]
            continue
        d = dict(zip(zag, r))
        im = str(d.get("IMEI") or "").strip()
        if not im: continue
        m = re.match(r"\d{15}", im)
        akt = d["Aktivno"] == "Da" and not im.upper().endswith("X")
        if m and akt: voz.append((m.group(0), s, d))
G = collections.defaultdict(list)
for i, s, d in voz: G[i].append((s, d))
dup = []
for i, x in sorted(G.items()):
    if len(x) < 2: continue
    gdje = "S1 + S2" if len({s for s, _ in x}) > 1 else "isti server (" + x[0][0] + ")"
    for s, d in sorted(x, key=lambda y: (y[0], y[1]["Grupa vozila"])):
        dup.append([i, len(x), gdje, s, d["Grupa vozila"], d["Tvrtka"], d["Vozilo"], str(d["IMEI"]).strip(), str(d.get("Vanjska šifra") or "").strip(), d["Vrsta uređaja"], str(d.get("Data broj (CSD)") or "").strip(), P.kategorija(d["Grupa vozila"]), d["Aktivno"], d["Opis vozila"].replace("\n", "; ")[:200]])
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = list_(wb, "Dupli IMEI", ["IMEI (prvih 15)", "Broj zapisa", "Gdje", "Server", "Grupa vozila", "Tvrtka", "Vozilo", "IMEI kako je upisan", "Vanjska šifra", "Vrsta uređaja", "SIM", "Kategorija grupe", "Aktivno", "Opis vozila"], dup, [18, 8, 16, 7, 40, 36, 26, 22, 20, 12, 16, 14, 8, 60])
ws.freeze_panes = "B2"
# naizmjenično sjenčanje po IMEI-ju da se parovi vide
sj = PatternFill("solid", fgColor="EEF1F7"); zadnji, on = None, False
for row in ws.iter_rows(min_row=2):
    if row[0].value != zadnji: on = not on; zadnji = row[0].value
    if on:
        for x in row: x.fill = sj
n = ws.max_row + 2
ws.cell(n, 1, f"Izvor: Pregled postavki vozila, stiglo {PPV_DAT}. Dupli = isti IMEI (prvih 15 znamenki) na dva ili više zapisa koji su oba Aktivno = Da i IMEI ne završava na X. Uspoređuje se samo IMEI s IMEI-jem.").font = Font(name="Arial", size=9, italic=True, color="555555")
wb.save(os.path.join(ARG.izlaz, f"Dupli_uredjaji_IMEI_S1_S2_{DANAS}.xlsx"))
print("DUPLI", json.dumps({"uredjaja": len({r[0] for r in dup}), "zapisa": len(dup), "gdje": dict(collections.Counter(r[2] for r in dup)), "aktivnih_s_imei": len(voz)}, ensure_ascii=False))
