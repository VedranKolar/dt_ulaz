# -*- coding: utf-8 -*-
"""
DT nazivi - referentna tablica naziva tvrtki po izvorima + popis tvrtki kojima nedostaje izvještaj.
Verzija 2026-11-13 (samo tvrtke s razlikom u nazivu, list Isključeno, prenosi ručne unose, list Ručni ispravci).   python dt_nazivi.py <mapa DT_ulaz> -o DT_nazivi_tvrtki_YYYY-MM-DD.xlsx
Koristi dt_priprema.py (ista pravila spajanja). Ulazne datoteke se samo čitaju.
"""
import argparse, collections, datetime as dt, os, re, sys, unicodedata
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz, process
import dt_priprema as P

NAVY, RED, SILVER, WHITE, TEXT, MUTED = "172C56", "C12737", "D9DCE3", "FFFFFF", "1F2937", "6B7280"
BG = {0: "DFF1E6", 1: "FFF1CC", 2: "FFF1CC", 3: "F8D7DA", 4: "F8D7DA"}
OCJ = {0: "OK", 1: "Razlika u pisanju", 2: "Mogući tipfeler", 3: "Skraćen ili proširen naziv", 4: "Različit naziv"}
fill = lambda h: PatternFill("solid", start_color=h, end_color=h)
fnt = lambda size=10, bold=False, color=TEXT, italic=False: Font(name="Calibri", size=size, bold=bold, color=color, italic=italic)

SUFIKS = re.compile(r"(\s*[-–_]\s*(LIVE|DEMO|GPS)\s*|\s*\(C\)\s*)+$", re.I)
bez_kvacica = lambda s: "".join(c for c in unicodedata.normalize("NFD", s.replace("Đ", "D").replace("đ", "d")) if unicodedata.category(c) != "Mn")
PRAVNI = re.compile(r"\b(J\.?\s?D\.?\s?O\.?\s?O\.?|D\.?\s?O\.?\s?O\.?|D\.?\s?D\.?|OBRT|VL\.?|VLASNIK)\b", re.I)
def jezgra(s): return P.norm2(bez_kvacica(PRAVNI.sub(" ", SUFIKS.sub("", s))))
def usporedi(ref, ime):
    """0 OK, 1 pisanje (razmaci, točke, kvačice, velika/mala slova, d.o.o.), 2 tipfeler, 3 skraćen/proširen, 4 različit"""
    a, b = SUFIKS.sub("", ref), SUFIKS.sub("", ime)
    if P.norm(a) == P.norm(b): return 0
    if P.norm2(bez_kvacica(a)) == P.norm2(bez_kvacica(b)) or jezgra(a) == jezgra(b): return 1
    ja, jb = jezgra(a), jezgra(b)
    if ja and jb and fuzz.ratio(ja, jb) >= 88: return 2
    if ja and jb and (ja in jb or jb in ja) and min(len(ja), len(jb)) >= 5: return 3
    return 4

def tablica_xlsx(ws, zag, redovi, ime, sirine, tab=SILVER, boje=None, prelomi=()):
    ws.sheet_view.showGridLines = False; ws.sheet_properties.tabColor = tab
    for j, h in enumerate(zag, 1):
        c = ws.cell(row=1, column=j, value=h); c.font = fnt(10, True, WHITE); c.fill = fill(NAVY)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = sirine[j - 1]
    ws.row_dimensions[1].height = 30
    tanka = Border(bottom=Side(style="thin", color=SILVER))
    for i, r in enumerate(redovi, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(row=i, column=j, value=v); c.font = fnt(10); c.border = tanka
            c.alignment = Alignment(vertical="top", wrap_text=(j - 1) in prelomi)
            if isinstance(v, int): c.number_format = "#,##0"
            b = boje.get((i - 2, j - 1)) if boje else None
            if b: c.fill = fill(b)
    t = Table(displayName=ime, ref=f"A1:{get_column_letter(len(zag))}{max(len(redovi), 1) + 1}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False); ws.add_table(t)
    ws.freeze_panes = "C2"

def glavno(mapa, izlaz, danas):
    D = P.glavno(mapa, danas)
    T = {t["k"]: t for t in D["tvrtke"] if not t["stanje"]}; N = D["nazivi"]
    spoj = lambda x: " | ".join(sorted(x, key=str.upper))
    # ---------- list Nazivi: samo tvrtke kojima se barem jedan naziv razlikuje (velika/mala slova i razmaci se ne broje)
    Z = ["OIB", "Server", "Tvrtka (šifrarnik)", "Grupa vozila", "Grupa vozača", "Tvrtka (Pregled postavki)", "Naziv u izvještajima", "Card Hotel naziv", "Artronic naziv",
         "Ocjena", "Gdje je razlika", "Prijedlog naziva", "Ispravan naziv (upiši)", "Napomena (upiši)", "Na oba servera", "Šifra partnera", "Status šifrarnik", "Aktivnih vozila"]
    redovi, boje, stat = [], {}, collections.Counter()
    for k, t in sorted(T.items(), key=lambda x: (x[1]["naz"].upper(), x[1]["srv"])):
        n = N[k]; ref = t["naz"] if t["sif"] else (n["tp"][0] if n["tp"] else t["naz"])
        stupci = [("Grupa vozila", n["gv"]), ("Grupa vozača", n["gvz"]), ("Tvrtka (Pregled postavki)", n["tp"]), ("Naziv u izvještajima", list(n["izv"])),
                  ("Card Hotel naziv", n["ch"]), ("Artronic naziv", n["art"])]
        najgore, gdje, b = 0, [], {}
        for j, (naslov, imena) in enumerate(stupci, 3):
            if not imena: continue
            raz = max(usporedi(ref, x) for x in imena)
            b[j] = BG[raz]; najgore = max(najgore, raz)
            if raz: gdje.append(naslov)
        stat["OK (nije u listu)" if not najgore and t["sif"] else (OCJ[najgore] if t["sif"] else "Nema u šifrarniku")] += 1
        if not najgore and t["sif"]: continue
        i = len(redovi)
        for j, c in b.items(): boje[(i, j)] = c
        boje[(i, 9)] = BG[najgore] if t["sif"] else "F8D7DA"
        ocj = OCJ[najgore] if t["sif"] else ("Nema u šifrarniku" + ("" if not najgore else "; " + OCJ[najgore].lower()))
        po_mailu = [o for o, kako in n["izv"].items() if kako == "e-mail"]
        upis, nap = n["upis"]
        redovi.append([t["oib"] or "", t["srv"][0], t["naz"] if t["sif"] else "", spoj(n["gv"]), spoj(n["gvz"]), spoj(n["tp"]), spoj(n["izv"]), spoj(n["ch"]), spoj(n["art"]),
                       ocj, ", ".join(gdje), ref, upis, nap or (("Izvještaj spojen po e-mailu: " + spoj(po_mailu)) if po_mailu else ""), "DA" if t["oba"] else "",
                       t["sif"]["sifra"] if t["sif"] else "", t["sif"]["status"] if t["sif"] else "", t["nv"]])
    wb = Workbook(); ws = wb.active; ws.title = "Nazivi"
    tablica_xlsx(ws, Z, redovi, "tblNazivi", [14, 8, 38, 38, 34, 38, 38, 34, 34, 24, 34, 38, 34, 34, 9, 10, 14, 10], boje=boje, prelomi={3, 4, 5, 6, 7, 8, 10, 13})
    # ---------- list Nedostaje izvještaj
    IZ = ["Greške", "Tjedni", "Rokovi", "Napredna", "Analiza"]
    Z2 = ["OIB", "Tvrtka", "Server", "Grupe vozila", "Paketi (aktivna vozila)", "Aktivnih vozila", "Nedostaje"] + IZ + ["Uključeni izvještaji", "Ručnih rasporeda (M:)", "E-mail tvrtke", "SoTah", "Na oba servera", "Komercijalist"]
    r2, b2 = [], {}
    for t in sorted((t for t in T.values() if t["ned"]), key=lambda t: (-len(t["ned"]), t["naz"].upper())):
        treba = {x for p in t["pak"] for x in P.OBAVEZNI.get(p, [])}
        i = len(r2); st = []
        for j, x in enumerate(IZ, 7):
            v = "NEDOSTAJE" if x in t["ned"] else ("ima" if x in t["izv"] else "nije obavezan")
            st.append(v); b2[(i, j)] = {"NEDOSTAJE": "F8D7DA", "ima": "DFF1E6"}.get(v)
        r2.append([t["oib"], t["naz"], t["srv"][0], spoj(t["grupe"]), ", ".join(f"{p} ({n})" for p, n in sorted(t["pak"].items())), t["nv"], ", ".join(t["ned"])] + st +
                  [", ".join(t["izv"]), t["rucni"], t["mail"], "DA" if t["sotah"] else "", "DA" if t["oba"] else "", t["sif"]["kom"] if t["sif"] else ""])
    ws2 = wb.create_sheet("Nedostaje izvještaj")
    tablica_xlsx(ws2, Z2, r2, "tblNedostaje", [14, 40, 8, 40, 30, 10, 26, 12, 12, 12, 12, 12, 40, 10, 34, 8, 9, 12], tab=RED, boje=b2, prelomi={3, 4, 12, 14})
    # ---------- list Nespojeno: najsličnija tvrtka na istom serveru kao prijedlog; ručni unosi se prenose
    kand = collections.defaultdict(dict)
    for k, t in T.items():
        for ime in {t["naz"]} | set(N[k]["gv"]) | set(N[k]["tp"]):
            for s in (t["srv"][0], "*"): kand[s].setdefault(jezgra(ime), (ime, t["oib"]))
    Z3 = ["Izvor", "Server / OIB u izvoru", "Naziv u izvoru", "E-mail u izvještaju", "Redova", "Najsličnija tvrtka", "OIB najsličnije", "Sličnost %", "Ispravna tvrtka ili OIB (upiši)", "Napomena (upiši)", "Stanje"]
    r3, b3 = [], {}
    for e in sorted(D["nespojeno"], key=lambda e: (e["izvor"], e["ime"].upper())):
        kk = kand[e["kljuc"] if e["kljuc"] in ("S1", "S2") else "*"]
        m = process.extractOne(jezgra(e["ime"]), list(kk), scorer=fuzz.ratio) if jezgra(e["ime"]) and kk else None
        naj, oo, sl = (kk[m[0]][0], kk[m[0]][1], round(m[1])) if m and m[1] >= 70 else ("", "", "")
        if sl != "": b3[(len(r3), 7)] = "DFF1E6" if sl >= 90 else "FFF1CC"
        r3.append([e["izvor"], e["kljuc"], e["ime"], e["mail"], e["n"], naj, oo, sl, e["upis"], e["nap"], e["stanje"]])
    ws3 = wb.create_sheet("Nespojeno")
    tablica_xlsx(ws3, Z3, r3, "tblNespojeno", [28, 16, 44, 36, 8, 44, 14, 10, 36, 34, 44], tab=RED, boje=b3, prelomi={3, 9, 10})
    # ---------- list Isključeno
    r4 = [[e["izvor"], e["kljuc"], e["ime"], e["n"], e["razlog"]] for e in sorted(D["iskljuceno"], key=lambda e: (e["izvor"], e["ime"].upper()))]
    ws4 = wb.create_sheet("Isključeno")
    tablica_xlsx(ws4, ["Izvor", "Server / OIB u izvoru", "Naziv u izvoru", "Redova", "Razlog"], r4, "tblIskljuceno", [28, 16, 50, 8, 60])
    # ---------- list Ručni ispravci: unosi koji su uspjeli; skripta ih čita pri svakom sljedećem pokretanju
    r5 = [[e["izvor"], e["kljuc"], e["ime"], e["upis"], e["nap"], e["na"], e["n"]] for e in sorted(D["rucno"], key=lambda e: (e["izvor"], e["ime"].upper()))]
    ws5 = wb.create_sheet("Ručni ispravci")
    tablica_xlsx(ws5, ["Izvor", "Server / OIB u izvoru", "Naziv u izvoru", "Ispravna tvrtka ili OIB (upiši)", "Napomena (upiši)", "Spojeno na", "Redova"], r5, "tblRucno", [28, 16, 44, 40, 40, 44, 8], prelomi={4})
    # ---------- list Upute
    wu = wb.create_sheet("Upute"); wu.sheet_view.showGridLines = False; wu.sheet_properties.tabColor = NAVY
    wu.column_dimensions["A"].width = 30; wu.column_dimensions["B"].width = 110
    L = [("DT nazivi tvrtki", f"Izrađeno {danas:%d.%m.%Y.} iz mape DT_ulaz. Ulazne datoteke nisu mijenjane. Preneseni su ručni unosi iz datoteke {D['izvori']['Ručni ispravci']['datoteka'] or '(nema)'}."), ("", ""),
         ("LIST NAZIVI", "Samo tvrtke kojima se barem jedan naziv razlikuje od referentnog. Razlika samo u velikim i malim slovima ili razmacima ne broji se i takve tvrtke nisu u listu."),
         ("Jedan red", "Tvrtka na jednom serveru (OIB + server). Tvrtka koja je na S1 i S2 ima dva reda i DA u stupcu 'Na oba servera'."),
         ("Referentni naziv", "Naziv iz šifrarnika (Naziv + Naziv2, zapis s najvišom šifrom, bez statusa NEAKTIVAN). Ako OIB nije u šifrarniku, Tvrtka iz Pregleda postavki."),
         ("Zeleno", "Naziv je jednak referentnom. Sufiksi - LIVE, - DEMO, - GPS i (C) se pri usporedbi zanemaruju."),
         ("Žuto", "Razlika u pisanju (točke, zarezi, navodnici, kvačice, d.o.o. / D.O.O.) ili mogući tipfeler (sličnost 88 % i više). Stupac Ocjena kaže koje od toga."),
         ("Crveno", "Skraćen ili proširen naziv, ili potpuno različit naziv. Kod grupa vozila to može biti i namjerno (npr. grupa po lokaciji)."),
         ("Što upisati", "'Ispravan naziv (upiši)': naziv koji želiš da vrijedi svugdje; skripta ga odmah koristi i kao dodatni naziv za spajanje. 'Napomena (upiši)': slobodan tekst."),
         ("", ""),
         ("LIST NESPOJENO", "Nazivi iz izvora koji nisu spojeni ni na jednu tvrtku. Spaja se samo unutar istog servera."),
         ("Što upisati", "'Ispravna tvrtka ili OIB (upiši)': OIB (najsigurnije) ili točan naziv grupe/tvrtke iz Pregleda postavki. OIB smije biti i u napomeni."),
         ("Isključivanje", "Napomena koja sadrži 'nema uređaja', 'makni' ili 'interna tvrtka' prebacuje red u list Isključeno pri sljedećoj izradi."),
         ("Stupac Stanje", "Zašto red još nije spojen, npr. 'naziv upisan, tvrtke nema u Pregledu postavki'."),
         ("Čega ovdje nema", "Nazivi koji postoje samo na drugom serveru (S1 i S2 se ne spajaju), kartice tvrtki bez vozila u SkyTracku, grupe vozača partnera iz šifrarnika koji nemaju nijedno vozilo te Artronic tvrtke bez vozila nisu za ručno spajanje; nalaze se u DT_spojeno_DATUM.xlsx u listovima 'Ostaci na drugom serveru', 'Kartice u hotelu bez vozila', 'Kartice u ladici', 'Bez vozila u SkyTracku' i 'Artronic bez vozila'. Testne i neaktivne grupe (- TEST, - NEAKTIVNI, tvrtka samo u AA_ testiranju) idu same u list Isključeno."),
         ("", ""),
         ("LIST RUČNI ISPRAVCI", "Tvoji unosi iz Nespojenog koji su uspjeli, s tvrtkom na koju je red spojen. Skripta ih čita pri svakom pokretanju. Za poništavanje obriši red; za promjenu ispravi OIB ili naziv."),
         ("", ""),
         ("LIST ISKLJUČENO", "Grupe vozača i ostali nazivi koje si isključio. Ne prikazuju se u Nespojenom ni na dashboardu. Za vraćanje obriši red iz ovog lista."),
         ("", ""),
         ("Kako se koristi", "Datoteku drži u mapi DT_ulaz. Skripta čita onu čije je ime zadnje po abecedi (DT_nazivi_tvrtki_DATUM.xlsx), pa starije verzije mogu ostati u mapi.")]
    for i, (a, b) in enumerate(L, 1):
        ca = wu.cell(row=i, column=1, value=a); cb = wu.cell(row=i, column=2, value=b)
        ca.font = fnt(20 if i == 1 else 10, True, NAVY); cb.font = fnt(10, color=MUTED if i == 1 else TEXT); cb.alignment = Alignment(wrap_text=True, vertical="top"); ca.alignment = Alignment(vertical="top")
        if a in ("Zeleno", "Žuto", "Crveno"): ca.fill = fill({"Zeleno": "DFF1E6", "Žuto": "FFF1CC", "Crveno": "F8D7DA"}[a])
    wu.row_dimensions[1].height = 30
    wb.properties.creator = "Digitalni Tahograf – Support"
    wb.save(izlaz)
    print("Nazivi:", len(redovi), dict(stat)); print("Nedostaje izvještaj:", len(r2))
    print("Nespojeno:", len(r3), dict(collections.Counter(r[0] for r in r3)), "| stanje:", dict(collections.Counter(r[10] or "(bez unosa)" for r in r3)))
    print("Ručni ispravci:", len(r5), dict(collections.Counter(r[0] for r in r5)))
    print("Isključeno:", len(r4), dict(collections.Counter(r[0] for r in r4)))

if __name__ == "__main__":
    ap = argparse.ArgumentParser(); ap.add_argument("mapa"); ap.add_argument("-o", "--izlaz", default=""); ap.add_argument("--danas", default="")
    a = ap.parse_args(); d = dt.date.fromisoformat(a.danas) if a.danas else dt.date.today()
    glavno(a.mapa, a.izlaz or f"DT_nazivi_tvrtki_{d:%Y-%m-%d}.xlsx", d)
