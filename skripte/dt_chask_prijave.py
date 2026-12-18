#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Prijave po tvrtki s ChaSK admin portala (Logovi -> Login logovi i Aktivne sesije), S1 i S2.

  python dt_chask_prijave.py [--dana 5] [izlaz.xlsx]

Samo čitanje (GET), ista prijava kao dt_chask_export.py. Login log ne nosi tvrtku, pa se čita
tvrtka po tvrtka (company_id). S1 i S2 se ne spajaju: tvrtka na oba servera su dva retka.
Bez izlaza piše ChaSK_prijave_S1_S2_GGGG-MM-DD.xlsx u trenutnu mapu.
"""
import collections
import datetime
import os
import sys
from concurrent.futures import ThreadPoolExecutor
from zoneinfo import ZoneInfo

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from dt_chask_export import CHASK, Portal  # noqa: E402

NAVY, CRVENA, SIVA = "172C56", "C12737", "F2F4F8"
TIPOVI = ["app_login", "web_login", "connect", "activate", "mcp", "admin_login"]
DRETVI = 8


def vrijeme(v):
    """login_at je lokalno vrijeme portala (Europe/Zagreb), bez zone."""
    try:
        return datetime.datetime.fromisoformat(str(v).replace(" ", "T")[:19])
    except ValueError:
        return None


def server(kod, od, sada):
    p = Portal(CHASK[kod])
    p.login()
    tvrtke = p.get("/admin/companies/enabled", {"lite": 1})["companies"]
    par = {"date_from": od.strftime("%Y-%m-%d")}
    gotovo = [0]

    def jedna(c):
        r = p.sve("/admin/logs/login", "logs", {**par, "company_id": c["id"]})
        gotovo[0] += 1
        if gotovo[0] % 200 == 0:
            print("  %s: %d / %d tvrtki" % (kod, gotovo[0], len(tvrtke)), flush=True)
        return c, r

    with ThreadPoolExecutor(DRETVI) as ex:
        po_tvrtki = list(ex.map(jedna, tvrtke))
    svi = p.sve("/admin/logs/login", "logs", par)
    sesije = p.get("/admin/sessions").get("sessions") or []

    u_roku = lambda l: (vrijeme(l.get("login_at")) or sada) >= od  # noqa: E731
    zapisi, vidjeno = [], set()
    for c, logs in po_tvrtki:
        for l in logs:
            vidjeno.add(l["id"])
            if u_roku(l):
                zapisi.append((c["id"], c["name"], l))
    for l in svi:  # administratori sustava i korisnici tvrtki koje nisu aktivne
        if l["id"] not in vidjeno and u_roku(l):
            zapisi.append((None, None, l))
    naziv = {c["id"]: c["name"] for c in tvrtke}
    print("%s: aktivnih tvrtki %d, zapisa u roku %d, aktivnih sesija %d" % (kod, len(tvrtke), len(zapisi), len(sesije)), flush=True)
    return {"kod": kod, "tvrtki": len(tvrtke), "zapisi": zapisi, "sesije": sesije, "naziv": naziv}


def sazmi(s):
    """Red po tvrtki: brojači uspješnih prijava po tipu, korisnici, odbijene, prva i zadnja prijava."""
    t = collections.OrderedDict()
    for cid, ime, l in s["zapisi"]:
        if cid is None:
            continue
        a = t.setdefault(cid, {"ime": ime, "ok": 0, "odb": 0, "kor": set(), "tip": collections.Counter(), "prva": None, "zadnja": None})
        if l.get("result") == "denied":
            a["odb"] += 1
            continue
        v = vrijeme(l.get("login_at"))
        a["ok"] += 1
        a["kor"].add(l.get("user_name") or "ID:%s" % l.get("user_id"))
        a["tip"][l.get("login_type") or ""] += 1
        if v:
            a["prva"] = min(a["prva"] or v, v)
            a["zadnja"] = max(a["zadnja"] or v, v)
    return t


def stil_lista(ws, zaglavlje, red=1, datumi=(), sirine=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for i, h in enumerate(zaglavlje, 1):
        c = ws.cell(red, i)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(vertical="center", wrap_text=True)
        sl = get_column_letter(i)
        if sirine and h in sirine:
            ws.column_dimensions[sl].width = sirine[h]
        else:
            n = max([len(str(h))] + [len(str(r[i - 1].value)) for r in ws.iter_rows(min_row=red + 1, max_row=min(ws.max_row, 1500))
                                      if r[i - 1].value is not None])
            ws.column_dimensions[sl].width = 17 if h in datumi else min(max(n + 2, 9), 55)
        if h in datumi:
            for (c,) in ws.iter_rows(min_row=red + 1, min_col=i, max_col=i):
                c.number_format = "DD.MM.YYYY HH:MM"
    ws.row_dimensions[red].height = 30
    ws.freeze_panes = ws.cell(red + 1, 1)
    ws.auto_filter.ref = "A%d:%s%d" % (red, get_column_letter(len(zaglavlje)), max(ws.max_row, red))


def excel(serveri, od, sada, dana, izlaz):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    saz = wb.active
    saz.title = "Sažetak"
    saz.sheet_view.showGridLines = False

    # Tvrtke
    wt = wb.create_sheet("Tvrtke")
    zt = ["Server", "ID tvrtke", "Tvrtka", "Uspješnih prijava", "Korisnika", "App (app_login)", "Web (web_login)",
          "Mobitel – spajanje (connect)", "Aktivacija uređaja", "AI asistent (mcp)", "Admin", "Odbijenih pokušaja",
          "Prva prijava", "Zadnja prijava", "Korisnici"]
    wt.append(zt)
    sazeci = {}
    for s in serveri:
        t = sazeci[s["kod"]] = sazmi(s)
        for cid, a in sorted(t.items(), key=lambda x: (-x[1]["ok"], x[1]["ime"])):
            if not a["ok"]:
                continue
            wt.append([s["kod"], cid, a["ime"], a["ok"], len(a["kor"])] + [a["tip"].get(k, 0) or None for k in TIPOVI]
                      + [a["odb"] or None, a["prva"], a["zadnja"], ", ".join(sorted(a["kor"], key=str.lower))])
    stil_lista(wt, zt, datumi=("Prva prijava", "Zadnja prijava"), sirine={"Korisnici": 70, "Tvrtka": 42})

    # Samo odbijene (tvrtka pokušala, nijedna prijava nije prošla)
    wn = wb.create_sheet("Samo odbijene")
    zn = ["Server", "ID tvrtke", "Tvrtka", "Odbijenih pokušaja", "Razlozi", "Zadnji pokušaj"]
    wn.append(zn)
    for s in serveri:
        for cid, a in sazeci[s["kod"]].items():
            if a["ok"]:
                continue
            odb = [l for c, _, l in s["zapisi"] if c == cid]
            raz = collections.Counter(l.get("denied_reason") or "odbijeno" for l in odb)
            wn.append([s["kod"], cid, a["ime"], len(odb), ", ".join("%s (%d)" % x for x in raz.most_common()),
                       max(filter(None, (vrijeme(l.get("login_at")) for l in odb)), default=None)])
    stil_lista(wn, zn, datumi=("Zadnji pokušaj",), sirine={"Tvrtka": 42, "Razlozi": 50})

    # Prijave (svi zapisi)
    wp = wb.create_sheet("Prijave")
    zp = ["Server", "ID zapisa", "ID tvrtke", "Tvrtka", "Korisnik", "Tip prijave", "Ishod", "Razlog odbijanja", "IP adresa",
          "App verzija", "Uređaj", "Vrijeme"]
    wp.append(zp)
    for s in serveri:
        for cid, ime, l in sorted(s["zapisi"], key=lambda x: str(x[2].get("login_at")), reverse=True):
            wp.append([s["kod"], l.get("id"), cid, ime or "(bez tvrtke / tvrtka nije aktivna)", l.get("user_name") or "ID:%s" % l.get("user_id"),
                       l.get("login_type"), "odbijeno" if l.get("result") == "denied" else "ok", l.get("denied_reason"),
                       l.get("ip_address"), l.get("app_version"), (l.get("device_uuid") or "")[:12] or None, vrijeme(l.get("login_at"))])
    stil_lista(wp, zp, datumi=("Vrijeme",), sirine={"Tvrtka": 42})
    crv = PatternFill("solid", fgColor="FDECEC")
    for r in wp.iter_rows(min_row=2):
        if r[6].value == "odbijeno":
            for c in r:
                c.fill = crv

    # Aktivne sesije (stanje u trenutku izvoza)
    wss = wb.create_sheet("Aktivne sesije")
    zs = ["Server", "ID tvrtke", "Tvrtka", "Korisnik", "Rola", "Izvor", "Kreirano", "Vrijedi još (h)"]
    wss.append(zs)
    for s in serveri:
        for x in sorted(s["sesije"], key=lambda x: -(x.get("created_at") or 0)):
            kad = datetime.datetime.fromtimestamp(x["created_at"], ZoneInfo("Europe/Zagreb")).replace(tzinfo=None, microsecond=0) if x.get("created_at") else None
            cid = x.get("user_group_id")
            wss.append([s["kod"], cid, s["naziv"].get(cid) or ("(administrator sustava)" if x.get("is_system_admin") else None),
                        x.get("user_name") or x.get("username"), x.get("role"),
                        "mobitel" if x.get("source") in ("mobile", "activate") else "web", kad, round((x.get("ttl") or 0) / 3600, 1)])
    stil_lista(wss, zs, datumi=("Kreirano",), sirine={"Tvrtka": 42})

    # Sažetak
    saz["A1"] = "ChaSK – prijave po tvrtki (S1 i S2)"
    saz["A1"].font = Font(bold=True, size=16, color=NAVY)
    saz["A2"] = "Razdoblje: %s – %s (zadnjih %d dana)   ·   Izvor: admin portal → Logovi → Login logovi i Aktivne sesije" % (
        od.strftime("%d.%m.%Y %H:%M"), sada.strftime("%d.%m.%Y %H:%M"), dana)
    saz["A2"].font = Font(color="555555")
    zag = ["Pokazatelj"] + [s["kod"] for s in serveri]
    for i, h in enumerate(zag, 1):
        c = saz.cell(4, i, h)
        c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY), Alignment(horizontal="center" if i > 1 else "left")

    def broj(s, f):
        return sum(1 for z in s["zapisi"] if f(z))
    ok = lambda z: z[2].get("result") != "denied"  # noqa: E731
    redovi = [("Aktivnih tvrtki na portalu", lambda s: s["tvrtki"]),
              ("Tvrtki s barem jednom uspješnom prijavom", lambda s: sum(1 for a in sazeci[s["kod"]].values() if a["ok"])),
              ("Udio tvrtki koje su se prijavile", lambda s: sum(1 for a in sazeci[s["kod"]].values() if a["ok"]) / s["tvrtki"] if s["tvrtki"] else 0),
              ("Tvrtki samo s odbijenim pokušajima", lambda s: sum(1 for a in sazeci[s["kod"]].values() if not a["ok"])),
              ("Uspješnih prijava ukupno (tvrtke)", lambda s: broj(s, lambda z: z[0] is not None and ok(z))),
              ("Različitih korisnika (tvrtke)", lambda s: sum(len(a["kor"]) for a in sazeci[s["kod"]].values()))]
    redovi += [("   od toga %s" % k, (lambda k: lambda s: broj(s, lambda z: z[0] is not None and ok(z) and z[2].get("login_type") == k))(k)) for k in TIPOVI]
    redovi += [("Odbijenih pokušaja (tvrtke)", lambda s: broj(s, lambda z: z[0] is not None and not ok(z))),
               ("Zapisa bez tvrtke (administratori sustava, neaktivne tvrtke)", lambda s: broj(s, lambda z: z[0] is None)),
               ("Aktivnih sesija u trenutku izvoza", lambda s: len(s["sesije"]))]
    for i, (naz, f) in enumerate(redovi, 5):
        saz.cell(i, 1, naz)
        for j, s in enumerate(serveri, 2):
            c = saz.cell(i, j, f(s))
            c.alignment = Alignment(horizontal="center")
            if naz.startswith("Udio"):
                c.number_format = "0.0%"
        if i in (6, 7):
            for j in range(1, len(serveri) + 2):
                saz.cell(i, j).font = Font(bold=True, color=CRVENA if i == 6 else NAVY)
        if i % 2 == 0:
            for j in range(1, len(serveri) + 2):
                saz.cell(i, j).fill = PatternFill("solid", fgColor=SIVA)
    n = 5 + len(redovi) + 1
    for k, tekst in enumerate([
            "S1 i S2 se ne spajaju: tvrtka koja je na oba servera ima po jedan redak za svaki server.",
            "Tvrtka = aktivna tvrtka na portalu; prijava se pripisuje tvrtki korisnika koji se prijavio.",
            "connect = mobilna aplikacija se ponovno spojila (bez upisa lozinke); app_login = web aplikacija; web_login = stari SkyTrack web.",
            "Vremena su lokalna (Europe/Zagreb), kako ih prikazuje portal."]):
        saz.cell(n + k, 1, tekst).font = Font(italic=True, color="555555")
    saz.column_dimensions["A"].width = 62
    for j in range(2, len(serveri) + 2):
        saz.column_dimensions[chr(64 + j)].width = 14
    wb.save(izlaz)


def main():
    arg = sys.argv[1:]
    dana = 5
    if "--dana" in arg:
        i = arg.index("--dana")
        dana = int(arg[i + 1])
        del arg[i:i + 2]
    sada = datetime.datetime.now(ZoneInfo("Europe/Zagreb")).replace(tzinfo=None, microsecond=0)
    od = sada - datetime.timedelta(days=dana)
    izlaz = arg[0] if arg else "ChaSK_prijave_S1_S2_%s.xlsx" % sada.strftime("%Y-%m-%d")
    serveri = [server(k, od, sada) for k in ("S1", "S2")]
    excel(serveri, od, sada, dana, izlaz)
    print("Spremljeno:", izlaz)


if __name__ == "__main__":
    main()
