#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Prijave po tvrtki s ChaSK admin portala (Logovi -> Login logovi i Aktivne sesije), S1 i S2.

  python dt_chask_prijave.py [--dana 5 | --od GGGG-MM-DD | --sve] [izlaz.xlsx]

  --dana N          zadnjih N dana (N x 24 sata unatrag od sada); bez ičega 5
  --od GGGG-MM-DD   od tog datuma u 00:00 do sada (npr. od zadnjeg pregleda)
  --sve             puna slika: cijeli log portala (izlaz ..._sve_GGGG-MM-DD.xlsx)
  --podaci dt_podaci.json   uz tvrtku dodaje paket i broj aktivnih vozila (izlaz dt_priprema.py)
  --json prijave.json       sažeti podaci cijelog loga za dashboard (dt_prijave_dashboard.py), bez IP adresa

Samo čitanje (GET), ista prijava kao dt_chask_export.py. Login log ne nosi tvrtku, pa se čita
tvrtka po tvrtka (company_id), i to cijeli log (portal čuva zadnjih 90 dana) da se vidi tko je NOV:
  nova tvrtka / novi korisnik = prva uspješna prijava u cijelom logu pada u traženo razdoblje.
S1 i S2 se ne spajaju: tvrtka na oba servera su dva retka.
Bez izlaza piše ChaSK_prijave_S1_S2_GGGG-MM-DD.xlsx u trenutnu mapu.
"""
import collections
import datetime
import ipaddress
import os
import sys
import threading
from concurrent.futures import ThreadPoolExecutor
from zoneinfo import ZoneInfo

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from dt_chask_export import CHASK, USLUGE, Greska, Portal  # noqa: E402

NAVY, CRVENA, SIVA = "172C56", "C12737", "F2F4F8"
TIPOVI = ["app_login", "web_login", "connect", "activate", "mcp", "admin_login"]
DANI = ["pon", "uto", "sri", "čet", "pet", "sub", "ned"]
DRETVI = 8
ZG = ZoneInfo("Europe/Zagreb")


class PortalS(Portal):
    """Portal koji se sam ponovno prijavi kad token istekne usred dugog čitanja (HTTP 401)."""
    brava = threading.Lock()

    def get(self, put, parametri=None):
        for _ in range(3):
            stari = self.token
            try:
                return super().get(put, parametri)
            except Greska as g:
                if getattr(g, "http", 0) != 401:
                    raise
            with self.brava:
                if self.token == stari:
                    self.login()
        return super().get(put, parametri)


def vrijeme(v):
    """login_at je lokalno vrijeme portala (Europe/Zagreb), bez zone."""
    try:
        return datetime.datetime.fromisoformat(str(v).replace(" ", "T")[:19])
    except (ValueError, TypeError):
        return None


def kor_ime(l):
    return l.get("user_name") or "ID:%s" % l.get("user_id")


def server(kod, od, pret, sada):
    """Čita cijeli login log po tvrtki i slaže brojke za razdoblje [od, sada] i prethodno [pret, od)."""
    p = PortalS(CHASK[kod])
    p.login()
    tvrtke = p.get("/admin/companies/enabled")["companies"]
    gotovo = [0]

    def jedna(c):
        r = {l["id"]: l for l in p.sve("/admin/logs/login", "logs", {"company_id": c["id"]})}
        # grupe vozila i grupe vozača koje tvrtka (grupa korisnika) vidi na portalu, s brojem vozila / vozača po grupi.
        # Tvrtka može imati i grupe vozila druge tvrtke, pa je broj vozila na portalu zbroj po svim njezinim grupama.
        def grupe(tip, put, polje, gid, jid):
            g = p.get("/admin/groups", {"type": tip, "company_id": c["id"]}).get("groups") or []
            if not g:
                return [], 0
            r = p.get(put, {"gids": ",".join(str(x["id"]) for x in g)}).get(polje) or []
            n = collections.Counter(x.get(gid) for x in r)
            return [[x["name"], n.get(x["id"], 0)] for x in g], len({x.get(jid) for x in r})
        try:
            gv, nvp = grupe("C", "/admin/vehicles/groups-batch", "vehicles", "CarGroupID", "CarID")
            gd, _ = grupe("D", "/admin/drivers/groups-batch", "drivers", "DriverGroupID", "DriverID")
        except Exception:
            gv, gd, nvp = None, None, None
        gotovo[0] += 1
        if gotovo[0] % 200 == 0:
            print("  %s: %d / %d tvrtki" % (kod, gotovo[0], len(tvrtke)), flush=True)
        return c, list(r.values()), (nvp, gv, gd)

    with ThreadPoolExecutor(DRETVI) as ex:
        po_tvrtki = list(ex.map(jedna, tvrtke))

    # zapisi bez tvrtke (administratori sustava, korisnici tvrtki koje nisu aktivne) - samo za razdoblje
    vidjeno = {l["id"] for _, logs, _ in po_tvrtki for l in logs}
    svi = p.sve("/admin/logs/login", "logs", {"date_from": od.strftime("%Y-%m-%d")})
    bez = [l for l in svi if l["id"] not in vidjeno and (vrijeme(l.get("login_at")) or sada) >= od]
    sesije = p.get("/admin/sessions").get("sessions") or []

    T, zapisi, pocetak = collections.OrderedDict(), [], None
    for c, logs, (nvp, gv, gd) in po_tvrtki:
        a = {"c": c, "ok": 0, "odb": 0, "tip": collections.Counter(), "kor": {}, "ip": set(), "dani": set(),
             "prva_ikad": None, "prije": None, "pret_ok": 0, "pret_kor": set(), "ukupno_log": 0, "zadnja": None, "prva": None,
             "razlozi": collections.Counter(), "zadnji_odb": None,
             "odn": collections.Counter(), "dt": None, "nvp": nvp, "gv": gv, "gd": gd}
        for l in logs:
            v = vrijeme(l.get("login_at"))
            if not v:
                continue
            pocetak = min(pocetak or v, v)
            u_roku = v >= od
            if u_roku:
                zapisi.append((c["id"], c["name"], l))
            if l.get("result") == "denied":
                a["odn"][v.date()] += 1
                if u_roku:
                    a["odb"] += 1
                    a["razlozi"][l.get("denied_reason") or "odbijeno"] += 1
                    a["zadnji_odb"] = max(a["zadnji_odb"] or v, v)
                continue
            a["ukupno_log"] += 1
            a["prva_ikad"] = min(a["prva_ikad"] or v, v)
            k = a["kor"].setdefault(l.get("user_id"), {"ime": kor_ime(l), "ok": 0, "tip": collections.Counter(), "prva_ikad": v,
                                                       "prije": None, "prva": None, "zadnja": None, "ip": set(), "ver": None,
                                                       "tip_prve": None, "dn": {}, "zadnja_ikad": v})
            k["dn"].setdefault(v.date(), collections.Counter())[l.get("login_type") or ""] += 1
            k["zadnja_ikad"] = max(k["zadnja_ikad"], v)
            if v <= k["prva_ikad"]:
                k["prva_ikad"], k["tip_prve"] = v, l.get("login_type")
            if u_roku:
                a["ok"] += 1
                a["tip"][l.get("login_type") or ""] += 1
                a["dani"].add(v.date())
                a["prva"], a["zadnja"] = min(a["prva"] or v, v), max(a["zadnja"] or v, v)
                k["ok"] += 1
                k["tip"][l.get("login_type") or ""] += 1
                k["prva"] = min(k["prva"] or v, v)
                if not k["zadnja"] or v >= k["zadnja"]:
                    k["zadnja"] = v
                    k["ver"] = l.get("app_version") or k["ver"]
                if l.get("ip_address"):
                    a["ip"].add(l["ip_address"])
                    k["ip"].add(l["ip_address"])
            else:
                a["prije"] = max(a["prije"] or v, v)
                k["prije"] = max(k["prije"] or v, v)
                if v >= pret:
                    a["pret_ok"] += 1
                    a["pret_kor"].add(l.get("user_id"))
        T[c["id"]] = a
    for l in bez:
        zapisi.append((None, None, l))

    # role, e-mail i datum otvaranja korisnika - za tvrtke s barem jednom prijavom u logu
    def korisnici(cid):
        try:
            return cid, {u.get("user_id"): u for u in p.sve("/admin/users", "users", {"company_id": cid})}
        except Exception:
            return cid, {}
    with ThreadPoolExecutor(DRETVI) as ex:
        U = dict(ex.map(korisnici, [cid for cid, a in T.items() if a["ukupno_log"]]))

    print("%s: aktivnih tvrtki %d, zapisa u razdoblju %d, log od %s, aktivnih sesija %d" % (
        kod, len(tvrtke), len(zapisi), pocetak and pocetak.strftime("%d.%m.%Y"), len(sesije)), flush=True)
    return {"kod": kod, "T": T, "U": U, "zapisi": zapisi, "sesije": sesije, "pocetak": pocetak,
            "naziv": {c["id"]: c["name"] for c in tvrtke}}


def spoji_podatke(serveri, put):
    """Uz tvrtku s portala dodaje paket i broj aktivnih vozila iz dt_podaci.json (dt_priprema.py).
    Samo isti server: prvo po OIB-u tvrtke s portala, zatim po jednoznačnom nazivu (točan, bez interpunkcije, bez pravnog oblika).
    Nema spajanja po sličnosti. Paketi se broje iz redaka vozila: aktivno, nije za skidanje / u prekidu i nije u grupi AA_STANJE
    (uređaji na skladištu ne pripadaju tvrtki, ni kad ih dt_priprema veže uz nju)."""
    import json
    import dt_priprema as P
    D = json.load(open(put, encoding="utf-8"))
    ix = {n: i for i, n in enumerate(D["vstupci"])}
    razine = [collections.defaultdict(set) for _ in range(3)]
    stavke = {}
    for t in D["tvrtke"]:
        if t.get("stanje"):
            continue
        stavke[t["k"]] = t
        for n in [t["naz"], t["naz2"]] + list(t["grupe"]) + [g[0] for g in t.get("gvz") or []]:
            if str(n or "").upper().startswith("AA_STANJE"):
                continue
            for r, f in zip(razine, (P.norm, P.norm2, P.norm3)):
                if f(n):
                    r[(t["srv"][0], f(n))].add(t["k"])

    def paketi(t):
        pak = collections.Counter()
        for v in t.get("v") or []:
            if v[ix["st"]] == "Aktivno" and not v[ix["oznaka"]] and not str(v[ix["g"]] or "").upper().startswith("AA_STANJE"):
                pak[v[ix["p"]] if v[ix["p"]] not in (None, "", "-") else "Bez paketa"] += 1
        return dict(pak)
    # grupa vozila u SkyTracku (isti server, točan naziv grupe) -> tvrtka kojoj pripada i paketi njezinih aktivnih vozila
    GR = {}
    for t in D["tvrtke"]:
        for v in t.get("v") or []:
            g = GR.setdefault((v[ix["s"]], P.norm(v[ix["g"]])), {"naz": t["naz"], "pak": collections.Counter()})
            if v[ix["st"]] == "Aktivno" and not v[ix["oznaka"]] and not str(v[ix["g"]] or "").upper().startswith("AA_STANJE"):
                g["pak"][v[ix["p"]] if v[ix["p"]] not in (None, "", "-") else "Bez paketa"] += 1
    n_oib = n_naz = n_sve = n_gr = 0
    for s in serveri:
        for a in s["T"].values():
            n_sve += 1
            t, kako = stavke.get("%s|%s" % ((a["c"].get("oib") or "").strip(), s["kod"])), "OIB"
            if not t:
                kako = "naziv"
                for r, f in zip(razine, (P.norm, P.norm2, P.norm3)):
                    k = r.get((s["kod"], f(a["c"]["name"])), ()) if f(a["c"]["name"]) else ()
                    if len(k) == 1:
                        t = stavke[next(iter(k))]
                    if k:
                        break
            # grupe vozila s portala: svaka dobiva tvrtku i pakete iz SkyTracka; paket tvrtke = zbroj po njezinim grupama vozila
            zb, nadjeno = collections.Counter(), 0
            for g in a.get("gv") or []:
                x = GR.get((s["kod"], P.norm(g[0])))
                g += [sum(x["pak"].values()), x["naz"], ", ".join("%s %d" % y for y in sorted(x["pak"].items(), key=lambda y: -y[1])),
                      P.norm3(x["naz"]) != P.norm3(a["c"]["name"])] if x else [None, None, None, False]
                if x:
                    zb.update(x["pak"]); nadjeno += 1
            if nadjeno:
                a["dt"] = {"pak": dict(zb), "nv": sum(zb.values()), "naz": t["naz"] if t else "", "ios": bool(t and t.get("sios")),
                           "odl": bool(t and t.get("odl")), "kako": "grupe vozila"}
                n_gr += 1
            elif t:
                pak = paketi(t)
                a["dt"] = {"pak": pak, "nv": sum(pak.values()), "naz": t["naz"], "ios": bool(t.get("sios")), "odl": bool(t.get("odl")), "kako": kako}
                n_oib, n_naz = n_oib + (kako == "OIB"), n_naz + (kako == "naziv")
    sp = [a for s in serveri for a in s["T"].values() if a.get("dt") and a.get("nvp") is not None]
    isto = sum(1 for a in sp if a["dt"]["nv"] == a["nvp"])
    print("Spajanje s %s: %d od %d tvrtki s portala ima paket i vozila (po grupama vozila s portala %d, po OIB-u %d, po nazivu %d)" % (
        os.path.basename(put), n_gr + n_oib + n_naz, n_sve, n_gr, n_oib, n_naz), flush=True)
    print("KONTROLA VOZILA: kod %d od %d spojenih tvrtki broj aktivnih vozila iz Pregleda postavki vozila jednak je broju vozila na portalu; "
          "razlika kod %d (list Kontrola vozila)" % (isto, len(sp), len(sp) - isto), flush=True)


def paket_txt(a):
    d = a.get("dt")
    if not d:
        return None
    return ", ".join("%s %d" % x for x in sorted(d["pak"].items(), key=lambda x: -x[1])) or ("IOS" if d["ios"] else "bez aktivnih vozila")


def json_izvoz(serveri, sada, izlaz):
    """Sažeti podaci cijelog loga za dashboard (dt_prijave_predlozak.html): tvrtke, korisnici i prijave po danu.
    Bez IP adresa. Tip prijave po danu: redom kao TIPOVI."""
    import json
    poc = min(s["pocetak"] for s in serveri if s["pocetak"]).date()
    di = lambda d: (d - poc).days  # noqa: E731
    f = lambda v: v.strftime("%Y-%m-%d %H:%M") if v else None  # noqa: E731
    C, U = [], []
    for s in serveri:
        for cid, a in s["T"].items():
            c, d = a["c"], a.get("dt")
            ci = len(C)
            C.append([s["kod"], cid, c["name"], (c.get("enabled_at") or "")[:10], c.get("user_count") or 0, c.get("driver_count") or 0,
                      usluge(c) or "", d["pak"] if d else None, d["nv"] if d else None,
                      sorted([di(x), n] for x, n in a["odn"].items() if x >= poc), a.get("nvp"), d["kako"] if d else None,
                      a.get("gv"), a.get("gd")])
            for uid, k in a["kor"].items():
                u = s["U"].get(cid, {}).get(uid) or {}
                U.append([ci, u.get("name") or k["ime"], (u.get("email") or "").strip(), u.get("role") or "", (u.get("created_at") or "")[:10],
                          f(k["prva_ikad"]), f(k["zadnja_ikad"]), k["tip_prve"] or "", k["ver"] or "",
                          sorted([di(x)] + [n.get(t, 0) for t in TIPOVI] for x, n in k["dn"].items())])
    D = {"gen": f(sada), "poc": poc.isoformat(), "dana": di(sada.date()) + 1, "tipovi": TIPOVI,
         "srv": {s["kod"]: len(s["T"]) for s in serveri}, "spojeno": any(a.get("dt") for s in serveri for a in s["T"].values()),
         "C": C, "U": U}
    json.dump(D, open(izlaz, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    print("Spremljeno: %s (%d tvrtki, %d korisnika, %.1f MB)" % (izlaz, len(C), len(U), os.path.getsize(izlaz) / 1e6), flush=True)


def stil_lista(ws, zaglavlje, datumi=(), sirine=None, red=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    sirine = {"Tvrtka": 42, "Korisnici": 70, "Paket (aktivna vozila)": 30, **(sirine or {})}
    for i, h in enumerate(zaglavlje, 1):
        c = ws.cell(red, i)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(vertical="center", wrap_text=True)
        sl = get_column_letter(i)
        if h in sirine:
            ws.column_dimensions[sl].width = sirine[h]
        elif h in datumi:
            ws.column_dimensions[sl].width = 17
        else:
            n = max([min(len(str(h)), 16)] + [len(str(r[i - 1].value)) for r in ws.iter_rows(min_row=red + 1, max_row=min(ws.max_row, 1500))
                                             if r[i - 1].value is not None])
            ws.column_dimensions[sl].width = min(max(n + 2, 9), 55)
        if h in datumi:
            for (c,) in ws.iter_rows(min_row=red + 1, min_col=i, max_col=i):
                c.number_format = "DD.MM.YYYY HH:MM"
    ws.row_dimensions[red].height = 32
    ws.freeze_panes = ws.cell(red + 1, 1)
    ws.auto_filter.ref = "A%d:%s%d" % (red, get_column_letter(len(zaglavlje)), max(ws.max_row, red))


def usluge(c):
    f = c.get("features") or {}
    return ", ".join(n for k, n in USLUGE if f.get(k)) or None


def excel(serveri, od, pret, sada, sve, izlaz):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    saz = wb.active
    saz.title = "Sažetak"
    saz.sheet_view.showGridLines = False
    nova = lambda x: bool(x["prva_ikad"] and x["prva_ikad"] >= od)  # noqa: E731
    dana_od = lambda a, b: (a - b).days if a and b else None  # noqa: E731

    def tvrtke_roka(s):
        return sorted(((cid, a) for cid, a in s["T"].items() if a["ok"]), key=lambda x: (-x[1]["ok"], x[1]["c"]["name"]))

    # --- Tvrtke
    wt = wb.create_sheet("Tvrtke")
    zt = ["Server", "ID tvrtke", "Tvrtka", "Nova tvrtka", "Uspješnih prijava", "Korisnika prijavljeno", "Novih korisnika",
          "Korisnika na portalu", "Vozača na portalu", "App (app_login)", "Web (web_login)", "Mobitel – spajanje (connect)",
          "Aktivacija uređaja", "AI asistent (mcp)", "Admin", "Odbijenih pokušaja", "Dana s prijavom", "Različitih IP adresa",
          "Prijava u prethodnom razdoblju", "Promjena", "Prva prijava u razdoblju", "Zadnja prijava", "Prethodna prijava (prije razdoblja)",
          "Dana pauze prije", "Prva prijava u logu", "ChaSK uključen", "Usluge", "Korisnici", "Paket (aktivna vozila)", "Aktivnih vozila (SkyTrack)", "Vozila na portalu"]
    wt.append(zt)
    for s in serveri:
        for cid, a in tvrtke_roka(s):
            c = a["c"]
            imena = sorted((k["ime"] + (" (novi)" if nova(k) else "") for k in a["kor"].values() if k["ok"]), key=str.lower)
            wt.append([s["kod"], cid, c["name"], "DA" if nova(a) else None, a["ok"], sum(1 for k in a["kor"].values() if k["ok"]),
                       sum(1 for k in a["kor"].values() if k["ok"] and nova(k)) or None, c.get("user_count"), c.get("driver_count")]
                      + [a["tip"].get(k) or None for k in TIPOVI]
                      + [a["odb"] or None, len(a["dani"]), len(a["ip"]) or None, a["pret_ok"] or None, a["ok"] - a["pret_ok"],
                         a["prva"], a["zadnja"], a["prije"], dana_od(a["prva"], a["prije"]), a["prva_ikad"], vrijeme(c.get("enabled_at")),
                         usluge(c), ", ".join(imena), paket_txt(a), (a.get("dt") or {}).get("nv"), a.get("nvp")])
    dt = ("Prva prijava u razdoblju", "Zadnja prijava", "Prethodna prijava (prije razdoblja)", "Prva prijava u logu", "ChaSK uključen")
    stil_lista(wt, zt, datumi=dt, sirine={"Usluge": 30})

    # --- Nove tvrtke
    wn = wb.create_sheet("Nove tvrtke")
    zn = ["Server", "ID tvrtke", "Tvrtka", "Prva prijava", "Tip prve prijave", "Prvi korisnik", "Uspješnih prijava", "Korisnika prijavljeno",
          "Korisnika na portalu", "Vozača na portalu", "ChaSK uključen", "Dana od uključenja do prve prijave", "Usluge", "Korisnici", "Paket (aktivna vozila)", "Aktivnih vozila (SkyTrack)", "Vozila na portalu"]
    wn.append(zn)
    for s in serveri:
        for cid, a in sorted(tvrtke_roka(s), key=lambda x: x[1]["prva_ikad"]):
            if not nova(a):
                continue
            c, prvi = a["c"], min((k for k in a["kor"].values() if k["ok"]), key=lambda k: k["prva_ikad"])
            wn.append([s["kod"], cid, c["name"], a["prva_ikad"], prvi["tip_prve"], prvi["ime"], a["ok"], sum(1 for k in a["kor"].values() if k["ok"]),
                       c.get("user_count"), c.get("driver_count"), vrijeme(c.get("enabled_at")), dana_od(a["prva_ikad"], vrijeme(c.get("enabled_at"))),
                       usluge(c), ", ".join(sorted((k["ime"] for k in a["kor"].values() if k["ok"]), key=str.lower)),
                       paket_txt(a), (a.get("dt") or {}).get("nv"), a.get("nvp")])
    stil_lista(wn, zn, datumi=("Prva prijava", "ChaSK uključen"), sirine={"Usluge": 30})

    # --- Korisnici (svi u razdoblju) i Novi korisnici
    wk, wnk = wb.create_sheet("Novi korisnici"), wb.create_sheet("Korisnici")
    zk = ["Server", "ID tvrtke", "Tvrtka", "Nova tvrtka", "Korisnik", "Novi korisnik", "Rola", "Uspješnih prijava", "Tipovi prijave",
          "Prva prijava u razdoblju", "Zadnja prijava", "Prethodna prijava (prije razdoblja)", "Dana pauze prije", "Prva prijava u logu",
          "Tip prve prijave", "Korisnik otvoren", "Različitih IP adresa", "App verzija"]
    wk.append(zk)
    wnk.append(zk)
    for s in serveri:
        for cid, a in tvrtke_roka(s):
            for uid, k in sorted(a["kor"].items(), key=lambda x: -x[1]["ok"]):
                if not k["ok"]:
                    continue
                u = s["U"].get(cid, {}).get(uid) or {}
                red = [s["kod"], cid, a["c"]["name"], "DA" if nova(a) else None, k["ime"], "DA" if nova(k) else None, u.get("role"), k["ok"],
                       ", ".join("%s (%d)" % x for x in k["tip"].most_common()), k["prva"], k["zadnja"], k["prije"], dana_od(k["prva"], k["prije"]),
                       k["prva_ikad"], k["tip_prve"], vrijeme(u.get("created_at")), len(k["ip"]) or None, k["ver"]]
                wnk.append(red)
                if nova(k):
                    wk.append(red)
    for w in (wk, wnk):
        stil_lista(w, zk, datumi=("Prva prijava u razdoblju", "Zadnja prijava", "Prethodna prijava (prije razdoblja)", "Prva prijava u logu",
                                  "Korisnik otvoren"), sirine={"Tipovi prijave": 34})

    # --- Prestale se prijavljivati
    wpr = wb.create_sheet("Prestale")
    zpr = ["Server", "ID tvrtke", "Tvrtka", "Prijava u prethodnom razdoblju", "Korisnika u prethodnom razdoblju", "Zadnja prijava",
           "Dana bez prijave", "Korisnika na portalu", "Vozača na portalu", "Usluge", "Paket (aktivna vozila)", "Aktivnih vozila (SkyTrack)", "Vozila na portalu"]
    wpr.append(zpr)
    for s in serveri:
        for cid, a in sorted(s["T"].items(), key=lambda x: -x[1]["pret_ok"]):
            if a["ok"] or not a["pret_ok"]:
                continue
            c = a["c"]
            wpr.append([s["kod"], cid, c["name"], a["pret_ok"], len(a["pret_kor"]), a["prije"], dana_od(sada, a["prije"]),
                        c.get("user_count"), c.get("driver_count"), usluge(c), paket_txt(a), (a.get("dt") or {}).get("nv"), a.get("nvp")])
    stil_lista(wpr, zpr, datumi=("Zadnja prijava",), sirine={"Usluge": 30})

    # --- Bez prijave (aktivne tvrtke bez ijedne uspješne prijave u cijelom logu)
    wb0 = wb.create_sheet("Nikad prijavljene")
    z0 = ["Server", "ID tvrtke", "Tvrtka", "ChaSK uključen", "Dana od uključenja", "Korisnika na portalu", "Vozača na portalu", "Usluge", "Paket (aktivna vozila)", "Aktivnih vozila (SkyTrack)", "Vozila na portalu"]
    wb0.append(z0)
    for s in serveri:
        for cid, a in sorted(s["T"].items(), key=lambda x: str(x[1]["c"].get("enabled_at") or ""), reverse=True):
            if a["ukupno_log"]:
                continue
            c = a["c"]
            wb0.append([s["kod"], cid, c["name"], vrijeme(c.get("enabled_at")), dana_od(sada, vrijeme(c.get("enabled_at"))),
                        c.get("user_count"), c.get("driver_count"), usluge(c), paket_txt(a), (a.get("dt") or {}).get("nv"), a.get("nvp")])
    stil_lista(wb0, z0, datumi=("ChaSK uključen",), sirine={"Usluge": 30})

    # --- Kontrola vozila: spojene tvrtke kojima se broj iz Pregleda postavki vozila razlikuje od broja vozila na portalu
    wkv = wb.create_sheet("Kontrola vozila")
    zkv = ["Server", "ID tvrtke", "Tvrtka na portalu", "OIB na portalu", "Spojeno po", "Tvrtka u SkyTracku", "Paket (aktivna vozila)",
           "Aktivnih vozila (SkyTrack)", "Vozila na portalu", "Razlika"]
    wkv.append(zkv)
    for s in serveri:
        for cid, a in s["T"].items():
            d = a.get("dt")
            if d and a.get("nvp") is not None and d["nv"] != a["nvp"]:
                wkv.append([s["kod"], cid, a["c"]["name"], a["c"].get("oib"), d["kako"], d["naz"], paket_txt(a), d["nv"], a["nvp"], d["nv"] - a["nvp"]])
    stil_lista(wkv, zkv, sirine={"Tvrtka na portalu": 42, "Tvrtka u SkyTracku": 42})

    # --- Grupe: koje grupe vozila i grupe vozača tvrtka (grupa korisnika) ima na portalu
    wg = wb.create_sheet("Grupe")
    zg = ["Server", "ID tvrtke", "Tvrtka", "Vrsta grupe", "Grupa", "Na portalu (vozila / vozača)", "Aktivnih vozila (SkyTrack)", "Tvrtka u SkyTracku",
          "Paket (aktivna vozila)", "Grupa druge tvrtke"]
    wg.append(zg)
    for s in serveri:
        for cid, a in s["T"].items():
            for g in a.get("gv") or []:
                wg.append([s["kod"], cid, a["c"]["name"], "Grupa vozila", g[0], g[1]] + (g[2:5] if len(g) > 2 else [None, None, None]) + ["DA" if len(g) > 5 and g[5] else None])
            for g in a.get("gd") or []:
                wg.append([s["kod"], cid, a["c"]["name"], "Grupa vozača", g[0], g[1], None, None, None, None])
    stil_lista(wg, zg, sirine={"Grupa": 42, "Tvrtka u SkyTracku": 42})

    # --- Po danima
    wd = wb.create_sheet("Po danima")
    zd = ["Server", "Datum", "Dan", "Tvrtki", "Korisnika", "Uspješnih prijava", "Novih tvrtki", "Novih korisnika", "Odbijenih pokušaja"]
    wd.append(zd)
    for s in serveri:
        d = collections.defaultdict(lambda: {"t": set(), "k": set(), "ok": 0, "odb": 0, "nt": 0, "nk": 0})
        for cid, _, l in s["zapisi"]:
            v = vrijeme(l.get("login_at"))
            if cid is None or not v:
                continue
            x = d[v.date()]
            if l.get("result") == "denied":
                x["odb"] += 1
            else:
                x["ok"] += 1
                x["t"].add(cid)
                x["k"].add(l.get("user_id"))
        for a in s["T"].values():
            if a["ok"] and nova(a):
                d[a["prva_ikad"].date()]["nt"] += 1
            for k in a["kor"].values():
                if k["ok"] and nova(k):
                    d[k["prva_ikad"].date()]["nk"] += 1
        for dan in sorted(d):
            x = d[dan]
            wd.append([s["kod"], dan, DANI[dan.weekday()], len(x["t"]), len(x["k"]), x["ok"], x["nt"] or None, x["nk"] or None, x["odb"] or None])
    stil_lista(wd, zd)
    for (c,) in wd.iter_rows(min_row=2, min_col=2, max_col=2):
        c.number_format = "DD.MM.YYYY"
    wd.column_dimensions["B"].width = 13

    # --- IP adrese s više tvrtki
    wip = wb.create_sheet("IP – više tvrtki")
    zip_ = ["Server", "IP adresa", "Tvrtki", "Korisnika", "Uspješnih prijava", "Tvrtke"]
    wip.append(zip_)
    for s in serveri:
        ip = collections.defaultdict(lambda: {"t": set(), "k": set(), "n": 0})
        for cid, ime, l in s["zapisi"]:
            if cid is None or l.get("result") == "denied" or not l.get("ip_address"):
                continue
            try:  # interna adresa servera (stari SkyTrack web ide preko nje) nije adresa klijenta
                if ipaddress.ip_address(l["ip_address"]).is_private:
                    continue
            except ValueError:
                pass
            x = ip[l["ip_address"]]
            x["t"].add(ime)
            x["k"].add(l.get("user_id"))
            x["n"] += 1
        for adr, x in sorted(ip.items(), key=lambda y: -len(y[1]["t"])):
            if len(x["t"]) > 1:
                wip.append([s["kod"], adr, len(x["t"]), len(x["k"]), x["n"], ", ".join(sorted(x["t"]))[:3000]])
    stil_lista(wip, zip_, sirine={"Tvrtke": 110})

    # --- Samo odbijene
    wo = wb.create_sheet("Samo odbijene")
    zo = ["Server", "ID tvrtke", "Tvrtka", "Odbijenih pokušaja", "Razlozi", "Zadnji pokušaj"]
    wo.append(zo)
    for s in serveri:
        for cid, a in s["T"].items():
            if a["odb"] and not a["ok"]:
                wo.append([s["kod"], cid, a["c"]["name"], a["odb"], ", ".join("%s (%d)" % x for x in a["razlozi"].most_common()), a["zadnji_odb"]])
    stil_lista(wo, zo, datumi=("Zadnji pokušaj",), sirine={"Razlozi": 50})

    # --- Prijave (svi zapisi razdoblja)
    wp = wb.create_sheet("Prijave")
    zp = ["Server", "ID zapisa", "ID tvrtke", "Tvrtka", "Korisnik", "Tip prijave", "Ishod", "Razlog odbijanja", "IP adresa",
          "App verzija", "Uređaj", "Vrijeme", "Dan", "Sat"]
    wp.append(zp)
    crv = PatternFill("solid", fgColor="FDECEC")
    for s in serveri:
        for cid, ime, l in sorted(s["zapisi"], key=lambda x: str(x[2].get("login_at")), reverse=True):
            v = vrijeme(l.get("login_at"))
            wp.append([s["kod"], l.get("id"), cid, ime or "(bez tvrtke / tvrtka nije aktivna)", kor_ime(l), l.get("login_type"),
                       "odbijeno" if l.get("result") == "denied" else "ok", l.get("denied_reason"), l.get("ip_address"), l.get("app_version"),
                       (l.get("device_uuid") or "")[:12] or None, v, v and DANI[v.weekday()], v and v.hour])
            if l.get("result") == "denied":
                for c in wp[wp.max_row]:
                    c.fill = crv
    stil_lista(wp, zp, datumi=("Vrijeme",))

    # --- Aktivne sesije
    wss = wb.create_sheet("Aktivne sesije")
    zs = ["Server", "ID tvrtke", "Tvrtka", "Korisnik", "Rola", "Izvor", "Kreirano", "Vrijedi još (h)"]
    wss.append(zs)
    for s in serveri:
        for x in sorted(s["sesije"], key=lambda x: -(x.get("created_at") or 0)):
            kad = datetime.datetime.fromtimestamp(x["created_at"], ZG).replace(tzinfo=None, microsecond=0) if x.get("created_at") else None
            cid = x.get("user_group_id")
            wss.append([s["kod"], cid, s["naziv"].get(cid) or ("(administrator sustava)" if x.get("is_system_admin") else None),
                        x.get("user_name") or x.get("username"), x.get("role"),
                        "mobitel" if x.get("source") in ("mobile", "activate") else "web", kad, round((x.get("ttl") or 0) / 3600, 1)])
    stil_lista(wss, zs, datumi=("Kreirano",))

    # --- Sažetak
    f = "%d.%m.%Y %H:%M"
    saz["A1"] = "ChaSK – prijave po tvrtki (S1 i S2)"
    saz["A1"].font = Font(bold=True, size=16, color=NAVY)
    if sve:
        saz["A2"] = "Razdoblje: cijeli log portala do %s (puna slika – nema ranijeg razdoblja, pa su svi „novi”)" % sada.strftime(f)
    else:
        saz["A2"] = "Razdoblje: %s – %s (%s)   ·   Prethodno razdoblje: %s – %s" % (
            od.strftime(f), sada.strftime(f), ("%.1f" % ((sada - od).total_seconds() / 86400)).replace(".0", "").replace(".", ",") + " dana",
            pret.strftime(f), od.strftime(f))
    saz["A3"] = "Izvor: admin portal → Logovi → Login logovi i Aktivne sesije   ·   Log na portalu počinje: " + ", ".join(
        "%s %s" % (s["kod"], s["pocetak"].strftime("%d.%m.%Y")) for s in serveri if s["pocetak"])
    saz["A2"].font = saz["A3"].font = Font(color="555555")
    for i, h in enumerate(["Pokazatelj"] + [s["kod"] for s in serveri], 1):
        c = saz.cell(5, i, h)
        c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY), Alignment(horizontal="center" if i > 1 else "left")

    def tv(s, uvjet):
        return sum(1 for a in s["T"].values() if uvjet(a))

    def ko(s, uvjet):
        return sum(1 for a in s["T"].values() for k in a["kor"].values() if uvjet(k))
    redovi = [("Aktivnih tvrtki na portalu", lambda s: len(s["T"]), ""),
              ("Tvrtki s barem jednom uspješnom prijavom", lambda s: tv(s, lambda a: a["ok"]), "b"),
              ("Udio tvrtki koje su se prijavile", lambda s: tv(s, lambda a: a["ok"]) / max(len(s["T"]), 1), "%"),
              ("   u prethodnom razdoblju", lambda s: tv(s, lambda a: a["pret_ok"]), ""),
              ("NOVE tvrtke (prva prijava u logu je u razdoblju)", lambda s: tv(s, lambda a: a["ok"] and nova(a)), "c"),
              ("Tvrtke koje su se vratile nakon 30+ dana pauze", lambda s: tv(s, lambda a: a["ok"] and a["prije"] and (a["prva"] - a["prije"]).days >= 30), ""),
              ("Tvrtke koje su se PRESTALE prijavljivati (bile u prethodnom razdoblju)", lambda s: tv(s, lambda a: not a["ok"] and a["pret_ok"]), ""),
              ("Aktivne tvrtke bez ijedne prijave u cijelom logu", lambda s: tv(s, lambda a: not a["ukupno_log"]), ""),
              ("Različitih korisnika s prijavom", lambda s: ko(s, lambda k: k["ok"]), "b"),
              ("NOVI korisnici (prva prijava u logu je u razdoblju)", lambda s: ko(s, lambda k: k["ok"] and nova(k)), "c"),
              ("   od toga u tvrtkama koje su već ranije imale prijave", lambda s: sum(
                  1 for a in s["T"].values() if not nova(a) for k in a["kor"].values() if k["ok"] and nova(k)), ""),
              ("Uspješnih prijava ukupno", lambda s: sum(a["ok"] for a in s["T"].values()), "b"),
              ("   u prethodnom razdoblju", lambda s: sum(a["pret_ok"] for a in s["T"].values()), "")]
    redovi += [("   od toga %s" % t, (lambda t: lambda s: sum(a["tip"].get(t, 0) for a in s["T"].values()))(t), "") for t in TIPOVI]
    redovi += [("Odbijenih pokušaja", lambda s: sum(a["odb"] for a in s["T"].values()), ""),
               ("Zapisa bez tvrtke (administratori sustava, neaktivne tvrtke)", lambda s: sum(1 for z in s["zapisi"] if z[0] is None), ""),
               ("Aktivnih sesija u trenutku izvoza", lambda s: len(s["sesije"]), "")]
    for i, (naz, fn, oz) in enumerate(redovi, 6):
        saz.cell(i, 1, naz)
        for j, s in enumerate(serveri, 2):
            c = saz.cell(i, j, fn(s))
            c.alignment = Alignment(horizontal="center")
            if oz == "%":
                c.number_format = "0.0%"
        for j in range(1, len(serveri) + 2):
            c = saz.cell(i, j)
            if oz in ("b", "c"):
                c.font = Font(bold=True, color=CRVENA if oz == "c" else NAVY)
            if i % 2 == 0:
                c.fill = PatternFill("solid", fgColor=SIVA)
    n = 6 + len(redovi) + 1
    for k, tekst in enumerate([
            "Nova tvrtka / novi korisnik: prva uspješna prijava u cijelom logu portala pada u razdoblje (prije toga nema nijedne od početka loga).",
            "Portal čuva zadnjih 90 dana loga, pa „nova” znači: bez prijave u prethodnih 90 dana. Punu sliku (--sve) vrijedi sačuvati kao polazište.",
            "S1 i S2 se ne spajaju: tvrtka koja je na oba servera ima po jedan redak za svaki server.",
            "Tvrtka = aktivna tvrtka na portalu; prijava se pripisuje tvrtki korisnika koji se prijavio.",
            "connect = mobilna aplikacija se ponovno spojila (bez upisa lozinke); app_login = web aplikacija; web_login = stari SkyTrack web;",
            "activate = aktivacija novog uređaja (QR); mcp = AI asistent; admin_login = administracija.",
            "IP – više tvrtki: ista IP adresa kod više tvrtki (knjigovodstveni servis, zajednički ured, mobilna mreža ili naša podrška).",
            "Vremena su lokalna (Europe/Zagreb), kako ih prikazuje portal."]):
        saz.cell(n + k, 1, tekst).font = Font(italic=True, color="555555")
    saz.column_dimensions["A"].width = 70
    for j in range(2, len(serveri) + 2):
        saz.column_dimensions[chr(64 + j)].width = 14
    wb._sheets.sort(key=lambda w: ["Sažetak", "Tvrtke", "Nove tvrtke", "Novi korisnici", "Korisnici", "Prestale", "Nikad prijavljene", "Kontrola vozila", "Grupe",
                                   "Po danima", "IP – više tvrtki", "Samo odbijene", "Prijave", "Aktivne sesije"].index(w.title))
    wb.save(izlaz)


def main():
    arg = sys.argv[1:]
    def opcija(ime):
        if ime not in arg:
            return None
        i = arg.index(ime)
        if i + 1 >= len(arg):
            raise SystemExit("Uz %s treba vrijednost" % ime)
        v = arg[i + 1]
        del arg[i:i + 2]
        return v
    podaci, json_put = opcija("--podaci"), opcija("--json")
    dana, od_txt, sve = opcija("--dana"), opcija("--od"), "--sve" in arg
    if sve:
        arg.remove("--sve")
    if sum(bool(x) for x in (dana, od_txt, sve)) > 1:
        raise SystemExit("Odaberi jedno: --dana N, --od GGGG-MM-DD ili --sve")
    sada = datetime.datetime.now(ZG).replace(tzinfo=None, microsecond=0)
    if sve:
        od = datetime.datetime(2000, 1, 1)
    elif od_txt:
        try:
            od = datetime.datetime.strptime(od_txt, "%Y-%m-%d")
        except ValueError:
            raise SystemExit("Datum uz --od mora biti GGGG-MM-DD, npr. 2026-12-19")
        if od >= sada:
            raise SystemExit("Datum uz --od je u budućnosti")
    else:
        od = sada - datetime.timedelta(days=int(dana or 5))
    pret = od - (sada - od)
    izlaz = arg[0] if arg else "ChaSK_prijave_S1_S2_%s%s.xlsx" % ("sve_" if sve else "", sada.strftime("%Y-%m-%d"))
    serveri = [server(k, od, pret, sada) for k in ("S1", "S2")]
    if podaci:
        spoji_podatke(serveri, podaci)
    excel(serveri, od, pret, sada, sve, izlaz)
    if json_put:
        json_izvoz(serveri, sada, json_put)
    print("Spremljeno:", izlaz)


if __name__ == "__main__":
    main()
