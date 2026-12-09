# -*- coding: utf-8 -*-
"""
dt_chask_export.py - SAMO ČITA ChaSK admin portal i slaže Excel: Tvrtke, Korisnici, Vozači, Uređaji.

  python skripte\\dt_chask_export.py                    # oba servera -> DT_ulaz\\ChaSK_export_S1/S2_GGGG-MM-DD.xlsx
  python skripte\\dt_chask_export.py S2                 # samo jedan server
  python skripte\\dt_chask_export.py S1 "<izlaz>.xlsx"  # zadani naziv izlaza
  python skripte\\dt_chask_export.py --provjera         # samo provjera prijave (broj aktivnih tvrtki), bez izvoza

Zamjena za scripts\\chask_export.py iz skila chask-export (isti listovi i stupci). Osim prijave šalje samo GET
zahtjeve - na portalu se ništa ne mijenja. Uz Excel sprema <izlaz>_raw.json sa sirovim podacima.

Prijava: varijable CHASK_USER / CHASK_PASSWORD ili %LOCALAPPDATA%\\DT_ulaz\\chask_prijava.xml (Export-Clixml, DPAPI;
isto kao dt_priprema.py). Lozinka se nigdje ne ispisuje. Ako prijave nema, ispiše NEMA PRIJAVE.
"""
import argparse, datetime, json, os, re, sys, time
import urllib.error, urllib.parse, urllib.request
from concurrent.futures import ThreadPoolExecutor
from zoneinfo import ZoneInfo

CHASK = {"S1": "https://chask.dtgps.hr", "S2": "https://chask2.dtgps.hr"}
USLUGE = [("chat", "Chat"), ("task", "Task"), ("eco", "Eco"), ("tacho", "Taho"), ("track", "Track"),
          ("vehicle_login", "Prijave"), ("share_link", "Link"), ("map_window", "Map"), ("road_route", "Rute")]
NAVY = "172C56"
DRETVI = 8


def prijava():
    """(korisnik, lozinka) admina portala; lozinka je šifrirana za ovog Windows korisnika i nigdje se ne ispisuje."""
    if os.environ.get("CHASK_USER") and os.environ.get("CHASK_PASSWORD"):
        return os.environ["CHASK_USER"], os.environ["CHASK_PASSWORD"]
    put = os.path.join(os.environ.get("LOCALAPPDATA") or "", "DT_ulaz", "chask_prijava.xml")
    if not os.path.exists(put):
        raise SystemExit("NEMA PRIJAVE (nema CHASK_USER / CHASK_PASSWORD ni datoteke %s)" % put)
    import ctypes, ctypes.wintypes as w
    b = open(put, "rb").read()
    x = b.decode("utf-16") if b[:2] in (bytes([255, 254]), bytes([254, 255])) else b.decode("utf-8-sig")
    kor = re.search(r'<S N="UserName">(.*?)</S>', x).group(1)
    raw = bytes.fromhex(re.search(r'<SS N="Password">([0-9a-fA-F]+)</SS>', x).group(1))

    class Blob(ctypes.Structure):
        _fields_ = [("n", w.DWORD), ("p", ctypes.POINTER(ctypes.c_char))]
    ul, iz = Blob(len(raw), ctypes.create_string_buffer(raw, len(raw))), Blob()
    if not ctypes.windll.crypt32.CryptUnprotectData(ctypes.byref(ul), None, None, None, None, 0, ctypes.byref(iz)):
        raise SystemExit("NEMA PRIJAVE (spremljena prijava se ne može dešifrirati na ovom računalu)")
    try:
        return kor, ctypes.string_at(iz.p, iz.n).decode("utf-16-le")
    finally:
        ctypes.windll.kernel32.LocalFree(iz.p)


class Greska(Exception):
    pass


class Portal:
    """Prijava (jedini POST) i GET zahtjevi. Token ide u zaglavlju i kao ?token= (proxy u cloudu briše zaglavlje)."""

    def __init__(self, baza):
        self.baza, self.token = baza.rstrip("/") + "/api/v1", None

    def _zahtjev(self, metoda, put, tijelo=None, parametri=None):
        par = dict(parametri or {})
        zag = {"Content-Type": "application/json", "Accept": "application/json"}
        if self.token:
            zag["Authorization"] = "Bearer " + self.token
            par["token"] = self.token
        url = self.baza + put + ("?" + urllib.parse.urlencode(par) if par else "")
        z = urllib.request.Request(url, data=json.dumps(tijelo).encode("utf-8") if tijelo is not None else None,
                                   headers=zag, method=metoda)
        try:
            with urllib.request.urlopen(z, timeout=60) as o:
                r = json.load(o)
        except urllib.error.HTTPError as e:
            try:
                por = json.load(e).get("error") or {}
            except Exception:
                por = {}
            if not isinstance(por, dict):
                por = {"message": str(por)}
            g = Greska("%s %s -> HTTP %s %s" % (metoda, put, e.code, por.get("message") or por.get("code") or ""))
            g.http = e.code
            raise g
        if not r.get("success"):
            raise Greska("%s %s -> %s" % (metoda, put, r.get("error") or "nepoznata greška"))
        return r.get("data") or {}

    def login(self):
        kor, loz = prijava()
        self.token = None
        self.token = self._zahtjev("POST", "/auth/admin/login", {"username": kor, "password": loz})["session_token"]

    def get(self, put, parametri=None):
        for pokusaj in range(4):
            try:
                return self._zahtjev("GET", put, None, parametri)
            except Greska as g:
                if getattr(g, "http", 0) not in (500, 502, 503, 504) or pokusaj == 3:
                    raise
            except (urllib.error.URLError, TimeoutError, ValueError):
                if pokusaj == 3:
                    raise
            time.sleep(2 ** pokusaj)

    def sve(self, put, kljuc, parametri):
        """Straničena lista (po 100) - čita dok offset < total."""
        out, off = [], 0
        while True:
            d = self.get(put, {**parametri, "limit": 100, "offset": off})
            retci = d.get(kljuc) or []
            out += retci
            off += 100
            if not retci or off >= int(d.get("total") or 0):
                return out


def datum(v):
    """Pravi Excel datum u lokalnom vremenu (kao na portalu); prazno ostaje prazno."""
    if not v:
        return None
    try:
        d = datetime.datetime.fromisoformat(str(v).replace(" ", "T").replace("Z", "+00:00"))
    except ValueError:
        return str(v)
    if d.tzinfo:
        d = d.astimezone(ZoneInfo("Europe/Zagreb")).replace(tzinfo=None)
    return d.replace(second=0, microsecond=0)


def da(v):
    return v in (1, "1", True, "Y")


def web(u):
    ima_mail, ima_loz = bool((u.get("email") or "").strip()), da(u.get("has_web_password"))
    if ima_mail and ima_loz:
        return "Da"
    if not da(u.get("is_active")):
        return "-"
    if ima_loz:
        return "Nema email"
    return "Bez pristupa" if u.get("role") in ("SUPERVISOR", "MANAGER") else "-"


def grupe(v):
    return ", ".join(str(x) for x in v) if v else None


def list_excel(ws, zaglavlje, retci, datumi=()):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    ws.append(zaglavlje)
    for r in retci:
        ws.append(r)
    for c in ws[1]:
        c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY), Alignment(vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, h in enumerate(zaglavlje, 1):
        sir = max([len(str(h))] + [len(str(r[i - 1])) for r in retci[:2000] if r[i - 1] is not None])
        ws.column_dimensions[get_column_letter(i)].width = 17 if h in datumi else min(max(sir + 2, 8), 60)
        if h in datumi:
            for (c,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                c.number_format = "DD.MM.YYYY HH:MM"


def izvoz(kod, baza, izlaz):
    from openpyxl import Workbook
    p = Portal(baza)
    p.login()
    tvrtke = p.get("/admin/companies/enabled")["companies"]
    print("%s: aktivnih tvrtki %d - čitam korisnike, vozače i uređaje..." % (kod, len(tvrtke)), flush=True)
    greske, gotovo = [], [0]

    def jedna(c):
        cid = c["id"]
        try:
            r = (p.sve("/admin/users", "users", {"company_id": cid, "exclude_role": "DRIVER"}),
                 p.sve("/admin/users", "users", {"company_id": cid, "role": "DRIVER"}),
                 p.sve("/admin/devices", "devices", {"company_id": cid}))
        except Exception as g:
            greske.append((cid, c.get("name"), str(g)))
            r = ([], [], [])
        gotovo[0] += 1
        if gotovo[0] % 200 == 0:
            print("%s: %d / %d tvrtki" % (kod, gotovo[0], len(tvrtke)), flush=True)
        return r

    with ThreadPoolExecutor(DRETVI) as ex:
        po_tvrtki = list(ex.map(jedna, tvrtke))

    raw = {"companies": tvrtke, "users": {}, "drivers": {}, "devices": {}}
    T, K, V, U = [], [], [], []
    for c, (korisnici, vozaci, uredjaji) in zip(tvrtke, po_tvrtki):
        cid, naziv, f, hc = c["id"], c.get("name"), c.get("features") or {}, c.get("home_country") or {}
        raw["users"][cid], raw["drivers"][cid], raw["devices"][cid] = korisnici, vozaci, uredjaji
        T.append([cid, naziv, " ".join(x for x in (hc.get("code"), hc.get("name")) if x) or None,
                  ", ".join(ime for k, ime in USLUGE if f.get(k))]
                 + ["Da" if da(f.get(k)) else "Ne" for k, _ in USLUGE]
                 + [c.get("driver_count") or 0, c.get("user_count") or 0, c.get("users_need_config") or 0, datum(c.get("enabled_at"))])
        for u in korisnici:
            K.append([cid, naziv, u.get("user_id"), u.get("name"), u.get("role"), u.get("email"), u.get("phone"),
                      "Aktivan" if da(u.get("is_active")) else "Neaktivan",
                      ("Da" if da(u.get("watch_alarm")) else "Ne") if "watch_alarm" in u else None,
                      web(u), grupe(u.get("driver_groups")), grupe(u.get("vehicle_groups")), datum(u.get("last_login"))])
        for u in vozaci:
            V.append([cid, naziv, u.get("user_id"), u.get("name"), u.get("email"), u.get("phone"),
                      "Aktivan" if da(u.get("is_active")) else "Neaktivan",
                      web(u), grupe(u.get("driver_groups")), grupe(u.get("vehicle_groups")), datum(u.get("last_login"))])
        for d in uredjaji:
            U.append([cid, naziv, d.get("id"), d.get("user_name") or "ID:%s" % d.get("user_id"), d.get("device_name"),
                      {"android": "Android", "ios": "iOS"}.get(d.get("device_type"), "Web"), d.get("app_version"), d.get("os_version"),
                      datum(d.get("activated_at")), datum(d.get("last_connected_at")), "Aktivan" if da(d.get("is_active")) else "Revociran"])

    with open(os.path.splitext(izlaz)[0] + "_raw.json", "w", encoding="utf-8") as fh:
        json.dump(raw, fh, ensure_ascii=False, default=str)
    wb = Workbook()
    ws = wb.active
    ws.title = "Tvrtke"
    list_excel(ws, ["ID", "Naziv", "Država", "Usluge (uključene)"] + [ime for _, ime in USLUGE]
               + ["Vozača", "Korisnika", "Treba konfig.", "Uključena"], T, ("Uključena",))
    list_excel(wb.create_sheet("Korisnici"), ["Tvrtka ID", "Tvrtka", "ID", "Ime", "Rola", "Email", "Telefon", "Aktivan",
               "Alarmi", "WEB", "Grupe vozača", "Grupe vozila", "Zadnja prijava"], K, ("Zadnja prijava",))
    list_excel(wb.create_sheet("Vozači"), ["Tvrtka ID", "Tvrtka", "ID", "Ime", "Email", "Telefon", "Aktivan", "WEB",
               "Grupe vozača", "Grupe vozila", "Zadnja prijava"], V, ("Zadnja prijava",))
    list_excel(wb.create_sheet("Uređaji"), ["Tvrtka ID", "Tvrtka", "ID", "Korisnik", "Uređaj", "Tip", "App", "OS",
               "Aktiviran", "Zadnji login", "Status"], U, ("Aktiviran", "Zadnji login"))
    wb.save(izlaz)
    print("%s gotovo: %d tvrtki, %d korisnika, %d vozača, %d uređaja, grešaka %d -> %s"
          % (kod, len(T), len(K), len(V), len(U), len(greske), izlaz), flush=True)
    for g in greske[:10]:
        print("   GREŠKA kod tvrtke %s %s: %s" % g, flush=True)
    return not greske


def main():
    for tok in (sys.stdout, sys.stderr):
        try:
            tok.reconfigure(errors="replace")
        except Exception:
            pass
    a = argparse.ArgumentParser(description="ChaSK admin -> Excel (samo čitanje)")
    a.add_argument("server", nargs="?", help="S1, S2 ili puna adresa servera; bez toga oba")
    a.add_argument("izlaz", nargs="?", help="izlazni .xlsx (samo uz jedan server)")
    a.add_argument("--provjera", action="store_true", help="samo provjeri prijavu i ispiši broj aktivnih tvrtki")
    arg = a.parse_args()
    if arg.server:
        kod = arg.server.upper() if arg.server.upper() in CHASK else next((k for k, v in CHASK.items() if v == arg.server.rstrip("/")), "ChaSK")
        serveri = [(kod, CHASK.get(kod, arg.server))]
    else:
        if arg.izlaz:
            a.error("naziv izlaza vrijedi samo uz jedan server")
        serveri = sorted(CHASK.items())
    mapa = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    danas = datetime.date.today().isoformat()
    sve_ok = True
    for kod, baza in serveri:
        if arg.provjera:
            p = Portal(baza)
            p.login()
            print("%s: prijava radi, aktivnih tvrtki %d" % (kod, len(p.get("/admin/companies/enabled")["companies"])), flush=True)
            continue
        izlaz = arg.izlaz or os.path.join(mapa, "ChaSK_export_%s_%s.xlsx" % (kod, danas))
        sve_ok = izvoz(kod, baza, izlaz) and sve_ok
    sys.exit(0 if sve_ok else 1)


if __name__ == "__main__":
    main()
