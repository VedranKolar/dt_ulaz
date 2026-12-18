# -*- coding: utf-8 -*-
"""DT demontaže za PAD - iz tablice demontaža i Pregleda postavki vozila S1/S2 radi tablicu za PAD flow „UredajiSkYT dodavanje”
(uređaji se vraćaju na AA_STANJE). Samo čita ulazne datoteke; piše jednu novu datoteku.

Upotreba:
  python dt_demontaze_pad.py                          najnovija demontaze-*.xlsx iz mape „Dodavanje uređaja PAD - SkyTrack”
  python dt_demontaze_pad.py demontaze-2026-12-18.xlsx
  python dt_demontaze_pad.py demontaze.xlsx --mapa "C:\\...\\DT_ulaz" -o izlaz.xlsx

Ulaz:
  - tablica demontaža, prvi list, zaglavlje u 1. retku: Server, Tvrtka, Naziv vozila, IMEI, …, Poslovnica, Datum demontaže
    („Stari server” = S1, „Novi server” = S2, ostalo = server nepoznat)
  - Pregled_postavki_vozilaS1.xlsx i …S2.xlsx iz mape DT_ulaz (zaglavlje u 3. retku)
Izlaz demontaze_SkyTrack_GGGG-MM-DD.xlsx (datum iz naziva ulazne tablice, inače današnji), u mapi ulazne tablice:
  - IMEI&SIM: uređaji za unos (IMEI, SIM, TipVozila, Grupa, Server …), složeno po serveru i tipu; flow ga čita izravno
  - po list za svaki server + tip
  - Demontaže: sve stavke s dodanim SIM-om, tipom, serverom, grupom, „Za unos” i napomenom (žuto = ne unositi)

Pravila (dogovor s Vedranom, prosinac 2026.):
  - SIM = „Data broj (CSD)”, tip = „Tip vozila” sa stavke demontiranog vozila (IMEI s nastavkom -1 ili X)
  - grupa = AA_STANJE + poslovnica gdje je uređaj skinut (ako ta grupa postoji na serveru), Teren i nepoznato = AA_STANJE LUČKO
  - ne unosi se: IMEI već na AA_STANJE, IMEI aktivan na drugom vozilu, klijentovo vozilo još nije arhivirano,
    IMEI nije pronađen, nema SIM-a ili SIM nije u obliku 385…
"""
import argparse, collections, datetime as dt, glob, os, re, sys, unicodedata
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NAVY, RED = '172C56', 'C12737'
ZADANA_GRUPA = 'AA_STANJE LUČKO'
MAPA_PAD = 'Dodavanje uređaja PAD - SkyTrack'
SERVER_IZ_TABLICE = {'stari server': 'S1', 'novi server': 'S2', 's1': 'S1', 's2': 'S2'}


def bez_kvacica(s):
    s = str(s or '').replace('Đ', 'D').replace('đ', 'd')
    return ''.join(c for c in unicodedata.normalize('NFKD', s) if not unicodedata.combining(c))


def norm(s):
    return re.sub(r'[^A-Z0-9]', '', bez_kvacica(s).upper())


def imei_osnova(x):
    m = re.match(r'\d{14,}', str(x or '').strip())
    return m.group(0) if m else None


def tekst(x):
    if x is None: return ''
    if isinstance(x, float) and x.is_integer(): x = int(x)
    return str(x).strip()


def citaj_ppv(put, server):
    """Pregled postavki vozila: zaglavlje je redak u kojem je stupac 'IMEI'."""
    ws = openpyxl.load_workbook(put, read_only=True, data_only=True).worksheets[0]
    stavke, zag = [], None
    for r in ws.iter_rows(values_only=True):
        if zag is None:
            if 'IMEI' in r and 'Tip vozila' in r:
                zag = {v: i for i, v in enumerate(r) if v}
            continue
        g = lambda k: r[zag[k]] if k in zag and zag[k] < len(r) else None
        imei = tekst(g('IMEI'))
        osn = imei_osnova(imei)
        if not osn: continue
        stavke.append(dict(s=server, naziv=tekst(r[0]), grupa=tekst(g('Grupa vozila')), tip=tekst(g('Tip vozila')), imei=imei, osn=osn,
                           sim=tekst(g('Data broj (CSD)')), akt=tekst(g('Aktivno')), opis=' '.join(tekst(g('Opis vozila')).split())))
    if zag is None: sys.exit(f'U {put} nije nađen redak zaglavlja sa stupcima IMEI i Tip vozila.')
    return stavke


def nadji_ppv(mapa):
    nadjeno = {}
    for f in glob.glob(os.path.join(mapa, 'Pregled_postavki_vozila*.xlsx')):
        m = re.search(r'Pregled_postavki_vozila_?S([12])\.xlsx$', os.path.basename(f), re.I)
        if m: nadjeno['S' + m.group(1)] = f
    for s in ('S1', 'S2'):
        if s not in nadjeno: sys.exit(f'U mapi {mapa} nema Pregled_postavki_vozila{s}.xlsx.')
    return nadjeno


def citaj_demontaze(put):
    ws = openpyxl.load_workbook(put, data_only=True).worksheets[0]
    redovi = list(ws.iter_rows(values_only=True))
    zag = {norm(v): i for i, v in enumerate(redovi[0]) if v}
    if 'IMEI' not in zag: sys.exit(f'U {put} prvi redak nema stupac IMEI.')
    g = lambda r, k: tekst(r[zag[k]]) if k in zag and zag[k] < len(r) else ''
    out = []
    for r in redovi[1:]:
        if not g(r, 'IMEI'): continue
        out.append(dict(server=g(r, 'SERVER'), tvrtka=g(r, 'TVRTKA'), naziv=g(r, 'NAZIVVOZILA'), imei=g(r, 'IMEI'),
                        uredaj=g(r, 'TIPVOZILA'), poslovnica=g(r, 'POSLOVNICA'), datum=g(r, 'DATUMDEMONTAZE')))
    return out


def obradi(dem, ppv):
    idx = collections.defaultdict(list)
    for x in ppv: idx[x['osn']].append(x)
    stanje = collections.defaultdict(dict)          # server -> normirana poslovnica -> naziv grupe
    for x in ppv:
        if x['grupa'].upper().startswith('AA_STANJE '):
            stanje[x['s']][norm(x['grupa'][len('AA_STANJE '):])] = x['grupa']
    rez = []
    for d in dem:
        imei = imei_osnova(d['imei']) or d['imei']
        h = idx.get(imei, [])
        arh = [x for x in h if x['imei'] != x['osn']]               # -1, X …: demontirane / arhivirane stavke
        aktivni = [x for x in h if x['imei'] == x['osn']]
        want = SERVER_IZ_TABLICE.get(d['server'].lower())
        isti = lambda x: d['naziv'] and norm(x['naziv']).startswith(norm(d['naziv'])[:6])
        nap, ok = [], True
        # stavka demontiranog vozila: isti naziv i server iz tablice, isti naziv, server iz tablice, bilo koja
        izbor = ([x for x in arh if isti(x) and x['s'] == want] or [x for x in arh if isti(x)]
                 or [x for x in arh if x['s'] == want] or arh)
        p = izbor[0] if izbor else None
        if not h:
            ok = False; nap.append('IMEI nije pronađen ni na S1 ni na S2')
        for a in aktivni:
            ok = False
            if a['grupa'].upper().startswith('AA_STANJE'):
                nap.append(f"Već je na stanju: {a['s']} {a['grupa']} ({a['opis']})")
            elif isti(a) or not arh:
                # klijentovo vozilo (isti naziv, ili nema nijedne demontirane stavke) još je aktivno s ovim IMEI-jem
                p = p or a
                nap.append(f"Vozilo još nije demontirano u SkyTracku: {a['s']} {a['naziv']}, {a['grupa']} je aktivno s ovim IMEI-jem. "
                           "Prvo ga arhivirati, inače SkyTrack javi da IMEI već postoji")
            else:
                nap.append(f"IMEI je aktivan na drugom vozilu: {a['s']} {a['naziv']}, {a['grupa']} ({a['opis']})")
        sim = p['sim'] if p else ''
        if p and not sim: ok = False; nap.append('U SkyTracku nema SIM broja')
        elif p and not sim.startswith('385'): ok = False; nap.append(f'SIM nije u obliku 385…: {sim}')
        if p and want and p['s'] != want: nap.append(f"U tablici piše {d['server']}, a vozilo je na {p['s']}")
        srv = p['s'] if p else (want or '')
        grupa = stanje.get(srv, {}).get(norm(d['poslovnica']))
        if not grupa:
            grupa = ZADANA_GRUPA
            nap.append(f"Poslovnica „{d['poslovnica'] or '-'}”: stavljeno {ZADANA_GRUPA}, provjeri")
        rez.append(dict(d, imei=imei, sim=sim, tip=p['tip'] if p else '', s=srv, grupa=grupa, ok=ok, nap='; '.join(nap)))
    return rez


def spremi(rez, izlaz):
    hf, hfill = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor=NAVY)
    zuto, crta = PatternFill('solid', fgColor='FFF2CC'), Side(style='thin', color='D0D5E0')

    def list_(ws, zag, redovi, sirine, tekstualni=()):
        ws.append(zag)
        for c in ws[1]: c.font, c.fill, c.alignment = hf, hfill, Alignment(vertical='center', wrap_text=True)
        for r in redovi: ws.append(r)
        for red in ws.iter_rows(min_row=2):
            for c in red:
                c.border = Border(bottom=crta)
                if c.column in tekstualni: c.number_format = '@'
        for i, w in enumerate(sirine, 1): ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions; ws.row_dimensions[1].height = 30

    wb = openpyxl.Workbook()
    za_unos = sorted([x for x in rez if x['ok']], key=lambda x: (x['s'], x['tip']))
    list_(wb.active, ['IMEI', 'SIM', 'TipVozila', 'Grupa', 'Server', 'Naziv vozila', 'Tvrtka', 'Poslovnica', 'Datum demontaže'],
          [[x['imei'], x['sim'], x['tip'], x['grupa'], x['s'], x['naziv'], x['tvrtka'], x['poslovnica'], x['datum']] for x in za_unos],
          [18, 15, 14, 20, 8, 18, 36, 12, 14], (1, 2))
    wb.active.title = 'IMEI&SIM'
    for (s, t), g in __import__('itertools').groupby(za_unos, key=lambda x: (x['s'], x['tip'])):
        list_(wb.create_sheet(f'{s} {t}'[:31]), ['IMEI', 'SIM', 'TipVozila', 'Grupa', 'Naziv vozila', 'Tvrtka', 'Poslovnica'],
              [[x['imei'], x['sim'], x['tip'], x['grupa'], x['naziv'], x['tvrtka'], x['poslovnica']] for x in g],
              [18, 15, 14, 20, 18, 36, 12], (1, 2))
    ws = wb.create_sheet('Demontaže')
    list_(ws, ['Server (tablica)', 'Server (SkyTrack)', 'Tvrtka', 'Naziv vozila', 'IMEI', 'SIM broj', 'Tip vozila (SkyTrack)', 'Uređaj (tablica)',
               'Poslovnica', 'Grupa (stanje)', 'Datum demontaže', 'Za unos', 'Napomena'],
          [[x['server'], x['s'], x['tvrtka'], x['naziv'], x['imei'], x['sim'], x['tip'], x['uredaj'], x['poslovnica'], x['grupa'], x['datum'],
            'Da' if x['ok'] else 'NE', x['nap'] or None] for x in rez],
          [14, 10, 34, 18, 18, 15, 14, 10, 11, 20, 12, 8, 80], (5, 6))
    for red in ws.iter_rows(min_row=2):
        if red[11].value == 'NE':
            for c in red: c.fill = zuto
            red[11].font = Font(bold=True, color=RED)
        elif red[12].value: red[12].font = Font(color=RED)
        red[12].alignment = Alignment(wrap_text=True, vertical='top')
    try:
        wb.save(izlaz)
    except PermissionError:
        sys.exit(f'Ne mogu spremiti {izlaz}: datoteka je otvorena u Excelu. Zatvori je i pokreni ponovno.')
    return za_unos


def main():
    ovdje = os.path.dirname(os.path.abspath(__file__))
    ap = argparse.ArgumentParser(description='Tablica demontaža za PAD unos na AA_STANJE (S1/S2).')
    ap.add_argument('demontaze', nargs='?', help='ulazna tablica demontaža (zadano: najnovija demontaze-*.xlsx u mapi PAD)')
    ap.add_argument('--mapa', default=os.path.dirname(ovdje), help='mapa DT_ulaz s Pregledima postavki vozila (zadano: mapa iznad skripte)')
    ap.add_argument('-o', '--izlaz', help='izlazna datoteka (zadano: demontaze_SkyTrack_<datum>.xlsx uz ulaznu tablicu)')
    a = ap.parse_args()

    dem = a.demontaze
    if not dem:
        kand = [f for f in glob.glob(os.path.join(a.mapa, MAPA_PAD, 'demontaze*.xlsx'))
                if not os.path.basename(f).lower().startswith(('demontaze_skytrack', 'demontaze_dopuna', '~$'))]
        if not kand: sys.exit(f'U mapi {os.path.join(a.mapa, MAPA_PAD)} nema tablice demontaza*.xlsx.')
        dem = max(kand, key=os.path.getmtime)
    m = re.search(r'(\d{4}-\d{2}-\d{2})', os.path.basename(dem))
    datum = m.group(1) if m else dt.date.today().isoformat()
    izlaz = a.izlaz or os.path.join(os.path.dirname(os.path.abspath(dem)), f'demontaze_SkyTrack_{datum}.xlsx')

    ppv_dat = nadji_ppv(a.mapa)
    ppv = [x for s, f in sorted(ppv_dat.items()) for x in citaj_ppv(f, s)]
    rez = obradi(citaj_demontaze(dem), ppv)
    za_unos = spremi(rez, izlaz)

    print(f'Ulaz: {dem}')
    for s, f in sorted(ppv_dat.items()):
        print(f'Pregled postavki {s}: {f} ({dt.datetime.fromtimestamp(os.path.getmtime(f)):%d.%m.%Y. %H:%M})')
    print(f'Izlaz: {izlaz}')
    print(f'Demontaža {len(rez)}, za unos {len(za_unos)}: ' +
          ', '.join(f'{k} {v}' for k, v in sorted(collections.Counter(x['s'] for x in za_unos).items())))
    ne = [x for x in rez if not x['ok']]
    if ne:
        print(f'Ne ide u unos ({len(ne)}):')
        for x in ne: print(f"  {x['naziv'] or '-':<26} {x['imei']:<16} {x['nap']}")


if __name__ == '__main__':
    main()
