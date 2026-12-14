# -*- coding: utf-8 -*-
"""DT tablica - iz dt_podaci.json (izlaz dt_priprema.py) radi DT_spojeno.xlsx: listovi Sažetak, Tvrtke, Nedostaje izvještaj, Vozila, Nespojeno,
Kartice u hotelu bez vozila, Kartice u ladici, Ostaci na drugom serveru, Bez vozila u SkyTracku, Artronic bez vozila, Uređaji na oba servera.
Verzija 2026-11-14. Upotreba:  python dt_tablica.py dt_podaci.json DT_spojeno.xlsx"""
import sys,json,datetime as dt,collections
from openpyxl import Workbook
from openpyxl.styles import PatternFill,Font,Alignment
from openpyxl.utils import get_column_letter as L
D=json.load(open(sys.argv[1],encoding='utf-8'))
TS=[t for t in D['tvrtke'] if not t['stanje']]            # list Tvrtke: i tvrtke koje imaju samo vozila za skidanje / u prekidu
T=[t for t in TS if not t.get('odl')]                     # pokazatelji u Sažetku: bez njih
dat=lambda s: dt.date.fromisoformat(s) if s else None
wb=Workbook()
HF=PatternFill('solid',fgColor='1F3864'); HFont=Font(bold=True,color='FFFFFF')
def tab(ws,zag,redovi,sir,r0=1):
    for j,z in enumerate(zag,1):
        c=ws.cell(r0,j,z); c.fill=HF; c.font=HFont; c.alignment=Alignment(vertical='center',wrap_text=True)
    for i,r in enumerate(redovi,r0+1):
        for j,v in enumerate(r,1):
            c=ws.cell(i,j,v)
            if isinstance(v,dt.date): c.number_format='DD.MM.YYYY.'
    for j,w in enumerate(sir,1): ws.column_dimensions[L(j)].width=w
    if r0==1: ws.freeze_panes='C2'
# --- Sažetak
ws=wb.active; ws.title='Sažetak'
kl=[t for t in T]
kpi=[('Tvrtki (OIB + server)',len(T)),('Od toga stavki tvrtki koje su na oba servera',sum(t['oba'] for t in T)//1),('Aktivnih vozila',sum(t['nv'] for t in T)),
     ('Vozila u greškama preuzimanja',sum(t['ngr'] for t in T)),('Vozila bez procesiranog podatka',sum(t['nbp'] for t in T)),
     ('Tvrtki kojima nedostaje obavezni izvještaj',sum(bool(t['ned']) for t in T)),('Vozača',sum(t['nvz'] for t in T)),
     ('Vozačkih kartica s istekom ≤ 90 dana',sum(t['vz90'] for t in T)),('Tvrtki s isteklom karticom tvrtke',sum(1 for t in T if t['kmin'] is not None and t['kmin']<0)),
     ('Tvrtki s karticom tvrtke ≤ 30 dana',sum(1 for t in T if t['kmin'] is not None and 0<=t['kmin']<=30)),
     ('Vozila za skidanje uređaja ili u prekidu',sum(t.get('nod',0) for t in TS)),('Nespojenih naziva (za ručni ispravak)',len(D['nespojeno'])),
     ('Tvrtki s karticom u hotelu, bez vozila u SkyTracku',sum(e['popis']=='Kartice u hotelu bez vozila' for e in D.get('izdvojeno',[]))),
     ('Tvrtki s karticom u ladici, bez vozila u SkyTracku',sum(e['popis']=='Kartice u ladici' for e in D.get('izdvojeno',[]))),
     ('Naziva koji postoje samo na drugom serveru (ostaci)',sum(e['popis']=='Ostaci na drugom serveru' for e in D.get('izdvojeno',[]))),
     ('Grupa vozača / izvještaja partnera bez vozila u SkyTracku',sum(e['popis']=='Bez vozila u SkyTracku' for e in D.get('izdvojeno',[]))),
     ('Artronic tvrtki bez vozila u SkyTracku',sum(e['popis']=='Artronic bez vozila' for e in D.get('izdvojeno',[]))),
     ('Uređaja aktivnih na oba servera',len(D.get('dupli',[])))]
ws['A1']='DT spojeni podaci S1+S2 — stanje '+dt.date.fromisoformat(D['danas']).strftime('%d.%m.%Y.'); ws['A1'].font=Font(bold=True,size=14)
tab(ws,['Pokazatelj','Ukupno','S1','S2'],[],[46,14,14,14],r0=3)
def ps(f,s,X=None): return f([t for t in (T if X is None else X) if t['srv'][0]==s])
fs=[lambda X:len(X),lambda X:sum(t['oba'] for t in X),lambda X:sum(t['nv'] for t in X),lambda X:sum(t['ngr'] for t in X),lambda X:sum(t['nbp'] for t in X),
    lambda X:sum(bool(t['ned']) for t in X),lambda X:sum(t['nvz'] for t in X),lambda X:sum(t['vz90'] for t in X),
    lambda X:sum(1 for t in X if t['kmin'] is not None and t['kmin']<0),lambda X:sum(1 for t in X if t['kmin'] is not None and 0<=t['kmin']<=30),lambda X:sum(t.get('nod',0) for t in X)]
for i,(n,v) in enumerate(kpi):
    ws.cell(4+i,1,n); ws.cell(4+i,2,v)
    if i<len(fs): X=TS if i==len(fs)-1 else None; ws.cell(4+i,3,ps(fs[i],'S1',X)); ws.cell(4+i,4,ps(fs[i],'S2',X))
    else:
        pass
r0=4+len(kpi)+2
ws.cell(r0-1,1,'Izvori podataka').font=Font(bold=True)
iz=[]
for n,x in D['izvori'].items():
    if n=='Ručni ispravci': iz.append([n,x['ispravaka'],x['datoteka'],None]); continue
    d=x.get('datum',{}); iz.append([n,x['redova'],d.get('S1'),d.get('S2')])
tab(ws,['Izvor','Redova','Datum S1','Datum S2'],iz,[46,14,24,24],r0=r0)
# --- Tvrtke
ZAG=['OIB','Tvrtka','Server','Na oba servera','Grupe vozila','Komercijalist','Grad','Šifra partnera','E-mail tvrtke','SoTah','Paketi (aktivna vozila)','Aktivnih vozila','Ukupno vozila',
 'U greškama preuzimanja','Bez procesiranog podatka','Nedostaje izvještaj','Greške','Tjedni','Rokovi','Napredna','Analiza','Uključeni izvještaji','Ručnih rasporeda (M:)',
 'Kartica tvrtke (dana do isteka)','Hotel','SCP konekcija','Vozača','Vozačke kartice ≤ 90 dana','Prva ugradnja','Partner','IOS','Za skidanje / prekid (vozila)','Grupe vozača']
IZ=['Greške','Tjedni','Rokovi','Napredna','Analiza']
def red(t):
    s=t['sif'] or {}
    ak=[k for k in t['kart'] if k[4].upper().startswith('AKTIV') and k[3]!='']
    hot=min(ak,key=lambda k:k[3])[0] if ak else None
    st=[('ima' if x in t['izv'] else ('NEDOSTAJE' if x in t['ned'] else ('preko e-maila' if x in t.get('izvm',[]) else None))) for x in IZ]
    return [t['oib'] or None,t['naz'],t['srv'][0],'DA' if t['oba'] else None,', '.join(t['grupe']),s.get('kom') or None,s.get('grad') or None,s.get('sifra'),t['mail'] or None,
        'DA' if t['sotah'] else None,', '.join(f'{p} {n}' for p,n in sorted(t['pak'].items(),key=lambda x:-x[1])) or None,t['nv'],t['nuk'],t['ngr'],t['nbp'],
        ', '.join(t['ned']) or None,*st,', '.join(t['izv']) or None,t['rucni'],t['kmin'],hot,len(t['scp']),t['nvz'],t['vz90'],dat(t['pu']),', '.join(t['par']) or None,
        'samo IOS' if t['sios'] else ('DA' if t['ios'] else None),t.get('nod') or None,
        ', '.join(f'{g[0]} ({g[1]})' for g in t.get('gvz',[])) or None]
R=[red(t) for t in TS]
ws=wb.create_sheet('Tvrtke'); tab(ws,ZAG,R,[14,42,7,9,36,22,16,9,34,7,26,9,9,10,10,26,11,11,11,11,11,30,9,10,24,9,8,10,12,16,9,14,40])
i=ZAG.index('Nedostaje izvještaj')
ws=wb.create_sheet('Nedostaje izvještaj'); N=sorted([r for r in R if r[i]],key=lambda r:-r[11])
tab(ws,ZAG,N,[14,42,7,9,36,22,16,9,34,7,26,9,9,10,10,26,11,11,11,11,11,30,9,10,24,9,8,10,12,16,9,14,40])
# --- Vozila (jedan red po vozilu; stupci se čitaju po nazivu iz D['vstupci'], pa novi stupac u pripremi ne pomiče postojeće)
VS={n:i for i,n in enumerate(D['vstupci'])}
def vp(v,n): return v[VS[n]] if n in VS and VS[n]<len(v) and v[VS[n]] not in ('',None) else None
def dv(x):   # 'GGGG-MM-DD SS:MM' -> datum i vrijeme, 'GGGG-MM-DD' -> datum
    if not x: return None
    return dt.datetime.strptime(x,'%Y-%m-%d %H:%M') if len(x)>10 else dt.date.fromisoformat(x)
VR=[[t['oib'] or None,t['naz'],vp(v,'s'),vp(v,'g'),vp(v,'v'),vp(v,'p'),vp(v,'u'),vp(v,'st'),vp(v,'registracija'),vp(v,'vin'),dat(vp(v,'datum_ugradnje')),
     dat(vp(v,'zadnje_preuz')),dv(vp(v,'najnoviji_live')),dat(vp(v,'istek_bazd')),vp(v,'oznaka')] for t in TS for v in t['v']]
ws=wb.create_sheet('Vozila')
tab(ws,['OIB','Tvrtka','Server','Grupa vozila','Vozilo','Paket','Uređaj','Status','Registracija (tahograf)','VIN','Datum ugradnje','Zadnje preuzimanje','Najnoviji Live podatak','Istek baždarenja','Oznaka'],
    VR,[14,42,7,36,18,20,14,12,16,20,13,13,18,13,22])
for r in range(2,len(VR)+2): ws.cell(r,13).number_format='DD.MM.YYYY. HH:MM'
ws.auto_filter.ref=f"A1:O{len(VR)+1}"
ws=wb.create_sheet('Nespojeno')
tab(ws,['Izvor','Server / OIB u izvoru','Naziv u izvoru','E-mail u izvještaju','Redova','Upisani ispravak','Napomena','Stanje'],
    [[e['izvor'],e['kljuc'],e['ime'],e['mail'] or None,e['n'],e['upis'] or None,e['nap'] or None,e['stanje'] or None] for e in sorted(D['nespojeno'],key=lambda e:(e['izvor'],-e['n']))],[28,18,46,34,8,34,40,44])
# --- izdvojeni popisi (ne broje se u nespojeno) i uređaji aktivni na oba servera
IZD=D.get('izdvojeno',[])
for naziv in ('Kartice u hotelu bez vozila','Kartice u ladici'):
    ws=wb.create_sheet(naziv)
    tab(ws,['OIB (Card Hotel)','Tvrtka (Card Hotel)','Lokacija','Slot','Status','Istek kartice','Dana do isteka','Broj kartice','Napomena (Card Hotel)'],
        sorted([[e['kljuc'] or None,e['ime'],k[0] or None,k[1] or None,k[4] or None,dat(k[2]),k[3] if k[3]!='' else None,k[5] or None,(k[6] if len(k)>6 and k[6] not in ('','0') else None)]
                for e in IZD if e['popis']==naziv for k in e['kart']],key=lambda r:(r[4] or '',r[2] or '',r[1].upper())),[16,46,22,7,12,13,9,20,60])
ws=wb.create_sheet('Ostaci na drugom serveru')
tab(ws,['Izvor','Server na kojem je ostatak','Naziv u izvoru','E-mail u izvještaju','Redova','Stanje'],
    [[e['izvor'],e['kljuc'],e['ime'],e['mail'] or None,e['n'],'tvrtka istog naziva je na '+('S2' if e['kljuc']=='S1' else 'S1')+'; S1 i S2 se ne spajaju']
     for e in sorted((e for e in IZD if e['popis']=='Ostaci na drugom serveru'),key=lambda e:(e['izvor'],-e['n']))],[28,14,46,34,8,52])
ws=wb.create_sheet('Bez vozila u SkyTracku')   # partner iz šifrarnika (po nazivu) čiji OIB nema nijedno vozilo ni na S1 ni na S2: za čišćenje grupa u SkyTracku
def ch_opis(kart): return ', '.join(sorted({(k[0] + ' ' + k[4]).strip() for k in kart})) or None
tab(ws,['Izvor','Server','Naziv u izvoru','Redova','OIB (šifrarnik)','Naziv u šifrarniku','Card Hotel (lokacija, status)'],
    [[e['izvor'],e['kljuc'],e['ime'],e['n'],e.get('sif_oib') or None,e.get('sif_naz') or None,ch_opis(e.get('kart',[]))]
     for e in sorted((e for e in IZD if e['popis']=='Bez vozila u SkyTracku'),key=lambda e:(e['izvor'],-e['n']))],[28,8,46,8,24,46,40])
ws=wb.create_sheet('Artronic bez vozila')
tab(ws,['OIB (Artronic)','Tvrtka (Artronic)','Stanje'],
    [[e['kljuc'],e['ime'],'OIB nema vozila u Pregledu postavki (prekid suradnje ili bivši klijent)'] for e in IZD if e['popis']=='Artronic bez vozila'],[16,46,60])
ws=wb.create_sheet('Uređaji na oba servera')
VRSTA_GR={'Skladište':'na stanju','Klijent':'kod klijenta','IOS':'kod klijenta (IOS)','Odlazi':'za skidanje / prekid'}
tab(ws,['Uređaj (IMEI / vanjska šifra)','Server','Gdje je','Grupa vozila','Vozilo','Tvrtka','Opis vozila'],
    [[d['uredjaj'],v['s'],VRSTA_GR.get(v['kat'],v['kat']),v['g'],v['v'],v['t'] or None,v['op'] or None] for d in D.get('dupli',[]) for v in d['vozila']],[30,8,22,40,24,40,60])
wb.save(sys.argv[2])
for w in wb: print(w.title,w.max_row,w.max_column,w.max_row*w.max_column)
