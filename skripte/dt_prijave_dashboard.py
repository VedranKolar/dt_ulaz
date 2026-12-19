# -*- coding: utf-8 -*-
"""Ugradi prijave.json (dt_chask_prijave.py --json) u dt_prijave_predlozak.html -> HTML dashboard „ChaSK prijave”.

  python dt_prijave_dashboard.py prijave.json dt_prijave_predlozak.html prijave.html

Provjerava da podaci imaju smisla prije nego što zapiše stranicu (oba servera, tvrtke, korisnici, prijave zadnjih dana)."""
import json
import sys

pod, pred, izl = sys.argv[1:4]
D = json.load(open(pod, encoding="utf-8"))
tvrtki = {s: sum(1 for c in D["C"] if c[0] == s) for s in ("S1", "S2")}
zadnjih7 = sum(sum(x[1:]) for u in D["U"] for x in u[9] if x[0] >= D["dana"] - 7)
problemi = [p for p, lose in (("nema tvrtki za S1", not tvrtki["S1"]), ("nema tvrtki za S2", not tvrtki["S2"]),
                              ("manje od 300 korisnika s prijavom", len(D["U"]) < 300), ("log kraći od 30 dana", D["dana"] < 30),
                              ("manje od 500 prijava u zadnjih 7 dana", zadnjih7 < 500)) if lose]
sp = [c for c in D["C"] if c[8] is not None and len(c) > 10 and c[10] is not None]
isto = sum(1 for c in sp if c[8] == c[10])
if D.get("spojeno") and (not sp or isto < 0.9 * len(sp)):
    problemi.append("broj vozila iz Pregleda postavki vozila slaže se s portalom kod samo %d od %d spojenih tvrtki" % (isto, len(sp)))
if problemi:
    raise SystemExit("NE OBJAVLJIVATI - podaci ne izgledaju ispravno: " + "; ".join(problemi))
js = json.dumps(D, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
html = open(pred, encoding="utf-8").read()
assert "__PODACI__" in html
open(izl, "w", encoding="utf-8").write(html.replace("__PODACI__", js))
print("KONTROLA VOZILA: %d od %d spojenih tvrtki ima isti broj vozila na portalu i u Pregledu postavki vozila" % (isto, len(sp)))
print("PROVJERA OK: S1 %d tvrtki, S2 %d tvrtki, %d korisnika s prijavom, %d prijava u zadnjih 7 dana, podaci %s, paketi %s | %s %.2f MB" % (
    tvrtki["S1"], tvrtki["S2"], len(D["U"]), zadnjih7, D["gen"], "DA" if D.get("spojeno") else "NE", izl, len(js) / 1e6))
