# -*- coding: utf-8 -*-
"""Ugradi dt_podaci.json u predlozak.html -> index.html (dashboard).  python dt_dashboard.py dt_podaci.json predlozak.html index.html"""
import sys, json
pod, pred, izl = sys.argv[1:4]
D = json.load(open(pod, encoding="utf-8"))
for t in D["tvrtke"]: t.pop("hot", None)
for kljuc in ("nazivi", "nespojeno", "izdvojeno", "dupli", "iskljuceno", "rucno", "nespojeni_rasporedi"): D.pop(kljuc, None)
js = json.dumps(D, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
html = open(pred, encoding="utf-8").read()
assert "__PODACI__" in html
open(izl, "w", encoding="utf-8").write(html.replace("__PODACI__", js))
print("index.html", round(len(js) / 1e6, 2), "MB podataka")
