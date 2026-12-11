#!/usr/bin/env python3
"""Zet het Aanvullend CAO-inkomensmodel (xlsx) om naar het datablok in index.html.

Gebruik:  python3 tools/xlsx_naar_data.py <inkomensmodel.xlsx> [index.html]

Leest de berekende celwaarden (dus: bestand eerst in Excel opslaan zodat de
formules zijn doorgerekend). Vervangt de inhoud tussen de markeringen
/*DATA-START*/ en /*DATA-EINDE*/ in index.html. Vereist: openpyxl.
"""
import sys, json, re, datetime
import openpyxl

# Vaste componenten: aanvulling uit het IKB-overzicht (peildatum 15-10-2026).
# sleutel = naam in blad 'Bronnen en aannames'
IKB = {
    "Gemeenten": dict(pct=0.1705, naam="Individueel keuzebudget (IKB)", opbouw="8% + 7,55% + 1,5% (laatste component minimaal € 33,33 p/m)", status="Bevestigd", bron="https://www.caogemeenten.nl/cao-gemeenten-2025-2027/individueel-keuzebudget"),
    "Rijk": dict(pct=0.165, naam="Individueel Keuzebudget (IKB)", opbouw="16,5% waarin 8% vakantie-uitkering; daarnaast 64 IKB-uren", status="Bevestigd", bron="https://www.caorijk.nl/cao-rijk/1.-algemeen/hoofdstuk-9/individueel-keuzebudget"),
    "Provincies": dict(pct=0.2237, pctVanafSchaal14=0.2182, naam="Individueel Keuzebudget (IKB)", opbouw="t/m schaal 13: 8% + 8,3% + 3,4% + 2,67% = 22,37%; vanaf schaal 14: 8% + 8,3% + 2,85% + 2,67% = 21,82%", status="Bevestigd", bron="https://www.ipo.nl/wp-content/uploads/sites/5/2026/07/Toegankelijk-CAO-provinciale-sector-2026-2028.pdf"),
    "Waterschappen": dict(pct=0.21, naam="Individueel Keuze Budget (IKB)", opbouw="8% vakantietoeslag + 13% salaris; overgangsverhogingen mogelijk", status="Bevestigd", bron="https://vwvw.nl/cao/arbeidsvoorwaarden/3-beloning/ss-32-individueel-keuze-budget-ikb/321-opbouw-van-het-ikb"),
    "Politie": dict(pct=0.1786, naam="IKB bruto", opbouw="8% vakantie + 8,33% eindejaar + 1,53% bovenwettelijk verlof; netto budget (€ 515,91 p/j in 2026) niet meegeteld", status="Bevestigd", bron="https://politiebond.nl/individueel-keuzebudget-ikb/"),
    "Defensie": dict(pct=0.1633, naam="Individueel Keuze Budget (IKB)", opbouw="8% vakantietoeslag + 8,33% eindejaarsuitkering", status="Bevestigd", bron="https://www.defensiebond.nl/onze-vakbond/odb-informeert-het-individueel-keuze-budget-ikb/"),
    "Primair Onderwijs": dict(pct=0.1633, naam="Vakantie-uitkering + eindejaarsuitkering", opbouw="8% + 8,33%; geen generiek nationaal IKB vastgesteld", status="Nader verifiëren voor dossiergebruik"),
    "Voortgezet Onderwijs": dict(pct=0.1633, naam="Vakantie-uitkering + eindejaarsuitkering", opbouw="8% + 8,33% (indicatie model); daarnaast IKB in uren: 50 + 40 klokuren per jaar", status="Indicatie; IKB in uren bevestigd"),
    "MBO": dict(pct=0.1633, naam="Vakantie-uitkering + eindejaarsuitkering", opbouw="8% + 8,33%; geen generiek nationaal IKB vastgesteld", status="Nader verifiëren voor dossiergebruik"),
    "HBO": dict(pct=0.163, naam="Vakantie-uitkering + eindejaarsuitkering", opbouw="8% + circa 8,3%", status="Nader verifiëren voor dossiergebruik"),
    "Universiteiten": dict(pct=0.163, naam="Vakantie-uitkering + eindejaarsuitkering", opbouw="8% + circa 8,3%; lokale keuzemodellen kunnen gelden", status="Nader verifiëren voor dossiergebruik"),
    "VVT": dict(pct=0.1633, naam="Vakantiegeld + eindejaarsuitkering (PAK bij werkgeversvariant)", opbouw="8% + 8,33%; toepassing als keuzebudget verschilt per werkgever", status="Componenten bevestigd; uitvoering werkgeverafhankelijk"),
    "Ziekenhuizen": dict(pct=0.1666, naam="Meerkeuzesysteem arbeidsvoorwaarden", opbouw="8,33% vakantietoeslag + 8,33% eindejaarsuitkering; daarnaast 57 PLB-uren bij voltijd", status="Componenten bevestigd"),
    "GGZ": dict(pct=0.1633, naam="Meerkeuzesysteem arbeidsvoorwaarden", opbouw="8% vakantietoeslag + 8,33% eindejaarsuitkering", status="Componenten bevestigd"),
    "Bouw & Infra": dict(pct=0.08, naam="Vakantietoeslag (Individueel budget / Tijdspaarfonds apart)", opbouw="8% vakantietoeslag; duurzame inzetbaarheid (bouwplaats 4,51% / UTA 2,30%) en waarde dagen niet meegeteld", status="Bevestigd; niet één totaalpercentage", bron="https://www.bter-bouw.nl/tijdspaarfonds/tijdsparen/speciaal-voor-werkgevers/individueel-budget"),
}

def d(x):
    return x.strftime("%Y-%m-%d") if isinstance(x, (datetime.datetime, datetime.date)) else None

def num(x):
    if x is None or x == "": return None
    return int(x) if float(x) == int(x) else round(float(x), 2)

def main():
    src = sys.argv[1]
    html = sys.argv[2] if len(sys.argv) > 2 else "index.html"
    wb = openpyxl.load_workbook(src, data_only=True)
    names = wb.sheetnames
    bron = wb[names[-1]]
    meta = {}
    for r in bron.iter_rows(min_row=5, values_only=True):
        if isinstance(r[0], (int, float)) and r[1]:
            meta[int(r[0])] = r
    ov = {}
    for r in wb[names[1]].iter_rows(min_row=5, values_only=True):
        if isinstance(r[0], (int, float)): ov[int(r[0])] = r
    caos = []
    warn = []
    for idx, name in enumerate(names[2:-1], start=1):
        ws = wb[name]
        m = meta[idx]; o = ov[idx]
        cao = dict(id=idx, naam=m[1], sector=o[2], tabelPer=d(ws["B5"].value), norm=num(ws["J7"].value),
                   datavorm=o[9], opm=ws["J8"].value, bronTabel=ws["J5"].value, bronOntw=ws["J6"].value, mut=[])
        for row in (6, 7):
            typ = ws.cell(row, 4).value
            status = ws.cell(row, 3).value
            if typ in (None, "Geen"): continue
            cao["mut"].append(dict(datum=d(ws.cell(row, 2).value), status=status, type=typ,
                                   pct=ws.cell(row, 5).value or 0, nom=ws.cell(row, 6).value or 0,
                                   tekst=ws.cell(row, 7).value))
        ikb = IKB.get(m[1])
        if ikb:
            cao["vast"] = ikb
            if m[6] is not None and abs(m[6] - ikb["pct"]) > 1e-9:
                warn.append(f"{m[1]}: model {m[6]} vs IKB-overzicht {ikb['pct']} -> IKB-overzicht gebruikt")
        elif m[6] is not None:
            cao["vast"] = dict(pct=m[6], naam="Vaste component (indicatie model)", opbouw="Indicatie uit het inkomensmodel; opbouw niet gespecificeerd", status="Indicatie; verifiëren")
        else:
            cao["vast"] = dict(pct=None, naam="Vaste component", opbouw="Niet in de bronbestanden opgenomen", status="Op aanvraag")
        hdr = next(r[0].row for r in ws.iter_rows() if r[0].value == "Categorie")
        cats = []; cur = None
        rows = [r for r in ws.iter_rows(min_row=hdr + 1, max_col=17, values_only=True) if r[0]]
        nxtchk = []
        for r in rows:
            cat, schaal, pos, D, nxt, F, _, _, _, J, K, _, _, _, O, P, kwal = r
            c = next((c for c in cats if c["naam"] == cat), None)
            if c is None:
                c = dict(naam=cat, schalen=[]); cats.append(c)
            s = next((s for s in c["schalen"] if s["naam"] == str(schaal)), None)
            if s is None:
                s = dict(naam=str(schaal), band=False, t=[]); c["schalen"].append(s)
            if str(pos) in ("Minimum", "Maximum"): s["band"] = True
            s["t"].append([str(pos), num(D), num(J), num(O)])
            nxtchk.append((s, len(s["t"]) - 1, nxt, num(F), num(K), num(P)))
        # consistentie: 'volgende periodiek' in het model = volgende trede van dezelfde schaal
        for s, i, nxt, F, K, P in nxtchk:
            last = i == len(s["t"]) - 1
            if nxt is None:
                if not last and not s["band"]: warn.append(f"{name} {s['naam']} {s['t'][i][0]}: geen volgende periodiek maar wel volgende trede")
            elif last or s["t"][i + 1] != [str(nxt), F, K, P]:
                warn.append(f"{name} {s['naam']} {s['t'][i][0]}: volgende periodiek wijkt af van volgende trede")
        cao["cats"] = cats
        caos.append(cao)
    data = dict(peildatum="2026-11-15", caos=caos)
    js = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    for w in warn: print("LET OP:", w, file=sys.stderr)
    try:
        t = open(html, encoding="utf-8").read()
        t2, n = re.subn(r"/\*DATA-START\*/.*?/\*DATA-EINDE\*/", lambda _: "/*DATA-START*/" + js + "/*DATA-EINDE*/", t, flags=re.S)
        if n != 1: raise SystemExit("Markeringen niet gevonden in " + html)
        open(html, "w", encoding="utf-8").write(t2)
        print(f"{html} bijgewerkt: {len(caos)} cao's, {len(js)//1024} kB")
    except FileNotFoundError:
        sys.stdout.write(js)

if __name__ == "__main__":
    main()
