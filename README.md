# Toekomstig inkomen

Standalone rekentool (één HTML-bestand, geen build-step, geen externe API's) die op basis van cao, schaal en periodiek/trede het huidige vaste inkomen en het vastgestelde toekomstige inkomen berekent, en daar een *Verklaring toekomstig inkomen* van maakt.

## Gebruik

Open `index.html` in een browser. Geschikt voor embed in Google Sites: geen localStorage, afdrukken via `window.open()`.

- **Berekening** – cao, schaal en trede kiezen (of laten zoeken op het bedrag van de salarisstrook), deeltijd, vaste componenten (IKB / vakantietoeslag / eindejaarsuitkering), periodiek en definitieve cao-wijzigingen binnen een instelbare termijn (standaard 6 maanden), vergelijking met UWV- en werkgeversverklaring-route.
- **Verklaring toekomstig inkomen** – afdrukbare onderbouwing met ondertekenblok voor de werkgever.
- **Cao-overzicht** – 20 bedrijfstakken met status, wijzigingen en bronnen.
- **Uitgangspunten & compliance** – rekenregels, bewijskracht en beperkingen.

## Gegevens bijwerken

De cao-gegevens staan in `index.html` tussen `/*DATA-START*/` en `/*DATA-EINDE*/` (peildatum 15-11-2026). Bijwerken vanuit het Excel-inkomensmodel:

```bash
python3 tools/xlsx_naar_data.py pad/naar/inkomensmodel.xlsx index.html
```

Vereist `openpyxl`. De percentages en opbouw van de vaste componenten (IKB-overzicht) staan bovenin het script.

## Beperking

Reken- en demonstratiehulpmiddel. Geen advies, geen acceptatie- of leencapaciteitsbesluit en geen vervanging van de werkgeversverklaring. Verifieer voor dossiergebruik altijd de actuele cao-bron.
