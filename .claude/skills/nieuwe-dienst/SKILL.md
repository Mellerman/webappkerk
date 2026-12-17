---
name: nieuwe-dienst
description: Een nieuwe soort kerkdienst (doop, avondmaal, belijdenis, bevestiging, ...) toevoegen aan de liturgie-webapp uit een ingevulde voorbeeld-PowerPoint, of een bestaand dienstprofiel verbeteren. Gebruik dit als de gebruiker een voorbeeld-.pptx van een dienst aanlevert, als een gegenereerde dienst van een profiel er verkeerd uitziet, of als de herkenning van de dienstopbouw niet klopt.
---

# Nieuwe soort dienst toevoegen

De app maakt van een liturgie-.docx een PowerPoint. Naast de standaarddienst (vaste dia-nummers
in `data/template_map.json`, code in `assemble.py`) zijn er **profielen**: een ingevulde
voorbeeld-PowerPoint van een eerdere dienst waarvan elke dia een *rol* heeft.

| bestand | wat |
|---|---|
| `template_analyse.py` | geeft elke dia een rol (`ROLLEN`), bundelt liedplekken (`liedplekken`), `maak_profiel` |
| `profiel_assemble.py` | `assemble_uit_rollen`: vult per rol in wat de liturgie geeft |
| `profielen.py` | `laad_profielen`, `bewaar_profiel`, `herken_profiel` (herkenningswoorden) |
| `pptx_surgery.py` | `PptxWorkspace`: dia's kopiëren/weghalen, alinea's herschrijven |
| `data/templates/<slug>_voorbeeld.pptx` | het voorbeeld |
| `data/profiles/<slug>.json` | het profiel (rollen + liedplekken + herken_woorden) |
| `app.py` `/beheer` | beheerpagina (wachtwoord `BEHEER_WACHTWOORD`) die hetzelfde doet |
| `selftest.py` sectie 5 | controleert elk profiel; verwachte aantallen per meegeleverd profiel |

## Stappen

1. **Kopieer het voorbeeld** naar `data/templates/<slug>_voorbeeld.pptx` (slug: kleine letters, `_`).
   Uploads van de gebruiker staan in de uploads-map van de sessie; lees ze, niets publiceren.
2. **Analyseer** en bekijk de rollen per dia:
   ```python
   from template_analyse import analyseer, liedplekken
   dias = analyseer("data/templates/<slug>_voorbeeld.pptx")
   for d in dias: print(d["nr"], d["rol"], d["zeker"], d["leeg"], d["plaatjes"], d["tekst"][:60])
   for p in liedplekken(dias): print(p)
   ```
   Klopt een rol niet, verbeter dan de **herkenning** in `template_analyse.py` (`_rol_op_tekst`,
   de regels in `analyseer`, `_nabewerking`, `liedplekken`). Zo werkt `/beheer` daarna ook beter.
   Pas het profiel alleen met de hand aan als het echt één uitzondering is.
3. **Sla op** met herkenningswoorden die alleen in dít soort liturgie staan:
   ```python
   from template_analyse import maak_profiel
   from profielen import bewaar_profiel
   bewaar_profiel("data", maak_profiel(dias, slug=..., label=..., template_file="templates/<slug>_voorbeeld.pptx",
                                       herken_woorden=[...]))
   ```
   Wijzig je `template_analyse.py`, maak dan **alle** profielen opnieuw (lees elk
   `data/profiles/*.json`, analyseer zijn `template_file` opnieuw, behoud `label` en
   `herken_woorden`) en kijk welke rollen veranderden.
4. **Test** (zie hieronder), kijk elke dia na, en stuur de gebruiker de render.
5. **Selftest**: voeg het profiel toe aan `meegeleverd` in `selftest.py` (aantal liedplekken +
   aantallen per rol die je hebt nagekeken) en een herkenningszin. `python selftest.py` → 0 fouten.
6. README-tabel "Andere soorten diensten" bijwerken.

## Testen

- Bouw een dienst rechtstreeks:
  ```python
  from liturgie_parser import parse_psalmregel as p
  from assemble import assemble_dienst
  lit = {"muziekmomenten": [p("Psalm 100: 1"), ...],   # evenveel als liedplekken
         "schriftlezingen": ["Lukas 22: 14-20"], "kerntekst": "Lukas 22: 19",
         "thema": "Proefthema", "type_dienst": "ochtend", "voorganger": "ds. J. Jansen"}
  bev = []
  assemble_dienst(lit, "GK", "uit.pptx", organist="Jan Dekker", aanvangstijd="09:30",
                  collectedoelen=["Diaconie", "Kerkrentmeesterlijk Beheer", "Huis van de Kerk"],
                  work_dir="werkmap", bevindingen=bev, service_profile="<slug>")
  ```
  Gebruik een **andere** kerntekst/lezing/catechismus-zondag dan in het voorbeeld, zodat je ziet
  dat alles echt vervangen wordt.
- Lijst per dia de tekst (`dia_volgorde` + `<a:t>`), en render: `soffice --headless --convert-to pdf`
  + `pdftoppm -jpeg -r 20` en plak de pagina's op een contactvel. Let op: verborgen dia's
  (`show="0"`) staan niet in de pdf, dus pdf-pagina ≠ dianummer.
- Controleer of elk xml-deel nog parseert (`xml.dom.minidom.parseString`). LibreOffice laat een
  kapot tekstvak stil weg, dan lijkt de tekst "leeg".
- End-to-end via de Flask-testclient: `/parse` met een echte liturgie-.docx (juiste profiel
  herkend? dopelingen? liedrijen?) en `/generate`.
- Regressie: de standaarddienst moet byte-gelijk blijven (zelfde grootte en aantal dia's als vóór
  je wijziging), en de andere profielen moeten nog net zo goed bouwen.

## Valkuilen (zijn allemaal al eens voorgekomen)

- **Orde van dienst is een tabel** (`<a:tbl>`, 7 kolommen: soort | nr: | verzen | leeg | soort |
  nr: | verzen). Vul per cel op positie: identieke cellen ("Ps") nooit met `str.replace`.
  Liederen kolomsgewijs (links van boven naar beneden, dan rechts), weggelaten plekken tellen
  niet mee. "Heidelbergse Catechismus" wordt "HC" in de orde.
- **Lezingdia's**: het voorbeeld heeft soms een verwijzingsdia op een eigen opmaak met
  "Schriftlezing" ín de layout. Nieuwe tekstdia's moeten de opmaak van een dia met een
  `ctrTitle`-plaatshouder krijgen (`_tekstdia`), anders is de bijbeltekst onzichtbaar.
- **Kerntekst** in twee stijlen: doop-stijl ("Kerntekst <ref>" als kop, tekst in eigen vak) en
  standaardstijl (kop + tekst in één vak, ref in een ander vak). De oude tekst kan over meerdere
  alinea's verdeeld zijn (één per vers): vervang ze allemaal. Neem de opmaak van de **langste** run
  (de eerste is vaak het versnummer in superscript); is er geen tekst, neem de `endParaRPr` (kleur!)
  en 28 pt. Regex voor `endParaRPr`/`rPr`: `<x\b[^>]*/>|<x\b[^>]*>.*?</x>`; een luie `.*?/>`
  stopt bij `<a:noFill/>` en maakt de XML kapot.
- **Naam van de dopeling**: er staat een onzichtbaar tekstvak (zwarte tekst, hoogte 0) met een
  oude naam. De namen gaan in de eerste lege run onder de titel; andere runs worden leeg.
- **Collecte tussen liedtitel en verzen**: titel → collectedia's → (zelfde) titel → verzen is
  één liedplek (titels samengevoegd). Een poster tussen twee collectedia's is een mededeling.
- **Collecte**: per collectereeks blijft de dia met 'penningmeesters' staan; de andere collecte-dia's
  (oude doelen) gaan weg en `collecte.zet_collecte_dias` zet de doelen-dia + Huis-van-de-Kerk-poster
  uit `data/assets/collecte_dias.pptx` erachter. Die doelen-dia krijgt de layout van de
  'Collecten'-dia; vet staat op de runs zelf (`_vet_uit_layout`), want andere layouts zetten het niet.
  Kijk in de render of elke reeks Collecten → doelen → poster is.
- **Voorzang**: het eerste lied vóór "votum" is de voorzang. Een voorzang in de liturgie wint van
  het psalmrooster; zonder voorzang blijft de plek leeg.
- **Liedplek-soorten en mijlpalen**: `analyseer` zet een `mijlpaal` op dia's die een blok beginnen
  (votum, wet, formulier, bediening, schriftlezing, verkondiging, catechismus, doop, afleggen,
  dankgebed, zegen ...). `liedplekken` geeft elke plek een `soort` (titelvoorvoegsel eerst, dan de
  mijlpalen eromheen) en een `blok`. Kijk na het analyseren of de soorten kloppen
  (`[p["soort"] for p in plekken]`): `verdeel_liederen` (profielen.py) koppelt de labels uit de
  liturgie (`liedsoort_uit_label`) aan die soorten. Nieuw label of nieuwe soort? Voeg hem toe in
  `_LABEL_SOORT`, `LIEDSOORTEN` en `SOORT_MIJLPAAL` in `template_analyse.py`.
- **Extra liederen / andere volgorde**: wat niet past wordt een extra lied (kopie van een liedtitel-
  dia + verzen, `_zet_extra_liederen`). Staan labels in een andere volgorde dan de blokken van het
  voorbeeld, dan verschuift `_volg_liturgie` het blok (`PptxWorkspace.verplaats_dias`). Beide geven
  een bevinding.
- **Echte liturgieën** zijn vaak mailstijl: "Voor preek: Ps. 89:1,9", "Weerklank 421'Als...'"
  (zonder 'lied', zonder verzen), "1e tafel: Ps. 32:3  3e of 4e: Ps. 32:4" (één lied, verzen 3 en 4).
  Test met zulke regels; zet echte liturgieën nooit in de repo (namen van gemeenteleden).
- **Mededelingen**: datum/aanmelden/"collecteopbrengst"/"is bestemd voor", een poster na een
  mededeling, en een losse foto zonder tekst tussen lege dia's (preekillustratie) worden weggehaald.
- **Lege dia's tussen verzen** (avondmaal: 'Bij voorbereiding tafel', 'Bij de bediening'): het
  patroon (`leeg_voor_eerste`, `leeg_tussen`) wordt per vers nagebouwd met een kopie van de lege dia.
- **Zelfde lied twee keer achter elkaar** (bv. 'Belijdende leden' / 'Gemeente'): één liedplek,
  de tweede titel staat in `weg_titels`.
- **Wet / Geloofsbelijdenis** zijn alleen een wisselpaar als ze naast elkaar staan; een losse
  "Geloofsbelijdenis" in een formulier is een vaste dia.
- **Catechismus**: een andere Zondag dan in het voorbeeld → vragen/antwoorden weg + melding;
  catechismusverwijzingen gaan niet mee als schriftlezing.
- **Herkenningswoorden**: let op overlap (alle avondmaalsdiensten noemen "heilig avondmaal").
  `herken_profiel` telt overeenkomende woorden; geef het specifiekere profiel genoeg eigen woorden
  en test met zinnen uit echte liturgieën.
- `remove_slides` haalt alleen de `sldId` weg: anker nooit nieuwe dia's aan een weggehaalde dia.

## Grenzen (melden aan de gebruiker)

- Catechismus-vragen en -antwoorden van een andere Zondag moeten met de hand geplakt worden.
- Een lied dat over twee groepen verdeeld is wordt één liedplek.
- Een extra lied komt direct na het vorige lied of het blok uit zijn label; soms moet het nog
  met de hand verschoven worden.
- De orde van dienst heeft plaats voor 8 liederen.
- Echte liturgie-.docx-bestanden van zo'n dienst zijn nodig om de herkenning goed te testen.
