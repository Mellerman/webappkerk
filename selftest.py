"""
selftest.py
===========
Snelle zelfcontrole van de hele app. Draai hem na elke wijziging en na het bijwerken van
data/ (nieuw jaarrooster, ander sjabloon):

    python selftest.py

Controleert:
  1. Rooster: elke voorzang in data/psalmrooster_*.json is te lezen door de parser en
     staat (voor psalmen/gezangen uit de eigen bibliotheek) ook echt in de index.
  2. Herkenning: kerntekst / thema / schriftlezing worden goed uit elkaar gehouden
     (tabelvorm en losse tekst, met allerlei labels).
  3. Sjabloon: staan de dia-nummers uit template_map.json nog op de juiste dia's?
  4. Data: lopen de jaarroosters nog lang genoeg door?
Geeft exitcode 1 bij een echte fout (waarschuwingen tellen niet mee).
"""
import glob
import json
import os
import re
import sys
import tempfile
import zipfile
from datetime import date, timedelta

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
DATA = os.path.join(BASE, "data")

fouten, waarschuwingen = [], []


def fout(tekst):
    fouten.append(tekst)
    print("  FOUT  ", tekst)


def let_op(tekst):
    waarschuwingen.append(tekst)
    print("  LET OP", tekst)


# ---------------------------------------------------------------- 1. rooster
def test_rooster():
    print("\n1. Psalmrooster tegen de bibliotheek")
    from assemble import _psalm_entry
    from liturgie_parser import parse_psalmregel
    psalm_index = json.load(open(os.path.join(DATA, "psalm_index.json"), encoding="utf-8"))
    gpad = os.path.join(DATA, "gezang_index.json")
    gezang_index = json.load(open(gpad, encoding="utf-8")) if os.path.exists(gpad) else {}
    totaal = weerklank = ok = 0
    for pad in sorted(glob.glob(os.path.join(DATA, "psalmrooster_*.json"))):
        for r in json.load(open(pad, encoding="utf-8")):
            v = r.get("voorzang")
            if not v:
                continue
            totaal += 1
            p = parse_psalmregel(v)
            if not p:
                let_op(f"{r['datum']} {r['tijd']} {r['kerk']}: voorzang '{v}' is geen psalm/gezang "
                       "(hoort de app te melden, niet automatisch te vullen)")
                continue
            if p["bundel"] == "Wk":
                weerklank += 1
                continue
            index = gezang_index if p["soort"] == "Gezang" else psalm_index
            ontbreekt = []
            for vn in p["verzen"]:
                e = _psalm_entry(index, p["nummer"], [vn])
                if e is None or vn not in {x["vers"] for x in e["verses"]}:
                    ontbreekt.append(vn)
            if ontbreekt:
                let_op(f"{r['datum']} {r['tijd']} {r['kerk']}: '{v}' -- vers {ontbreekt} staat niet in de "
                       "bibliotheek (dia moet zelf aangeleverd worden)")
            else:
                ok += 1
    print(f"  {totaal} voorzangen: {ok} volledig automatisch, {weerklank} Weerklank (zipje nodig)")


# ------------------------------------------------------------- 2. herkenning
def _tabel(rijen, titel="Liturgie zondag 27 sept - ds. J. Jansen"):
    from docx import Document
    from liturgie_parser import parse_liturgie
    d = Document()
    d.add_paragraph(titel)
    t = d.add_table(rows=0, cols=2)
    for a, b in rijen:
        r = t.add_row()
        r.cells[0].text, r.cells[1].text = a, b
    with tempfile.TemporaryDirectory() as tmp:
        p = os.path.join(tmp, "t.docx")
        d.save(p)
        return parse_liturgie(p)


def _los(regels, titel="Liturgie zondag 27 sept - ds. J. Jansen"):
    from docx import Document
    from liturgie_parser import parse_liturgie
    d = Document()
    d.add_paragraph(titel)
    for r in ["Psalm 100: 1"] + regels:
        d.add_paragraph(r)
    with tempfile.TemporaryDirectory() as tmp:
        p = os.path.join(tmp, "l.docx")
        d.save(p)
        return parse_liturgie(p)


def test_herkenning():
    print("\n2. Kerntekst / thema / schriftlezing uit elkaar houden")
    cases = [
        ("tabel: Tekstkeuze = verwijzing", _tabel([("Tekstkeuze", "Johannes 3: 16")]), dict(kerntekst="Johannes 3: 16", thema=None)),
        ("tabel: Tekstkeuze met 'Thema:'", _tabel([("Tekstkeuze", "Thema: 'Vrede'")]), dict(thema="Vrede", kerntekst=None)),
        ("tabel: Preektekst zonder verwijzing = thema", _tabel([("Preektekst", "Vrede in de storm")]), dict(thema="Vrede in de storm", kerntekst=None)),
        ("tabel: Thema is een verwijzing = kerntekst", _tabel([("Thema", "Efeziers 2: 8-10")]), dict(kerntekst="Efeziers 2: 8-10", thema=None)),
        ("tabel: Bijbelgedeelte + kerntekst vers 16", _tabel([("Bijbelgedeelte", "Johannes 3: 1-21 (kerntekst: vers 16)")]), dict(schriftlezingen=["Johannes 3: 1-21"], kerntekst="Johannes 3: 16")),
        ("tabel: Schriftlezing en tekst", _tabel([("Schriftlezing en tekst", "Marcus 4: 35-41")]), dict(schriftlezingen=["Marcus 4: 35-41"], kerntekst="Marcus 4: 35-41")),
        ("tabel: Kerntekst met citaat", _tabel([("Kerntekst", "'Uw woord is een lamp' (Psalm 119: 105)")]), dict(kerntekst="Psalm 119: 105")),
        ("tabel: lezing + kerntekst + thema los", _tabel([("Schriftlezing", "Genesis 1: 1-5"), ("Kerntekst", "Johannes 1: 14"), ("Thema", "Genade")]), dict(schriftlezingen=["Genesis 1: 1-5"], kerntekst="Johannes 1: 14", thema="Genade")),
        ("tabel: Thema met verwijzing erachter", _tabel([("Thema", "Liefde (Johannes 3: 16)")]), dict(thema="Liefde", kerntekst="Johannes 3: 16")),
        ("tabel: Bijbeltekst, 1 vers = kerntekst", _tabel([("Bijbeltekst", "Johannes 3: 16")]), dict(kerntekst="Johannes 3: 16", schriftlezingen=[])),
        ("tabel: Bijbeltekst, bereik = lezing", _tabel([("Bijbeltekst", "Genesis 1: 1-5")]), dict(kerntekst=None, schriftlezingen=["Genesis 1: 1-5"])),
        ("tabel: label Tekst + verwijzing", _tabel([("Tekst", "Romeinen 8: 28")]), dict(kerntekst="Romeinen 8: 28")),
        ("tabel: label Tekst zonder verwijzing", _tabel([("Tekst", "Zondag 1")]), dict(kerntekst=None, thema=None)),
        ("tabel: Kerntekst zonder verwijzing = thema", _tabel([("Kerntekst", "Genade & waarheid")]), dict(thema="Genade & waarheid", kerntekst=None)),
        ("tabel: thema en tekst allebei ingevuld", _tabel([("Thema", "Liefde"), ("Kerntekst", "Alleen door genade")]), dict(thema="Liefde", kerntekst="Alleen door genade")),
        ("los: Preek: zonder verwijzing = thema", _los(["Preek: Genade & waarheid"]), dict(thema="Genade & waarheid", kerntekst=None)),
        ("los: Kerntekst + Thema", _los(["Kerntekst: Johannes 1: 14", "Thema: 'Genade'"]), dict(kerntekst="Johannes 1: 14", thema="Genade")),
        ("los: Thema: verwijzing = kerntekst", _los(["Thema: Johannes 3: 16"]), dict(kerntekst="Johannes 3: 16", thema=None)),
        ("los: Schriftlezing, kerntekst vers 16", _los(["Schriftlezing: Johannes 3: 1-21, kerntekst vers 16"]), dict(schriftlezingen=["Johannes 3: 1-21"], kerntekst="Johannes 3: 16")),
        ("los: Lezing ... en tekst: ...", _los(["Lezing: Genesis 1: 1-5 en tekst: Marcus 4: 35-41"]), dict(schriftlezingen=["Genesis 1: 1-5"], kerntekst="Marcus 4: 35-41")),
        ("los: Prediking: verwijzing", _los(["Prediking: Johannes 3: 16"]), dict(kerntekst="Johannes 3: 16")),
        ("los: Tekst: verwijzing", _los(["Tekst: Johannes 3: 16"]), dict(kerntekst="Johannes 3: 16", schriftlezingen=[])),
        ("los: Onderwerp met verwijzing", _los(["Onderwerp: 'Vrede' - Filippenzen 4: 7"]), dict(thema="Vrede", kerntekst="Filippenzen 4: 7")),
        ("los: Schriftlezing en tekst", _los(["Schriftlezing en tekst: Marcus 4: 35-41"]), dict(schriftlezingen=["Marcus 4: 35-41"], kerntekst="Marcus 4: 35-41")),
        ("los: Thema=verwijzing + Preek=tekst", _los(["Thema: Johannes 3: 16", "Preek: Genade & waarheid"]), dict(kerntekst="Johannes 3: 16", thema="Genade & waarheid")),
        # boekloze kerntekst ("Tekst 2:13a '...'") krijgt het boek van de schriftlezing; een lezing
        # 'A 2:11-25 en 3:8-12' wordt twee lezingen (los kunnen ze wel automatisch gevuld worden)
        ("los: tekst zonder boek op aparte regel", _los(["Schriftlezing: 1 Petr. 2:11-25 en 3:8-12", "Tekst 2:13a 'Onderwerp u dan omwille van de Heere'"]), dict(schriftlezingen=["1 Petr. 2:11-25", "1 Petr. 3:8-12"], kerntekst="1 Petrus 2: 13a", thema=None)),
        ("los: tekst zonder boek achter de lezing", _los(["Schriftlezing: 1 Petr. 2:11-25 en 3:8-12; Tekst 2:13a 'Onderwerp u dan'"]), dict(schriftlezingen=["1 Petr. 2:11-25", "1 Petr. 3:8-12"], kerntekst="1 Petrus 2: 13a", thema=None)),
        ("los: tekst VOOR de lezing", _los(["Tekst 3:8 'Wees eensgezind'", "Schriftlezing: 1 Petr. 2:11-25 en 3:8-12"]), dict(kerntekst="1 Petrus 3: 8", thema=None)),
        ("los: Kerntekst: vers 13", _los(["Schriftlezing: 1 Petr. 2:11-25", "Kerntekst: vers 13"]), dict(kerntekst="1 Petrus 2: 13")),
        ("los: lezing (tekst: 2:13a)", _los(["Lezing: 1 Petr. 2:11-25 (tekst: 2:13a)"]), dict(schriftlezingen=["1 Petr. 2:11-25"], kerntekst="1 Petrus 2: 13a")),
        ("los: boekloze tekst zonder lezing blijft kerntekst", _los(["Tekst 2:13a 'Onderwerp u dan'"]), dict(kerntekst="2:13a", thema=None, schriftlezingen=[])),
        ("los: 'thema' midden in een liedregel", _los(["Psalm 25: 1 (thema van de dag)", "Preek: Genade"]), dict(thema="Genade")),
    ]
    for naam, res, verwacht in cases:
        slecht = {k: (res.get(k), v) for k, v in verwacht.items() if res.get(k) != v}
        if slecht:
            fout(f"{naam}: {slecht}")
    print(f"  {len(cases) - len([1 for n, r, v in cases if any(r.get(k) != x for k, x in v.items())])}"
          f" van {len(cases)} herkenningsgevallen goed")

    # regels als 'Psalm 100: 1, 2 (zie ook Joh 3)' mogen de '3' niet als vers zien
    from liturgie_parser import parse_psalmregel
    for tekst, verwacht in [("WPs 135: 2", ("Wk", "Psalm", [2])), ("Gz 2: 3", ("OB", "Gezang", [3])),
                            ("WLd 297: 9", ("Wk", "Lied", [9])),
                            ("Psalm 100: 1, 2 (zie ook Joh 3)", ("OB", "Psalm", [1, 2])),
                            ("Ps. 100: 1 en 4her", ("OB", "Psalm", [1, 4]))]:
        p = parse_psalmregel(tekst)
        got = p and (p["bundel"], p["soort"], p["verzen"])
        if got != verwacht:
            fout(f"parse_psalmregel('{tekst}') gaf {got}, verwacht {verwacht}")


# ------------------------------------------------------------------ 3. sjabloon
def test_sjabloon():
    print("\n3. Sjabloon tegen template_map.json")
    tm = json.load(open(os.path.join(DATA, "template_map.json"), encoding="utf-8"))
    pptx = os.path.join(DATA, tm["template_file"])
    if not os.path.exists(pptx):
        fout(f"sjabloon {tm['template_file']} ontbreekt in data/")
        return
    z = zipfile.ZipFile(pptx)
    namen = set(z.namelist())

    def tekst(n):
        naam = f"ppt/slides/slide{n}.xml"
        if naam not in namen:
            return None
        return " ".join(re.findall(r"<a:t>([^<]*)</a:t>", z.read(naam).decode("utf-8")))

    verwacht = [
        ("titeldia", [tm["titel_dia"]["slide"]], ["Welkom in deze dienst", "Aanvang"]),
        ("welkomdia", [tm["welkom_dia"]["slide"]], ["Voorganger", "Organist"]),
        ("orde van dienst", tm["orde_van_dienst_dias"], ["Orde van dienst"]),
        ("wet", [tm["wet_en_geloofsbelijdenis"]["wet_slide"]], ["Wet"]),
        ("geloofsbelijdenis", [tm["wet_en_geloofsbelijdenis"]["geloofsbelijdenis_slide"]], ["Geloofsbelijdenis"]),
        ("collecte", tm["collecte_doel_dias"], ["Rondgang"]),
        ("schriftlezing-overzicht", [tm["schriftlezing"]["overzicht_dia"]], ["Schriftlezingen"]),
        ("kerntekst", tm["schriftlezing"]["kerntekst_dias"], ["Kerntekst"]),
        ("verkondiging", [tm["schriftlezing"]["verkondiging_referentie_dia"]], ["Verkondiging"]),
        ("thema", tm["schriftlezing"]["thema_dias"][1:], ["Thema"]),
    ]
    for naam, dias, woorden in verwacht:
        for n in dias:
            t = tekst(n)
            if t is None:
                fout(f"sjabloon: dia {n} ({naam}) bestaat niet meer -- template_map.json is niet meer bijgewerkt")
            else:
                for w in woorden:
                    if w.lower() not in t.lower():
                        fout(f"sjabloon: dia {n} moet '{naam}' zijn maar bevat niet '{w}' (dia's verschoven?)")
    for sectie, cfg in tm["secties"].items():
        if sectie.startswith("_"):
            continue
        for n in cfg["titel_dias"] + cfg["oude_versdias"]:
            if tekst(n) is None and f"ppt/slides/slide{n}.xml" not in namen:
                fout(f"sjabloon: dia {n} (sectie {sectie}) bestaat niet")
    # tekstruns met kenmerken (<a:t xml:space=...>) of leeg (<a:t/>) worden door de vervang-functies niet gezien
    for n in {n for _, dias, _ in verwacht for n in dias}:
        naam = f"ppt/slides/slide{n}.xml"
        if naam in namen:
            xml = z.read(naam).decode("utf-8")
            if re.search(r"<a:t\s[^>]*>|<a:t/>", xml):
                let_op(f"sjabloon: dia {n} heeft <a:t ...>/<a:t/>-runs; de vervang-functies zien die niet")
    # oude Huis-van-de-Kerk-posters: dia's met alleen een afbeelding
    for n in tm.get("collecte_poster_dias", []):
        naam = f"ppt/slides/slide{n}.xml"
        if naam not in namen:
            fout(f"sjabloon: collecte-poster dia {n} bestaat niet")
        elif tekst(n).strip() or "/image" not in z.read(f"ppt/slides/_rels/slide{n}.xml.rels").decode():
            fout(f"sjabloon: dia {n} hoort de oude Huis-van-de-Kerk-poster te zijn (alleen een afbeelding)")
    # de collectedia's die in elke dienst komen (collecte.py)
    from collecte import asset_pad
    asset = asset_pad(DATA)
    if not os.path.exists(asset):
        fout("data/assets/collecte_dias.pptx ontbreekt: geen collectedia's in de diensten")
    else:
        za = zipfile.ZipFile(asset)
        dias = sorted(n for n in za.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
        if len(dias) < 2:
            fout("collecte_dias.pptx: verwacht 2 dia's (doelen-dia en poster)")
        else:
            t1 = " ".join(re.findall(r"<a:t>([^<]*)</a:t>", za.read("ppt/slides/slide1.xml").decode()))
            for label in ("Eerste Rondgang:", "Tweede Rondgang:", "Derde Rondgang:"):
                if label not in t1:
                    fout(f"collecte_dias.pptx dia 1 mist '{label}'")
            if "/image" not in za.read("ppt/slides/_rels/slide2.xml.rels").decode():
                fout("collecte_dias.pptx dia 2 heeft geen afbeelding (poster)")
    print("  sjabloon gecontroleerd")


# ------------------------------------------------------------------- 4. data
def test_data():
    print("\n4. Jaarroosters")
    vandaag = date.today()
    grens = (vandaag + timedelta(days=60)).isoformat()
    for naam, sleutel in [("psalmrooster_*.json", "datum"), ("collecterooster_*.json", None)]:
        eind = None
        for pad in glob.glob(os.path.join(DATA, naam)):
            d = json.load(open(pad, encoding="utf-8"))
            datums = [r[sleutel] for r in d] if sleutel else list(d.keys())
            if datums:
                eind = max(datums + ([eind] if eind else []))
        if eind is None:
            fout(f"geen {naam} in data/")
        elif eind < vandaag.isoformat():
            fout(f"{naam}: loopt tot {eind}, dat is al voorbij")
        elif eind < grens:
            let_op(f"{naam}: loopt tot {eind} -- laad binnenkort het nieuwe jaarrooster in")
        else:
            print(f"  {naam}: loopt tot {eind}")


def test_profielen():
    print("\n5. Andere soorten diensten (data/profiles/)")
    from profielen import laad_profielen
    from template_analyse import analyseer, dia_volgorde, liedplekken
    from liturgie_parser import parse_psalmregel, vind_dopelingen
    profielen = {k: v for k, v in laad_profielen(DATA).items() if v.get("engine") == "rollen"}
    for slug, p in profielen.items():
        pptx = os.path.join(DATA, p["template_file"])
        if not os.path.exists(pptx):
            fout(f"profiel {slug}: {p['template_file']} ontbreekt")
            continue
        nrs = set(dia_volgorde(pptx))
        for d in p["dias"]:
            if d["nr"] not in nrs:
                fout(f"profiel {slug}: dia {d['nr']} ({d['rol']}) staat niet meer in de PowerPoint")
        plekken = liedplekken(p["dias"])
        if not plekken:
            fout(f"profiel {slug}: geen liedplekken")
        for plek in plekken:
            if not plek["vers_dias"]:
                let_op(f"profiel {slug}: {plek['naam']} heeft geen versdia's (nakijken op /beheer)")
        # is de PowerPoint veranderd sinds het profiel gemaakt is?
        nu = {d["nr"]: d["rol"] for d in analyseer(pptx)}
        anders = [d["nr"] for d in p["dias"] if nu.get(d["nr"]) not in (None, d["rol"])]
        if anders:
            let_op(f"profiel {slug}: rol van dia {anders[:8]} wijkt af van een nieuwe analyse "
                   "(handmatig aangepast op /beheer? dan is dit goed)")
        print(f"  {p.get('label', slug)}: {len(plekken)} liedplekken, {len(p['dias'])} dia's")
    # meegeleverde voorbeelden: aantallen die we bij het toevoegen hebben nagekeken
    meegeleverd = {
        "doop": (8, {"lied_titel": 8, "doop_namen": 1, "mededeling": 4, "schriftlezing_titel": 1,
                     "kerntekst": 1, "collecte": 6}),
        "avondmaal": (8, {"lied_titel": 9, "mededeling": 3, "kerntekst": 2, "collecte": 6}),
        "avondmaal_voorbereiding": (6, {"lied_titel": 9, "mededeling": 1, "kerntekst": 2, "collecte": 6}),
        "avondmaal_voortzetting": (7, {"lied_titel": 8, "mededeling": 3, "catechismus": 1, "collecte": 6}),
        "belijdenis": (8, {"lied_titel": 11, "mededeling": 8, "kerntekst": 2, "collecte": 6}),
        "bevestiging": (8, {"lied_titel": 9, "mededeling": 3, "kerntekst": 2, "collecte": 6}),
    }
    for slug, (n_plekken, verwacht) in meegeleverd.items():
        if slug not in profielen:
            continue
        p = profielen[slug]
        rollen = [d["rol"] for d in p["dias"]]
        if len(p["liedplekken"]) != n_plekken:
            fout(f"{slug}: {len(p['liedplekken'])} liedplekken, verwacht {n_plekken}")
        for rol, aantal in verwacht.items():
            if rollen.count(rol) != aantal:
                fout(f"{slug}: {rollen.count(rol)}x '{rol}', verwacht {aantal}")
    # herkenning van de dienstopbouw aan woorden in de liturgie
    from profielen import herken_profiel
    for tekst, verwacht in [
            ("Viering Heilig Avondmaal. Bij de bediening Psalm 116", "avondmaal"),
            ("Voorbereiding op het Heilig Avondmaal", "avondmaal_voorbereiding"),
            ("Voortzetting van de viering van het Heilig Avondmaal en dankzegging", "avondmaal_voortzetting"),
            ("Afleggen van de openbare geloofsbelijdenis", "belijdenis"),
            ("Bevestiging van ambtsdragers", "bevestiging"),
            ("Bediening van de Heilige Doop", "doop"),
            ("Votum en groet. Schriftlezing. Preek. Dankgebed", None)]:
        if all(s in profielen for s in ("avondmaal", "doop")) and herken_profiel(tekst, profielen) != verwacht:
            fout(f"herkenning '{tekst}': {herken_profiel(tekst, profielen)}, verwacht {verwacht}")
    for tekst, verwacht in [("Bediening van de Heilige Doop aan Viennaly", ["Viennaly"]),
                            ("Dopelingen: Anna, Bram en Cas", ["Anna", "Bram", "Cas"]),
                            ("Psalm 134: 3 (toezingen dopeling)", [])]:
        if vind_dopelingen(tekst) != verwacht:
            fout(f"dopelingen in '{tekst}': {vind_dopelingen(tekst)}, verwacht {verwacht}")


def test_liturgie_labels():
    """Echte liturgieen (mailstijl): labels voor het lied, Weerklank midden in
    de regel en zonder verzen, tafelregels, bestandsnaam met datum/tijd."""
    from liturgie_parser import (parse_muziekmomenten, voorganger_uit_regel,
                                 vind_datum, _DATUM_COMPACT)
    tekst = ("Voorzang Weerklank lied 47:1\n"
             "Ps. 80:1,2\n"
             "Na lezing wet: Weerklank 419:1,2\n"
             "De belijdende leden zingen Weerklank 421'Als ik' (2x)\n"
             "Ps. 89:1,9\n"
             "Aan de tafel: 1e tafel: Ps. 32:3  3e of 4e: Ps. 32:4")
    momenten = parse_muziekmomenten(tekst)
    gezien = [(m["soort"], m["nummer"], m["verzen"], m.get("liturgie_label")) for m in momenten]
    verwacht = [("Lied", "047", [1], "Voorzang"),
                ("Psalm", "080", [1, 2], None),
                ("Lied", "419", [1, 2], "Na lezing wet"),
                ("Lied", "421", [], "De belijdende leden zingen"),
                ("Psalm", "089", [1, 9], None),
                ("Psalm", "032", [3, 4], "Aan de tafel: 1e tafel")]
    if gezien != verwacht:
        fout(f"liedregels met labels: {gezien}, verwacht {verwacht}")
    # bestandsnaam
    regel = "20260628 GK Liturgie avonddienst 1800 wijk4 ds SJ Verheijvoortzetting"
    if voorganger_uit_regel(regel) != "SJ Verheij":
        fout(f"voorganger uit '{regel}': {voorganger_uit_regel(regel)}")
    regel = "20261129 GK Liturgie tweede morgendienst 1100 wijk4 ds sj Verheij HA"
    if voorganger_uit_regel(regel) != "SJ Verheij":
        fout(f"voorganger uit '{regel}': {voorganger_uit_regel(regel)}")
    if str(vind_datum([regel])) != "2026-11-29":
        fout(f"datum uit bestandsnaam: {vind_datum([regel])}")
    # label uit de liturgie -> soort liedplek
    from template_analyse import liedsoort_uit_label
    for label, soort in [("Na lezing wet", "na_wet"), ("Voor preek", "voor_preek"),
                         ("Slotlied", "slot"), ("Toezingen", "toezingen"),
                         ("De belijdende leden zingen", "belijdende_leden"),
                         ("Voorbereiden tafel", "voorbereiding_tafel"),
                         ("Na de bediening HA", "bediening"), ("Voorzang", "voorzang"),
                         (None, None)]:
        if liedsoort_uit_label(label) != soort:
            fout(f"liedsoort_uit_label('{label}'): {liedsoort_uit_label(label)}, verwacht {soort}")


def test_liederen_verdelen():
    """Liederen gaan op de plek waar hun label bij past; wat niet past wordt
    een extra lied, een plek zonder lied blijft leeg."""
    from profielen import laad_profielen, verdeel_liederen
    profielen = laad_profielen(DATA)
    # soorten liedplekken per meegeleverd profiel
    for slug, soorten in {
            "avondmaal": ["voorzang", "na_votum", "na_wet", "voor_preek", "na_preek",
                          "voorbereiding_tafel", "bediening", "slot"],
            "belijdenis": ["voorzang", "na_votum", "na_wet", "voor_preek", "na_preek",
                           "belijdende_leden", "na_geloofsbelijdenis", "slot"],
            "avondmaal_voortzetting": ["voorzang", "na_votum", "voorbereiding_tafel", "bediening",
                                       "voor_preek", "na_preek", "slot"]}.items():
        if slug not in profielen:
            continue
        gezien = [pl.get("soort") for pl in profielen[slug]["liedplekken"]]
        if gezien != soorten:
            fout(f"{slug}: soorten liedplekken {gezien}, verwacht {soorten}")
    if "avondmaal" not in profielen or "belijdenis" not in profielen:
        return

    def m(nr, label=None):
        return {"soort": "Psalm", "nummer": nr, "verzen": [1], "liturgie_label": label,
                "label_soort": None, "ruwe_tekst": f"Psalm {nr}"}
    from template_analyse import liedsoort_uit_label
    def momenten(*items):
        uit = []
        for nr, label in items:
            x = m(nr, label)
            x["label_soort"] = liedsoort_uit_label(label)
            uit.append(x)
        return uit
    # HA zonder lied na de wet: die plek blijft leeg, niets schuift op
    rijen = verdeel_liederen(momenten(("1", "Voorzang"), ("2", None), ("3", "Voor preek"),
                                      ("4", "Na preek"), ("5", "Voorbereiden tafel"),
                                      ("6", "Aan de tafel"), ("7", "Slotlied")),
                             profielen["avondmaal"]["liedplekken"])
    per_soort = {r["soort"]: (r["moment"] or {}).get("nummer") for r in rijen if r.get("plek") is not None}
    if per_soort.get("na_wet") or per_soort.get("voor_preek") != "3" or per_soort.get("bediening") != "6":
        fout(f"avondmaal verdelen: {per_soort}")
    # belijdenis met een lied meer dan er plekken zijn -> extra lied
    rijen = verdeel_liederen(momenten(("1", "Voorzang"), ("2", None), ("3", None), ("4", None),
                                      ("5", None), ("6", "De belijdende leden zingen"),
                                      ("7", "Toezingen"), ("8", "Na het belijden"), ("9", "Slotlied")),
                             profielen["belijdenis"]["liedplekken"])
    extra = [r["moment"]["nummer"] for r in rijen if r.get("plek") is None and r.get("moment")]
    geplaatst = [r["moment"]["nummer"] for r in rijen if r.get("moment")]
    if extra != ["7"] or geplaatst != [str(i) for i in range(1, 10)]:
        fout(f"belijdenis verdelen: extra {extra}, volgorde {geplaatst}")


if __name__ == "__main__":
    for test in (test_rooster, test_herkenning, test_sjabloon, test_data, test_profielen,
                 test_liturgie_labels, test_liederen_verdelen):
        try:
            test()
        except Exception as e:  # een crash in een test is zelf ook een fout
            import traceback
            traceback.print_exc()
            fout(f"{test.__name__} crashte: {e}")
    print(f"\n{len(fouten)} fout(en), {len(waarschuwingen)} waarschuwing(en)")
    sys.exit(1 if fouten else 0)
