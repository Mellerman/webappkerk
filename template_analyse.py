"""
template_analyse.py
===================
Leest een ingevulde voorbeeld-PowerPoint (bv. een doopdienst) en bepaalt per
dia welke ROL hij heeft: titeldia, liedtitel, versdia van een lied,
schriftlezing, kerntekst, collecte, dopelingen, mededeling, ... Uit die
rollen maakt assemble.py later een nieuwe dienst (zie
assemble._assemble_uit_rollen), zonder dat er dia-nummers met de hand
uitgezocht hoeven te worden.

De rollen worden op de beheerpagina (/beheer) getoond en kunnen daar
gecorrigeerd worden voordat het profiel wordt opgeslagen in
data/profiles/<slug>.json.

Gebruik vanaf de opdrachtregel (toont de rollen per dia):
    python template_analyse.py pad/naar/voorbeeld.pptx
"""
import json
import os
import re
import sys
import zipfile
from html import unescape

from liturgie_parser import parse_psalmregel

# Alle rollen met een korte uitleg (voor de keuzelijst op de beheerpagina).
ROLLEN = {
    "titel": "Titeldia (kerk, aanvang, voorganger, thema)",
    "orde_van_dienst": "Orde van dienst (liederen + lezingen)",
    "welkom": "Welkom (voorganger + organist)",
    "lied_titel": "Liedtitel (Psalm/Gezang ...)",
    "lied_vers": "Versdia van het lied erboven",
    "schriftlezing_titel": "Schriftlezing: titeldia",
    "bijbeltekst": "Schriftlezing: bijbeltekstdia",
    "kerntekst": "Kerntekst",
    "verkondiging": "Verkondiging (met kerntekstverwijzing)",
    "thema": "Thema",
    "wet": "Wet van God (ochtenddienst)",
    "geloofsbelijdenis": "Geloofsbelijdenis (avonddienst)",
    "collecte": "Collecte (hier komen de collectedoelen bij)",
    "doop_namen": "Dopeling(en): naam/namen invullen",
    "catechismus": "Heidelbergse Catechismus: titeldia (zondag)",
    "catechismus_tekst": "Heidelbergse Catechismus: vraag en antwoord",
    "mededeling": "Mededeling (wordt weggehaald)",
    "vast": "Vaste dia (blijft zoals hij is)",
}

# Rollen die de app niet zelf invult maar wel bij een lied kunnen staan
# (de collecte tijdens het lied, zoals in het doopvoorbeeld: titel -> collecte -> verzen)
_TUSSEN_LIED_EN_VERZEN = {"collecte"}


def _tekstruns(xml):
    return [unescape(t) for t in re.findall(r"<a:t(?:\s[^>]*)?>([^<]*)</a:t>", xml)]


def dia_volgorde(zip_of_pad):
    """Dia-nummers (slideN.xml) in de volgorde waarin ze in de presentatie staan."""
    z = zip_of_pad if isinstance(zip_of_pad, zipfile.ZipFile) else zipfile.ZipFile(zip_of_pad)
    pres = z.read("ppt/presentation.xml").decode("utf-8")
    rels = z.read("ppt/_rels/presentation.xml.rels").decode("utf-8")
    rid_naar_nr = {}
    for rel in re.findall(r"<Relationship\b[^>]*/>", rels):
        rid = re.search(r'Id="(rId\d+)"', rel)
        doel = re.search(r'Target="slides/slide(\d+)\.xml"', rel)
        if rid and doel:
            rid_naar_nr[rid.group(1)] = int(doel.group(1))
    return [rid_naar_nr[r] for r in re.findall(r'<p:sldId\b[^>]*r:id="(rId\d+)"', pres)
            if r in rid_naar_nr]


def _dia_info(z, nr):
    xml = z.read(f"ppt/slides/slide{nr}.xml").decode("utf-8")
    runs = _tekstruns(xml)
    tekst = re.sub(r"\s+", " ", " ".join(r for r in runs if r.strip())).strip()
    # een lied-titel staat soms in losse runs ('Psalm ' | '95' | ': 3, 4'): aan elkaar plakken
    samen = re.sub(r"\s+", " ", "".join(runs)).strip()
    return {
        "nr": nr,
        "tekst": tekst,
        "samen": samen,
        "runs": runs,
        "plaatjes": xml.count("<p:pic"),
        "verborgen": bool(re.search(r'<p:sld\b[^>]*show="0"', xml)),
    }


_LIEDTITEL = re.compile(r"(?<![\w])(?:weerklank\s+|wk\s+)?(?:psalm|ps\.?|gezang|gz\.?|lied|ld)\s+\d{1,3}\b",
                        re.IGNORECASE)
_DATUM = re.compile(r"\b(?:maandag|dinsdag|woensdag|donderdag|vrijdag|zaterdag)\b|"
                    r"\b\d{1,2}\s+(?:januari|februari|maart|april|mei|juni|juli|augustus|"
                    r"september|oktober|november|december)\b|\b20\d\d\b|aanmelden|programma|"
                    r"collecteopbrengst|is bestemd voor",
                    re.IGNORECASE)


def _norm(tekst):
    return re.sub(r"[^a-z0-9]", "", (tekst or "").lower())


def liedverwijzing(tekst):
    """De liedverwijzing in een (korte) diatekst, ook met tekst ervoor
    ('Bij de bediening Psalm 43: 1, 2', 'Kerkenraad zingt Psalm 143: 10')
    of erna (de naam van een Weerklank-lied). Geeft (begin, parsed) of None."""
    for m in _LIEDTITEL.finditer(tekst or ""):
        parsed = parse_psalmregel(tekst[m.start():])
        if parsed:
            return m.start(), parsed
    return None


def _rol_op_tekst(info, titel_tekst):
    t = info["tekst"].lower()
    if "welkom in deze dienst" in t and "vanuit" in t:
        return "titel"
    if t.startswith("orde van dienst"):
        return "orde_van_dienst"
    if "voorganger" in t and "organist" in t:
        return "welkom"
    if t.startswith("schriftlezing"):
        return "schriftlezing_titel"
    if t.startswith("kerntekst"):
        return "kerntekst"
    if t.startswith("verkondiging") or re.match(r"preek\b", t):
        return "verkondiging"
    if t.startswith("heidelbergse catechismus"):
        return "catechismus"
    # een liedtitel is kort (titel + eventueel 'Bij de bediening' of de liednaam);
    # een lange tekst met 'Psalm 23: 1' erin is een bijbeltekst of formulier
    if len(info["tekst"]) <= 90 and liedverwijzing(info["tekst"]):
        return "lied_titel"
    if t.startswith("de wet van god") or t == "wet van god" or t.startswith("wetslezing"):
        return "wet"
    if t.startswith("geloofsbelijdenis"):
        return "geloofsbelijdenis"
    if t.startswith("collecte") or "rondgang" in t:
        return "collecte"
    if (t.startswith("bediening heilige doop") or t.startswith("bediening van de heilige doop")) \
            and len([r for r in info["runs"] if r.strip()]) >= 2:
        return "doop_namen"
    if t.startswith("thema"):
        return "thema"
    # thema zonder het woord 'Thema' ('Serie Hebreeën (3): Meer dan Mozes'):
    # dezelfde tekst staat ook op de titeldia
    if titel_tekst and len(_norm(t)) >= 8 and _norm(t) in _norm(titel_tekst):
        return "thema"
    return None


def analyseer(pptx_pad):
    """Geeft een lijst dia's (in presentatievolgorde) met een voorgestelde rol
    en een 'zeker'-vlag (False = even nakijken op de beheerpagina)."""
    z = zipfile.ZipFile(pptx_pad)
    volgorde = dia_volgorde(z)
    infos = [_dia_info(z, nr) for nr in volgorde]
    titel_tekst = next((i["tekst"] for i in infos
                        if "welkom in deze dienst" in i["tekst"].lower() and "vanuit" in i["tekst"].lower()), "")

    dias = []
    vorige_rol = None
    for info in infos:
        rol = _rol_op_tekst(info, titel_tekst)
        zeker = rol is not None
        if rol is None:
            alleen_plaatje = not info["tekst"] and info["plaatjes"] > 0
            alleen_tekst = info["tekst"] and info["plaatjes"] == 0
            # versdia's: plaatjes zonder tekst direct na een liedtitel (of na
            # een collecte die midden in een lied staat)
            if alleen_plaatje and vorige_rol in ("lied_titel", "lied_vers"):
                rol, zeker = "lied_vers", True
            elif alleen_plaatje and vorige_rol in _TUSSEN_LIED_EN_VERZEN and _laatste_lied_open(dias):
                rol, zeker = "lied_vers", False   # collecte tussen titel en verzen: nakijken
            elif alleen_plaatje and vorige_rol == "mededeling":
                rol, zeker = "mededeling", False  # poster na een mededeling
            elif alleen_tekst and vorige_rol in ("schriftlezing_titel", "bijbeltekst") \
                    and not re.match(r"^(formulier|gebed|zegen|dankgebed)\b", info["tekst"], re.I):
                rol, zeker = "bijbeltekst", True
            elif alleen_tekst and vorige_rol in ("catechismus", "catechismus_tekst"):
                rol, zeker = "catechismus_tekst", True
            elif info["tekst"] and _DATUM.search(info["tekst"]) and len(info["tekst"]) < 600:
                rol, zeker = "mededeling", False
            else:
                rol, zeker = "vast", True
        dias.append({"nr": info["nr"], "rol": rol, "zeker": zeker,
                     "tekst": info["tekst"][:160], "kop": info["samen"][:40].strip(),
                     "plaatjes": info["plaatjes"], "verborgen": info["verborgen"],
                     "leeg": not info["tekst"] and not info["plaatjes"]})
        # lege dia's (zonder tekst en plaatjes) breken een lied niet af en ook
        # geen collectereeks: ze tellen niet als 'vorige'
        if info["tekst"] or info["plaatjes"]:
            vorige_rol = rol
    _nabewerking(dias)
    _zet_mijlpalen(dias)
    return dias


# Dia's die een blok van de dienst beginnen. Een blok loopt tot de volgende
# mijlpaal; als de liturgie een andere volgorde heeft (bv. eerst de bediening,
# dan de wet) verschuift profiel_assemble hele blokken.
_MIJLPAAL_TEKST = [
    ("votum", r"votum"),
    ("formulier", r"^(?:vervolg\s+)?(?:lezing\s+)?formulier"),
    ("bediening", r"^(?:viering\s+(?:van\s+het\s+)?heilig\s+avondmaal|voortzetting\s+en\s+dankzegging"
                  r"|bediening\s+(?:van\s+de\s+)?heilige\s+doop)"),
    ("afleggen", r"^afleggen"),
    ("bevestiging", r"^\(?her\)?bevestiging|^ambtsdragersbevestiging"),
    ("persoonlijk_woord", r"^persoonlijk\s+woord"),
    ("slot_formulier", r"^slot\s+(?:van\s+het\s+)?formulier"),
    ("dankgebed", r"^dankgebed"),
    ("gebed", r"^gebed$"),
    ("zegen", r"^zegen"),
]


def mijlpaal_van(d, vorige=None):
    """Mijlpaal-sleutel van een dia (of None). `vorige` = de niet-lege dia ervoor."""
    rol = d.get("rol")
    if rol in ("wet", "geloofsbelijdenis"):
        # wet en geloofsbelijdenis wisselen elkaar af en staan naast elkaar: één blok
        if vorige and vorige.get("rol") in ("wet", "geloofsbelijdenis"):
            return None
        return "wet"
    if rol == "schriftlezing_titel":
        return "schriftlezing"
    if rol in ("verkondiging", "catechismus", "doop_namen"):
        return {"doop_namen": "doop"}.get(rol, rol)
    if rol != "vast" or not d.get("tekst"):
        return None
    kop = re.sub(r"\s+", " ", (d.get("kop") or d["tekst"])).strip().lower()
    if kop == "geloofsbelijdenis":
        return "geloofsbelijdenis"      # losse geloofsbelijdenis (bv. in het belijdenisformulier)
    for sleutel, patroon in _MIJLPAAL_TEKST:
        if re.search(patroon, kop):
            return sleutel
    return None


def _zet_mijlpalen(dias):
    vorige = None
    for d in dias:
        d["mijlpaal"] = None if d.get("leeg") else mijlpaal_van(d, vorige)
        if not d.get("leeg"):
            vorige = d


# Soorten liedplekken, en hoe een label uit de liturgie heet ('Voor preek:', ...)
LIEDSOORTEN = {
    "voorzang": "voorzang", "na_votum": "na votum en groet", "na_wet": "na de wet",
    "voor_preek": "vóór de preek", "na_preek": "na de preek", "voorbereiding_tafel": "bij voorbereiding tafel",
    "bediening": "bij de bediening", "belijdende_leden": "belijdende leden", "toezingen": "toezingen",
    "na_geloofsbelijdenis": "na de geloofsbelijdenis", "slot": "slotlied", "overig": "",
}
_LABEL_SOORT = [
    ("voorzang", r"voorzang|aanvangs(?:psalm|lied)|intocht"),
    ("voorbereiding_tafel", r"voorbereid\w*\s+(?:van\s+)?(?:de\s+)?tafel|bij\s+voorbereiding"),
    ("bediening", r"tafel|bediening|tijdens\s+de\s+viering|uitdeling"),
    ("belijdende_leden", r"belijdende\s+leden|(?:nieuwe\s+)?lidmaten\s+zingen"),
    ("toezingen", r"toe\s*(?:zingen|gezongen)|na\s+de\s+doop"),
    ("na_geloofsbelijdenis", r"na\s+het\s+belijden|na\s+de\s+(?:apostolische\s+)?geloofsbelijdenis|apostolische"),
    ("na_wet", r"na\s+(?:de\s+)?(?:lezing\s+)?(?:van\s+)?(?:de\s+)?(?:wet|tien\s+geboden|leefregels)"),
    ("voor_preek", r"v[oó][oó]r\s+(?:de\s+)?(?:preek|verkondiging|prediking)|na\s+(?:de\s+)?(?:schrift)?lezing"),
    ("na_preek", r"na\s+(?:de\s+)?(?:preek|verkondiging|prediking)"),
    ("slot", r"slot(?:lied|zang|psalm)?\b|na\s+(?:het\s+)?dankgebed|zegen"),
    ("na_votum", r"na\s+(?:het\s+)?(?:votum|groet)"),
]
# waar een extra lied met dit soort label komt als er geen passende liedplek is
SOORT_MIJLPAAL = {"na_wet": "wet", "bediening": "bediening", "voorbereiding_tafel": "formulier",
                  "na_preek": "verkondiging", "slot": "dankgebed", "na_votum": "votum",
                  "na_geloofsbelijdenis": "geloofsbelijdenis", "belijdende_leden": "afleggen"}


def liedsoort_uit_label(label):
    """'Voor preek' -> 'voor_preek', 'Na lezing wet' -> 'na_wet', ... (of None)."""
    t = (label or "").lower()
    for soort, patroon in _LABEL_SOORT:
        if re.search(patroon, t):
            return soort
    return None


def _buren(dias, i):
    """De dichtstbijzijnde niet-lege dia vóór en na dia i."""
    voor = next((dias[j] for j in range(i - 1, -1, -1) if not dias[j]["leeg"]), None)
    na = next((dias[j] for j in range(i + 1, len(dias)) if not dias[j]["leeg"]), None)
    return voor, na


def _nabewerking(dias):
    for i, d in enumerate(dias):
        voor, na = _buren(dias, i)
        # een plaatje (poster) tussen twee collectedia's hoort bij die collecte
        # van toen (bv. de avondmaalscollecte): weghalen
        if d["plaatjes"] and not d["tekst"] and voor and na \
                and voor["rol"] == "collecte" and na["rol"] == "collecte":
            d["rol"], d["zeker"] = "mededeling", False
        # een losse foto zonder tekst tussen lege dia's (preekillustratie van
        # die ene dienst): weghalen
        elif d["rol"] == "vast" and d["plaatjes"] and not d["tekst"] \
                and 0 < i < len(dias) - 1 and dias[i - 1]["leeg"] and dias[i + 1]["leeg"]:
            d["rol"], d["zeker"] = "mededeling", False
        # Wet en Geloofsbelijdenis wisselen elkaar af (ochtend/avond) en staan
        # naast elkaar; een losse 'Geloofsbelijdenis' (bv. in het formulier van
        # openbare belijdenis) is een vaste dia
        if d["rol"] in ("wet", "geloofsbelijdenis"):
            ander = "geloofsbelijdenis" if d["rol"] == "wet" else "wet"
            if not ((voor and voor["rol"] == ander) or (na and na["rol"] == ander)):
                d["rol"] = "vast"
    # versdia's die (door de poster-regel) geen titel/vers meer vóór zich hebben
    vorige = None
    for d in dias:
        if d["leeg"]:
            continue
        if d["rol"] == "lied_vers" and (vorige is None or vorige["rol"] not in
                                         ("lied_titel", "lied_vers", "collecte")):
            d["rol"], d["zeker"] = "vast", False
        vorige = d


def _laatste_lied_open(dias):
    """Is er een lied waarvan we de verzen nog niet gezien hebben? (titel,
    eventueel collecte-dia's ertussen, maar nog geen versdia)"""
    for d in reversed(dias):
        if d["rol"] == "lied_vers":
            return False
        if d["rol"] == "lied_titel":
            return True
        if d["rol"] not in _TUSSEN_LIED_EN_VERZEN and (d["tekst"] or d["plaatjes"]):
            return False
    return False


def _liednummer(tekst):
    gevonden = liedverwijzing(tekst or "")
    return int(gevonden[1]["nummer"]) if gevonden else None


def liedplekken(dias):
    """Bundelt lied_titel + bijbehorende lied_vers-dia's tot liedplekken, met
    een naam die zegt waar ze in de dienst staan ('na Gebed', ...).

    - Een titel zonder eigen versdia's, met daarna alleen collecte/mededeling/
      lege dia's en dan weer een titel, is hetzelfde lied (de titel staat er
      twee keer, met de collecte ertussen): één plek met twee titeldia's.
    - Een titel met hetzelfde liednummer direct na de verzen van de vorige plek
      (bv. 'lied 419: 1 (Belijdende leden)' en 'lied 419: 2 (Gemeente)') is het
      vervolg van dat lied: één plek; die extra titel gaat weg.
    - Lege dia's tussen titel en verzen of tussen de verzen (zoals tijdens de
      avondmaalsviering) blijven bij het nieuwe lied op dezelfde manier staan.
    """
    plekken = []
    laatste_kop = None
    laatste_mijlpaal = None
    votum_gezien = False
    open_titel = None          # plek met alleen titel(s) en nog geen verzen
    leeg_sinds = []            # lege dia's sinds de laatste titel/vers van de huidige plek
    for d in dias:
        if "votum" in (d.get("tekst") or "").lower():
            votum_gezien = True
        rol = d["rol"]
        if d.get("mijlpaal"):
            laatste_mijlpaal = d["mijlpaal"]
            if plekken and "_volgende" not in plekken[-1]:
                plekken[-1]["_volgende"] = d["mijlpaal"]
        if d.get("leeg"):
            if plekken and rol == "vast":
                leeg_sinds.append(d["nr"])
            continue
        if rol == "lied_titel":
            nummer = _liednummer(d["tekst"])
            vorige = plekken[-1] if plekken else None
            if open_titel is not None:
                open_titel["titel_dias"].append(d["nr"])
                leeg_sinds = []
                continue
            if vorige and vorige["vers_dias"] and nummer is not None and nummer == vorige.get("nummer") \
                    and vorige.get("_laatst_vers"):
                vorige["weg_titels"].append(d["nr"])
                vorige["titel_dias"].append(d["nr"])
                leeg_sinds = []
                continue
            # het lied vóór votum en groet is de voorzang (uit het psalmrooster)
            voorzang = not plekken and not votum_gezien
            naam = "Voorzang" if voorzang else f"Lied {len(plekken) + 1}"
            if laatste_kop and not voorzang:
                naam += f" (na {laatste_kop})"
            plek = {"naam": naam, "titel_dia": d["nr"], "titel_dias": [d["nr"]], "vers_dias": [],
                    "leeg_dias": [], "leeg_voor_eerste": False, "leeg_tussen": False,
                    "weg_titels": [], "voorbeeld": d["tekst"], "voorzang": voorzang,
                    "nummer": nummer, "_laatst_vers": False, "_mijlpaal_voor": laatste_mijlpaal}
            plekken.append(plek)
            open_titel = plek
            leeg_sinds = []
            continue
        if rol == "lied_vers" and plekken:
            plek = plekken[-1]
            if leeg_sinds:
                plek["leeg_dias"] += leeg_sinds
                if plek["vers_dias"]:
                    plek["leeg_tussen"] = True
                else:
                    plek["leeg_voor_eerste"] = True
            leeg_sinds = []
            plek["vers_dias"].append(d["nr"])
            plek["_laatst_vers"] = True
            open_titel = None
            continue
        if rol in ("collecte", "mededeling") and open_titel is not None:
            continue          # titel - collecte - titel: zelfde lied
        # iets anders: de huidige plek is af
        if plekken:
            plekken[-1]["_laatst_vers"] = False
        if open_titel is not None and rol not in ("collecte", "mededeling"):
            open_titel = None
        leeg_sinds = []
        if d["tekst"] and rol not in ("lied_vers", "bijbeltekst", "mededeling", "collecte",
                                      "catechismus_tekst"):
            laatste_kop = _korte_kop(d)
    vorige_mp = object()
    for i, plek in enumerate(plekken):
        plek.pop("_laatst_vers", None)
        mp_voor, mp_na = plek.pop("_mijlpaal_voor", None), plek.pop("_volgende", None)
        plek["blok"] = mp_voor
        uit_titel = _plek_soort_uit_titel(plek)
        if uit_titel:
            plek["soort"] = uit_titel
        elif mp_voor == vorige_mp and mp_voor is not None:
            # tweede lied in hetzelfde blok (bv. toezingen, daarna het lied vóór de preek)
            plek["soort"] = "voor_preek" if mp_na == "verkondiging" else (
                "slot" if i == len(plekken) - 1 else "overig")
        else:
            plek["soort"] = _plek_soort(plek, mp_voor, mp_na, is_laatste=(i == len(plekken) - 1))
        vorige_mp = mp_voor
        if plek["voorzang"]:
            plek["naam"] = "Voorzang"
        elif LIEDSOORTEN.get(plek["soort"]):
            plek["naam"] = f"Lied {i + 1} ({LIEDSOORTEN[plek['soort']]})"
        else:   # geen bekende soort: 'na <kop van de dia ervoor>'
            plek["naam"] = re.sub(r"^Lied \d+", f"Lied {i + 1}", plek["naam"])
    return plekken


def _plek_soort_uit_titel(plek):
    if plek["voorzang"]:
        return "voorzang"
    titel = (plek.get("voorbeeld") or "").lower()
    if re.match(r"\s*bij\s+(?:de\s+)?voorbereiding", titel):
        return "voorbereiding_tafel"
    if re.match(r"\s*bij\s+de\s+bediening", titel):
        return "bediening"
    if re.match(r"\s*toezingen", titel):
        return "toezingen"
    return None


def _plek_soort(plek, mijlpaal_voor, mijlpaal_na, is_laatste=False):
    """Wat voor liedplek is dit? Uit de titel ('Bij de bediening ...') en de
    mijlpalen ervoor en erna."""
    uit_titel = _plek_soort_uit_titel(plek)
    if uit_titel:
        return uit_titel
    titel = (plek.get("voorbeeld") or "").lower()
    if mijlpaal_na == "verkondiging" and mijlpaal_voor in ("schriftlezing", "catechismus", "gebed", None):
        return "voor_preek"
    return {"votum": "na_votum", "wet": "na_wet", "verkondiging": "na_preek", "afleggen": "belijdende_leden",
            "geloofsbelijdenis": "na_geloofsbelijdenis", "dankgebed": "slot",
            "doop": "toezingen", "bediening": "bediening"}.get(mijlpaal_voor,
                                                                              "slot" if is_laatste else "overig")


def _korte_kop(d):
    kop = {"titel": "begin", "welkom": "welkom", "schriftlezing_titel": "Schriftlezing",
           "kerntekst": "Kerntekst", "verkondiging": "Verkondiging", "doop_namen": "Bediening Heilige Doop",
           "wet": "Wet van God", "geloofsbelijdenis": "Geloofsbelijdenis", "thema": "Preek",
           "catechismus": "Catechismus"}.get(d["rol"])
    if kop:
        return kop
    return re.sub(r"\s+", " ", d.get("kop") or d["tekst"])[:40].strip()


def maak_profiel(dias, *, slug, label, template_file, herken_woorden=None):
    """Het profiel zoals het in data/profiles/<slug>.json komt."""
    return {
        "slug": slug,
        "label": label,
        "kind": "voorbeeld",
        "engine": "rollen",
        "template_file": template_file,
        "herken_woorden": herken_woorden or [],
        "dias": [{"nr": d["nr"], "rol": d["rol"], "tekst": d["tekst"],
                  "leeg": bool(d.get("leeg")), "plaatjes": d.get("plaatjes", 0),
                  "mijlpaal": d.get("mijlpaal")} for d in dias],
        "liedplekken": liedplekken(dias),
    }


def slugify(tekst):
    s = re.sub(r"[^a-z0-9]+", "_", (tekst or "").lower()).strip("_")
    return s or "profiel"


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("gebruik: python template_analyse.py voorbeeld.pptx")
        sys.exit(1)
    resultaat = analyseer(sys.argv[1])
    for d in resultaat:
        print(f"{d['nr']:>3} {d['rol']:<20} {'' if d['zeker'] else '?'} {d['tekst'][:70]}")
    print(json.dumps(liedplekken(resultaat), indent=1, ensure_ascii=False))
