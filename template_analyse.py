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


_LIEDTITEL = re.compile(r"^(?:weerklank\s+|wk\s+)?(?:psalm|ps\.?|gezang|gz\.?|lied|ld)\s+\d{1,3}",
                        re.IGNORECASE)
_DATUM = re.compile(r"\b(?:maandag|dinsdag|woensdag|donderdag|vrijdag|zaterdag)\b|"
                    r"\b\d{1,2}\s+(?:januari|februari|maart|april|mei|juni|juli|augustus|"
                    r"september|oktober|november|december)\b|\b20\d\d\b|aanmelden|programma",
                    re.IGNORECASE)


def _rol_op_tekst(info, thema_tekst):
    t = info["tekst"].lower()
    s = info["samen"]
    if "welkom in deze dienst vanuit" in t:
        return "titel"
    if t.startswith("orde van dienst"):
        return "orde_van_dienst"
    if "voorganger" in t and "organist" in t:
        return "welkom"
    if _LIEDTITEL.match(s) and parse_psalmregel(s):
        return "lied_titel"
    if t.startswith("schriftlezing") or t.startswith("schriftlezingen"):
        return "schriftlezing_titel"
    if t.startswith("kerntekst"):
        return "kerntekst"
    if t.startswith("verkondiging"):
        return "verkondiging"
    if t.startswith("de wet van god") or t == "wet van god" or t.startswith("wetslezing"):
        return "wet"
    if t.startswith("geloofsbelijdenis"):
        return "geloofsbelijdenis"
    if t.startswith("collecte") or "rondgang" in t:
        return "collecte"
    if (t.startswith("bediening heilige doop") or t.startswith("bediening van de heilige doop")) \
            and len([r for r in info["runs"] if r.strip()]) >= 2:
        return "doop_namen"
    if thema_tekst and t and t.replace(" ", "") == thema_tekst.lower().replace(" ", ""):
        return "thema"
    if t.startswith("thema"):
        return "thema"
    return None


def analyseer(pptx_pad):
    """Geeft een lijst dia's (in presentatievolgorde) met een voorgestelde rol
    en een 'zeker'-vlag (False = even nakijken op de beheerpagina)."""
    z = zipfile.ZipFile(pptx_pad)
    volgorde = dia_volgorde(z)
    infos = [_dia_info(z, nr) for nr in volgorde]

    # thema = de laatste tekstrun op de titeldia (zo staat hij er in de sjablonen)
    thema_tekst = None
    for info in infos:
        if "welkom in deze dienst vanuit" in info["tekst"].lower():
            laatste = [r for r in info["runs"] if r.strip()]
            if len(laatste) >= 2:
                thema_tekst = re.sub(r"\s+", " ", laatste[-1]).strip()
            break

    dias = []
    vorige_rol = None
    for info in infos:
        rol = _rol_op_tekst(info, thema_tekst)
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
            elif alleen_tekst and vorige_rol in ("schriftlezing_titel", "bijbeltekst") \
                    and not re.match(r"^(formulier|gebed|zegen|dankgebed)\b", info["tekst"], re.I):
                rol, zeker = "bijbeltekst", True
            elif info["tekst"] and _DATUM.search(info["tekst"]):
                rol, zeker = "mededeling", False
            else:
                rol, zeker = "vast", True
        dias.append({"nr": info["nr"], "rol": rol, "zeker": zeker,
                     "tekst": info["tekst"][:160], "kop": info["samen"][:40].strip(), "plaatjes": info["plaatjes"],
                     "verborgen": info["verborgen"]})
        # lege dia's (zonder tekst en plaatjes) breken een lied niet af en ook
        # geen collectereeks: ze tellen niet als 'vorige'
        if info["tekst"] or info["plaatjes"]:
            vorige_rol = rol
    return dias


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


def liedplekken(dias):
    """Bundelt lied_titel + bijbehorende lied_vers-dia's tot liedplekken, met
    een naam die zegt waar ze in de dienst staan ('na Gebed', ...)."""
    plekken = []
    laatste_kop = None
    votum_gezien = False
    for d in dias:
        if "votum" in (d.get("tekst") or "").lower():
            votum_gezien = True
        if d["rol"] == "lied_titel":
            # het lied vóór votum en groet is de voorzang (uit het psalmrooster)
            voorzang = not plekken and not votum_gezien
            naam = "Voorzang" if voorzang else f"Lied {len(plekken) + 1}"
            if laatste_kop and not voorzang:
                naam += f" (na {laatste_kop})"
            plekken.append({"naam": naam, "titel_dia": d["nr"], "vers_dias": [],
                            "voorbeeld": d["tekst"], "voorzang": voorzang})
        elif d["rol"] == "lied_vers" and plekken:
            plekken[-1]["vers_dias"].append(d["nr"])
        elif d["tekst"] and d["rol"] not in ("lied_vers", "bijbeltekst", "mededeling", "collecte"):
            laatste_kop = _korte_kop(d)
    return plekken


def _korte_kop(d):
    kop = {"titel": "begin", "welkom": "welkom", "schriftlezing_titel": "Schriftlezing",
           "kerntekst": "Kerntekst", "verkondiging": "Verkondiging", "doop_namen": "Bediening Heilige Doop",
           "wet": "Wet van God", "geloofsbelijdenis": "Geloofsbelijdenis", "thema": "Preek"}.get(d["rol"])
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
        "dias": [{"nr": d["nr"], "rol": d["rol"], "tekst": d["tekst"]} for d in dias],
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
