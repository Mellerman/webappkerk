"""
collecte.py
===========
De collectedia's die in ELKE dienst komen (standaard, doop, avondmaal, ...):

  1. de doelen-dia "De collecten in deze dienst zijn bestemd voor:" met
     Eerste/Tweede/Derde Rondgang (ingevuld uit het collecterooster), en
  2. de poster van het Huis van de Kerk (alleen als dat een doel is).

Beide staan in data/assets/collecte_dias.pptx (dia 1 en 2). Andere dia's
nodig (nieuw doel, nieuwe poster)? Vervang dat bestand door een PowerPoint
met dezelfde opbouw: dia 1 met de drie 'Rondgang:'-labels, dia 2 de poster.
"""
import os
import re

ASSET = os.path.join("assets", "collecte_dias.pptx")
POSTER_DOEL = "huis van de kerk"
_RUN = re.compile(r"<a:t>([^<]*)</a:t>")


def asset_pad(data_dir):
    return os.path.join(data_dir, ASSET)


def poster_nodig(doelen):
    """Zonder doelen (geen rooster) weten we het niet: dan de poster wel,
    in 2026 is de 3e rondgang altijd het Huis van de Kerk."""
    if not doelen:
        return True
    return any(POSTER_DOEL in (d or "").lower() for d in doelen)


def _haal_zie_vlg_dia_weg(ws, nr):
    """'(zie vlg dia)' weghalen (kan over meerdere runs verdeeld zijn)."""
    pad = ("ppt/slides", f"slide{nr}.xml")
    xml = ws._read(*pad)
    runs = list(_RUN.finditer(xml))
    teksten = [m.group(1) for m in runs]
    leeg = set()
    for i, t in enumerate(teksten):
        if "(" not in t:
            continue
        samen = ""
        for j in range(i, min(i + 6, len(teksten))):
            samen += teksten[j]
            if ")" in teksten[j]:
                if re.search(r"\(\s*zie\s+vlg\.?\s+dia\s*\)", samen, re.IGNORECASE):
                    leeg.update(range(i, j + 1))
                break
    for i in sorted(leeg, reverse=True):
        m = runs[i]
        rest = re.sub(r"\(\s*zie\s+vlg\.?\s+dia\s*\)", "", m.group(1), flags=re.IGNORECASE) \
            if "(" in m.group(1) and ")" in m.group(1) else ""
        xml = xml[:m.start()] + f"<a:t>{rest}</a:t>" + xml[m.end():]
    ws._write(xml, *pad)


def _vet_uit_layout(ws, nr):
    """In de asset krijgen de 'Rondgang:'-labels hun vette letters van de layout
    (de doelen zelf hebben b="0"). Andere sjablonen hebben die layout niet, dus
    zetten we b="1" op elke run die geen eigen b heeft."""
    pad = ("ppt/slides", f"slide{nr}.xml")
    xml = ws._read(*pad)
    xml = re.sub(r"<a:(rPr|endParaRPr)\b(?![^>]*\sb=)", r'<a:\1 b="1"', xml)
    ws._write(xml, *pad)


def zet_collecte_dias(ws, na_slide, layout, doelen, data_dir, poster_layout=None):
    """Zet de doelen-dia (en zo nodig de poster) direct na dia `na_slide`.
    Geeft de nieuwe dia-nummers terug."""
    bron = asset_pad(data_dir)
    rid, doel_nr = ws.copy_slide_from(bron, 1, ws.get_rid_for_slide(na_slide), layout)
    _vet_uit_layout(ws, doel_nr)
    if doelen:
        ws.fill_rondgang_collecte(doel_nr, doelen)
    nieuw = [doel_nr]
    if poster_nodig(doelen):
        _, poster_nr = ws.copy_slide_from(bron, 2, rid, poster_layout or layout)
        nieuw.append(poster_nr)
    else:
        _haal_zie_vlg_dia_weg(ws, doel_nr)
    return nieuw
