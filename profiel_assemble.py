"""
profiel_assemble.py
===================
Maakt een dienst-PowerPoint uit een geanalyseerde voorbeeldpresentatie
(een profiel uit data/profiles/, zie template_analyse.py), bijvoorbeeld een
doopdienst. Elke dia heeft daar een ROL; deze module vult per rol in wat de
liturgie geeft:

- liedplekken: in documentvolgorde (liturgie['muziekmomenten']); titel
  vervangen, oude versdia's eruit, nieuwe versdia's uit de bibliotheek erin
  (zelfde code als de andere diensten: assemble._vul_muziekmoment);
- titel/welkom/orde van dienst/thema/kerntekst/verkondiging;
- schriftlezingen (titeldia + bijbeltekstdia's, zoals de standaarddienst);
- dopeling(en) op de 'Bediening Heilige Doop'-dia;
- collectedoelen: vóór elke collectereeks komt de Rondgang-dia uit het
  standaardsjabloon, ingevuld met de doelen uit het collecterooster;
- mededelingen uit het voorbeeld worden weggehaald.

De standaarddienst gebruikt deze module NIET (die blijft op template_map.json).
"""
import os
import re

from assemble import (_load_json, _meld, _geldige_tijd, _pas_lezingen_in,
                      _vul_muziekmoment, _vul_schriftlezing)
from bijbeltekst import (STANDAARD_VERTALING, verwijzing_parsen, verwijzing_ophalen,
                         tekst_paginas, regels_naar_xml)
from pptx_surgery import PptxWorkspace
from template_analyse import liedplekken

PLACEHOLDER = "[ Bijbeltekst hier plakken ]"
_RUN = re.compile(r"<a:t>([^<]*)</a:t>")   # zelfde runs als replace_all_text ziet


def _runs(ws, nr):
    from html import unescape
    return [unescape(t) for t in _RUN.findall(ws._read("ppt/slides", f"slide{nr}.xml"))]


def _vorige(volgorde, nr):
    i = volgorde.index(nr)
    return volgorde[i - 1] if i > 0 else None


def namen_tekst(namen):
    namen = [n.strip() for n in namen or [] if n and n.strip()]
    if len(namen) <= 1:
        return "".join(namen)
    return ", ".join(namen[:-1]) + " en " + namen[-1]


def _orde_regels(momenten, n_plekken):
    """Liederen voor de 'Orde van dienst'-tabel: 2 kolommen, in de XML per rij
    (links, rechts, links, rechts, ...), links de eerste helft van de dienst."""
    rijen = (n_plekken + 1) // 2
    links = list(range(0, rijen))
    rechts = list(range(rijen, n_plekken))
    volgorde = []
    for r in range(rijen):
        volgorde.append(links[r])
        if r < len(rechts):
            volgorde.append(rechts[r])
    regels = []
    for i in volgorde:
        regel = momenten[i] if i < len(momenten) else None
        if regel:
            kort = {"Psalm": "Ps", "Lied": "Ld", "Gezang": "Gz"}.get(regel.get("soort"), "Ld")
            if regel.get("bundel") == "Wk":
                kort = "Wk " + kort
            regels += [kort, f"{int(regel['nummer'])}:",
                       ", ".join(str(v) for v in regel.get("verzen", []))]
        else:
            regels += ["", "", ""]
    return regels


def _vul_orde(ws, nr, momenten, n_plekken, lezingen):
    """Kop + liedregels + lezingen. De runs na de liederen worden per alinea
    gevuld (1 lezing per regel), zodat een lezing die in het voorbeeld over
    meerdere runs verdeeld stond niet aan de volgende vast komt te zitten."""
    xml = ws._read("ppt/slides", f"slide{nr}.xml")
    per_alinea = [len(_RUN.findall(p)) for p in re.findall(r"<a:p(?:\s[^>]*)?>.*?</a:p>", xml, re.S)]
    per_alinea = [n for n in per_alinea if n]
    liederen = ["Orde van dienst"] + _orde_regels(momenten, n_plekken)
    # welke alinea's komen ná de liedruns?
    gebruikt, rest_alineas = 0, []
    for n in per_alinea:
        if gebruikt >= len(liederen):
            rest_alineas.append(n)
        gebruikt += n
    rest_runs = sum(per_alinea) - len(liederen)
    if rest_runs < 0:
        raise ValueError(f"de orde van dienst heeft te weinig tekstvakjes voor {n_plekken} liederen")
    lezing_regels = _pas_lezingen_in(lezingen, len(rest_alineas))
    rest = []
    for i, n in enumerate(rest_alineas):
        rest += [lezing_regels[i] if i < len(lezing_regels) else ""] + [""] * (n - 1)
    rest += [""] * (rest_runs - len(rest))
    ws.replace_all_text(nr, liederen + rest[:rest_runs])


def _vul_titel(ws, nr, kerk, aanvangstijd, voorganger, titel_prefix, thema, bevindingen):
    runs = _runs(ws, nr)
    tijd = _geldige_tijd(aanvangstijd)
    if aanvangstijd and not tijd:
        _meld(bevindingen, f"Aanvangstijd '{aanvangstijd}' is geen geldige tijd (HH:MM): weggelaten op de titeldia.")
    nieuw = list(runs)
    kerknaam = "Maranathakerk" if kerk == "MK" else "Grote Kerk"
    thema_index = None
    for i, r in enumerate(runs):
        rl = r.lower()
        if "welkom in deze dienst vanuit" in rl:
            nieuw[i] = f"Welkom in deze dienst vanuit de {kerknaam}"
        elif rl.strip().startswith("aanvang"):
            nieuw[i] = r if tijd else ""
            if re.search(r"\d", r):  # 'Aanvang: 09:00 uur' in één run
                nieuw[i] = f"Aanvang: {tijd[0]}:{tijd[1]} uur" if tijd else ""
        elif re.fullmatch(r"\s*\d{1,2}[:.]\d{2}\s*", r):
            nieuw[i] = f"{tijd[0]}:{tijd[1]}" if tijd else ""
        elif rl.strip() == "uur":
            nieuw[i] = r if tijd else ""
        elif re.fullmatch(r"\s*(ds|prop|dr|drs|prof|kand)\.?\s*", rl):
            nieuw[i] = titel_prefix
            if i + 1 < len(runs):
                nieuw[i + 1] = voorganger
    # het thema is de laatste gevulde run (als die nog niet hierboven gebruikt is)
    gevuld = [i for i, r in enumerate(runs) if r.strip()]
    if gevuld and nieuw[gevuld[-1]] == runs[gevuld[-1]] and len(gevuld) >= 3:
        thema_index = gevuld[-1]
        nieuw[thema_index] = thema or ""
    ws.replace_all_text(nr, nieuw)


def _vul_welkom(ws, nr, voorganger_volledig, organist):
    runs = _runs(ws, nr)
    nieuw = list(runs)
    for i, r in enumerate(runs):
        if r.lower().startswith("voorganger") and i + 1 < len(runs):
            nieuw[i + 1] = voorganger_volledig
        if r.lower().startswith("organist") and i + 1 < len(runs):
            witruimte = re.match(r"\s*", runs[i + 1]).group(0)
            nieuw[i + 1] = witruimte + (organist or "(nog aan te vullen)")
    ws.replace_all_text(nr, nieuw)


def _kerntekst_paginas(verzen):
    """Zo groot mogelijk op één dia: 44 pt, en anders kleiner (tot 28 pt).
    Past het ook dan niet, dan 44 pt over meerdere dia's. Geeft (paginas, sz)."""
    from bijbeltekst import _MAX_BREEDTE
    for sz in (4400, 4000, 3600, 3200, 2800):
        factor = 4400 / sz
        paginas = tekst_paginas(verzen, max_breedte=int(_MAX_BREEDTE * factor),
                                max_regels=int(5 * factor))
        if len(paginas) <= 1:
            return paginas, sz
    return tekst_paginas(verzen, max_regels=5), 4400


def _kerntekst_xml(pagina, sz=4400):
    """Bijbeltekstregels in de opmaak van de kerntekst-dia (wit, Century Gothic)."""
    xml = regels_naar_xml(pagina)
    xml = re.sub(r"<a:rPr([^/>]*)/>",
                 rf'<a:rPr lang="nl-NL" sz="{sz}"\1><a:solidFill><a:prstClr val="white"/></a:solidFill>'
                 r'<a:latin typeface="Century Gothic"/></a:rPr>', xml)
    return xml.replace("<a:p>", '<a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr>')


def _bekende_doelen(data_dir):
    """Alle collectedoelen die in een collecterooster voorkomen."""
    import glob, json
    doelen = set()
    for pad in glob.glob(os.path.join(data_dir, "collecterooster_*.json")):
        with open(pad, encoding="utf-8") as f:
            for regels in json.load(f).values():
                doelen |= {r["doel"].strip().lower() for r in regels if r.get("doel")}
    return doelen


def _alineas(ws, nr):
    from html import unescape
    xml = ws._read("ppt/slides", f"slide{nr}.xml")
    return [unescape("".join(_RUN.findall(p))).strip()
            for p in re.findall(r"<a:p(?:\s[^>]*)?>.*?</a:p>", xml, re.S)]


def _oude_doelen(ws, nr, bekend):
    """Het lijstje collectedoelen van een vorige dienst op een collectedia.
    Herkend aan minstens 2 regels die in het collecterooster voorkomen; het
    lijstje loopt door over de korte regels ervoor (zo telt ook een doel dat
    in het voorbeeld anders gespeld is, zoals 'Leerstoelfonds GB', mee)."""
    alineas = [t for t in _alineas(ws, nr) if t]
    treffers = [i for i, t in enumerate(alineas) if t.lower() in bekend]
    if len(treffers) < 2:
        return []
    eind = treffers[-1]
    begin = eind
    while begin - 1 >= 0 and eind - (begin - 1) < 3 and len(alineas[begin - 1]) <= 40 \
            and not alineas[begin - 1].rstrip().endswith((".", ":", "!", "?")):
        begin -= 1
    return alineas[begin:eind + 1]


def _vervang_doelen(ws, nr, oude, nieuwe):
    # eerst naar unieke merktekens, dan pas naar de nieuwe doelen: zo raakt een
    # nieuw doel dat toevallig ook een oud doel is niet de verkeerde regel
    for k, tekst in enumerate(oude):
        ws.replace_text_pattern(nr, r"^\s*" + re.escape(tekst) + r"\s*$", f"@@DOEL{k}@@")
    for k in range(len(oude)):
        ws.replace_text_pattern(nr, re.escape(f"@@DOEL{k}@@"), nieuwe[k] if k < len(nieuwe) else "")


def assemble_uit_rollen(profiel, liturgie, kerk, output_path, *, organist=None,
                        voorganger_override=None, aanvangstijd=None, collectedoelen=None,
                        data_dir=None, work_dir="/tmp/pptx_werkmap",
                        bijbel_vertaling=STANDAARD_VERTALING, weerklank_afbeeldingen=None,
                        bevindingen=None):
    data_dir = data_dir or os.path.join(os.path.dirname(__file__), "data")
    ws = PptxWorkspace.unpack(os.path.join(data_dir, profiel["template_file"]), work_dir)
    volgorde = ws.slide_order()
    rol_van = {d["nr"]: d["rol"] for d in profiel["dias"]}

    def met_rol(rol):
        return [n for n in volgorde if rol_van.get(n) == rol]

    psalm_index = _load_json(os.path.join(data_dir, "psalm_index.json"))
    gezang_pad = os.path.join(data_dir, "gezang_index.json")
    gezang_index = _load_json(gezang_pad) if os.path.exists(gezang_pad) else None
    render_cache_dir = os.path.join(data_dir, "render_cache")

    # -- liedplekken (in documentvolgorde) ---------------------------------
    plekken = liedplekken(profiel["dias"])
    momenten = list(liturgie.get("muziekmomenten") or [])
    while momenten and not momenten[-1]:
        momenten.pop()
    if len(momenten) > len(plekken):
        over = ", ".join((m or {}).get("ruwe_tekst") or "?" for m in momenten[len(plekken):])
        raise ValueError(f"Deze dienstopbouw ({profiel.get('label')}) heeft {len(plekken)} liedplekken, "
                         f"maar er zijn {len(momenten)} liederen ({over} te veel). "
                         "Laat op het controlescherm een lied weg of voeg het samen.")
    for i, plek in enumerate(plekken):
        parsed = momenten[i] if i < len(momenten) else None
        anker = plek["titel_dia"]
        if plek["vers_dias"]:
            anker = _vorige(volgorde, plek["vers_dias"][0]) or anker
        if not parsed:
            _meld(bevindingen, f"{plek['naam']}: geen lied in de liturgie -- plek weggelaten.")
        _vul_muziekmoment(
            ws, {"titel_dias": [plek["titel_dia"]], "oude_versdias": plek["vers_dias"],
                 "anker_dia": anker},
            parsed, psalm_index, render_cache_dir, gezang_index=gezang_index,
            wk_plaatjes=(weerklank_afbeeldingen or {}).get(str(i)),
            bevindingen=bevindingen, label=(parsed or {}).get("label"))

    # -- titel, welkom, orde van dienst --------------------------------------
    voorganger = voorganger_override or liturgie.get("voorganger") or "(nog aan te vullen)"
    heeft_al_titel = bool(re.match(r'^(ds\.?|prop\.?|dhr\.?|drs\.?|dr\.?|prof\.?|kand\.?)\s',
                                   voorganger, re.IGNORECASE))
    titel_prefix = "" if heeft_al_titel else "Ds. "
    thema = liturgie.get("thema")
    lezingen = [l for l in liturgie.get("schriftlezingen") or [] if l]

    fotos = profiel.get("orgelfoto_per_kerk") or {"GK": "assets/orgel_grotekerk.png",
                                                   "MK": "assets/orgel_maranathakerk.png"}
    for nr in met_rol("titel"):
        _vul_titel(ws, nr, kerk, aanvangstijd, voorganger, titel_prefix, thema, bevindingen)
        foto = os.path.join(data_dir, fotos.get(kerk) or next(iter(fotos.values())))
        if os.path.exists(foto):
            try:
                ws.replace_slide_image(nr, foto)
            except Exception as e:
                _meld(bevindingen, f"Orgelfoto op de titeldia vervangen mislukt: {e}")
    for nr in met_rol("welkom"):
        _vul_welkom(ws, nr, f"{titel_prefix}{voorganger}", organist)
    for nr in met_rol("orde_van_dienst"):
        try:
            _vul_orde(ws, nr, momenten, len(plekken), lezingen)
        except Exception as e:
            _meld(bevindingen, f"Orde van dienst op dia {nr} invullen mislukt: {e}")

    # -- Wet van God / Geloofsbelijdenis --------------------------------------
    is_ochtend = liturgie.get("type_dienst") == "ochtend"
    for nr in met_rol("wet"):
        ws.set_slide_hidden(nr, hidden=not is_ochtend)
    for nr in met_rol("geloofsbelijdenis"):
        ws.set_slide_hidden(nr, hidden=is_ochtend)

    # -- schriftlezingen ---------------------------------------------------------
    oud = met_rol("schriftlezing_titel") + met_rol("bijbeltekst")
    if oud:
        eerste = min(oud, key=volgorde.index)
        anker_nr = _vorige(volgorde, eerste)
        tekstdias = met_rol("bijbeltekst")
        layout = ws.get_slide_layout(tekstdias[0] if tekstdias else eerste)
        placeholder = profiel.get("bijbeltekst_placeholder_tekst") or PLACEHOLDER
        anker_rid = ws.get_rid_for_slide(anker_nr) if anker_nr else None
        if anker_rid:
            for lezing in lezingen:
                try:
                    anker_rid = _vul_schriftlezing(ws, lezing, anker_rid, layout, bijbel_vertaling,
                                                   placeholder, bevindingen=bevindingen)
                except Exception as e:
                    _meld(bevindingen, f"Schriftlezing '{lezing}' kon niet automatisch gevuld worden ({e}).")
        ws.remove_slides(oud)
        if not lezingen:
            _meld(bevindingen, "Geen schriftlezing in de liturgie: de lezingdia's zijn weggelaten.")
    elif lezingen:
        _meld(bevindingen, "Deze dienstopbouw heeft geen schriftlezingdia: lezingen staan alleen in de orde van dienst.")

    # -- kerntekst, verkondiging, thema --------------------------------------------
    kerntekst = liturgie.get("kerntekst")
    for nr in met_rol("verkondiging"):
        try:
            ws.set_title_text(nr, f"{kerntekst} " if kerntekst else "", run_index=1)
        except Exception as e:
            _meld(bevindingen, f"Verkondiging-dia {nr} invullen mislukt: {e}")
    for nr in met_rol("kerntekst"):
        if not kerntekst:
            ws.set_slide_hidden(nr, hidden=True)
            continue
        try:
            ws.set_title_text(nr, f"{kerntekst} ", run_index=1)
            verw = verwijzing_parsen(kerntekst)
            verzen = verwijzing_ophalen(bijbel_vertaling, verw, met_delen=True) if verw else None
            paginas, sz = _kerntekst_paginas(verzen) if verzen else ([], 4400)
            if paginas:
                ws.replace_shape_paragraphs(nr, 1, _kerntekst_xml(paginas[0], sz))
                if len(paginas) > 1:
                    rid = ws.get_rid_for_slide(nr)
                    layout = ws.get_slide_layout((met_rol("bijbeltekst") or [nr])[0])
                    for pagina in paginas[1:]:
                        rid = ws.add_bijbeltekstdia_after(rid, regels_naar_xml(pagina), layout)
                    _meld(bevindingen, f"Kerntekst '{kerntekst}' past niet op één dia: "
                          f"{len(paginas) - 1} extra tekstdia('s) erachter gezet.")
            else:
                ws.replace_shape_paragraphs(nr, 1, _kerntekst_xml([[("n", PLACEHOLDER)]]))
                _meld(bevindingen, f"Kerntekst '{kerntekst}' kon niet automatisch gevuld worden: "
                      "placeholder op de kerntekst-dia.")
        except Exception as e:
            _meld(bevindingen, f"Kerntekst-dia {nr} invullen mislukt: {e}")
    for nr in met_rol("thema"):
        if thema:
            n_runs = len(_runs(ws, nr))
            ws.replace_all_text(nr, [thema] + [""] * max(0, n_runs - 1))
            ws.set_slide_hidden(nr, hidden=False)
        else:
            ws.set_slide_hidden(nr, hidden=True)

    # -- dopeling(en) ------------------------------------------------------------------
    namen = namen_tekst(liturgie.get("dopelingen") or [])
    for nr in met_rol("doop_namen"):
        runs = _runs(ws, nr)
        titel = next((i for i, r in enumerate(runs) if "doop" in r.lower()), 0)
        na_titel = list(range(titel + 1, len(runs)))
        # de namenregel: de eerste lege regel onder de titel (zo staat hij in het
        # doopvoorbeeld klaar); anders de laatste gevulde run
        doel = next((i for i in na_titel if not runs[i].strip()), None)
        if doel is None:
            gevuld = [i for i in na_titel if runs[i].strip()]
            doel = gevuld[-1] if gevuld else None
        if doel is not None:
            for i in na_titel:
                runs[i] = ""          # oude naam (ook in een onzichtbaar vakje) weg
            runs[doel] = namen
            ws.replace_all_text(nr, runs)
        if not namen:
            _meld(bevindingen, "Geen naam van de dopeling(en) ingevuld: de doopdia heeft nu alleen de titel.")

    # -- collectedoelen ---------------------------------------------------------------
    # Staan er in een collectereeks al doelen van een vorige dienst (regels die
    # in het collecterooster voorkomen), dan worden die vervangen. Heeft de reeks
    # geen eigen lijstje, dan komt de Rondgang-dia uit het standaardsjabloon ervoor.
    groepen, vorige = [], None
    for nr in volgorde:
        if rol_van.get(nr) == "collecte":
            if vorige is not None and volgorde.index(nr) == volgorde.index(vorige) + 1:
                groepen[-1].append(nr)
            else:
                groepen.append([nr])
            vorige = nr
    bekend = _bekende_doelen(data_dir)
    for groep in groepen:
        oude = {nr: _oude_doelen(ws, nr, bekend) for nr in groep}
        heeft_lijst = any(oude.values())
        if not collectedoelen:
            if heeft_lijst:
                _meld(bevindingen, f"Geen collectedoelen voor deze datum: op dia {groep[0]} staan nog de "
                      "doelen uit het voorbeeld. Pas die zelf aan.")
            continue
        try:
            if heeft_lijst:
                for nr, teksten in oude.items():
                    if teksten:
                        _vervang_doelen(ws, nr, teksten, collectedoelen)
                continue
            std_map = _load_json(os.path.join(data_dir, "template_map.json"))
            voor = _vorige(volgorde, groep[0])
            if not voor:
                continue
            _, nieuw_nr = ws.copy_slide_from(os.path.join(data_dir, std_map["template_file"]),
                                             std_map["collecte_doel_dias"][0],
                                             ws.get_rid_for_slide(voor), ws.get_slide_layout(groep[0]))
            ws.fill_rondgang_collecte(nieuw_nr, collectedoelen)
        except Exception as e:
            _meld(bevindingen, f"Collectedoelen bij dia {groep[0]} invullen mislukt: {e}")

    # -- mededelingen uit het voorbeeld weg -------------------------------------
    mededelingen = met_rol("mededeling")
    if mededelingen:
        ws.remove_slides(mededelingen)

    ws.repack(output_path)
    return output_path
