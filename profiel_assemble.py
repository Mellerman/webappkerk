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

from assemble import (_load_json, _meld, _geldige_tijd, _pas_lezingen_in, _sectie_titel,
                      _verse_image_paths, _vul_muziekmoment, _vul_schriftlezing)
from bijbeltekst import (STANDAARD_VERTALING, verwijzing_parsen, verwijzing_ophalen,
                         tekst_paginas, regels_naar_xml)
from pptx_surgery import PptxWorkspace
from template_analyse import liedplekken, liedverwijzing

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


def _orde_lied(regel):
    if not regel:
        return ["", "", ""]
    kort = {"Psalm": "Ps", "Lied": "Ld", "Gezang": "Gz"}.get(regel.get("soort"), "Ld")
    if regel.get("bundel") == "Wk":
        kort = "Wk " + kort
    return [kort, f"{int(regel['nummer'])}:", ", ".join(str(v) for v in regel.get("verzen", []))]


def _zet_cel(tc, tekst):
    """Tekst in een tabelcel: in de eerste run (andere runs leeg); een lege cel
    krijgt een run met de opmaak van zijn endParaRPr."""
    from xml.sax.saxutils import escape
    runs = list(re.finditer(r"<a:r>.*?</a:r>", tc, re.S))
    if runs:
        teller = iter(range(10 ** 6))
        return re.sub(r"<a:t>[^<]*</a:t>",
                      lambda m: f"<a:t>{escape(tekst) if next(teller) == 0 else ''}</a:t>", tc)
    if not tekst:
        return tc
    end = re.search(r"<a:endParaRPr\b([^>]*?)(/>|>.*?</a:endParaRPr>)", tc, re.S)
    rpr = ""
    if end:
        rpr = (f"<a:rPr{end.group(1)}/>" if end.group(2) == "/>"
               else f"<a:rPr{end.group(1)}>{end.group(2)[1:-len('</a:endParaRPr>')]}</a:rPr>")
        return tc[:end.start()] + f"<a:r>{rpr}<a:t>{escape(tekst)}</a:t></a:r>" + tc[end.start():]
    return tc.replace("</a:p>", f"<a:r><a:t>{escape(tekst)}</a:t></a:r></a:p>", 1)


def _vul_orde_tabel(ws, nr, momenten, n_plekken, lezingen, bevindingen=None, weg_eerst=()):
    """Orde van dienst als tabel: per rij liedgroepen van 3 cellen (soort, nummer,
    verzen), gescheiden door lege kolommen; eerst de linkerkolom van boven naar
    beneden, dan de rechter. Lezingen in het losse tekstvak eronder."""
    path = ("ppt/slides", f"slide{nr}.xml")
    xml = ws._read(*path)
    tbl = re.search(r"<a:tbl>.*?</a:tbl>", xml, re.S)
    rijen = re.findall(r"<a:tr\b.*?</a:tr>", tbl.group(0), re.S)
    cellen = [re.findall(r"<a:tc\b.*?</a:tc>", r, re.S) for r in rijen]
    gevuld = {i for rij in cellen for i, c in enumerate(rij) if re.search(r"<a:t>[^<]*\S", c)}
    groepen, huidig = [], []
    for i in range(max(len(r) for r in cellen)):
        if i in gevuld:
            huidig.append(i)
        elif huidig:
            groepen.append(huidig); huidig = []
    if huidig:
        groepen.append(huidig)
    # weggelaten plekken (bv. geen voorzang) geven geen lege regel in de orde
    momenten = [m for m in momenten[:n_plekken] if m]
    n_plekken = len(momenten)
    # alleen rijen die in het voorbeeld gevuld waren; liederen evenwichtig over de kolommen
    bruikbaar = [r for r, rij in enumerate(cellen) if any(re.search(r"<a:t>[^<]*\S", c) for c in rij)]
    per_kolom = -(-n_plekken // len(groepen)) if groepen else 0
    if per_kolom > len(bruikbaar):
        per_kolom = len(rijen)
        bruikbaar = list(range(len(rijen)))
    if per_kolom * len(groepen) < n_plekken:
        past = per_kolom * len(groepen)
        # eerst extra liederen weglaten, daarna de laatste
        te_veel = len(momenten) - past
        weg = list(weg_eerst)[:te_veel]
        weg += [k for k in range(len(momenten) - 1, -1, -1) if k not in weg][:te_veel - len(weg)]
        _meld(bevindingen, f"De orde van dienst heeft plek voor {past} liederen; "
              f"{', '.join(_sectie_titel(momenten[k]) for k in sorted(weg))} staat er niet op.")
        momenten = [m for k, m in enumerate(momenten) if k not in weg]
        n_plekken = past
    toewijzing = {}
    for k in range(n_plekken):
        g, r = divmod(k, per_kolom)
        toewijzing[(bruikbaar[r], g)] = momenten[k] if k < len(momenten) else None
    nieuw = [list(r) for r in cellen]
    for r in range(len(rijen)):
        for gi, g in enumerate(groepen):
            teksten = _orde_lied(toewijzing.get((r, gi)))
            teksten = ((teksten + [""] * len(g))[:len(g)] if len(g) >= 3
                       else [" ".join(teksten).strip()] + [""] * (len(g) - 1))
            for i, t in zip(g, teksten):
                if i < len(nieuw[r]):
                    nieuw[r][i] = _zet_cel(nieuw[r][i], t)
    # opnieuw opbouwen op positie (identieke cellen mogen niet verwisseld worden)
    tbl_xml = tbl.group(0)
    stukken, pos = [], 0
    for r, rij_m in enumerate(re.finditer(r"<a:tr\b.*?</a:tr>", tbl_xml, re.S)):
        rij, rpos, rij_stukken = rij_m.group(0), 0, []
        for c, cel_m in enumerate(re.finditer(r"<a:tc\b.*?</a:tc>", rij, re.S)):
            rij_stukken += [rij[rpos:cel_m.start()], nieuw[r][c]]
            rpos = cel_m.end()
        rij_stukken.append(rij[rpos:])
        stukken += [tbl_xml[pos:rij_m.start()], "".join(rij_stukken)]
        pos = rij_m.end()
    stukken.append(tbl_xml[pos:])
    tbl_xml = "".join(stukken)
    ws._write(xml[:tbl.start()] + tbl_xml + xml[tbl.end():], *path)
    # lezingen: alle gevulde alinea's buiten de kop 'Orde van dienst'
    al = [(v, a) for v, a, t in ws.alineas(nr) if t.strip() and not t.strip().lower().startswith("orde van dienst")]
    regels = _pas_lezingen_in(lezingen, len(al))
    plek = {va: (regels[i] if i < len(regels) else "") for i, va in enumerate(al)}
    ws.herschrijf_alineas(nr, lambda v, a, t: plek.get((v, a)))


def _vul_orde(ws, nr, momenten, n_plekken, lezingen, bevindingen=None, weg_eerst=()):
    """Kop + liedregels + lezingen. De runs na de liederen worden per alinea
    gevuld (1 lezing per regel), zodat een lezing die in het voorbeeld over
    meerdere runs verdeeld stond niet aan de volgende vast komt te zitten."""
    xml = ws._read("ppt/slides", f"slide{nr}.xml")
    lezingen = [re.sub(r"(?i)heidelbergse\s+catechismus", "HC", l) for l in lezingen]
    if "<a:tbl>" in xml:
        return _vul_orde_tabel(ws, nr, momenten, n_plekken, lezingen, bevindingen, weg_eerst)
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


_TITEL_WOORD = r"(?:ds|prop|dr|drs|prof|kand|dhr)\.?"
_VOORGANGER = re.compile(rf"(?<![\w]){_TITEL_WOORD}\s+\S.*$", re.IGNORECASE)
_TIJD = re.compile(r"\d{1,2}\s*[:.]\s*\d{2}")


def _titel_soort(tekst):
    t = tekst.strip().lower()
    if "welkom" in t or t.startswith("vanuit"):
        return "welkom"
    if "aanvang" in t or _TIJD.fullmatch(t.replace("uur", "").strip()) or t == "uur":
        return "tijd"
    if _VOORGANGER.search(tekst) or re.fullmatch(_TITEL_WOORD, t):
        return "voorganger"
    return None


def _vul_titel(ws, nr, kerk, aanvangstijd, voorganger, titel_prefix, thema, bevindingen):
    """Titeldia per alinea: kerk, aanvangstijd en voorganger vervangen waar ze
    staan (in één stukje tekst of verdeeld over losse stukjes); het tekstvak met
    alleen andere tekst is het thema."""
    tijd = _geldige_tijd(aanvangstijd)
    if aanvangstijd and not tijd:
        _meld(bevindingen, f"Aanvangstijd '{aanvangstijd}' is geen geldige tijd (HH:MM): weggelaten op de titeldia.")
    kerknaam = "Maranathakerk" if kerk == "MK" else "Grote Kerk"
    vak_soorten = {}
    for v, _a, t in ws.alineas(nr):
        if t.strip():
            vak_soorten.setdefault(v, set()).add(_titel_soort(t))
    thema_vakken = {v for v, soorten in vak_soorten.items() if soorten == {None}}
    staat = {"thema_gezet": set(), "naam_volgt": False}

    def fn(v, a, t):
        if not t.strip():
            return None
        if v in thema_vakken:
            if v in staat["thema_gezet"]:
                return ""
            staat["thema_gezet"].add(v)
            return thema or ""
        if staat["naam_volgt"]:          # 'Ds.' stond los, de naam in de volgende alinea
            staat["naam_volgt"] = False
            return ""
        nieuw = re.sub(r"vanuit de .*$", f"vanuit de {kerknaam}", t, flags=re.IGNORECASE)
        if _titel_soort(t) == "tijd":
            if tijd:
                nieuw = _TIJD.sub(f"{tijd[0]}:{tijd[1]}", nieuw)
            else:
                nieuw = re.sub(r"aanvang:?\s*", "", nieuw, flags=re.IGNORECASE)
                nieuw = re.sub(r"\s*\d{1,2}\s*[:.]\s*\d{2}\s*(uur)?", "", nieuw)
                nieuw = re.sub(r"^\s*uur\s*$", "", nieuw)
        if re.fullmatch(_TITEL_WOORD, nieuw.strip(), re.IGNORECASE):
            staat["naam_volgt"] = True
            return f"{titel_prefix}{voorganger}"
        nieuw = _VOORGANGER.sub(f"{titel_prefix}{voorganger}", nieuw)
        return nieuw
    ws.herschrijf_alineas(nr, fn)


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


def _vervang_doellijst(ws, nr, bekend, doelen):
    """Vervangt het lijstje collectedoelen van een vorige dienst (te herkennen
    aan een regel die in het collecterooster voorkomt) door de nieuwe doelen,
    één regel per doel in de opmaak van die regel. Labels in het oude lijstje
    ('Avondmaalscollecte', 'Rondgang') gaan mee weg: de doelen uit het rooster
    zeggen het zelf al. Geeft True als er een lijstje was."""
    alineas = ws.alineas(nr)
    for vak in sorted({v for v, _, _ in alineas}):
        regels = [(a, t.strip()) for v, a, t in alineas if v == vak]
        treffers = [a for a, t in regels if t and t.lower() in bekend]
        if not treffers:
            continue
        begin = regels[0][0]
        for a, t in regels:
            if a < treffers[0] and t and (len(t) > 40 or t.endswith((".", ":", "!", "?"))):
                begin = a + 1
        if doelen:
            ws.replace_paragraphs_from(nr, vak, begin, list(doelen), treffers[0])
        return True
    return False


def _vervang_liedtitel(ws, nr, nieuwe_titel):
    """Zet de nieuwe liedtitel op een titeldia. Tekst ervóór ('Bij de bediening',
    'Kerkenraad zingt') blijft staan; een losse regel 'Weerklank' en wat er ná de
    oude titel in hetzelfde tekstvak staat (de naam van het oude lied,
    '(Gemeente)') gaan weg."""
    staat = {"vak": None}

    def fn(v, a, t):
        if staat["vak"] is not None:
            return "" if v == staat["vak"] and t.strip() else None
        if re.fullmatch(r"\s*(weerklank|wk)\s*", t, re.IGNORECASE):
            return ""
        gevonden = liedverwijzing(t)
        if gevonden:
            staat["vak"] = v
            return t[:gevonden[0]] + nieuwe_titel
        return None
    ws.herschrijf_alineas(nr, fn)
    return staat["vak"] is not None


def _verse_verzen(index, render_cache_dir, parsed, bevindingen, titel):
    """Per vers de dia-afbeeldingen: [[pad, ...], ...] (herhaalde verzen dubbel)."""
    herhaal = parsed.get("herhaal", [])
    uit = []
    for vers in parsed.get("verzen", []):
        for _ in range(2 if vers in herhaal else 1):
            try:
                uit.append(_verse_image_paths(index, render_cache_dir, parsed["nummer"], [vers],
                                              soort=parsed.get("soort", "Psalm")))
            except (ValueError, FileNotFoundError) as e:
                _meld(bevindingen, f"{titel}: {e}; vers overgeslagen.")
    return uit


def _rpr_met(rpr, sz=None, superscript=False):
    """Kopie van een <a:rPr> met een andere grootte / als versnummer."""
    kop = re.match(r"<a:rPr\b[^>]*?/?>", rpr).group(0)
    rest = rpr[len(kop):]
    zelfsluitend = kop.endswith("/>")
    kop = kop[:-2] if zelfsluitend else kop[:-1]
    for attr, waarde in (("sz", str(sz) if sz else None),
                         ("baseline", "30000" if superscript else "0"),
                         ("b", "0" if superscript else None),
                         ("i", "1" if superscript else None)):
        if waarde is None:
            continue
        if re.search(rf'\s{attr}="[^"]*"', kop):
            kop = re.sub(rf'\s{attr}="[^"]*"', f' {attr}="{waarde}"', kop)
        else:
            kop += f' {attr}="{waarde}"'
    return kop + ("/>" if zelfsluitend else ">") + rest


def _vul_kerntekst_standaard(ws, nr, kerntekst, verzen, bevindingen):
    """Kerntekst-dia zoals in het standaardsjabloon: kop 'Kerntekst' met de tekst
    eronder in hetzelfde tekstvak, de verwijzing in een eigen tekstvak."""
    from xml.sax.saxutils import escape
    import math
    al = ws.alineas(nr)
    kop_v, kop_a = next((v, a) for v, a, t in al if t.strip().lower().startswith("kerntekst"))
    # verwijzing: in het andere (korte) tekstvak
    andere = [v for v in sorted({v for v, _, _ in al}) if v != kop_v]
    for v in andere:
        gezet = {"klaar": False}

        def fn(vv, a, t, v=v, gezet=gezet):
            if vv != v or not t.strip():
                return None
            if gezet["klaar"]:
                return ""
            gezet["klaar"] = True
            return kerntekst
        ws.herschrijf_alineas(nr, fn)
    # tekst: de eerste gevulde alinea onder de kop (of de alinea direct eronder)
    na_kop = [(a, t) for v, a, t in al if v == kop_v and a > kop_a]
    gevuld = [a for a, t in na_kop if len(t.strip()) > 2]   # oude tekst, soms 1 alinea per vers
    body = gevuld[0] if gevuld else None
    oude_lengte = sum(len(t) for a, t in na_kop if a in gevuld)
    if body is None:
        body = na_kop[0][0] if na_kop else None
        gevuld = [body] if body is not None else []
    path = ("ppt/slides", f"slide{nr}.xml")
    xml = ws._read(*path)
    vakken = [m for m in ws._SP.finditer(xml) if "<p:txBody>" in m.group(0)]
    vak = vakken[kop_v]
    alineas = list(ws._ALINEA.finditer(vak.group(0)))
    sjabloon = alineas[body if body is not None else kop_a].group(0)
    ppr = re.match(r"<a:p(?:\s[^>]*)?>\s*(<a:pPr\b[^>]*/>|<a:pPr\b.*?</a:pPr>)?", sjabloon, re.S).group(1) or ""
    # opmaak van de langste run (niet die van een versnummer in superscript)
    runs = re.findall(r"<a:r>\s*(<a:rPr\b[^>]*/>|<a:rPr\b[^>]*>.*?</a:rPr>)\s*<a:t>([^<]*)</a:t>", sjabloon, re.S)
    rpr = max(runs, key=lambda r: len(r[1]))[0] if runs else None
    if not rpr:   # lege alinea: neem de opmaak van zijn endParaRPr (kleur, letter)
        end = re.search(r"<a:endParaRPr\b[^>]*/>|<a:endParaRPr\b[^>]*>.*?</a:endParaRPr>", sjabloon, re.S)
        rpr = (end.group(0).replace("<a:endParaRPr", "<a:rPr").replace("</a:endParaRPr>", "</a:rPr>")
               if end else '<a:rPr lang="nl-NL"/>')
    basis = int(re.search(r'sz="(\d+)"', rpr).group(1)) if re.search(r'sz="(\d+)"', rpr) else 2800
    if body is None or not oude_lengte:
        basis, oude_lengte = 2800, 400   # geen voorbeeldtekst: standaard 28 pt
    if verzen:
        stukken = []
        for hfdst in sorted(verzen, key=int):
            for versnr in sorted(verzen[hfdst], key=lambda k: (int(re.match(r"\d+", k).group(0)), k)):
                stukken.append((versnr, " " + verzen[hfdst][versnr].strip() + " "))
    else:
        stukken = [("", PLACEHOLDER)]
        _meld(bevindingen, f"Kerntekst '{kerntekst}' kon niet automatisch gevuld worden: placeholder op de dia.")
    lengte = sum(len(a) + len(b) for a, b in stukken)
    sz = basis if lengte <= oude_lengte else int(basis * math.sqrt(oude_lengte / lengte) / 100) * 100
    sz = max(sz, 1800)
    if sz == 1800 and lengte > oude_lengte * (basis / 1800) ** 2:
        _meld(bevindingen, f"Kerntekst '{kerntekst}' is lang: op 18 pt gezet; kijk of hij op de dia past.")
    runs = "".join((f"<a:r>{_rpr_met(rpr, sz, True)}<a:t>{escape(n)}</a:t></a:r>" if n else "")
                   + f"<a:r>{_rpr_met(rpr, sz)}<a:t>{escape(t)}</a:t></a:r>" for n, t in stukken)
    nieuwe = f"<a:p>{ppr}{runs}</a:p>"
    vak_xml = vak.group(0)
    if body is not None:
        for a in reversed(gevuld):
            m = alineas[a]
            vak_xml = vak_xml[:m.start()] + (nieuwe if a == body else "") + vak_xml[m.end():]
    else:
        m = alineas[kop_a]
        vak_xml = vak_xml[:m.end()] + nieuwe + vak_xml[m.end():]
    ws._write(xml[:vak.start()] + vak_xml + xml[vak.end():], *path)


def _tekstdia(ws, nrs):
    """De bijbeltekstdia waarvan de opmaak bruikbaar is voor nieuwe tekstdia's:
    liefst een met een ctrTitle-plaatshouder (de tekstpagina's), niet de
    verwijzingsdia die soms op een eigen 'Schriftlezing'-opmaak staat."""
    for nr in nrs:
        if 'type="ctrTitle"' in ws._read("ppt/slides", f"slide{nr}.xml"):
            return nr
    return nrs[0] if nrs else None


def _vul_verkondiging(ws, nr, tekst):
    """Kop ('Verkondiging'/'Preek') blijft; de verwijzing(en) eronder worden de kerntekst."""
    al = ws.alineas(nr)
    kop = next(((v, a) for v, a, t in al
                if re.match(r"\s*(verkondiging|preek)\b", t, re.IGNORECASE)), None)
    staat = {"klaar": False}

    def fn(v, a, t):
        if not t.strip() or (kop and (v, a) == kop):
            return None
        if kop and v == kop[0] and a < kop[1]:
            return None
        if staat["klaar"]:
            return ""
        staat["klaar"] = True
        return tekst
    ws.herschrijf_alineas(nr, fn)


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
    rijen = liedrijen_van(liturgie, plekken)
    momenten = [None] * len(plekken)
    for r in rijen:
        if r.get("plek") is not None and 0 <= r["plek"] < len(plekken):
            momenten[r["plek"]] = r.get("moment")
    template_pad = os.path.join(data_dir, profiel["template_file"])
    for i, plek in enumerate(plekken):
        parsed = momenten[i] if i < len(momenten) else None
        titels = plek.get("titel_dias") or [plek["titel_dia"]]
        weg = plek.get("weg_titels") or []
        leeg = plek.get("leeg_dias") or []
        verzen_oud = plek["vers_dias"]
        if not parsed:
            _meld(bevindingen, f"{plek['naam']}: geen lied in de liturgie -- plek weggelaten.")
            ws.remove_slides(titels + verzen_oud + leeg)
            continue
        titel = _sectie_titel(parsed)
        if parsed.get("label") == "Gebed des Heeren":
            titel = "Gezang 5, Gebed des Heeren"
        for t in titels:
            if t in weg:
                continue
            if not _vervang_liedtitel(ws, t, titel):
                _meld(bevindingen, f"{plek['naam']}: geen liedtitel gevonden op dia {t}; "
                      "zet de titel zelf goed.")
        # de nieuwe verzen komen waar de oude begonnen (na de titel, of na een
        # collecte die tussen titel en verzen staat)
        anker = [t for t in titels if t not in weg][-1]
        if verzen_oud:
            kandidaat = _vorige(volgorde, verzen_oud[0])
            while kandidaat in leeg or kandidaat in weg:
                kandidaat = _vorige(volgorde, kandidaat)
            if kandidaat:
                anker = kandidaat
        met_lege = parsed.get("bundel") != "Wk" and leeg and (plek.get("leeg_voor_eerste") or plek.get("leeg_tussen"))
        if met_lege:
            index = gezang_index if parsed.get("soort") == "Gezang" else psalm_index
            ws.remove_slides(verzen_oud + leeg + weg)
            per_vers = _verse_verzen(index, render_cache_dir, parsed, bevindingen, titel) if index else []
            rid = ws.get_rid_for_slide(anker)
            layout_leeg = ws.get_slide_layout(leeg[0]) if os.path.exists(
                ws._p("ppt/slides/_rels", f"slide{leeg[0]}.xml.rels")) else None
            for k, paden in enumerate(per_vers):
                if (k == 0 and plek.get("leeg_voor_eerste")) or (k > 0 and plek.get("leeg_tussen")):
                    rid, _ = ws.copy_slide_from(template_pad, leeg[0], rid, layout_leeg or "slideLayout7.xml")
                for pad in paden:
                    rid = ws.add_picture_slide_after(rid, pad)
            continue
        _vul_muziekmoment(
            ws, {"titel_dias": [], "oude_versdias": verzen_oud, "anker_dia": anker},
            parsed, psalm_index, render_cache_dir, gezang_index=gezang_index,
            wk_plaatjes=(weerklank_afbeeldingen or {}).get(str(i)),
            bevindingen=bevindingen, label=parsed.get("label"))
        if leeg or weg:
            ws.remove_slides(leeg + weg)

    # -- extra liederen (geen passende liedplek in het voorbeeld) -------------
    extra_dias = _zet_extra_liederen(ws, profiel, plekken, rijen, volgorde, template_pad,
                                     psalm_index, gezang_index, render_cache_dir,
                                     weerklank_afbeeldingen, bevindingen)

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
            orde = [r["moment"] for r in rijen if r.get("moment")]
            weg_eerst = [k for k, r in enumerate(r for r in rijen if r.get("moment")) if r.get("plek") is None]
            _vul_orde(ws, nr, orde, len(orde), lezingen, bevindingen=bevindingen, weg_eerst=weg_eerst)
        except Exception as e:
            _meld(bevindingen, f"Orde van dienst op dia {nr} invullen mislukt: {e}")

    # -- Wet van God / Geloofsbelijdenis --------------------------------------
    is_ochtend = liturgie.get("type_dienst") == "ochtend"
    if any(r.get("soort") == "na_wet" for r in rijen if r.get("moment")):
        is_ochtend = True     # de liturgie noemt de lezing van de wet ('Na lezing wet: ...')
    for nr in met_rol("wet"):
        ws.set_slide_hidden(nr, hidden=not is_ochtend)
    for nr in met_rol("geloofsbelijdenis"):
        ws.set_slide_hidden(nr, hidden=is_ochtend)

    # -- Heidelbergse Catechismus -------------------------------------------------
    cat_dias, cat_tekst = met_rol("catechismus"), met_rol("catechismus_tekst")
    cat_refs = [l for l in lezingen if re.search(r"catechismus|\bHC\b", l, re.IGNORECASE)]
    if cat_dias:
        lezingen_dias = [l for l in lezingen if l not in cat_refs]
        nieuw = re.search(r"zondag\s*(\d+)", cat_refs[0], re.IGNORECASE) if cat_refs else None
        if nieuw:
            oud_tekst = " ".join(t for _, _, t in ws.alineas(cat_dias[0]))
            oud_m = re.search(r"zondag\s*(\d+)", oud_tekst, re.IGNORECASE)
            for nr in cat_dias:
                ws.herschrijf_alineas(nr, lambda v, a, t: re.sub(
                    r"(zondag\s*)\d+", rf"\g<1>{nieuw.group(1)}", t, flags=re.IGNORECASE))
            if cat_tekst and (not oud_m or oud_m.group(1) != nieuw.group(1)):
                ws.remove_slides(cat_tekst)
                _meld(bevindingen, f"Catechismus Zondag {nieuw.group(1)}: de vragen en antwoorden uit het "
                      f"voorbeeld (Zondag {oud_m.group(1) if oud_m else '?'}) zijn weggehaald. "
                      "Plak de tekst van deze zondag zelf achter de catechismusdia.")
        else:
            ws.remove_slides(cat_dias + cat_tekst)
            if cat_refs:
                _meld(bevindingen, f"'{cat_refs[0]}': geen zondagnummer gevonden; catechismusdia's weggelaten.")
    else:
        lezingen_dias = lezingen

    # -- schriftlezingen ---------------------------------------------------------
    oud = met_rol("schriftlezing_titel") + met_rol("bijbeltekst")
    if oud:
        eerste = min(oud, key=volgorde.index)
        anker_nr = _vorige(volgorde, eerste)
        tekstdias = met_rol("bijbeltekst")
        layout = ws.get_slide_layout(_tekstdia(ws, tekstdias) or eerste)
        placeholder = profiel.get("bijbeltekst_placeholder_tekst") or PLACEHOLDER
        anker_rid = ws.get_rid_for_slide(anker_nr) if anker_nr else None
        if anker_rid:
            for lezing in lezingen_dias:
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
            _vul_verkondiging(ws, nr, f"{kerntekst} " if kerntekst else "")
        except Exception as e:
            _meld(bevindingen, f"Verkondiging-dia {nr} invullen mislukt: {e}")
    for nr in met_rol("kerntekst"):
        if not kerntekst:
            ws.set_slide_hidden(nr, hidden=True)
            continue
        try:
            ws.set_slide_hidden(nr, hidden=False)
            verw = verwijzing_parsen(kerntekst)
            verzen = verwijzing_ophalen(bijbel_vertaling, verw, met_delen=True) if verw else None
            al = ws.alineas(nr)
            kop = next(((v, t) for v, a, t in al if t.strip().lower().startswith("kerntekst")), None)
            per_vak = {}
            for v, a, t in al:
                per_vak[v] = per_vak.get(v, 0) + len(t.strip())
            lang_elders = kop and any(n > 40 for v, n in per_vak.items() if v != kop[0])
            if not (kop and kop[1].strip().lower() != "kerntekst" and lang_elders):
                _vul_kerntekst_standaard(ws, nr, kerntekst, verzen, bevindingen)
                continue
            # stijl van het doopvoorbeeld: 'Kerntekst <verwijzing>' als kop, tekst in een eigen vak
            ws.set_title_text(nr, f"{kerntekst} ", run_index=1)
            paginas, sz = _kerntekst_paginas(verzen) if verzen else ([], 4400)
            if paginas:
                ws.replace_shape_paragraphs(nr, 1, _kerntekst_xml(paginas[0], sz))
                if len(paginas) > 1:
                    rid = ws.get_rid_for_slide(nr)
                    layout = ws.get_slide_layout(_tekstdia(ws, met_rol("bijbeltekst")) or nr)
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
    leeg_nrs = {d["nr"] for d in profiel["dias"] if d.get("leeg")}
    rij = [n for n in volgorde if rol_van.get(n) != "mededeling" and n not in leeg_nrs]
    groepen = []
    for k, nr in enumerate(rij):
        if rol_van.get(nr) != "collecte":
            continue
        if k > 0 and rol_van.get(rij[k - 1]) == "collecte":
            groepen[-1].append(nr)
        else:
            groepen.append([nr])
    bekend = _bekende_doelen(data_dir)
    for groep in groepen:
        try:
            heeft_lijst = False
            for nr in groep:
                heeft_lijst |= _vervang_doellijst(ws, nr, bekend, collectedoelen or [])
            if not collectedoelen:
                if heeft_lijst:
                    _meld(bevindingen, f"Geen collectedoelen voor deze datum: op dia {groep[0]} staan nog de "
                          "doelen uit het voorbeeld. Pas die zelf aan.")
                continue
            if heeft_lijst:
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

    # -- volgorde van de liturgie -------------------------------------------------
    try:
        _volg_liturgie(ws, profiel, plekken, rijen, extra_dias, bevindingen)
    except Exception as e:
        _meld(bevindingen, f"Volgorde aanpassen aan de liturgie mislukt ({e}); de volgorde van het voorbeeld is gehouden.")

    ws.repack(output_path)
    return output_path


def liedrijen_van(liturgie, plekken):
    """De liedrijen van het controlescherm (liturgie['liedrijen'], zie
    profielen.verdeel_liederen). Zonder die rijen: liturgie['muziekmomenten']
    per liedplek (zoals vroeger); liederen voorbij de laatste plek worden extra
    liederen achter het laatste lied."""
    if liturgie.get("liedrijen") is not None:
        return [r for r in liturgie["liedrijen"] if r]
    momenten = list(liturgie.get("muziekmomenten") or [])
    rijen = [{"plek": i, "moment": m, "naam": plekken[i]["naam"]} for i, m in enumerate(momenten[:len(plekken)])]
    for m in momenten[len(plekken):]:
        if m:
            rijen.append({"plek": None, "moment": m, "naam": "Extra lied", "na_plek": len(plekken) - 1})
    return rijen


def _blok_eind_voor(ws, profiel, mijlpaal):
    """Het nummer van de dia waarvóór het blok van `mijlpaal` ophoudt (de volgende
    mijlpaal-dia die er nog is), en het nummer van de mijlpaal-dia zelf."""
    orde = ws.slide_order()
    mp_van = {d["nr"]: d.get("mijlpaal") for d in profiel["dias"]}
    begin = next((n for n in orde if mp_van.get(n) == mijlpaal), None)
    if begin is None:
        return None, None
    for n in orde[orde.index(begin) + 1:]:
        if mp_van.get(n):
            return n, begin
    return None, begin


def _zet_extra_liederen(ws, profiel, plekken, rijen, volgorde, template_pad, psalm_index, gezang_index,
                        render_cache_dir, weerklank_afbeeldingen, bevindingen):
    """Een lied zonder passende liedplek krijgt een eigen liedtitel-dia (kopie van
    een liedtitel uit het voorbeeld) met de verzen erachter: na het blok uit het
    label ('na lezing wet' -> na de wet), anders direct na het vorige lied.
    Geeft per extra lied de nieuwe dianummers (voor _volg_liturgie)."""
    extra = [(k, r) for k, r in enumerate(rijen) if r.get("plek") is None and r.get("moment")]
    if not extra:
        return {}
    # bron voor de titeldia: een gewone liedtitel (geen voorzang, geen 'Bij ...'-titel)
    bron = next((p["titel_dias"][0] for p in plekken if p.get("soort") in ("na_votum", "na_wet", "na_preek",
                                                                            "voor_preek", "slot", "overig")),
                plekken[0]["titel_dias"][0] if plekken else None)
    if bron is None:
        _meld(bevindingen, "Extra liederen konden niet worden toegevoegd: het voorbeeld heeft geen liedtitel-dia.")
        return {}
    layout = ws.get_slide_layout(bron)
    nieuw = {}
    for k, r in extra:
        parsed = r["moment"]
        voor_nr = None
        if r.get("na_mijlpaal"):
            voor_nr, begin = _blok_eind_voor(ws, profiel, r["na_mijlpaal"])
            if begin is None:
                voor_nr = None
        if voor_nr is None and r.get("na_plek") is not None and 0 <= r["na_plek"] < len(plekken):
            p = plekken[r["na_plek"]]
            eigen = set(p.get("titel_dias", []) + p["vers_dias"] + p.get("leeg_dias", []))
            laatste = max(eigen, key=volgorde.index)
            orde = ws.slide_order()
            voor_nr = next((n for n in volgorde[volgorde.index(laatste) + 1:] if n in orde and n not in eigen), None)
        orde = ws.slide_order()
        if voor_nr is not None and voor_nr in orde and orde.index(voor_nr) > 0:
            na_rid = ws.get_rid_for_slide(orde[orde.index(voor_nr) - 1])
        else:
            na_rid = ws.get_rid_for_slide(orde[-1])
        rid, titel_nr = ws.copy_slide_from(template_pad, bron, na_rid, layout)
        titel = _sectie_titel(parsed)
        if parsed.get("label") == "Gebed des Heeren":
            titel = "Gezang 5, Gebed des Heeren"
        _vervang_liedtitel(ws, titel_nr, titel)
        voor = set(ws.slide_order())
        _vul_muziekmoment(ws, {"titel_dias": [], "oude_versdias": [], "anker_dia": titel_nr},
                          parsed, psalm_index, render_cache_dir, gezang_index=gezang_index,
                          wk_plaatjes=(weerklank_afbeeldingen or {}).get(f"x{k}"),
                          bevindingen=bevindingen, label=parsed.get("label"))
        nieuw[k] = [titel_nr] + [n for n in ws.slide_order() if n not in voor]
        waar = (f"na '{r['na_mijlpaal']}'" if r.get("na_mijlpaal") and voor_nr is not None
                else "achter het vorige lied")
        _meld(bevindingen, f"{titel}: geen passende liedplek in het voorbeeld -- als extra lied toegevoegd ({waar}).")
    return nieuw


def _volg_liturgie(ws, profiel, plekken, rijen, extra_dias, bevindingen):
    """Staan de gelabelde liederen in de liturgie in een andere volgorde dan de
    blokken van het voorbeeld (bv. 'Na de bediening' vóór 'Na lezing wet'), dan
    verschuift het hele blok (mijlpaal-dia t/m de dia vóór de volgende mijlpaal,
    met de liederen erin) naar achter het blok dat er in de liturgie vóór komt."""
    mp_van = {d["nr"]: d.get("mijlpaal") for d in profiel["dias"]}
    namen = {d["nr"]: (d.get("tekst") or "").strip() for d in profiel["dias"]}
    # blok per gelabeld lied, in liturgievolgorde
    reeks = []
    for k, r in enumerate(rijen):
        if not r.get("moment") or not r.get("soort") or r.get("soort") == "voorzang":
            continue
        if r.get("plek") is not None:
            blok = plekken[r["plek"]].get("blok") if r["plek"] < len(plekken) else None
        else:
            blok = r.get("na_mijlpaal") if k in extra_dias else None
        if blok and (not reeks or reeks[-1] != blok):
            reeks.append(blok)

    def blokken():
        orde = ws.slide_order()
        res, huidig = {}, None
        for n in orde:
            mp = mp_van.get(n)
            if mp and mp not in res:
                huidig = mp
                res[mp] = []
            elif mp:
                huidig = None    # tweede dia met dezelfde mijlpaal: hoort niet bij het eerste blok
            if huidig:
                res[huidig].append(n)
        return res

    for vorige, blok in zip(reeks, reeks[1:]):
        b = blokken()
        if vorige not in b or blok not in b:
            continue
        orde = ws.slide_order()
        if orde.index(b[blok][0]) > orde.index(b[vorige][0]):
            continue          # staat al goed
        ws.verplaats_dias(b[blok], b[vorige][-1])
        _meld(bevindingen, f"Volgorde aangepast aan de liturgie: '{namen.get(b[blok][0]) or blok}' staat nu na "
              f"'{namen.get(b[vorige][0]) or vorige}'.")
