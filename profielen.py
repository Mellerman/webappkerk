"""
profielen.py
============
Laadt de dienstprofielen: de standaarddienst uit data/service_profiles.json
plus elk profiel dat op de beheerpagina is gemaakt (data/profiles/<slug>.json,
zie template_analyse.py). Een profiel uit data/profiles/ wint van een profiel
met dezelfde naam in service_profiles.json.
"""
import glob
import json
import os
import re

PROFIEL_MAP = "profiles"


def laad_profielen(data_dir):
    profielen = {}
    pad = os.path.join(data_dir, "service_profiles.json")
    if os.path.exists(pad):
        with open(pad, encoding="utf-8") as f:
            profielen.update(json.load(f))
    for bestand in sorted(glob.glob(os.path.join(data_dir, PROFIEL_MAP, "*.json"))):
        try:
            with open(bestand, encoding="utf-8") as f:
                profiel = json.load(f)
        except (OSError, ValueError):
            continue  # kapot bestand: overslaan, de rest werkt gewoon
        slug = profiel.get("slug") or os.path.splitext(os.path.basename(bestand))[0]
        profielen[slug] = profiel
    return profielen


def bewaar_profiel(data_dir, profiel):
    map_ = os.path.join(data_dir, PROFIEL_MAP)
    os.makedirs(map_, exist_ok=True)
    pad = os.path.join(map_, f"{profiel['slug']}.json")
    with open(pad, "w", encoding="utf-8") as f:
        json.dump(profiel, f, ensure_ascii=False, indent=1)
    return pad


def verwijder_profiel(data_dir, slug):
    if not re.fullmatch(r"[a-z0-9_]+", slug or ""):
        return False
    pad = os.path.join(data_dir, PROFIEL_MAP, f"{slug}.json")
    if os.path.exists(pad):
        os.remove(pad)
        return True
    return False


def herken_profiel(tekst, profielen):
    """Welk profiel past bij deze liturgietekst? Het profiel met de meeste
    herkenningswoorden in de tekst; geen enkel woord -> None."""
    tekst = (tekst or "").lower()
    beste, beste_score = None, 0
    for slug, profiel in profielen.items():
        score = sum(1 for w in profiel.get("herken_woorden") or [] if w and w.lower() in tekst)
        if score > beste_score:
            beste, beste_score = slug, score
    return beste


# ---------------------------------------------------------------------------
# Liederen uit de liturgie verdelen over de liedplekken van een dienstopbouw
# ---------------------------------------------------------------------------

# plekken waar alleen een lied met het passende label (of geen ander lied) hoort
_SPECIFIEK = {"voorbereiding_tafel", "bediening", "belijdende_leden", "toezingen", "na_geloofsbelijdenis"}
_KOSTEN_LEEG = 2.0      # liedplek blijft leeg (dia's weg)
_KOSTEN_EXTRA = 6.0     # lied krijgt een eigen, extra plek


def _kosten(soort_lied, soort_plek, j):
    if soort_plek == "voorzang":
        return 0.0 if soort_lied == "voorzang" else 50.0
    if soort_lied is None:
        return (3.0 if soort_plek in _SPECIFIEK else 1.0) + 0.01 * j
    if soort_lied == soort_plek:
        return 0.0
    if soort_plek == "overig":
        return 2.5
    return 8.0


def verdeel_liederen(momenten, plekken):
    """Zet de liederen (in liturgievolgorde) op de liedplekken (in dienstvolgorde),
    met de labels uit de liturgie ('Voor preek', 'Toezingen', ...) als leidraad.
    De volgorde blijft gelijk; een plek zonder lied blijft leeg, een lied zonder
    passende plek wordt een extra lied.

    Geeft rijen in dienstvolgorde: {"plek": j | None, "naam": ..., "moment": parsed | None,
    "soort": soort van het lied (uit het label), "na_plek": j | None, "na_mijlpaal": key | None}.
    Bij een extra lied ("plek": None) zegt na_mijlpaal/na_plek waar het komt."""
    from template_analyse import liedsoort_uit_label, SOORT_MIJLPAAL, LIEDSOORTEN
    liederen = [m for m in (momenten or []) if m]
    soorten = [liedsoort_uit_label(m.get("liturgie_label") or (m.get("label") if m.get("label") != "Gebed des Heeren" else None))
               for m in liederen]
    n, m = len(liederen), len(plekken)
    INF = float("inf")
    kost = [[INF] * (m + 1) for _ in range(n + 1)]
    stap = [[None] * (m + 1) for _ in range(n + 1)]
    kost[n][m] = 0.0
    for i in range(n, -1, -1):
        for j in range(m, -1, -1):
            if i == n and j == m:
                continue
            beste, keuze = INF, None
            if i < n and j < m:
                k = _kosten(soorten[i], plekken[j].get("soort"), j) + kost[i + 1][j + 1]
                if k < beste:
                    beste, keuze = k, "zet"
            if j < m:
                k = _KOSTEN_LEEG + kost[i][j + 1]
                if k < beste:
                    beste, keuze = k, "leeg"
            if i < n:
                k = _KOSTEN_EXTRA + kost[i + 1][j]
                if k < beste:
                    beste, keuze = k, "extra"
            kost[i][j], stap[i][j] = beste, keuze
    rijen, i, j, laatste_plek = [], 0, 0, None
    while (i, j) != (n, m):
        keuze = stap[i][j]
        if keuze == "zet":
            rijen.append({"plek": j, "naam": plekken[j]["naam"], "moment": liederen[i], "soort": soorten[i],
                          "na_plek": None, "na_mijlpaal": None})
            laatste_plek = j
            i, j = i + 1, j + 1
        elif keuze == "leeg":
            rijen.append({"plek": j, "naam": plekken[j]["naam"], "moment": None, "soort": None,
                          "na_plek": None, "na_mijlpaal": None})
            j += 1
        else:
            uitleg = LIEDSOORTEN.get(soorten[i] or "") or ""
            rijen.append({"plek": None, "moment": liederen[i], "soort": soorten[i],
                          "naam": "Extra lied" + (f" ({uitleg})" if uitleg else ""),
                          "na_plek": laatste_plek if laatste_plek is not None else (j - 1 if j > 0 else None),
                          "na_mijlpaal": SOORT_MIJLPAAL.get(soorten[i] or "")})
            i += 1
    return rijen
