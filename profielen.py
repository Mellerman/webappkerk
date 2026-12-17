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
