#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Passe "produits uniques" (sans PM) :
 - ajoute les colonnes EUMKG0120-fr_FR, EUMKG0030-fr_FR, EUMKG0040-fr_FR à la feuille produits
   si absentes (attributs obligatoires au niveau produit pour un produit simple dans Akeneo)
 - pour chaque produit SANS parent (produit simple/unique) :
     EUMKG0160-fr_FR = désignation en casse propre (minuscules, majuscules conservées pour
                       marques/acronymes appris des désignations existantes, unités en minuscules)
     EUMKG0120-fr_FR = version générique = tronc de la désignation sans les attributs
                       (taille / RAL / dimensions en fin de nom)
     EUMKG0130-fr_FR = idem si vide
     EUMKG0030-fr_FR = desc courte = tronc
     EUMKG0040-fr_FR = desc longue = désignation complète (si vide)
     + attributs trouvables (couleur, Ø, dimensions, taille) dans les champs vides
 - les produits AVEC parent ne sont pas touchés (c'est le PM qui porte ces champs)

Entrée : exports/pim_source_pour_controle_PRODUITS_v2.xlsx
Sortie : exports/pim_source_pour_controle_PRODUITS_v3.xlsx + fixlog
"""
import os
import re
import json
import shutil
import unicodedata
from collections import Counter, defaultdict

import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REFS = os.path.join(BASE, "refs")
XLSX_IN = os.path.join(BASE, "exports", "pim_source_pour_controle_PRODUITS_v2.xlsx")
EXPORTS = os.path.join(BASE, "exports")
XLSX_OUT = os.path.join(EXPORTS, "pim_source_pour_controle_PRODUITS_v3.xlsx")
LOG = os.path.join(EXPORTS, "passe_uniques_fixlog.json")
OPTIONS_XLSX = os.path.join(REFS, "4miK7tzO-export_04___Attribute_Options_xlsx_2026-12-01_07-58-57.xlsx")

UNITES = {"MM": "mm", "CM": "cm", "ML": "ml", "M2": "m²", "M3": "m³", "KG": "kg", "G": "g", "M": "m", "L": "l", "W": "w", "H": "h"}
ACRONYMES = {"PVC", "RAL", "NCS", "PET", "PU", "EPDM", "ABS", "PP", "PE", "PS", "EVA", "SBR",
             "POM", "PTFE", "PA", "PC", "PMMA", "INOX", "INOX", "SPIT", "PO", "HD", "BP", "HT",
             "XL", "XXL", "XS", "S", "M", "L", "TVA", "ECO", "PRO", "MAX", "MIN", "DIAM", "Ø"}

def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().upper()
    s = re.sub(r"[^A-Z0-9 ]+", " ", s)
    return " ".join(s.split())

RE_SIZE = re.compile(r"^(XS|S|M|L|XL|XXL|UNIQUE|T\d{2}|\d{2,3})$")
RE_DIM = re.compile(r"^\d+(?:[.,]\d+)?\s*(MM|CM|M|ML)?$")
RE_DIA = re.compile(r"(?:Ø|DIA(?:M[ÈE]TRE)?|DIAM\.?|diam\.)\s*[.:]?\s*(\d+(?:[.,]\d+)?)", re.I)
RE_3D = re.compile(r"(\d+(?:[.,]\d+)?)\s*[/xX×]\s*(\d+(?:[.,]\d+)?)\s*[/xX×]\s*(\d+(?:[.,]\d+)?)")
RE_2D_M = re.compile(r"(\d+(?:[.,]\d+)?)\s*[xX×]\s*(\d+(?:[.,]\d+)?)\s*(ML|M2|M²|M)\b", re.I)
RE_MM = re.compile(r"(\d+(?:[.,]\d+)?)\s*MM\b", re.I)

def split_variant(name):
    orig = str(name or "")
    ntoks = norm(orig).split()
    work = list(ntoks)
    while work:
        t = work[-1]
        if re.fullmatch(r"\d{4}", t) and len(work) >= 2 and work[-2] == "RAL":
            work.pop(); work.pop(); continue
        if t == "RAL":
            work.pop(); continue
        if RE_SIZE.match(t) or RE_DIM.match(t):
            work.pop(); continue
        break
    stem_norm = " ".join(work)
    # mots originaux du tronc : on consomme les mots dont les tokens normalisés
    # correspondent au début du tronc (évite de dupliquer "Pare-gravier" -> PARE+GRAVIER)
    stem_set = work
    stem_orig = []
    si = 0
    for w in orig.split():
        wt = norm(w).split()
        if wt and all(si + k < len(stem_set) and stem_set[si + k] == t for k, t in enumerate(wt)):
            stem_orig.append(w)
            si += len(wt)
        else:
            break
    return stem_norm, stem_orig

def proper_case(name, upper_words):
    """Minuscules sauf majuscules nécessaires (marques/acronymes appris, unités en minuscules)."""
    out = []
    for w in str(name or "").split():
        u = norm(w)
        if not u:
            out.append(w)  # ponctuation / Ø : on garde tel quel
            continue
        if any(ch.isdigit() for ch in w):
            out.append(w)
        elif u in UNITES:
            out.append(UNITES[u])
        elif u in ACRONYMES or (u in upper_words and len(u) >= 3):
            out.append(w)  # marque/acronyme appris : on garde tel quel
        elif u.upper() == u and len(u) <= 4:
            out.append(u)  # acronyme court (PVC, PU, SIKA, RAL…)
        else:
            out.append(w[:1].upper() + w[1:].lower())
    return " ".join(out)

def load_options():
    opts = defaultdict(dict)
    wb = openpyxl.load_workbook(OPTIONS_XLSX, read_only=True)
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        hdr = None
        for r in rows:
            if r and any(str(c).strip().lower() in ("code", "attribute") for c in r if c):
                hdr = [str(c).strip().lower() if c else "" for c in r]
                break
        if not hdr or "code" not in hdr:
            continue
        ci = hdr.index("code")
        ai = hdr.index("attribute") if "attribute" in hdr else None
        li = next((hdr.index(c) for c in ("label-fr_FR", "label-fr", "label") if c in hdr), None)
        for r in rows:
            if not r or not r[ci]:
                continue
            code = str(r[ci]).strip()
            attr = str(r[ai]).strip() if ai is not None and r[ai] else (code.rsplit("_OPTION", 1)[0] if "_OPTION" in code else None)
            if attr:
                opts[attr][code] = str(r[li]).strip() if li is not None and r[li] else code
    wb.close()
    return opts

def build_color_matcher(opts):
    d = opts.get("EUINF0233", {})
    exact = {norm(l): c for c, l in d.items()}
    contain = sorted(((norm(l), c, l) for c, l in d.items() if len(norm(l)) >= 5), key=lambda t: -len(t[0]))
    codes = [(m.group(1), c, l) for c, l in d.items() for m in re.finditer(r"\b(\d{4})\b", l)]
    return {"exact": exact, "contain": contain, "codes": codes, "raw": d}

def match_color(m, text):
    t = norm(text)
    for mm in re.finditer(r"RAL\s*(\d{4})", text, re.I):
        for code4, c, l in m["codes"]:
            if code4 == mm.group(1):
                return c
    for mm in re.finditer(r"\b(\d{4})\b", text):
        hits = [(c, l) for code4, c, l in m["codes"] if code4 == mm.group(1)]
        if len(hits) == 1:
            return hits[0][0]
    if t in m["exact"]:
        return m["exact"][t]
    for lab, c, l in m["contain"]:
        if lab in t:
            return c
    return None

def extract_from_name(name, opts, mcolor):
    v = {}
    mc = match_color(mcolor, name)
    if mc:
        v["EUINF0233"] = mc
    md = RE_DIA.search(name)
    if md:
        val = str(md.group(1)).replace(",", ".")
        code = None
        for c, l in opts.get("EUINF0140", {}).items():
            if str(l).replace(",", ".") == val:
                code = c
                break
        v["EUINF0140"] = code if code else (float(val) if "." in val else int(float(val)))
        v["EUINF0140-unit"] = "MILLIMETER"
    m3 = RE_3D.search(name)
    f = lambda x: float(x) if "." in x else int(float(x))
    if m3:
        a, b, c = (x.replace(",", ".") for x in m3.groups())
        unit = "METER" if re.search(r"\b(ML|M2|M²)\b", name, re.I) and float(c) < 100 else "MILLIMETER"
        v["EUINF0240"], v["EUINF0250"], v["EUINF0260"] = f(a), f(b), f(c)
        v["EUINF0240-unit"] = v["EUINF0250-unit"] = v["EUINF0260-unit"] = unit
    else:
        m2 = RE_2D_M.search(name)
        if m2 and m2.group(3).upper() not in ("M2", "M²"):
            a, b = (x.replace(",", ".") for x in m2.groups()[:2])
            v["EUINF0250"], v["EUINF0240"] = f(a), f(b)
            v["EUINF0240-unit"] = v["EUINF0250-unit"] = "METER"
        elif not md:
            mm = RE_MM.search(name)
            if mm:
                a = mm.group(1).replace(",", ".")
                v["EUINF0240"] = f(a)
                v["EUINF0240-unit"] = "MILLIMETER"
    mt = re.search(r"TAILLE\s+([A-Z0-9]{1,6}(?:[-/][A-Z0-9]{1,6})*)", name, re.I)
    if mt and RE_SIZE.match(norm(mt.group(1))):
        v["EUINF0290"] = mt.group(1).upper()
    return v

def main():
    shutil.copy(XLSX_IN, XLSX_OUT)
    opts = load_options()
    mcolor = build_color_matcher(opts)

    wb = openpyxl.load_workbook(XLSX_OUT)
    ws = wb["produits"]
    hdr = [str(c.value).strip() if c.value else "" for c in ws[1]]
    ci = {h: i + 1 for i, h in enumerate(hdr)}

    # ajoute les colonnes manquantes
    added_cols = []
    for h in ("EUMKG0120-fr_FR", "EUMKG0030-fr_FR", "EUMKG0040-fr_FR"):
        if h not in ci:
            ws.cell(row=1, column=ws.max_column + 1).value = h
            ci[h] = ws.max_column
            hdr.append(h)
            added_cols.append(h)

    rows = [(r, {h: ws.cell(row=r, column=ci[h]).value for h in hdr})
            for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=1).value not in (None, "")]

    # mots en capitales appris des désignations existantes : uniquement dans les noms
    # en casse mixte (sinon un nom tout en capitales "apprendrait" tous ses mots en majuscules)
    upper_words = set()
    for _, p in rows:
        name = str(p.get("EUMKG0160-fr_FR") or "")
        if not name or name == name.upper() or name == name.lower():
            continue  # nom tout en capitales ou tout en minuscules : pas fiable
        for w in name.split():
            u = norm(w)
            if len(u) >= 3 and u == u.upper() and u.isalpha():
                upper_words.add(u)

    log = {"colonnes_ajoutees": added_cols, "produits_uniques_traites": 0, "champs": Counter(),
           "exemples": []}
    for r, p in rows:
        parent = str(p.get("parent") or "").strip()
        if parent:
            continue  # produit rattaché à un PM : inchangé
        name = str(p.get("EUMKG0160-fr_FR") or "").strip()
        if not name:
            continue
        log["produits_uniques_traites"] += 1
        # EUMKG0160 en casse propre
        pc = proper_case(name, upper_words)
        if pc != name:
            ws.cell(row=r, column=ci["EUMKG0160-fr_FR"]).value = pc
            log["champs"]["EUMKG0160-fr_FR (casse)"] += 1
        # tronc générique
        stem_norm, stem_toks = split_variant(name)
        generic = proper_case(" ".join(stem_toks), upper_words) if stem_toks else pc
        if "EUMKG0120-fr_FR" in ci and not str(p.get("EUMKG0120-fr_FR") or "").strip():
            ws.cell(row=r, column=ci["EUMKG0120-fr_FR"]).value = generic
            log["champs"]["EUMKG0120-fr_FR"] += 1
        if "EUMKG0130-fr_FR" in ci and not str(p.get("EUMKG0130-fr_FR") or "").strip():
            ws.cell(row=r, column=ci["EUMKG0130-fr_FR"]).value = generic
            log["champs"]["EUMKG0130-fr_FR"] += 1
        if not str(p.get("EUMKG0030-fr_FR") or "").strip():
            ws.cell(row=r, column=ci["EUMKG0030-fr_FR"]).value = generic
            log["champs"]["EUMKG0030-fr_FR"] += 1
        if not str(p.get("EUMKG0040-fr_FR") or "").strip():
            ws.cell(row=r, column=ci["EUMKG0040-fr_FR"]).value = pc
            log["champs"]["EUMKG0040-fr_FR"] += 1
        # attributs trouvables
        ext = extract_from_name(name, opts, mcolor)
        for c, v in ext.items():
            if c in ci and not str(p.get(c) or "").strip():
                ws.cell(row=r, column=ci[c]).value = v
                log["champs"][c] += 1
        if len(log["exemples"]) < 12:
            log["exemples"].append({"sku": p.get("sku"), "avant": name[:60], "apres": pc[:60], "generique": generic[:60]})

    wb.save(XLSX_OUT)
    log["champs"] = dict(log["champs"])
    with open(LOG, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=1)
    print("OK ->", XLSX_OUT)
    print("colonnes ajoutées:", added_cols)
    print("produits uniques traités:", log["produits_uniques_traites"])
    print("champs:", log["champs"])
    for e in log["exemples"][:6]:
        print("  ", e["sku"], "|", e["avant"], "->", e["apres"], "| gén:", e["generique"])

if __name__ == "__main__":
    main()
