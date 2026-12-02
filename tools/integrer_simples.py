#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Passe d'intégration des produits simples (sans PM) dans le fichier de contrôle.

Entrées :
  - xlsx "dernière version" (upload)                       -> base
  - CSV produits simples (SKU;DESIGNATION, latin-1)        -> liste à intégrer
  - export Akeneo products CSV (01/12)                      -> enabled + attributs si présents
  - export Akeneo Attribute Options (01/12)                 -> codes options EUINF0233 / EUINF0140

Sortie : exports/pim_source_pour_controle_SIMPLES_integrees.xlsx
  - feuille PM inchangée
  - feuille produits : lignes existantes intactes + 1 ligne par produit simple
    (sku, EUMKG0160-fr_FR = désignation, enabled, family/categories appris du 1er mot
     de la désignation vs produits existants, couleur RAL/NCS/mot -> EUINF0233_OPTIONxxxx,
     diamètre -> EUINF0140(+unit), dimensions -> EUINF0240/0250/0260(+unit), taille -> EUINF0290)
  - rattachement à un PM UNIQUEMENT si nom normalisé identique aux produits d'un seul PM
    (copie des valeurs de la ligne sœur) ; sinon parent vide (produit simple conservé)
"""
import csv
import os
import re
import sys
import json
import shutil
import unicodedata
from collections import Counter, defaultdict

import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
UP = "/mnt/vibefs/uploads/af4e451f-8b8c-437c-94d1-14b1659d5e8a"
XLSX_IN = os.path.join(UP, "XXj7kxgp-pim_source_pour_controle.xlsx")
CSV_SIMPLES = os.path.join(UP, "FBFlKHEm-produits_simple_laude.csv")
AKENEO_CSV = "/mnt/vibefs/uploads/ee8d6135-4bf6-44e4-b15e-de3bcd06c351/y00tt9VO-1_products_export_fr_FR_ecommerce_2026-11-30_14_38_46.csv"
OPTIONS_XLSX = os.path.join(BASE, "refs", "4miK7tzO-export_04___Attribute_Options_xlsx_2026-12-01_07-58-57.xlsx")
EXPORTS = os.path.join(BASE, "exports")
XLSX_OUT = os.path.join(EXPORTS, "pim_source_pour_controle_SIMPLES_integrees.xlsx")
LOG = os.path.join(EXPORTS, "simples_integration_fixlog.json")

# ---------------------------------------------------------------- utilitaires
def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().upper()
    s = re.sub(r"[^A-Z0-9 ]+", " ", s)
    return " ".join(s.split())

def squash(s):
    return norm(s)

def num(s):
    return s.strip().replace(",", ".")

# ---------------------------------------------------------------- refs options
def load_options():
    """attr -> {code: label} + structures de matching pour EUINF0233 / EUINF0140."""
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
        li = None
        for cand in ("label-fr_FR", "label-fr", "label-en_US", "label-en_sop", "label"):
            if cand in hdr:
                li = hdr.index(cand)
                break
        for r in rows:
            if not r or not r[ci]:
                continue
            code = str(r[ci]).strip()
            attr = str(r[ai]).strip() if ai is not None and r[ai] else (code.rsplit("_OPTION", 1)[0] if "_OPTION" in code else None)
            if attr:
                lab = str(r[li]).strip() if li is not None and r[li] else code
                opts[attr][code] = lab
    wb.close()
    return opts

def build_matchers(opts):
    """Pour EUINF0233 : label exact squashé, label contenu, code RAL/NCS dans le label.
       Pour EUINF0140 : labels numériques."""
    m = {}
    for attr in ("EUINF0233", "EUINF0140"):
        d = opts.get(attr, {})
        exact = {squash(l): c for c, l in d.items()}
        contain = sorted(((squash(l), c, l) for c, l in d.items() if len(squash(l)) >= 5),
                         key=lambda t: -len(t[0]))
        codes = []  # (code extrait du label, option)
        for c, l in d.items():
            for mm in re.finditer(r"\b(\d{4})\b", l):
                codes.append((mm.group(1), c, l))
        m[attr] = {"exact": exact, "contain": contain, "codes": codes, "raw": d}
    return m

def match_color(m233, text):
    """Retourne (code_option, label) ou None."""
    t = squash(text)
    # RAL explicite
    for mm in re.finditer(r"RAL\s*(\d{4})", text, re.I):
        for code4, c, l in m233["codes"]:
            if code4 == mm.group(1):
                return c, l
    for mm in re.finditer(r"NCS\s*S?\s*(\d{4})", text, re.I):
        for code4, c, l in m233["codes"]:
            if code4 == mm.group(1):
                return c, l
    # nombre à 4 chiffres quelconque (ex. "GRIS CLAIR 7047")
    for mm in re.finditer(r"\b(\d{4})\b", text):
        hits = [(c, l) for code4, c, l in m233["codes"] if code4 == mm.group(1)]
        if len(hits) == 1:
            return hits[0]
    # label exact puis contenu
    if t in m233["exact"]:
        c = m233["exact"][t]
        return c, m233["raw"][c]
    for lab, c, l in m233["contain"]:
        if lab in t:
            return c, l
    return None

def match_diameter(m140, value):
    """value numérique -> code option si un label est exactement ce nombre."""
    v = num(value)
    for c, l in m140["raw"].items():
        if num(l) == v:
            return c
    return None

# ---------------------------------------------------------------- chargement
def load_xlsx(path):
    wb = openpyxl.load_workbook(path)
    return wb

def sheet_dicts(ws):
    rows = ws.iter_rows(values_only=True)
    hdr = [str(h).strip() if h is not None else "" for h in next(rows)]
    out = []
    for r in rows:
        if r and any(c is not None and str(c).strip() != "" for c in r):
            out.append((hdr, dict(zip(hdr, r))))
    return hdr, [d for _, d in out]

def load_simples():
    raw = open(CSV_SIMPLES, "rb").read().decode("latin-1")
    rdr = csv.reader(raw.splitlines(), delimiter=";")
    next(rdr, None)
    out = {}
    for r in rdr:
        if r and r[0].strip():
            out.setdefault(r[0].strip(), (r[1].strip() if len(r) > 1 else ""))
    return out

def load_akeneo():
    ak = {}
    with open(AKENEO_CSV, encoding="utf-8", errors="replace") as f:
        rdr = csv.reader(f, delimiter=";")
        hdr = next(rdr)
        idx = {h: i for i, h in enumerate(hdr)}
        keep = ["sku", "enabled", "family", "categories"] + [
            "EUINF0233", "EUINF0140", "EUINF0240", "EUINF0240-unit", "EUINF0250", "EUINF0250-unit",
            "EUINF0260", "EUINF0260-unit", "EULOG0060", "EULOG0060-unit", "EULOG0040", "EULOG0040-unit",
            "EUINF0400", "EUMKG0160-fr_FR", "EUMKG0130-fr_FR", "EUFIL130", "EULOG0050", "EULOG0050-unit",
            "EUINF0290", "EUTEC0110"]
        cols = [(c, idx[c]) for c in keep if c in idx]
        for r in rdr:
            if len(r) < 2:
                continue
            d = {c: r[i] for c, i in cols}
            ak[r[idx["sku"]]] = d
    return ak

# ---------------------------------------------------------------- extraction désignation
RE_RAL = re.compile(r"RAL\s*(\d{4})", re.I)
RE_DIA = re.compile(r"(?:Ø|DIA(?:M[ÈE]TRE)?|DIAM\.?|diam\.)\s*[.:]?\s*(\d+(?:[.,]\d+)?)", re.I)
RE_3D_SLASH = re.compile(r"(\d+(?:[.,]\d+)?)\s*/\s*(\d+(?:[.,]\d+)?)\s*/\s*(\d+(?:[.,]\d+)?)")
RE_3D_X = re.compile(r"(\d+(?:[.,]\d+)?)\s*[xX×]\s*(\d+(?:[.,]\d+)?)\s*[xX×]\s*(\d+(?:[.,]\d+)?)")
RE_2D_M = re.compile(r"(\d+(?:[.,]\d+)?)\s*[xX×]\s*(\d+(?:[.,]\d+)?)\s*(ML|M2|M²|M)\b", re.I)
RE_MM = re.compile(r"(\d+(?:[.,]\d+)?)\s*MM\b", re.I)
RE_TAILLE = re.compile(r"TAILLE\s+([A-Z0-9]{1,6}(?:[-/][A-Z0-9]{1,6})*)", re.I)

def extract(des, m):
    """Extrait attributs depuis la désignation. Retourne dict de colonnes produits."""
    v = {}
    # couleur
    mc = match_color(m["EUINF0233"], des)
    if mc:
        v["EUINF0233"] = mc[0]
    # diamètre explicite
    md = RE_DIA.search(des)
    if md:
        val = num(md.group(1))
        code = match_diameter(m["EUINF0140"], val)
        v["EUINF0140"] = code if code else float(val) if "." in val else int(float(val))
        v["EUINF0140-unit"] = "MILLIMETER"
    # 3 dimensions "a/b/c" ou "a x b x c"
    m3 = RE_3D_X.search(des) or RE_3D_SLASH.search(des)
    if m3:
        a, b, c = num(m3.group(1)), num(m3.group(2)), num(m3.group(3))
        unit = "METER" if re.search(r"\b(ML|M2|M²)\b", des, re.I) and float(c) < 100 else "MILLIMETER"
        v["EUINF0240"] = float(a) if "." in a else int(float(a))
        v["EUINF0250"] = float(b) if "." in b else int(float(b))
        v["EUINF0260"] = float(c) if "." in c else int(float(c))
        v["EUINF0240-unit"] = v["EUINF0250-unit"] = v["EUINF0260-unit"] = unit
    else:
        m2 = RE_2D_M.search(des)
        if m2:
            a, b = num(m2.group(1)), num(m2.group(2))
            unit = "M2" if m2.group(3).upper().startswith("M2") or m2.group(3) in ("M²",) else "METER"
            if unit == "METER":
                # "1,2x0,30M" -> largeur x longueur
                v["EUINF0250"] = float(a) if "." in a else int(float(a))
                v["EUINF0240"] = float(b) if "." in b else int(float(b))
                v["EUINF0240-unit"] = v["EUINF0250-unit"] = "METER"
        elif not md:
            mm = RE_MM.search(des)
            if mm:
                a = num(mm.group(1))
                v["EUINF0240"] = float(a) if "." in a else int(float(a))
                v["EUINF0240-unit"] = "MILLIMETER"
    mt = RE_TAILLE.search(des)
    if mt and re.fullmatch(r"XS|S|M|L|XL|XXL|UNIQUE|T\d{2}|\d{2,3}", mt.group(1), re.I):
        v["EUINF0290"] = mt.group(1).upper()
    return v

# ---------------------------------------------------------------- main
def main():
    shutil.copy(XLSX_IN, os.path.join(EXPORTS, os.path.basename(XLSX_IN)))
    shutil.copy(CSV_SIMPLES, os.path.join(EXPORTS, os.path.basename(CSV_SIMPLES)))

    opts = load_options()
    m = build_matchers(opts)
    simples = load_simples()
    ak = load_akeneo()

    wb = load_xlsx(XLSX_IN)
    ws_pr = wb["produits"]
    ws_pm = wb["PM"]
    pr_hdr, pr_rows = sheet_dicts(ws_pr)
    pm_hdr, pm_rows = sheet_dicts(ws_pm)
    pm_by_code = {str(r["code"]).strip(): r for r in pm_rows}

    # apprentissage 1er token -> famille / catégories / EUINF0110
    tok = defaultdict(lambda: {"family": Counter(), "categories": Counter(), "EUINF0110": Counter()})
    by_name = defaultdict(list)
    for p in pr_rows:
        name = str(p.get("EUMKG0160-fr_FR") or "")
        n = norm(name)
        if n:
            by_name[n].append(p)
            t = n.split()[0]
            if len(t) >= 3:
                if p.get("family"): tok[t]["family"][str(p["family"])] += 1
                if p.get("categories"): tok[t]["categories"][str(p["categories"])] += 1
                if p.get("EUINF0110"): tok[t]["EUINF0110"][str(p["EUINF0110"])] += 1

    col_idx = {h: i + 1 for i, h in enumerate(pr_hdr)}
    log = {"ajoutes": 0, "rattaches_pm": [], "hors_akeneo": [], "champs": Counter(),
           "exemples": defaultdict(list), "non_completes": []}
    start_row = ws_pr.max_row + 1
    r = start_row

    for sku in sorted(simples):
        des = simples[sku]
        a = ak.get(sku, {})
        name = str(a.get("EUMKG0160-fr_FR") or "").strip() or des
        n = norm(name)
        t = n.split()[0] if n else ""
        learned = tok.get(t) if len(t) >= 3 else None

        values = {h: None for h in pr_hdr}
        values["sku"] = sku
        values["EUMKG0160-fr_FR"] = name
        values["enabled"] = (str(a.get("enabled")).strip() or "1") if a else ""
        values["parent"] = ""
        fam = (str(a.get("family") or "").strip()) or (learned["family"].most_common(1)[0][0] if learned and learned["family"] else "")
        cat = (str(a.get("categories") or "").strip()) or (learned["categories"].most_common(1)[0][0] if learned and learned["categories"] else "")
        if fam: values["family"] = fam
        if cat: values["categories"] = cat
        if learned and learned["EUINF0110"]: values["EUINF0110"] = learned["EUINF0110"].most_common(1)[0][0]
        # attributs Akeneo déjà remplis (couleurs en codes, etc.)
        for c in ("EUINF0233", "EUINF0140", "EUINF0240", "EUINF0240-unit", "EUINF0250", "EUINF0250-unit",
                  "EUINF0260", "EUINF0260-unit", "EUINF0400", "EUMKG0130-fr_FR", "EUFIL130",
                  "EULOG0060", "EULOG0060-unit", "EULOG0040", "EULOG0040-unit", "EULOG0050", "EULOG0050-unit", "EUINF0290"):
            av = str(a.get(c) or "").strip()
            if av and not values.get(c):
                values[c] = av
        # extraction depuis la désignation (ne remplace pas Akeneo)
        ext = extract(name, m)
        for c, v in ext.items():
            if not values.get(c):
                values[c] = v
                log["champs"][c] += 1
                if len(log["exemples"][c]) < 5:
                    log["exemples"][c].append({"sku": sku, "des": name[:60], "val": str(v)[:40]})

        # rattachement PM : nom identique aux produits d'un seul PM
        attach = None
        if n in by_name:
            pms = {str(p.get("parent") or "") for p in by_name[n]}
            pms.discard("")
            if len(pms) == 1:
                code = pms.pop()
                if code in pm_by_code:
                    attach = code
                    sibling = by_name[n][0]
                    for h in pr_hdr:
                        if h in ("sku", "EUMKG0160-fr_FR"):
                            continue
                        if sibling.get(h) not in (None, ""):
                            values[h] = sibling.get(h)
                    values["parent"] = code
                    log["rattaches_pm"].append({"sku": sku, "pm": code, "des": name[:60]})

        if sku not in ak:
            log["hors_akeneo"].append(sku)
        # écriure la ligne
        for h, i in col_idx.items():
            v = values.get(h)
            if v is not None and v != "":
                ws_pr.cell(row=r, column=i).value = v
        r += 1
        log["ajoutes"] += 1
        if not fam and not cat:
            log["non_completes"].append(sku)

    wb.save(XLSX_OUT)
    with open(LOG, "w", encoding="utf-8") as f:
        json.dump({k: (dict(v) if isinstance(v, Counter) else v) for k, v in log.items()},
                  f, ensure_ascii=False, indent=1)
    print("OK ->", XLSX_OUT)
    print("ajoutés:", log["ajoutes"], "| rattachés à un PM:", len(log["rattaches_pm"]),
          "| hors export Akeneo:", len(log["hors_akeneo"]))
    print("champs remplis par extraction:", dict(log["champs"]))
    print("sans famille/cat apprises:", len(log["non_completes"]))

if __name__ == "__main__":
    main()
