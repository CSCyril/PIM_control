#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Passe complète sur les produits (base = fichier avec produits simples intégrés) :

A. Remplissage des champs vides de TOUTES les lignes produits :
   - family / categories / EUINF0110 appris par mots de la désignation (vote majoritaire)
   - extraction depuis le nom : couleur -> EUINF0233 (option si existe), Ø -> EUINF0140(+unit),
     dimensions -> EUINF0240/0250/0260(+unit), taille -> EUINF0290
   - si le produit a un parent : axes de la variante du PM vides -> remplis depuis le nom
B. Regroupement des orphelins en PM : produits simples dont le nom débarrassé des tokens
   de variante (taille/couleur/dim) est identique, avec au moins une valeur d'axe qui varie
   -> création d'un PM (code NSPLD libre suivant, family_variant réel si possible,
      desc courte/nom modèle = tronc commun) et rattachement des produits (parent + axes)

Sortie : exports/pim_source_pour_controle_PRODUITS_v2.xlsx + fixlog JSON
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
XLSX_IN = os.path.join(BASE, "exports", "pim_source_pour_controle_SIMPLES_integrees.xlsx")
EXPORTS = os.path.join(BASE, "exports")
XLSX_OUT = os.path.join(EXPORTS, "pim_source_pour_controle_PRODUITS_v2.xlsx")
LOG = os.path.join(EXPORTS, "passe_produits_fixlog.json")
OPTIONS_XLSX = os.path.join(REFS, "4miK7tzO-export_04___Attribute_Options_xlsx_2026-12-01_07-58-57.xlsx")

# ------------------------------------------------------------------ helpers
def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().upper()
    s = re.sub(r"[^A-Z0-9 ]+", " ", s)
    return " ".join(s.split())

def num(s):
    return str(s).strip().replace(",", ".")

RE_SIZE = re.compile(r"^(XS|S|M|L|XL|XXL|UNIQUE|T\d{2}|\d{2,3})$")
RE_RAL = re.compile(r"^RAL\s*(\d{4})$")
RE_DIM = re.compile(r"^\d+(?:[.,]\d+)?\s*(MM|CM|M|ML)?$")
RE_DIA = re.compile(r"(?:Ø|DIA(?:M[ÈE]TRE)?|DIAM\.?|diam\.)\s*[.:]?\s*(\d+(?:[.,]\d+)?)", re.I)
RE_3D = re.compile(r"(\d+(?:[.,]\d+)?)\s*[/xX×]\s*(\d+(?:[.,]\d+)?)\s*[/xX×]\s*(\d+(?:[.,]\d+)?)")
RE_2D_M = re.compile(r"(\d+(?:[.,]\d+)?)\s*[xX×]\s*(\d+(?:[.,]\d+)?)\s*(ML|M2|M²|M)\b", re.I)
RE_MM = re.compile(r"(\d+(?:[.,]\d+)?)\s*MM\b", re.I)

def split_variant(name):
    """Retourne (stem_norm, suffix_norm, stem_orig_toks) : enlève les tokens de variante en fin
       (taille, paire RAL+4 chiffres, dimensions)."""
    orig = str(name or "")
    ntoks = norm(orig).split()
    omap = {}
    for w in orig.split():
        for t in norm(w).split():
            omap.setdefault(t, w)
    work = list(ntoks)
    while work:
        t = work[-1]
        if re.fullmatch(r"\d{4}", t) and len(work) >= 2 and work[-2] == "RAL":
            work.pop(); work.pop()
            continue
        if t == "RAL":
            work.pop()
            continue
        if RE_SIZE.match(t) or RE_DIM.match(t):
            work.pop()
            continue
        break
    stem_norm = " ".join(work)
    suffix_norm = " ".join(ntoks[len(work):])
    stem_orig_toks = [omap.get(t, t) for t in work]
    return stem_norm, suffix_norm, stem_orig_toks

def classify_suffix(suffix):
    """suffixe normalisé -> dict axe -> valeur (1ère occurrence par axe)."""
    out = {}
    toks = suffix.split()
    i = 0
    while i < len(toks):
        t = toks[i]
        if t == "RAL" and i + 1 < len(toks) and re.fullmatch(r"\d{4}", toks[i + 1]):
            out.setdefault("EUINF0233", "RAL " + toks[i + 1])
            i += 2
            continue
        if RE_SIZE.match(t):
            out.setdefault("EUINF0290", t)
        elif RE_DIM.match(t):
            out.setdefault("EUINF0240", t)
        i += 1
    return out

def prettify(stem_tokens):
    words = []
    for w in stem_tokens:
        w2 = w[:1].upper() + w[1:].lower()
        words.append(w2)
    return " ".join(words)

# ------------------------------------------------------------------ refs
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

def match_diameter(opts, value):
    v = num(value)
    for c, l in opts.get("EUINF0140", {}).items():
        if num(l) == v:
            return c
    return None

def load_variants():
    variants = {}
    for f in os.listdir(REFS):
        if not f.lower().endswith(".xlsx"):
            continue
        if "LINKINGTABLE" not in f and "ADDENDUM" not in f:
            continue
        wb = openpyxl.load_workbook(os.path.join(REFS, f), read_only=True)
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            hi = None
            for i, r in enumerate(rows[:8]):
                if r and any(str(c).strip().lower() == "variant original" for c in r if c):
                    hi = i
                    break
            if hi is None:
                continue
            hdr = [str(h).strip().lower() if h else "" for h in rows[hi]]
            vi = hdr.index("variant original")
            fi = hdr.index("variant 1 fam") if "variant 1 fam" in hdr else None
            axes_cols = [i for i, h in enumerate(hdr) if h and re.fullmatch(r"variant \d+", h)]
            for r in rows[hi + 1:]:
                if r and r[vi]:
                    v = str(r[vi]).strip()
                    fam = str(r[fi]).strip() if fi is not None and fi < len(r) and r[fi] else (v.split("_")[0] if "_" in v else None)
                    axes = [str(r[i]).strip() for i in axes_cols if i < len(r) and r[i]]
                    variants[v] = {"family": fam, "axes": axes}
        wb.close()
    return variants

def load_categories():
    cats = set()
    for f in os.listdir(REFS):
        if "arbo" not in f.lower() or not f.lower().endswith(".xlsx"):
            continue
        wb = openpyxl.load_workbook(os.path.join(REFS, f), read_only=True)
        for ws in wb.worksheets:
            rows = ws.iter_rows(values_only=True)
            hdr = None
            for r in rows:
                if r and any(str(c).strip().lower() == "code" for c in r if c):
                    hdr = [str(c).strip().lower() if c else "" for c in r]
                    break
            if not hdr or "code" not in hdr:
                continue
            ci = hdr.index("code")
            for r in rows:
                if r and r[ci]:
                    cats.add(str(r[ci]).strip())
        wb.close()
    cats.add("EU")
    return cats

# ------------------------------------------------------------------ extraction nom
def extract_from_name(name, opts, mcolor):
    v = {}
    mc = match_color(mcolor, name)
    if mc:
        v["EUINF0233"] = mc
    md = RE_DIA.search(name)
    if md:
        val = num(md.group(1))
        code = match_diameter(opts, val)
        v["EUINF0140"] = code if code else (float(val) if "." in val else int(float(val)))
        v["EUINF0140-unit"] = "MILLIMETER"
    m3 = RE_3D.search(name)
    if m3:
        a, b, c = num(m3.group(1)), num(m3.group(2)), num(m3.group(3))
        unit = "METER" if re.search(r"\b(ML|M2|M²)\b", name, re.I) and float(c) < 100 else "MILLIMETER"
        f = lambda x: float(x) if "." in x else int(float(x))
        v["EUINF0240"], v["EUINF0250"], v["EUINF0260"] = f(a), f(b), f(c)
        v["EUINF0240-unit"] = v["EUINF0250-unit"] = v["EUINF0260-unit"] = unit
    else:
        m2 = RE_2D_M.search(name)
        if m2:
            a, b = num(m2.group(1)), num(m2.group(2))
            if not m2.group(3).upper().startswith("M2") and m2.group(3) != "M²":
                f = lambda x: float(x) if "." in x else int(float(x))
                v["EUINF0250"], v["EUINF0240"] = f(a), f(b)
                v["EUINF0240-unit"] = v["EUINF0250-unit"] = "METER"
        elif not md:
            mm = RE_MM.search(name)
            if mm:
                a = num(mm.group(1))
                v["EUINF0240"] = float(a) if "." in a else int(float(a))
                v["EUINF0240-unit"] = "MILLIMETER"
    mt = re.search(r"TAILLE\s+([A-Z0-9]{1,6}(?:[-/][A-Z0-9]{1,6})*)", name, re.I)
    if mt and RE_SIZE.match(norm(mt.group(1))):
        v["EUINF0290"] = mt.group(1).upper()
    return v

# ------------------------------------------------------------------ main
def main():
    shutil.copy(XLSX_IN, XLSX_OUT)
    opts = load_options()
    mcolor = build_color_matcher(opts)
    variants = load_variants()
    cats_arbo = load_categories()

    wb = openpyxl.load_workbook(XLSX_OUT)
    ws_pr, ws_pm = wb["produits"], wb["PM"]
    pr_hdr = [str(c.value).strip() if c.value else "" for c in ws_pr[1]]
    pm_hdr = [str(c.value).strip() if c.value else "" for c in ws_pm[1]]
    pr_ci = {h: i + 1 for i, h in enumerate(pr_hdr)}
    pm_ci = {h: i + 1 for i, h in enumerate(pm_hdr)}

    def row_values(ws, r, hdr):
        return {h: ws.cell(row=r, column=i + 1).value for i, h in enumerate(hdr)}

    pr_rows = [(r, row_values(ws_pr, r, pr_hdr)) for r in range(2, ws_pr.max_row + 1)
               if ws_pr.cell(row=r, column=1).value not in (None, "")]
    pm_rows = [(r, row_values(ws_pm, r, pm_hdr)) for r in range(2, ws_pm.max_row + 1)
               if ws_pm.cell(row=r, column=1).value not in (None, "")]
    pm_by_code = {str(v.get("code") or "").strip(): (r, v) for r, v in pm_rows}

    # ---------- apprentissage par mots de la désignation ----------
    word_fam, word_cat, word_110 = defaultdict(Counter), defaultdict(Counter), defaultdict(Counter)
    word_brand, word_type, word_appli = defaultdict(Counter), defaultdict(Counter), defaultdict(Counter)
    for r, p in pr_rows:
        name = str(p.get("EUMKG0160-fr_FR") or "")
        words = [w for w in norm(name).split() if len(w) >= 4]
        par = str(p.get("parent") or "").strip()
        pmv = pm_by_code.get(par, (None, {}))[1] if par in pm_by_code else {}
        for w in words:
            if p.get("family"): word_fam[w][str(p["family"])] += 1
            if p.get("categories"): word_cat[w][str(p["categories"])] += 1
            if p.get("EUINF0110"): word_110[w][str(p["EUINF0110"])] += 1
            if pmv.get("EUINF0010"): word_brand[w][str(pmv["EUINF0010"])] += 1
            if pmv.get("EUINF0020"): word_type[w][str(pmv["EUINF0020"])] += 1
            if pmv.get("EUINF0030"): word_appli[w][str(pmv["EUINF0030"])] += 1

    def vote(counter_map, name, min_votes=2):
        votes = Counter()
        for w in norm(name).split():
            if len(w) >= 4 and w in counter_map:
                for val, n in counter_map[w].items():
                    votes[val] += n
        if votes:
            val, n = votes.most_common(1)[0]
            if n >= min_votes:
                return val
        return None

    log = {"champs_remplis": Counter(), "pm_crees": [], "groupes_ignores_doublons": [],
           "exemples_pm": [], "axes_remplis_depuis_nom": 0}

    # ---------- A. remplissage des lignes produits ----------
    for r, p in pr_rows:
        name = str(p.get("EUMKG0160-fr_FR") or "")
        # family / categories / EUINF0110
        if not str(p.get("family") or "").strip():
            v = vote(word_fam, name)
            if v:
                ws_pr.cell(row=r, column=pr_ci["family"]).value = v
                log["champs_remplis"]["family"] += 1
        if not str(p.get("categories") or "").strip():
            v = vote(word_cat, name)
            if v:
                ws_pr.cell(row=r, column=pr_ci["categories"]).value = v
                log["champs_remplis"]["categories"] += 1
        if "EUINF0110" in pr_ci and not str(p.get("EUINF0110") or "").strip():
            v = vote(word_110, name)
            if v:
                ws_pr.cell(row=r, column=pr_ci["EUINF0110"]).value = v
                log["champs_remplis"]["EUINF0110"] += 1
        # extraction depuis le nom (champs vides uniquement)
        if name:
            ext = extract_from_name(name, opts, mcolor)
            for c, v in ext.items():
                if c in pr_ci and not str(p.get(c) or "").strip():
                    ws_pr.cell(row=r, column=pr_ci[c]).value = v
                    log["champs_remplis"][c] += 1
        # axes du PM vides -> depuis le nom
        par = str(p.get("parent") or "").strip()
        if par in pm_by_code:
            fv = str(pm_by_code[par][1].get("family_variant") or "")
            entry = variants.get(fv)
            axes = entry["axes"] if entry else [a for a in fv.split("_")[1:] if a in pr_ci]
            ext = extract_from_name(name, opts, mcolor) if name else {}
            for a in axes:
                if a in pr_ci and not str(p.get(a) or "").strip() and a in ext:
                    ws_pr.cell(row=r, column=pr_ci[a]).value = ext[a]
                    log["axes_remplis_depuis_nom"] += 1

    # ---------- B. regroupement des orphelins en PM ----------
    # recharger l'état courant
    pr_rows = [(r, row_values(ws_pr, r, pr_hdr)) for r in range(2, ws_pr.max_row + 1)
               if ws_pr.cell(row=r, column=1).value not in (None, "")]
    orphans = [(r, p) for r, p in pr_rows
               if not str(p.get("parent") or "").strip() or str(p["parent"]).strip() not in pm_by_code]

    # regrouper par tronc (le suffixe de variante peut varier au sein du groupe)
    by_stem = defaultdict(list)
    for r, p in orphans:
        name = str(p.get("EUMKG0160-fr_FR") or "")
        if not name:
            continue
        stem, suffix, stem_orig = split_variant(name)
        by_stem[stem].append((r, p, name, stem_orig, suffix))

    max_n = max([int(m.group(1)) for c in pm_by_code for m in [re.fullmatch(r"NSPLD(\d+)", c)] if m] or [0])
    fam_default = Counter(str(p.get("family") or "") for _, p in pr_rows if p.get("family")).most_common(1)[0][0]

    def pick_variant(fam, axes):
        axes = sorted(axes)
        cand = "%s_%s" % (fam, "_".join(axes))
        if cand in variants:
            return cand
        same_fam = [(v, d) for v, d in variants.items() if d.get("family") == fam]
        exact = [v for v, d in same_fam if sorted(d["axes"]) == axes]
        if exact:
            return exact[0]
        subset = [v for v, d in same_fam if set(axes).issubset(set(d["axes"]))]
        if subset:
            return sorted(subset, key=lambda v: len(variants[v]["axes"]))[0]
        return cand

    for stem, members in sorted(by_stem.items(), key=lambda kv: -len(kv[1])):
        if len(members) < 2:
            continue
        # axes qui varient réellement
        axis_vals = defaultdict(set)
        for r, p, name, stem_orig, suffix in members:
            for a, v in classify_suffix(suffix).items():
                axis_vals[a].add(v)
        axes = sorted(a for a, vals in axis_vals.items() if len(vals) > 1)
        if not axes:
            log["groupes_ignores_doublons"].append({"stem": stem, "n": len(members),
                                                     "skus": [str(p.get("sku")) for _, p, *_ in members][:8]})
            continue
        # PM
        max_n += 1
        code = "NSPLD%03d" % max_n
        stem_name = stem
        title = prettify(members[0][3]) if members[0][3] else prettify(str(members[0][2]).split()[:6])
        fam = vote(word_fam, stem_name, min_votes=1) or fam_default
        fv = pick_variant(fam, axes)
        cat = vote(word_cat, stem_name, min_votes=1) or ""
        brand = vote(word_brand, stem_name, min_votes=1) or ""
        typ = vote(word_type, stem_name, min_votes=1) or ""
        appli = vote(word_appli, stem_name, min_votes=1) or ""
        r_new = ws_pm.max_row + 1
        ws_pm.cell(row=r_new, column=pm_ci["code"]).value = code
        ws_pm.cell(row=r_new, column=pm_ci["family_variant"]).value = fv
        if cat: ws_pm.cell(row=r_new, column=pm_ci["categories"]).value = cat
        if brand: ws_pm.cell(row=r_new, column=pm_ci["EUINF0010"]).value = brand
        if typ: ws_pm.cell(row=r_new, column=pm_ci["EUINF0020"]).value = typ
        if appli: ws_pm.cell(row=r_new, column=pm_ci["EUINF0030"]).value = appli
        ws_pm.cell(row=r_new, column=pm_ci["EUMKG0030-fr_FR"]).value = title
        ws_pm.cell(row=r_new, column=pm_ci["EUMKG0120-fr_FR"]).value = title
        pm_by_code[code] = (r_new, {"code": code, "family_variant": fv, "categories": cat})
        # produits rattachés
        for r, p, name, stem_orig, suffix in members:
            ws_pr.cell(row=r, column=pr_ci["parent"]).value = code
            ws_pr.cell(row=r, column=pr_ci["family"]).value = fam
            if cat: ws_pr.cell(row=r, column=pr_ci["categories"]).value = cat
            for a, v in classify_suffix(suffix).items():
                if a == "EUINF0233":
                    mc = match_color(mcolor, v) or match_color(mcolor, name)
                    ws_pr.cell(row=r, column=pr_ci["EUINF0233"]).value = mc or v
                elif a in pr_ci:
                    val = v
                    if a == "EUINF0240" and RE_DIM.match(v):
                        mnum = re.match(r"(\d+(?:\.\d+)?)(.*)", v)
                        if mnum:
                            val = float(mnum.group(1)) if "." in mnum.group(1) else int(float(mnum.group(1)))
                            if a + "-unit" in pr_ci:
                                ws_pr.cell(row=r, column=pr_ci[a + "-unit"]).value = mnum.group(2).strip() or "MILLIMETER"
                    ws_pr.cell(row=r, column=pr_ci[a]).value = val
        log["pm_crees"].append({"code": code, "family_variant": fv, "axes": axes, "n": len(members),
                                 "titre": title, "skus": [str(p.get("sku")) for _, p, *_ in members]})
        if len(log["exemples_pm"]) < 15:
            log["exemples_pm"].append({"code": code, "titre": title, "axes": axes,
                                       "noms": [n[:60] for _, _, n, _, _ in members[:6]]})

    wb.save(XLSX_OUT)
    log["champs_remplis"] = dict(log["champs_remplis"])
    with open(LOG, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=1)
    print("OK ->", XLSX_OUT)
    print("PM créés:", len(log["pm_crees"]), "| champs remplis:", log["champs_remplis"],
          "| axes remplis depuis nom:", log["axes_remplis_depuis_nom"])
    print("groupes ignorés (doublons de nom):", len(log["groupes_ignores_doublons"]))
    for e in log["exemples_pm"][:10]:
        print("  ", e["code"], e["axes"], e["titre"][:60], "x", len(e["noms"]))

if __name__ == "__main__":
    main()
