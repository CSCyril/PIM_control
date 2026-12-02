# Rapport — Intégration des produits simples (upload du 02/12)

## Entrées
- `XXj7kxgp-pim_source_pour_controle.xlsx` — dernière version du PIM (upload 02/12)
- `FBFlKHEm-produits_simple_laude.csv` — liste des produits simples (SKU;DÉSIGNATION, latin-1) : **1 930 lignes, 1 927 SKU uniques** (3 doublons : LD_00001933, LD_00002111, LD_00002112)
- Export Akeneo products 01/12 (`y00tt9VO…csv`, 47 211 produits) — pour `enabled` et attributs déjà remplis
- Export Akeneo Attribute Options 01/12 — codes `EUINF0233_OPTIONxxxx` / `EUINF0140_OPTIONxxxx`

## Diff upload 02/12 vs sauvegarde 01/12
- Feuilles identiques (produits 27 cols, PM 9 cols) ; **1 produit supprimé** : `LD_00002190`
- **422 cellules produits modifiées** (dont les conversions options déjà intégrées côté Akeneo : `BLANC GRANITE` → `EUINF0233_OPTION0188`, `119` → `OPTION0358`, `712` → `OPTION0470`…)
- **11 cellules PM modifiées** (ex. `NSPLD015` family_variant `FAM005_EUINF0400` → `FAM005_EUINF0240`, `NSPLD071` → `FAM001_EUINF0233_EUINF0260`, renommages EUMKG0120)

## Produits simples : constats
- **0 SKU du CSV n'était dans le xlsx** → les 1 927 produits simples étaient totalement absents du fichier de contrôle
- 1 840 retrouvés dans l'export Akeneo (tous `enabled=1`, **sans parent, sans famille, sans catégories, sans nom** dans Akeneo → la désignation du CSV est la seule source de nom)
- 87 SKU absents de l'export Akeneo (probablement désactivés/supprimés côté Akeneo) → intégrés quand même, `enabled` laissé vide
- Les 28 orphelins existants du xlsx sont aussi sans parent dans Akeneo → laissés tels quels

## Passe réalisée (`tools/integrer_simples.py` → `pim_source_pour_controle_SIMPLES_integrees.xlsx`)
- Feuille **PM inchangée** ; lignes produits existantes **inchangées** (vérifié cellule par cellule) ; **1 927 lignes ajoutées**
- Remplissage par ligne : `sku`, `EUMKG0160-fr_FR` = désignation (CSV, nettoyée latin-1), `enabled=1` (si présent dans Akeneo)
- **Famille + catégories apprises** : 1er mot de la désignation → famille/catégories les plus fréquentes des produits existants portant ce mot (ex. `SARNAFIL` → FAM001 / NT_02_05, `BOITE A EAU` → FAM001 / NT_04_02) → **1 094/1 927 complétés**, 833 laissés vides (token inconnu)
- **Extraction depuis la désignation** :
  - couleur : RAL/NCS/4 chiffres/mot → `EUINF0233_OPTIONxxxx` : **120** (ex. RAL 1013 → OPTION0351, RAL 7047 → OPTION0501)
  - diamètre `Ø/DIA/DIAM xx` : **54** → `EUINF0140` (code option si le nombre existe dans le dictionnaire, sinon valeur brute + `MILLIMETER`, règle « brut conservé »)
  - dimensions `a/b/c`, `a x b x c`, `a x b M/ML` : EUINF0240/0250/0260 + unité → **354 / 134 / 42** (convention : `a x b M` = largeur × longueur → 0250=a, 0240=b)
  - `N MM` isolé → EUINF0240 (longueur, ex. agrafes 14 MM → 14) ; `TAILLE xx` (taille reconnue : XL, 10…) → EUINF0290 : **6**
- **Rattachement à un PM** : uniquement si le nom normalisé est identique aux produits d'un **seul** PM → **1 cas** : `LD_00002990` « PARE GRAVIER 200X200-HT70 » → rattaché à **NSPLD069** (valeurs copiées de la ligne sœur LD_2408 : EUFIL130_OPTION0009, EUINF0250=200, FAM007, EU,NT_01,NT_01_01). Aucun autre simple ne correspondait à un PM existant → les 1 926 autres restent des **produits simples** (`parent` vide), comme dans Akeneo.

## Contrôles après intégration (app lancée sur le fichier de sortie)
| contrôle | upload 02/12 seul | + simples | delta |
|---|---|---|---|
| parent_sans_pm (orphelins) | 28 | 1 954 | +1 926 (les produits simples, attendus) |
| option_invalide | 813 | 874 | +61 (49 Ø sans option au dictionnaire → bruts conservés, 6 tailles brutes, ~6 divers) |
| categorie_inconnue | 30 | 37 | +7 (hérité de NT_04_04 via apprentissage — même cause connue) |
| axe_variant_doublon / axe_variant_vide | 48 / 13 | 48 / 13 | 0 |
| **total** | **960** | **2 954** | |

La vue **🧩 Sans PM** de l'outil liste désormais les 1 954 orphelins (28 anciens + 1 926 nouveaux), tous éditables et cochables ✅ dans l'onglet Validation.

## Fichiers
- `exports/pim_source_pour_controle_SIMPLES_integrees.xlsx` — fichier de contrôle complété (base = upload 02/12)
- `exports/XXj7kxgp-pim_source_pour_controle.xlsx`, `exports/FBFlKHEm-produits_simple_laude.csv` — uploads copiés pour traçabilité
- `exports/simples_integration_fixlog.json` — détail (champs remplis, exemples, rattachés, hors Akeneo)
- `tools/integrer_simples.py` — script rejouable

## Reste à faire (manuel)
- 833 produits simples sans famille/catégories apprises → à classer (marque inconnue du fichier existant)
- 87 SKU absents de l'export Akeneo → vérifier s'ils doivent exister (enabled ?)
- 49 diamètres et 6 tailles en valeur brute (pas d'option dans le dictionnaire Akeneo) → à créer dans Akeneo ou à laisser en texte
- NT_04_04 (37 cas maintenant) toujours absent de l'arbo
