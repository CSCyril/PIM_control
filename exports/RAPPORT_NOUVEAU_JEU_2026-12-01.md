# Rapport — nouveau jeu de données du 01/12/2026

Fichiers reçus (dossier upload `ee8d6135…`) :
- `1_products_export_fr_FR_ecommerce_2026-11-30_14_38_46.csv` — export Akeneo **produits** (47 211 lignes × 334 colonnes)
- `2_product_models_export_fr_FR_ecommerce_2026-11-30_14_38_46.csv` — export Akeneo **product models** (9 755 lignes × 241 colonnes)
- `export_04___Attribute_Options_xlsx_2026-12-01_07-58-57.xlsx` — export **options d'attributs** (12 612 codes, 173 attributs)
- `arbo_akeneo.xlsx` — **arbre de catégories Akeneo** (119 codes NT_xx avec parent + libellés fr_FR)
- `sauvegarde_20261201_085656_pim_source_pour_controle.xlsx` — ta sauvegarde du 01/12 (fichier de contrôle, codes NSPLD001…)

## 1. Référentiels mis à jour dans l'outil (`refs/`)
| Ressource | Avant | Après |
|---|---:|---:|
| Options d'attributs | 7 445 | **13 926** (nouvel export 01/12 fusionné ; ex. EUINF0233 passe de 0 à **873 options**) |
| Catégories | 886 (arbre EU_) | **1 006** (+ arbre NT_ de `arbo_akeneo.xlsx` + racine `EU`) |
| Variantes (family_variant) | 183 | **388** (addendum régénéré : 307 variantes Akeneo + 51 du fichier de contrôle) |
| Familles | 10 | **13** (+ FAM999, FAM09900 vues dans l'export Akeneo) |

L'autocomplétion des catégories couvre donc enfin l'arbre **NT_** utilisé dans le fichier (`EU,NT_02,NT_02_02` → NT_02 = « Accessoires & finition terrasse »…). `app.py` charge maintenant **tous** les fichiers refs correspondant (plusieurs exports d'options fusionnés, arbo en plus du dictionnaire de catégories).

## 2. Statistiques des exports Akeneo (le « vrai » PIM)
- **Produits** : 47 211 lignes, 47 201 SKU uniques (10 doublons de SKU), 4 552 SKU préfixés `LD_`
  - familles : FAM001 10 216, FAM003 9 234, FAM005 6 111, SFAM004 2 696, FAM004 2 584, FAM999 1 721, FAM007 1 516, FAM002 1 309, FAM006 1 135, FAM09900 830, SFAM002 47, **9 812 sans famille**
  - 32 365 avec parent (PM), 14 846 sans parent
- **Product models** : 9 755 PM (codes EUP/COP/SOP/CAS…), **307 family_variant** distincts (top : SFAM004_SOSINF005 1 831, FAM001_EUINF0240_EUINF0250 542, FAM09900_EUINF0400 452…), catégories majoritairement racine `EU`

## 3. Réconciliation : ta sauvegarde du 01/12 vs mes derniers exports et vs Akeneo
- vs mon dernier export `CODES_NSPLD` : **+1 PM ajouté (NSPLD385)**, 0 SKU ajouté/supprimé, mais des valeurs modifiées : EUINF0400 78, EUINF0140 33, EUINF0233 26, EUINF0290 15, EUINF0140-unit 9, EULOG0050(+unit) 4+4, EUFIL130 3, EUINF0240 3, EUMKG0130 2 → ta sauvegarde est bien la version la plus à jour.
- vs export Akeneo : **1 681 / 1 914 SKU** du fichier de contrôle existent dans l'export Akeneo (233 SKU locaux non présents côté Akeneo) ; 4 552 SKU `LD_` côté Akeneo.
- Contrôles de l'outil **sur ta sauvegarde avec les nouveaux refs** : 1 301 anomalies (option_invalide 1 214, axe_variant_doublon 20 PM, axe_variant_vide 10 PM, parent_sans_pm 28, desactive 28, valeur_sans_unite 1). `famille_inconnue` et `family_variant_non_reference` ont disparu (FAM007/FAM999/variantes Akeneo maintenant connus).

## 4. Constat clé pour l'import Akeneo
Dans l'export Akeneo, **EUINF0233 et EUINF0400 utilisent des codes d'option** (`EUINF0233_OPTION0068`…) ; pour les SKU `LD_` ces champs y sont vides. Or le fichier de contrôle contient des **codes couleur bruts** (910, 716, TW01…) et du **texte libre** en EUINF0400. → Avant import dans Akeneo, il faudra une **table de mapping** codes locaux → `EUINFxxxx_OPTIONxxxx` (les libellés du nouvel export sont des RAL/NCS : `1009`, `NCS S 0500-N`…). L'autocomplétion de l'outil propose déjà ces codes+libellés.

## 5. Fichiers livrés
- `refs/` : nouvel export d'options (01/12) + `arbo_akeneo.xlsx` + addendum régénéré (variantes/familles Akeneo)
- `app.py` : chargement multi-fichiers des options et catégories (arbo)
- `exports/sauvegarde_20261201_085656_pim_source_pour_controle.xlsx` : ta sauvegarde copiée pour traçabilité
- les 2 gros CSV Akeneo (60 Mo) restent en local (trop lourds pour git) : ils ont servi à l'analyse et à l'addendum
