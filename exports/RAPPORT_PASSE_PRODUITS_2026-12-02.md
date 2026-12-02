# Rapport — Passe complète sur les produits (02/12)

Base : `pim_source_pour_controle_SIMPLES_integrees.xlsx` (upload 02/12 + 1 927 produits simples)
Sortie : **`pim_source_pour_controle_PRODUITS_v2.xlsx`** — script `tools/passe_produits.py` (rejouable)

## A. Remplissage des champs vides (toutes les lignes produits)
Vérifié : aucune ligne supprimée/ajoutée (3 840 lignes avant = après), seules des cellules vides ont été remplies :
| colonne | cellules remplies |
|---|---|
| family (apprise par mots de la désignation) | 681 |
| categories (idem) | 680 |
| EUINF0240 (+unit) — longueur extraite du nom (`N MM`, `a x b`, `a/b/c`) | 369 |
| EUINF0250 / EUINF0260 (+unit) — largeur / épaisseur | 90 / 40 |
| EUINF0290 — taille (`TAILLE xx`, suffixe S/M/L…) | 50 |
| EUINF0140 (+unit) — diamètre `Ø/DIA xx` | 6 |
| EUINF0233 — couleur RAL/NCS/mot → option | 12 |
| EUINF0110 | 8 |
| axe de variante du PM vide rempli depuis le nom | 1 |

Règles : on ne remplit que les cellules **vides** ; couleur → code `EUINF0233_OPTIONxxxx` si l'option existe, sinon brut ; diamètre → code option si le nombre existe, sinon valeur brute + `MILLIMETER`.

## B. Regroupement des produits simples en PM (ta question sur les bouchons)
Regroupement des orphelins par **tronc de nom** (nom sans les tokens de variante en fin : taille, RAL, dimensions). Un PM est créé quand ≥ 2 produits partagent le tronc **et qu'au moins un axe varie réellement**.

- **29 PM créés** (`NSPLD386` … `NSPLD414`), **70 produits rattachés** (`parent` renseigné, famille/catégories/axes remplis)
- `family_variant` **réel** tiré de la LINKINGTABLE/addendum quand il existe pour la famille apprise + les axes (ex. `FAM006_EUINF0290`, `FAM005_EUINF0233`) ; nom du modèle = tronc joli (ex. « 5 Paires Bouchon De Remplacement À Mémoire De Forme »)
- **Tes bouchons → 2 PM**, exactement comme attendu :
  - `NSPLD390` — « 5 Paires Bouchon De Remplacement À Mémoire De Forme », `FAM006_EUINF0290`, produits LD_00009390/91/92 avec EUINF0290 = L/M/S
  - `NSPLD391` — « 5 Paires Bouchon De Remplacement Silicone », `FAM007_EUINF0290`, LD_00009393/94/95 = L/M/S
- Autres exemples : `NSPLD387` Belvis 5.5*25 (5 RAL → axe EUINF0233), `NSPLD388` Douilles monobloc (010/012/013 → EUINF0290), `NSPLD392` Porte-dalle orange, `NSPLD393` Pinceau plat eco 40/70mm…
- **16 groupes ignorés** = noms strictement identiques (vrais doublons de SKU, ex. « SERPILLERE DOUBLE » ×2) → laissés simples, listés dans le fixlog

## Contrôles (app sur le fichier de sortie vs base)
| contrôle | avant | après |
|---|---|---|
| parent_sans_pm / orphelins (vue 🧩) | 1 954 | **1 884** (−70 rattachés) |
| option_invalide | 874 | 941 (+67 : tailles S/M/L et Ø sans option au dictionnaire → bruts conservés, règle habituelle) |
| axe_variant_vide | 13 | 15 |
| categorie_inconnue | 37 | 42 (+5 hérité NT_04_04) |
| total | 2 954 | 2 958 |

Vérification d'intégrité : feuille PM = préfixe identique + 29 lignes ajoutées ; feuille produits = mêmes lignes, seules les cellules listées ci-dessus ont changé.

## Fichiers
- `exports/pim_source_pour_controle_PRODUITS_v2.xlsx` — fichier de contrôle à jour
- `exports/passe_produits_fixlog.json` — détail (PM créés, champs remplis, groupes ignorés)
- `tools/passe_produits.py` — script rejouable

Lancement sur ce fichier : `PIM_FILE=exports/pim_source_pour_controle_PRODUITS_v2.xlsx PIM_PORT=8781 python3 app.py`

## Reste à faire (manuel)
- Tailles S/M/L/XL en brut dans EUINF0290 (pas d'options dans le dictionnaire Akeneo) → à créer dans Akeneo
- 16 groupes « doublons de nom » à dédoublonner ou fusionner
- ~800 produits simples toujours sans famille/catégories (mots inconnus du fichier)
- NT_04_04 toujours absent de l'arbo (42 cas)
