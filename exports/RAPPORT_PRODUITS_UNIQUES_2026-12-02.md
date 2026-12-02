# Rapport — Produits uniques (sans PM) + interface dédiée (02/12)

Base : `pim_source_pour_controle_PRODUITS_v2.xlsx` → sortie **`pim_source_pour_controle_PRODUITS_v3.xlsx`**

## 1. Produits simples = cas normal, plus une erreur
- Dans l'app, cocher **⭐ unique** sur une ligne de la vue 🧩 Sans PM la marque comme « produit unique confirmé » (persisté dans le sidecar de validation `data/validation_<fichier>.json`, champ `__unique__`, **le xlsx n'est pas modifié**)
- Le contrôle `parent_sans_pm` (warning) bascule alors en **`produit_unique` (info)** : « Produit simple (unique) confirmé — pas besoin de PM ». Testé : 1 884 warnings → 1 883 + 1 info, et retour arrière au décochage

## 2. Champs obligatoires des produits uniques (niveau produit, comme dans Akeneo)
3 colonnes ajoutées à la feuille **produits** (absentes avant) : `EUMKG0120-fr_FR`, `EUMKG0030-fr_FR`, `EUMKG0040-fr_FR`

Pour les **1 884 produits sans parent** (les produits avec parent sont inchangés — 0 cellule modifiée, vérifié) :
| champ | règle appliquée | remplis |
|---|---|---|
| `EUMKG0160-fr_FR` | casse propre : minuscules, majuscules conservées pour marques/acronymes (appris des noms en casse mixte + liste acronymes PVC/RAL/PET…), unités en minuscules (MM→mm, ML→ml, KG→kg…), Ø conservé | 1 268 reformatés |
| `EUMKG0120-fr_FR` | **générique** = désignation sans les attributs de variante en fin (taille, RAL, dimensions) | 1 884 |
| `EUMKG0130-fr_FR` | idem (si vide) | 1 856 |
| `EUMKG0030-fr_FR` | desc courte = tronc générique | 1 884 |
| `EUMKG0040-fr_FR` | desc longue = désignation complète en casse propre (si vide) | 1 884 |
| autres attributs | extraction nom (couleur→option, Ø, dims, taille) dans les champs vides | déjà fait en amont |

Exemples : `AGRAFES TYPE A 14 MM SOFOP TALIAPLAST` → `Agrafes type A 14 mm SOFOP TALIAPLAST` ; `ANGLE SORTANT SARNAFIL BEIGE RAL 1013` → EUMKG0160 `Angle sortant Sarnafil beige RAL 1013`, EUMKG0120 `Angle sortant Sarnafil beige`.

## 3. Interface 🧩 Sans PM améliorée (app)
- Barre d'outils : **recherche** (SKU ou nom), **filtres** (Tous / sans ⭐ unique / ⭐ uniques confirmés / obligatoires manquants), bouton **✨ Compléter tous les produits simples**
- Par ligne : ✅ validation, **⭐ unique**, colonne **oblig. n/5** (champs obligatoires remplis, manquants en tooltip), édition cellule par cellule (autosave), contrôles avec libellés, boutons **✨ compléter cette ligne**, **➕ PM** (créer la fiche PM + rattacher), 🗑
- Lignes uniques confirmées surlignées en vert
- Nouvelles API : `POST /api/produit/row/<r>/completer`, `POST /api/produits/completer_uniques` (ajoute les 3 colonnes si absentes, puis remplit — testé sur v2 : 1 884 lignes), `GET /api/orphans` renvoie `unique` + `mandatory` par ligne

## Fichiers
- `exports/pim_source_pour_controle_PRODUITS_v3.xlsx` — fichier à jour
- `exports/passe_uniques_fixlog.json`, `tools/passe_uniques.py`
- app : `app.py`, `templates/index.html`, `static/app.js`, `static/style.css`

Lancement : `PIM_FILE=exports/pim_source_pour_controle_PRODUITS_v3.xlsx PIM_PORT=8782 python3 app.py`
