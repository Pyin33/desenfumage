# Configurer `desenf.xlsx` dans LibreOffice

Guide pas à pas pour les macros Python (`Desenfumage.py`) du classeur de dimensionnement désenfumage SSI.

---

## Contexte de ce classeur

| Élément | Détail |
| --- | --- |
| **Objectif** | Dimensionner le désenfumage par local (UP, débits, surfaces VB/VH, gaines) et produire une récapitulation projet |
| **Fichier source** | `Fichiers/Desenfumage/desenf.xlsm` |
| **Fichier Calc** | `desenf.xlsx` (sans VBA, formules métier retirées du modèle) |
| **Feuilles** | `Vierge` (modèle), `Initialisation` (listes), `Recapitulation` (synthèse), + une feuille par local |
| **Calculs** | Python (`calculs_desenfumage.py`) — plus de formules sur le modèle migré |
| **Fichier lié** | Aucun |
| **INDIRECT externe** | Aucun |

### Événements VBA → macros Python

| VBA | Macro Python | Déclencheur LibreOffice |
| --- | --- | --- |
| `Nouvelle2` | `nouvelle_local` | Bouton « Nouveau local » |
| `pacoursfeuille` | `mettre_a_jour_recapitulation` | Bouton « Mettre à jour récap » |
| `Masquer` / `Afficher` | `rafraichir_affichage` | Optionnel (inclus dans recalcul) |
| Formules + `Worksheet_Change` | `recalculer_feuille_active` | Bouton « Recalculer » (+ après changement D7/D8/D15 si événement assigné) |
| — | `debug_recalcul` | Test manuel |

### Équivalences VBA → Python (résumé)

- `Nouvelle` → **non portée** ; seule `Nouvelle2` est livrée (`nouvelle_local`)
- UserForm `Cadre` / `DF_Calcul` → **hors périmètre** (saisie directe dans les cellules)
- Formules feuille `Vierge` → `calculs_desenfumage.recalculer_local`
- Typo Excel « Naturel / Natuel » → corrigée en Python
- `Mécanique / Mécanique` : libellés VB/VH comme « Naturel / Mécanique »
- Garde-fou Excel `D38` / `D44` → branche explicite sur le mode `D15`

### Incertitudes / adaptations

- Les formules d’**écart** sur `Recapitulation` (l. 17–29, `H − I/J/K`) restent en formules Calc.
- `% VB/VH` (`D64`, `D70`…) : interprétés comme multiplicateurs décimaux (ex. `0,5` = 50 %), comme dans le VBA d’origine.
- Bug VBA `pacoursfeuille` (colonne K sans `!`) corrigé dans `mettre_a_jour_recapitulation`.

---

## Prérequis

- **LibreOffice Calc** (7.x ou 24+)
- Classeur : `Fichiers/Desenfumage/desenf.xlsx`
- Modules : `Desenfumage.py` + `calculs_desenfumage.py`
- Python du projet (tests) : venv racine Excel

---

## 0. Préparer le classeur (une fois)

Depuis la racine du dépôt :

```bash
cd /Users/betpb/_codes/Excel
.venv/bin/python Fichiers/Desenfumage/preparer_desenf.py
```

→ produit `Fichiers/Desenfumage/desenf.xlsx` sans VBA et sans formules de calcul sur le modèle.

Tests unitaires (optionnel) :

```bash
cd Fichiers/Desenfumage
../../.venv/bin/python -m unittest test_calculs_desenfumage.py -v
```

---

## 1. Installer les modules Python

Copier **les deux fichiers** vers :

```text
~/Library/Application Support/LibreOffice/4/user/Scripts/python/
```

- `Desenfumage.py`
- `calculs_desenfumage.py`

1. **Aller → Aller au dossier…** (`⇧⌘G`) → chemin ci-dessus.
2. Quitter complètement LibreOffice, rouvrir.
3. **Outils → Macros → Organiser les scripts Python…** → vérifier **`Desenfumage`** :
   - `nouvelle_local`
   - `recalculer_feuille_active`
   - `rafraichir_affichage`
   - `mettre_a_jour_recapitulation`
   - `debug_recalcul`

---

## 2. Ouvrir le classeur

Ouvrir **`desenf.xlsx`** avec LibreOffice Calc et enregistrer une fois (`⌘S`).

---

## 3. Boutons recommandés

| Bouton | Macro |
| --- | --- |
| Nouveau local | `Desenfumage → nouvelle_local` |
| Recalculer | `Desenfumage → recalculer_feuille_active` |
| Mettre à jour récap | `Desenfumage → mettre_a_jour_recapitulation` |

Création : **Affichage → Barres d’outils → Contrôles de formulaire** → bouton → **Contrôle… → Événements → Exécuter une action → Macro…**

---

## 4. (Optionnel) Recalcul automatique à la saisie

Sur chaque feuille local, vous pouvez assigner un événement **Modification du contenu** vers `recalculer_feuille_active` (lourd si saisie cellule par cellule). En pratique, le **bouton Recalculer** après saisie de `D7`, `D8`, `D15`, dimensions et VB/VH est suffisant.

---

## 5. Utilisation

1. **Nouveau local** → saisir le nom → feuille créée (copie de `Vierge`), `D6` rempli.
2. Renseigner **D7** (Local / Circulation), **D8**, **D15**, dimensions, **D12/D13**.
3. **Recalculer** → valeurs et lignes visibles mises à jour.
4. Répéter pour chaque local.
5. **Mettre à jour récap** → alimente `Recapitulation` (dimensions VB/VH, HSP).

---

## 6. Structure du code (maintenance)

| Fichier | Rôle |
| --- | --- |
| `calculs_desenfumage.py` | Logique métier par blocs (UP, débits, Naturel/Naturel, VB/VH, alertes) |
| `Desenfumage.py` | I/O Calc (UNO), macros boutons, récap |
| `preparer_desenf.py` | Migration xlsm → xlsx |
| `desenf_extraction.md` | Référence formules / VBA d’origine |

Constantes réglementaires (seuils UP, plafonds débit) : section **CONSTANTES** en tête de `calculs_desenfumage.py`.

---

## Dépannage

| Problème | Piste |
| --- | --- |
| Macro absente | Les **deux** `.py` doivent être dans `Scripts/python/` ; redémarrer LO |
| « Feuille introuvable » | Vérifier noms `Vierge`, `Recapitulation`, `Initialisation` |
| Lignes toutes visibles | Lancer **Recalculer** (remplit colonne A + masquage) |
| Récap vide | Vérifier libellés colonne C (« Dimensions retenues gaine VB/VH », HSP) |

---

## Régénérer après modification du `.xlsm`

```bash
.venv/bin/python Fichiers/Desenfumage/preparer_desenf.py
```

Puis rouvrir `desenf.xlsx` dans Calc.
