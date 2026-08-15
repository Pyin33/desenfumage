# -*- coding: utf-8 -*-
"""
Macros Python LibreOffice pour le classeur Desenfumage (dimensionnement SSI).

Équivalences VBA → Python LibreOffice
-------------------------------------
  Nouvelle2              → nouvelle_local
  pacoursfeuille         → mettre_a_jour_recapitulation
  Masquer / Afficher     → rafraichir_affichage
  Worksheet_Change D7/D8/D15 → recalculer_feuille_active (+ rafraichir_affichage)
  Formules feuille Vierge  → calculs_desenfumage.recalculer_local

Installation (macOS)
--------------------
  1. Copier vers ``~/Library/Application Support/LibreOffice/4/user/Scripts/python/`` :
     - ``Desenfumage.py``
     - ``calculs_desenfumage.py``
  2. Ouvrir ``desenf.xlsx`` dans LibreOffice Calc.
  3. Affecter les boutons (voir Desenfumage_LibreOffice.md).

Guide : ``Desenfumage_LibreOffice.md``
"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def _ajouter_chemin_scripts_lo() -> None:
    """
    LibreOffice exécute les macros via exec() : ``__file__`` n'existe pas.
    On ajoute le dossier Scripts/python du profil utilisateur au sys.path.
    """
    candidats: List[Path] = []
    try:
        candidats.append(Path(__file__).resolve().parent)
    except NameError:
        pass
    home = Path.home()
    candidats.extend(
        (
            home / "Library/Application Support/LibreOffice/4/user/Scripts/python",
            home / "AppData/Roaming/LibreOffice/4/user/Scripts/python",
            home / ".config/libreoffice/4/user/Scripts/python",
        )
    )
    for dossier in candidats:
        if dossier.is_dir():
            texte = str(dossier)
            if texte not in sys.path:
                sys.path.insert(0, texte)
            return


_ajouter_chemin_scripts_lo()

import uno

try:
    from calculs_desenfumage import (
        LIGNES_VISIBILITE,
        SaisieLocal,
        SectionManuelle,
        _entier,
        _nombre,
        recalculer_local,
    )
except ImportError as exc:
    raise ImportError(
        "Module calculs_desenfumage introuvable. Copiez-le dans le même dossier "
        "que Desenfumage.py (Scripts/python du profil LibreOffice)."
    ) from exc

# =============================================================================
# CONFIGURATION — À ADAPTER
# =============================================================================

NOM_FEUILLE_MODELE: str = "Vierge"
NOM_FEUILLE_INIT: str = "Initialisation"
NOM_FEUILLE_RECAP: str = "Recapitulation"

# Feuilles système (non parcourues pour la récap)
FEUILLES_SYSTEME: Tuple[str, ...] = (
    NOM_FEUILLE_MODELE,
    NOM_FEUILLE_INIT,
    NOM_FEUILLE_RECAP,
)

# Copie modèle Nouvelle2 : colonnes A à P
COLONNE_COPIE_DEBUT: str = "A"
COLONNE_COPIE_FIN: str = "P"

# Cellules de saisie (feuille local)
COORD_LOCALISATION: str = "D6"
COORD_TYPE_LOCAL: str = "D7"
COORD_FORME_CIRCULATION: str = "D8"
COORD_HSP: str = "D9"
COORD_NBRE_VB: str = "D12"
COORD_NBRE_VH: str = "D13"
COORD_MODE: str = "D15"
COORD_DIM_LOCAL_1: str = "D18"
COORD_DIM_LOCAL_2: str = "D19"
COORD_LONG_CIRCUL: str = "D24"
COORD_LARG_CIRCUL: str = "D25"
COORD_LONG_NON_RECT: str = "D29"
COORD_SURFACE_NON_RECT: str = "D30"
COORD_COEF_SURFACE: str = "D35"
COORD_DEBIT_UNITAIRE: str = "D46"

# Récap — libellés recherchés en colonne C (pacoursfeuille)
LIBELLE_DIM_VB: str = "Dimensions retenues gaine VB"
LIBELLE_DIM_VH: str = "Dimensions retenues gaine VH"
LIBELLE_HSP: str = "Hauteur sous plafond (en m.)"
RECAP_LIGNE_DEBUT: int = 3

# Masquage lignes (Masquer VBA)
LIGNE_MASQUAGE_DEBUT: int = 1
LIGNE_MASQUAGE_FIN: int = 120
COLONNE_MASQUAGE: int = 0  # A = index 0

# Cellules recalculées (effacement avant réécriture)
_CELLULES_LIST: List[str] = [
    "D20", "G20", "D26", "G26", "D31", "D32", "G32",
    "D36", "D37", "D38", "D41", "E41", "D42", "D43", "D44", "D45",
    "D47", "D48", "F15", "C50", "C60", "E24", "E25", "E29", "E31",
]
for _col in ("D", "E", "F"):
    for _row in range(53, 59):
        _CELLULES_LIST.append(f"{_col}{_row}")
for _col in ("D", "E", "F"):
    for _row in range(63, 77):
        _CELLULES_LIST.append(f"{_col}{_row}")
for _col in ("H", "I", "J", "K", "L", "M", "N", "O", "P"):
    for _row in (67, 72, 74, 76):
        _CELLULES_LIST.append(f"{_col}{_row}")
CELLULES_EFFACABLES: Tuple[str, ...] = tuple(_CELLULES_LIST)

DEBUG_DESENFUMAGE: bool = False
# =============================================================================


class ErreurDesenfumage(Exception):
    """Erreur métier explicite."""


# ---------------------------------------------------------------------------
# UI
# ---------------------------------------------------------------------------


def _fenetre_parente():
    try:
        return (
            XSCRIPTCONTEXT.getDocument()
            .getCurrentController()
            .getFrame()
            .getContainerWindow()
        )
    except Exception:
        ctx = XSCRIPTCONTEXT.getComponentContext()
        toolkit = ctx.getServiceManager().createInstanceWithContext(
            "com.sun.star.awt.Toolkit", ctx
        )
        return toolkit.getDesktopWindow()


def msgbox(message: str, titre: str = "Desenfumage") -> None:
    try:
        from com.sun.star.awt.MessageBoxButtons import BUTTONS_OK
        from com.sun.star.awt.MessageBoxType import INFOBOX

        ctx = XSCRIPTCONTEXT.getComponentContext()
        toolkit = ctx.getServiceManager().createInstanceWithContext(
            "com.sun.star.awt.Toolkit", ctx
        )
        box = toolkit.createMessageBox(
            _fenetre_parente(), INFOBOX, BUTTONS_OK, titre, message
        )
        box.execute()
    except Exception:
        sys.stderr.write(f"[{titre}] {message}\n")


def demander_texte(
    message: str, titre: str, defaut: str = ""
) -> Optional[str]:
    """
    Équiv. VBA InputBox (Nouvelle2).

    Sur macOS, les dialogues UNO personnalisés ne reçoivent pas le focus UI
    et se bloquent ; on appelle AppleScript natif à la place.
    Fallback UNO sur les autres plateformes.
    """
    import platform

    if platform.system() == "Darwin":
        try:
            escaped_msg = message.replace('"', '\\"')
            escaped_title = titre.replace('"', '\\"')
            escaped_default = defaut.replace('"', '\\"')
            script = (
                f'tell application "System Events"\n'
                f'  display dialog "{escaped_msg}" default answer "{escaped_default}" '
                f'with title "{escaped_title}" buttons {{"Annuler", "OK"}} '\n'
                f'  default button "OK" cancel button "Annuler"\n'
                f'end tell'
            )
            proc = subprocess.run(
                ["osascript", "-e", script],
                capture_output=True, text=True, timeout=10
            )
            if proc.returncode != 0 or "User canceled" in proc.stderr:
                return None
            for line in proc.stdout.splitlines():
                if line.startswith("text returned:"):
                    texte = line.split(":", 1)[1].strip()
                    return texte if texte else None
            return None
        except Exception:
            pass  # fallback UNO

    # Fallback UNO (Windows / Linux)
    PUSH_BUTTON_OK = 1
    PUSH_BUTTON_CANCEL = 2
    dlg = None
    try:
        ctx = XSCRIPTCONTEXT.getComponentContext()
        sm = ctx.getServiceManager()
        toolkit = sm.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx)
        parent = _fenetre_parente()

        dlg_model = sm.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialogModel", ctx
        )
        dlg_model.Title = titre
        dlg_model.PositionX = 200
        dlg_model.PositionY = 200
        dlg_model.Width = 340
        dlg_model.Height = 110

        label = dlg_model.createInstance("com.sun.star.awt.UnoControlFixedTextModel")
        label.PositionX = 10
        label.PositionY = 8
        label.Width = 310
        label.Height = 14
        label.Label = message
        dlg_model.insertByName("lbl", label)

        field_model = dlg_model.createInstance("com.sun.star.awt.UnoControlEditModel")
        field_model.Name = "txt"
        field_model.PositionX = 10
        field_model.PositionY = 28
        field_model.Width = 310
        field_model.Height = 18
        field_model.Text = defaut
        dlg_model.insertByName("txt", field_model)

        btn_ok_model = dlg_model.createInstance("com.sun.star.awt.UnoControlButtonModel")
        btn_ok_model.Name = "ok"
        btn_ok_model.PositionX = 90
        btn_ok_model.PositionY = 58
        btn_ok_model.Width = 70
        btn_ok_model.Height = 20
        btn_ok_model.Label = "OK"
        btn_ok_model.PushButtonType = PUSH_BUTTON_OK
        btn_ok_model.DefaultButton = True
        dlg_model.insertByName("ok", btn_ok_model)

        btn_cancel_model = dlg_model.createInstance(
            "com.sun.star.awt.UnoControlButtonModel"
        )
        btn_cancel_model.Name = "cancel"
        btn_cancel_model.PositionX = 170
        btn_cancel_model.PositionY = 58
        btn_cancel_model.Width = 70
        btn_cancel_model.Height = 20
        btn_cancel_model.Label = "Annuler"
        btn_cancel_model.PushButtonType = PUSH_BUTTON_CANCEL
        dlg_model.insertByName("cancel", btn_cancel_model)

        dlg = sm.createInstanceWithContext("com.sun.star.awt.UnoControlDialog", ctx)
        dlg.setModel(dlg_model)
        dlg.createPeer(toolkit, parent)
        dlg.getControl("txt").setFocus()

        ret = dlg.execute()
        texte = dlg.getControl("txt").getModel().Text

        if ret != PUSH_BUTTON_OK:
            return None
        texte = (texte or "").strip()
        return texte if texte else None
    except Exception as exc:
        msgbox(f"Erreur ouverture dialogue : {exc}", "Desenfumage")
        return None
    finally:
        if dlg is not None:
            dlg.dispose()


# ---------------------------------------------------------------------------
# UNO — feuilles / cellules
# ---------------------------------------------------------------------------


def document_courant():
    doc = XSCRIPTCONTEXT.getDocument()
    if doc is None:
        raise ErreurDesenfumage("Aucun document Calc ouvert.")
    return doc


def exiger_feuille(doc, nom: str):
    feuilles = doc.getSheets()
    if not feuilles.hasByName(nom):
        raise ErreurDesenfumage(
            f"Feuille introuvable : « {nom} »."
        )
    return feuilles.getByName(nom)


def _col_index(lettre: str) -> int:
    lettre = lettre.upper()
    idx = 0
    for ch in lettre:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _cellule(feuille, coord: str):
    col = _col_index("".join(c for c in coord if c.isalpha()))
    row = int("".join(c for c in coord if c.isdigit())) - 1
    return feuille.getCellByPosition(col, row)


def lire_cellule(feuille, coord: str) -> Any:
    cell = _cellule(feuille, coord)
    try:
        return cell.getFormula() if cell.getFormula() else cell.getValue()
    except Exception:
        return cell.getString()


def lire_texte(feuille, coord: str) -> str:
    cell = _cellule(feuille, coord)
    formule = cell.getFormula()
    if formule and formule.startswith("="):
        val = cell.getValue()
        if val != 0.0:
            if val == int(val):
                return str(int(val))
            return str(val)
    txt = cell.getString()
    if txt:
        return txt.strip()
    val = cell.getValue()
    if val == 0.0:
        return ""
    if val == int(val):
        return str(int(val))
    return str(val)


def ecrire_cellule(feuille, coord: str, valeur: Any) -> None:
    cell = _cellule(feuille, coord)
    if valeur is None or valeur == "":
        cell.setString("")
        return
    if isinstance(valeur, (int, float)) and not isinstance(valeur, bool):
        cell.setValue(float(valeur))
    else:
        cell.setString(str(valeur))


def _section_manuelle(feuille, col_l: str, col_h: str, row: int) -> SectionManuelle:
    return SectionManuelle(
        largeur_cm=_nombre(lire_texte(feuille, f"{col_l}{row}")),
        hauteur_cm=_nombre(lire_texte(feuille, f"{col_h}{row}")),
    )


def lire_saisie(feuille) -> SaisieLocal:
    """Lit la saisie utilisateur sur une feuille local."""
    return SaisieLocal(
        localisation=lire_texte(feuille, COORD_LOCALISATION),
        type_local=lire_texte(feuille, COORD_TYPE_LOCAL),
        forme_circulation=lire_texte(feuille, COORD_FORME_CIRCULATION),
        hsp_m=_nombre(lire_texte(feuille, COORD_HSP)),
        nbre_vb=_entier(lire_texte(feuille, COORD_NBRE_VB)),
        nbre_vh=_entier(lire_texte(feuille, COORD_NBRE_VH)),
        mode_desenfumage=lire_texte(feuille, COORD_MODE),
        dim_local_1=_nombre(lire_texte(feuille, COORD_DIM_LOCAL_1)),
        dim_local_2=_nombre(lire_texte(feuille, COORD_DIM_LOCAL_2)),
        longueur_circul=_nombre(lire_texte(feuille, COORD_LONG_CIRCUL))
        or _nombre(lire_texte(feuille, COORD_LONG_NON_RECT)),
        largeur_circul=_nombre(lire_texte(feuille, COORD_LARG_CIRCUL)),
        surface_circul=_nombre(lire_texte(feuille, COORD_SURFACE_NON_RECT)),
        coef_surface_up=_nombre(lire_texte(feuille, COORD_COEF_SURFACE)),
        debit_unitaire=_nombre(lire_texte(feuille, COORD_DEBIT_UNITAIRE)),
        pct_vb=(
            _nombre(lire_texte(feuille, "D64")),
            _nombre(lire_texte(feuille, "E64")),
            _nombre(lire_texte(feuille, "F64")),
        ),
        pct_vh=(
            _nombre(lire_texte(feuille, "D70")),
            _nombre(lire_texte(feuille, "E70")),
            _nombre(lire_texte(feuille, "F70")),
        ),
        vitesses_vh=(
            _nombre(lire_texte(feuille, "D71")),
            _nombre(lire_texte(feuille, "E71")),
            _nombre(lire_texte(feuille, "F71")),
        ),
        sections_vb=(
            _section_manuelle(feuille, "H", "I", 67),
            _section_manuelle(feuille, "K", "L", 67),
            _section_manuelle(feuille, "N", "O", 67),
        ),
        sections_vh=(
            _section_manuelle(feuille, "H", "I", 74),
            _section_manuelle(feuille, "K", "L", 74),
            _section_manuelle(feuille, "N", "O", 74),
        ),
        titre_vb_retenu=lire_texte(feuille, "H68"),
        titre_vh_retenu=lire_texte(feuille, "H76"),
    )


def effacer_cellules_calculees(feuille) -> None:
    for coord in CELLULES_EFFACABLES:
        ecrire_cellule(feuille, coord, "")
    for ligne, _ in LIGNES_VISIBILITE:
        ecrire_cellule(feuille, f"A{ligne}", "")


def appliquer_resultat(feuille, cellules: Dict[str, Any]) -> None:
    for coord, valeur in cellules.items():
        ecrire_cellule(feuille, coord, valeur)


def masquer_lignes_inactives(feuille) -> None:
    """Équiv. Masquer : masque les lignes où A est vide."""
    for row in range(LIGNE_MASQUAGE_DEBUT - 1, LIGNE_MASQUAGE_FIN):
        cell = feuille.getCellByPosition(COLONNE_MASQUAGE, row)
        visible = bool(cell.getString() or cell.getValue())
        feuille.getRows().getByIndex(row).IsVisible = visible


def afficher_toutes_lignes(feuille) -> None:
    """Équiv. Afficher."""
    for row in range(LIGNE_MASQUAGE_DEBUT - 1, LIGNE_MASQUAGE_FIN):
        feuille.getRows().getByIndex(row).IsVisible = True


def _recalculer_feuille(feuille) -> None:
    saisie = lire_saisie(feuille)
    effacer_cellules_calculees(feuille)
    resultat = recalculer_local(saisie)
    appliquer_resultat(feuille, resultat.cellules)
    masquer_lignes_inactives(feuille)
    if DEBUG_DESENFUMAGE:
        msgbox(
            f"Recalcul « {saisie.localisation} »\n"
            f"{len(resultat.cellules)} cellules, "
            f"{len(resultat.alertes)} alerte(s).",
            "Debug Desenfumage",
        )


def _index_avant_recap(doc) -> int:
    """Position d'insertion (avant Recapitulation) — équivalent Nouvelle2."""
    feuilles = doc.getSheets()
    if feuilles.hasByName(NOM_FEUILLE_RECAP):
        recap = feuilles.getByName(NOM_FEUILLE_RECAP)
        for i in range(feuilles.getCount()):
            if feuilles.getByIndex(i) == recap:
                return max(0, i)
    return max(0, feuilles.getCount() - 1)


def _copier_plage(feuille_src, feuille_dst, col_debut: str, col_fin: str) -> None:
    c0 = _col_index(col_debut)
    c1 = _col_index(col_fin)
    rows = min(feuille_src.getRows().getCount(), 120)
    for row in range(rows):
        for col in range(c0, c1 + 1):
            src = feuille_src.getCellByPosition(col, row)
            dst = feuille_dst.getCellByPosition(col, row)
            dst.setString(src.getString())
            if src.getValue() != 0.0 and not src.getString():
                dst.setValue(src.getValue())


def _derniere_ligne_colonne(feuille, col_index: int) -> int:
    for row in range(feuille.getRows().getCount() - 1, -1, -1):
        cell = feuille.getCellByPosition(col_index, row)
        if cell.getString() or cell.getValue():
            return row + 1
    return 0


def _extraire_largeur_dim(texte: str) -> Optional[float]:
    if "x" not in texte.lower():
        return None
    partie = texte.lower().split("x")[0].strip()
    try:
        return float(partie.replace(",", ".")) * 0.01
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# Macros publiques
# ---------------------------------------------------------------------------


def nouvelle_local(*args) -> None:
    """Équiv. VBA ``Nouvelle2`` : nouvelle feuille + copie Vierge!A:P."""
    try:
        doc = document_courant()
        exiger_feuille(doc, NOM_FEUILLE_MODELE)
        n = doc.getSheets().getCount()
        nom = demander_texte("Entrez le nom du local :", f"Local {n + 1}")
        if not nom:
            return
        # Caractères interdits dans les noms de feuille Calc
        for ch in ('\\', '/', '?', '*', '[', ']', ':', "'"):
            nom = nom.replace(ch, "_")
        feuilles = doc.getSheets()
        idx = _index_avant_recap(doc)
        feuilles.insertNewByName(nom, idx)
        nouvelle = feuilles.getByName(nom)
        modele = feuilles.getByName(NOM_FEUILLE_MODELE)
        _copier_plage(modele, nouvelle, COLONNE_COPIE_DEBUT, COLONNE_COPIE_FIN)
        ecrire_cellule(nouvelle, COORD_LOCALISATION, nom)
        doc.getCurrentController().setActiveSheet(nouvelle)
        _recalculer_feuille(nouvelle)
        msgbox(f"Feuille « {nom} » créée.", "Desenfumage")
    except ErreurDesenfumage as exc:
        msgbox(str(exc), "Desenfumage")
    except Exception as exc:
        msgbox(f"Erreur nouvelle_local : {exc}", "Desenfumage")


def recalculer_feuille_active(*args) -> None:
    """Recalcule la feuille active (local). Équiv. formules + Worksheet_Change."""
    try:
        doc = document_courant()
        feuille = doc.getCurrentController().getActiveSheet()
        nom = feuille.getName()
        if nom in FEUILLES_SYSTEME:
            msgbox(
                "Sélectionnez une feuille de local (pas Vierge / Init / Récap).",
                "Desenfumage",
            )
            return
        _recalculer_feuille(feuille)
    except ErreurDesenfumage as exc:
        msgbox(str(exc), "Desenfumage")
    except Exception as exc:
        msgbox(f"Erreur recalcul : {exc}", "Desenfumage")


def rafraichir_affichage(*args) -> None:
    """Équiv. Afficher + Masquer sur la feuille active."""
    try:
        doc = document_courant()
        feuille = doc.getCurrentController().getActiveSheet()
        afficher_toutes_lignes(feuille)
        masquer_lignes_inactives(feuille)
    except Exception as exc:
        msgbox(f"Erreur affichage : {exc}", "Desenfumage")


def mettre_a_jour_recapitulation(*args) -> None:
    """Équiv. VBA ``pacoursfeuille``."""
    try:
        doc = document_courant()
        recap = exiger_feuille(doc, NOM_FEUILLE_RECAP)
        feuilles = doc.getSheets()
        nligne = RECAP_LIGNE_DEBUT

        for i in range(feuilles.getCount()):
            feuille = feuilles.getByIndex(i)
            nom = feuille.getName()
            if nom in FEUILLES_SYSTEME:
                continue

            localisation = lire_texte(feuille, COORD_LOCALISATION)
            ecrire_cellule(recap, f"A{nligne}", localisation)

            derniere = _derniere_ligne_colonne(feuille, 2) + 1
            for row in range(1, derniere + 1):
                libelle = lire_texte(feuille, f"C{row}")
                if libelle == LIBELLE_DIM_VB:
                    for j, col in enumerate(("E", "F", "G")):
                        dim = lire_texte(feuille, f"{('D','E','F')[j]}{row}")
                        ecrire_cellule(recap, f"{col}{nligne}", dim)
                        larg = _extraire_largeur_dim(dim)
                        if larg is not None:
                            ecrire_cellule(recap, f"{('L','M','N')[j]}{nligne}", larg)
                elif libelle == LIBELLE_DIM_VH:
                    for j, col in enumerate(("B", "C", "D")):
                        dim = lire_texte(feuille, f"{('D','E','F')[j]}{row}")
                        ecrire_cellule(recap, f"{col}{nligne}", dim)
                        larg = _extraire_largeur_dim(dim)
                        if larg is not None:
                            ecrire_cellule(recap, f"{('I','J','K')[j]}{nligne}", larg)
                elif libelle == LIBELLE_HSP:
                    hsp = lire_texte(feuille, f"D{row}")
                    ecrire_cellule(recap, f"H{nligne}", hsp)

            nligne += 1

        msgbox(f"Récapitulation mise à jour ({nligne - RECAP_LIGNE_DEBUT} local(aux)).", "Desenfumage")
    except ErreurDesenfumage as exc:
        msgbox(str(exc), "Desenfumage")
    except Exception as exc:
        msgbox(f"Erreur récap : {exc}", "Desenfumage")


def debug_recalcul(*args) -> None:
    """Affiche saisie + extrait des résultats (DEBUG)."""
    try:
        doc = document_courant()
        feuille = doc.getCurrentController().getActiveSheet()
        saisie = lire_saisie(feuille)
        res = recalculer_local(saisie)
        lignes = [
            f"Local : {saisie.localisation}",
            f"Type : {saisie.type_local} / {saisie.forme_circulation}",
            f"Mode : {saisie.mode_desenfumage}",
            f"VB/VH : {saisie.nbre_vb}/{saisie.nbre_vh}",
            f"Cellules : {len(res.cellules)}",
        ]
        for cle in ("D20", "D26", "D32", "D37", "D43", "D44"):
            if cle in res.cellules:
                lignes.append(f"  {cle} = {res.cellules[cle]}")
        if res.alertes:
            lignes.append("Alertes : " + "; ".join(res.alertes))
        msgbox("\n".join(lignes), "Debug Desenfumage")
    except Exception as exc:
        msgbox(str(exc), "Debug")


g_exportedScripts = (
    nouvelle_local,
    recalculer_feuille_active,
    rafraichir_affichage,
    mettre_a_jour_recapitulation,
    debug_recalcul,
)
