# -*- coding: utf-8 -*-
"""
Calculs de dimensionnement désenfumage — logique métier pure (sans UNO).

Chaque fonction publique documente les cellules Excel d'origine (feuille « Vierge »).
Point d'entrée : ``recalculer_local(saisie)``.

Adaptations par rapport au classeur Excel source
------------------------------------------------
- Branche Naturel/Naturel : ``D38`` ne teste plus ``D44`` ; le mode ``D15`` suffit.
- Libellés VB/VH : correction typo « Naturel / Natuel » → « Naturel / Naturel ».
- ``Mécanique / Mécanique`` : libellés VB/VH identiques à « Naturel / Mécanique ».
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

# =============================================================================
# CONSTANTES — seuils et libellés (feuille Initialisation / listes déroulantes)
# =============================================================================

TYPE_LOCAL = "Local"
TYPE_CIRCULATION = "Circulation"

CIRC_RECTILIGNE = "Rectiligne (Calcul au nbre UP)"
CIRC_NON_RECTILIGNE = "Non Rectiligne (Calcul UP moyen)"

MODE_NATUREL_NATUREL = "Naturel / Naturel"
MODE_NATUREL_MECANIQUE = "Naturel / Mécanique"
MODE_MECANIQUE_MECANIQUE = "Mécanique / Mécanique"

MODES_MECANIQUES: Tuple[str, ...] = (
    MODE_NATUREL_MECANIQUE,
    MODE_MECANIQUE_MECANIQUE,
)

SANS_OBJET = "Sans Objet"
SANS_OBJET_MIN = "Sans objet"

# Seuils UP (D26, D32) — source : formules Vierge
SEUIL_UP_SANS_OBJET_M = 0.9
SEUIL_UP_DEUX = 1.4
SEUIL_UP_DIVISEUR = 1.8
DIVISEUR_UP = 0.6

COEF_CIRCULATION_M3S_PAR_UP = 0.5
COEF_LOCAL_X_VOLUME = 12
PLAFOND_CIRCULATION_M3H = 28000
DEBIT_MIN_LOCAL_M3H = 1.5 * 3600
DEBIT_MAX_LOCAL_FACTEUR = 3
DIVISEUR_SURFACE_MECANIQUE = 5

COLONNES_TRAPPES: Tuple[str, ...] = ("D", "E", "F")

# Lignes masquables (colonne A = 1 si visible) — aligné sur les formules IF(A*)
LIGNES_VISIBILITE: Tuple[Tuple[int, str], ...] = (
    (8, "circulation"),
    (17, "local"),
    (18, "local"),
    (19, "local"),
    (20, "local"),
    (22, "circulation"),
    (23, "circ_rect"),
    (24, "circ_rect"),
    (25, "circ_rect"),
    (26, "circ_rect"),
    (28, "circ_non_rect"),
    (29, "circ_non_rect"),
    (30, "circ_non_rect"),
    (31, "circ_non_rect"),
    (32, "circ_non_rect"),
    (34, "naturel_naturel"),
    (35, "naturel_naturel"),
    (36, "naturel_naturel"),
    (37, "naturel_naturel"),
    (38, "naturel_naturel"),
    (40, "mecanique"),
    (41, "mecanique"),
    (42, "mecanique"),
    (43, "mecanique"),
    (44, "mecanique"),
    (45, "mecanique"),
    (52, "naturel_naturel"),
    (53, "naturel_naturel"),
    (54, "naturel_naturel"),
    (55, "naturel_naturel"),
    (56, "naturel_naturel"),
    (57, "naturel_naturel"),
    (58, "naturel_naturel"),
    (59, "naturel_naturel"),
    (62, "mecanique"),
    (63, "mecanique"),
    (64, "mecanique"),
    (65, "mecanique"),
    (66, "mecanique"),
    (67, "mecanique"),
    (68, "mecanique"),
    (69, "mecanique"),
    (70, "mecanique"),
    (71, "mecanique"),
    (72, "mecanique"),
    (73, "mecanique"),
    (74, "mecanique"),
    (75, "mecanique"),
    (76, "mecanique"),
    (77, "mecanique"),
    (78, "mecanique"),
)

Nombre = Union[int, float]
ValeurCellule = Union[str, int, float, None]


@dataclass
class SectionManuelle:
    """Section gaine saisie manuellement (H/I, K/L, N/O)."""

    largeur_cm: Optional[float] = None
    hauteur_cm: Optional[float] = None


@dataclass
class SaisieLocal:
    """Entrées utilisateur d'une feuille local (équivalent plage D6–D70 + overrides)."""

    localisation: str = ""
    type_local: str = ""
    forme_circulation: str = ""
    hsp_m: Optional[float] = None
    nbre_vb: Optional[int] = None
    nbre_vh: Optional[int] = None
    mode_desenfumage: str = ""
    dim_local_1: Optional[float] = None  # D18
    dim_local_2: Optional[float] = None  # D19
    longueur_circul: Optional[float] = None  # D24 / D29
    largeur_circul: Optional[float] = None  # D25
    surface_circul: Optional[float] = None  # D30
    coef_surface_up: Optional[float] = None  # D35
    debit_unitaire: Optional[float] = None  # D46
    pct_vb: Tuple[Optional[float], Optional[float], Optional[float]] = (None, None, None)
    pct_vh: Tuple[Optional[float], Optional[float], Optional[float]] = (None, None, None)
    vitesses_vh: Tuple[Optional[float], Optional[float], Optional[float]] = (
        None,
        None,
        None,
    )  # D71/E71/F71
    sections_vb: Tuple[SectionManuelle, SectionManuelle, SectionManuelle] = field(
        default_factory=lambda: (SectionManuelle(), SectionManuelle(), SectionManuelle())
    )
    sections_vh: Tuple[SectionManuelle, SectionManuelle, SectionManuelle] = field(
        default_factory=lambda: (SectionManuelle(), SectionManuelle(), SectionManuelle())
    )
    titre_vb_retenu: str = ""  # H68
    titre_vh_retenu: str = ""  # H76


@dataclass
class ResultatLocal:
    """Sorties à écrire sur la feuille (coordonnées → valeur)."""

    cellules: Dict[str, ValeurCellule] = field(default_factory=dict)
    alertes: List[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Utilitaires
# ---------------------------------------------------------------------------


def _nombre(valeur: Any) -> Optional[float]:
    if valeur is None or valeur == "":
        return None
    if isinstance(valeur, bool):
        return None
    if isinstance(valeur, (int, float)):
        return float(valeur)
    texte = str(valeur).strip().replace(",", ".")
    if not texte:
        return None
    try:
        return float(texte)
    except ValueError:
        return None


def _entier(valeur: Any) -> Optional[int]:
    n = _nombre(valeur)
    if n is None:
        return None
    return int(n)


def _est_sans_objet(valeur: Any) -> bool:
    if valeur is None or valeur == "":
        return True
    texte = str(valeur).strip().lower()
    return texte in ("sans objet", "sans objet.")


def _pluriel_metre(valeur: Optional[float]) -> str:
    """Équiv. E24, E25, E29, E31."""
    if valeur is not None and valeur > 1:
        return "métres"
    return "métre"


def _mode_est_naturel_naturel(mode: str) -> bool:
    return mode == MODE_NATUREL_NATUREL


def _mode_est_mecanique(mode: str) -> bool:
    return mode in MODES_MECANIQUES


def _libelles_trappes(prefixe: str, nbre: Optional[int]) -> Tuple[str, str, str]:
    n = nbre or 0
    return (
        f"{prefixe}1" if n > 0 else "",
        f"{prefixe}2" if n > 1 else "",
        f"{prefixe}3" if n > 2 else "",
    )


# ---------------------------------------------------------------------------
# Bloc 1 — Volume local (D20, G20)
# ---------------------------------------------------------------------------


def calculer_volume_local(
    type_local: str, dim1: Optional[float], dim2: Optional[float]
) -> Tuple[ValeurCellule, int]:
    """
    Équiv. ``D20`` / ``G20``.

    Local → volume = D18 × D19 ; sinon « Sans Objet ».
    """
    if type_local != TYPE_LOCAL:
        return SANS_OBJET, 0
    if dim1 is None or dim2 is None:
        return SANS_OBJET, 0
    return dim1 * dim2, 1


# ---------------------------------------------------------------------------
# Bloc 2 — Unités de passage (D26, D31, D32, G26, G32)
# ---------------------------------------------------------------------------


def calculer_up_depuis_largeur(largeur_m: float) -> ValeurCellule:
    """
    Équiv. noyau de ``D26`` / ``D32``.

    Seuils : 1,8 m → L/0,6 ; 1,4 m → 2 ; < 0,9 m → sans objet ; sinon 1.
    """
    if largeur_m < SEUIL_UP_SANS_OBJET_M:
        return SANS_OBJET_MIN
    if largeur_m >= SEUIL_UP_DIVISEUR:
        return largeur_m / DIVISEUR_UP
    if largeur_m >= SEUIL_UP_DEUX:
        return 2
    return 1


def calculer_up_rectiligne(
    type_local: str, forme: str, largeur: Optional[float]
) -> Tuple[ValeurCellule, int]:
    """Équiv. ``D26`` / ``G26``."""
    if type_local != TYPE_CIRCULATION or forme != CIRC_RECTILIGNE:
        return SANS_OBJET, 0
    if largeur is None:
        return SANS_OBJET, 0
    up = calculer_up_depuis_largeur(largeur)
    actif = 0 if _est_sans_objet(up) else 1
    return up, actif


def calculer_up_non_rectiligne(
    type_local: str,
    forme: str,
    longueur: Optional[float],
    surface: Optional[float],
) -> Tuple[Optional[float], ValeurCellule, int]:
    """
    Équiv. ``D31`` / ``D32`` / ``G32``.

    Retourne (up_moyen, nbre_up, flag_actif).
    """
    if type_local != TYPE_CIRCULATION or forme != CIRC_NON_RECTILIGNE:
        return None, SANS_OBJET, 0
    if not longueur:
        return 0.0, SANS_OBJET, 0
    up_moyen = (surface or 0) / longueur
    up = calculer_up_depuis_largeur(up_moyen)
    actif = 0 if _est_sans_objet(up) else 1
    return up_moyen, up, actif


def _up_entier_pour_calcul(up: ValeurCellule) -> Optional[int]:
    if _est_sans_objet(up):
        return None
    n = _nombre(up)
    if n is None:
        return None
    return int(round(n))


# ---------------------------------------------------------------------------
# Bloc 3 — Dimension gaine rectangulaire (D38, D45, D48, D67, D74…)
# ---------------------------------------------------------------------------


def dimension_gaine_rectangulaire(
    surface_m2: Optional[float],
    surface_reference: Optional[float] = None,
) -> str:
    """
    Équiv. formules ``ROUND(SQRT(S)*10,…) & " x " & …``.

    ``surface_reference`` : pour D45 qui utilise D37 pour le côté arrondi à la dizaine.
    """
    if surface_m2 is None or surface_m2 <= 0:
        return SANS_OBJET_MIN
    ref = surface_reference if surface_reference and surface_reference > 0 else surface_m2
    cote = round(math.sqrt(surface_m2) * 10)
    petit = round(math.sqrt(ref) * 10, -1)
    grand = cote + (cote - petit)
    return f"{grand} x {petit}"


def _dimension_depuis_section_manuelle(section: SectionManuelle) -> str:
    if section.largeur_cm and section.hauteur_cm:
        l = int(section.largeur_cm) if section.largeur_cm == int(section.largeur_cm) else section.largeur_cm
        h = int(section.hauteur_cm) if section.hauteur_cm == int(section.hauteur_cm) else section.hauteur_cm
        return f"{l} x {h}"
    return ""


def _surface_section_cm2(section: SectionManuelle) -> Optional[float]:
    if section.largeur_cm and section.hauteur_cm:
        return section.largeur_cm * section.hauteur_cm / 100.0
    return None


# ---------------------------------------------------------------------------
# Bloc 4 — Naturel / Naturel (D36–D38, D53–D58)
# ---------------------------------------------------------------------------


def calculer_naturel_naturel(
    coef_surface: Optional[float],
    up_rect: ValeurCellule,
    up_non_rect: ValeurCellule,
) -> Tuple[ValeurCellule, ValeurCellule, str]:
    """
    Équiv. ``D36``, ``D37``, ``D38`` (sans garde-fou D44).

    Surface = coef × ROUND(UP actif).
    """
    up = None
    if not _est_sans_objet(up_rect):
        up = up_rect
    elif not _est_sans_objet(up_non_rect):
        up = up_non_rect
    if up is None or coef_surface is None:
        return SANS_OBJET, SANS_OBJET, SANS_OBJET_MIN
    up_i = _up_entier_pour_calcul(up)
    if up_i is None:
        return SANS_OBJET, SANS_OBJET, SANS_OBJET_MIN
    surface = coef_surface * up_i
    dim = dimension_gaine_rectangulaire(surface)
    return surface, surface, dim


# ---------------------------------------------------------------------------
# Bloc 5 — Débits mécaniques (D41–D48)
# ---------------------------------------------------------------------------


def coefficient_debit(type_local: str) -> Tuple[float, str]:
    """Équiv. ``D41`` / ``E41``."""
    if type_local == TYPE_CIRCULATION:
        return COEF_CIRCULATION_M3S_PAR_UP, "m3/s/UP"
    return COEF_LOCAL_X_VOLUME, " x le volume"


def calculer_debit_brut(
    type_local: str,
    coef: float,
    volume: ValeurCellule,
    up_rect: ValeurCellule,
    up_non_rect: ValeurCellule,
) -> Optional[float]:
    """Équiv. ``D42``."""
    if type_local == TYPE_LOCAL and not _est_sans_objet(volume):
        vol = _nombre(volume)
        if vol is not None:
            return vol * coef
    up = None
    if not _est_sans_objet(up_rect):
        up = _up_entier_pour_calcul(up_rect)
    elif not _est_sans_objet(up_non_rect):
        up = _up_entier_pour_calcul(up_non_rect)
    if up is not None:
        return coef * up * 3600
    return None


def calculer_debit_retenu(
    debit_brut: Optional[float],
    type_local: str,
    hauteur_local_pct: Optional[float],
) -> Optional[float]:
    """Équiv. ``D43``."""
    if debit_brut is None:
        return None
    if type_local == TYPE_LOCAL:
        plafond = DEBIT_MAX_LOCAL_FACTEUR * 3600 * ((hauteur_local_pct or 0) / 100.0)
        plancher = DEBIT_MIN_LOCAL_M3H
        if debit_brut > plafond:
            return plafond
        if debit_brut < plancher:
            return plancher
        return debit_brut
    if debit_brut < PLAFOND_CIRCULATION_M3H:
        return debit_brut
    return float(PLAFOND_CIRCULATION_M3H)


def calculer_surface_mecanique(debit_retenu: Optional[float]) -> Optional[float]:
    """Équiv. ``D44`` = D43/3600/5*100."""
    if debit_retenu is None:
        return None
    return debit_retenu / 3600.0 / DIVISEUR_SURFACE_MECANIQUE * 100.0


def calculer_surface_alternative(
    debit_brut: Optional[float], debit_unitaire: Optional[float]
) -> Tuple[Optional[float], str]:
    """Équiv. ``D47`` / ``D48``."""
    if debit_unitaire is None or debit_unitaire == 0 or debit_brut is None:
        return None, ""
    surface = debit_brut / (debit_unitaire * 3600.0 / 100.0)
    dim = dimension_gaine_rectangulaire(surface)
    return surface, dim


# ---------------------------------------------------------------------------
# Bloc 6 — VB / VH mécaniques (D63–D76)
# ---------------------------------------------------------------------------


def _dimension_gaine_mecanique(
    surface: Optional[float],
    section: SectionManuelle,
    surface_ref: Optional[float] = None,
) -> str:
    manuelle = _dimension_depuis_section_manuelle(section)
    if manuelle:
        return manuelle
    if surface is None or surface <= 0:
        return ""
    return dimension_gaine_rectangulaire(surface, surface_ref)


def calculer_trappes_mecaniques(
    saisie: SaisieLocal,
    surface_mecanique: Optional[float],
    debit_retenu: Optional[float],
    surface_naturelle_ref: Optional[float],
) -> Dict[str, ValeurCellule]:
    """
    Équiv. bloc ``D63``–``F76`` (3 colonnes).

    ``Naturel / Mécanique`` : formules D66 actives.
    ``Mécanique / Mécanique`` : libellés VB/VH identiques, sans D66.
    """
    out: Dict[str, ValeurCellule] = {}
    if not _mode_est_mecanique(saisie.mode_desenfumage):
        return out

    lib_vb = _libelles_trappes("VB", saisie.nbre_vb)
    lib_vh = _libelles_trappes("VH", saisie.nbre_vh)
    cols = COLONNES_TRAPPES

    for i, col in enumerate(cols):
        if lib_vb[i]:
            out[f"{col}63"] = lib_vb[i]
        if lib_vh[i]:
            out[f"{col}69"] = lib_vh[i]

    cols_vh_prop = ("H", "K", "N")
    cols_vb_larg = ("H", "K", "N")
    cols_vb_haut = ("I", "L", "O")
    cols_vb_surf = ("J", "M", "P")

    for i, col in enumerate(cols):
        if not lib_vb[i]:
            continue
        pct = saisie.pct_vb[i]
        if pct is None or surface_mecanique is None:
            continue
        surf_vb = surface_mecanique * pct
        out[f"{col}65"] = surf_vb
        if saisie.mode_desenfumage == MODE_NATUREL_MECANIQUE and surf_vb:
            if i == 0:
                out[f"{col}66"] = round(
                    (debit_retenu or 0) / (surf_vb / 100.0) / 3600.0, 1
                )
            else:
                out[f"{col}66"] = round(
                    (debit_retenu or 0)
                    * (pct or 0)
                    / (surf_vb / 100.0)
                    / 3600.0,
                    1,
                )
        sec = saisie.sections_vb[i]
        manuelle = _dimension_depuis_section_manuelle(sec)
        if manuelle:
            out[f"{col}67"] = manuelle
            if sec.largeur_cm and sec.hauteur_cm:
                out[f"{cols_vb_larg[i]}67"] = sec.largeur_cm
                out[f"{cols_vb_haut[i]}67"] = sec.hauteur_cm
                out[f"{cols_vb_surf[i]}67"] = (
                    sec.largeur_cm * sec.hauteur_cm / 100.0
                )
        else:
            out[f"{col}67"] = dimension_gaine_rectangulaire(
                surf_vb, surf_vb if i == 0 else surface_mecanique
            )
        if saisie.titre_vb_retenu and manuelle:
            out[f"{col}68"] = f"{saisie.titre_vb_retenu} x {manuelle}"

    for i, col in enumerate(cols):
        if not lib_vh[i]:
            continue
        pct = saisie.pct_vh[i]
        if pct is None or debit_retenu is None:
            continue
        debit_vh = debit_retenu * pct
        out[f"{col}72"] = debit_vh
        out[f"{cols_vh_prop[i]}72"] = f"Proposition gaine {lib_vh[i]}"
        sec = saisie.sections_vh[i]
        manuelle = _dimension_depuis_section_manuelle(sec)
        vitesse = saisie.vitesses_vh[i]
        if manuelle and sec.largeur_cm and sec.hauteur_cm:
            out[f"{cols_vb_larg[i]}74"] = sec.largeur_cm
            out[f"{cols_vb_haut[i]}74"] = sec.hauteur_cm
            surf_cm2 = sec.largeur_cm * sec.hauteur_cm / 100.0
            out[f"{cols_vb_surf[i]}74"] = surf_cm2
            out[f"{col}73"] = surf_cm2
            out[f"{col}74"] = manuelle
            out[f"{col}75"] = debit_vh / surf_cm2 / 3600.0 * 100.0
        elif vitesse:
            surface_vh = debit_vh / (vitesse * 3600.0 / 100.0)
            out[f"{col}73"] = surface_vh
            out[f"{col}74"] = dimension_gaine_rectangulaire(surface_vh)
            out[f"{col}75"] = vitesse
        if saisie.titre_vh_retenu and manuelle:
            out[f"{col}76"] = f"{saisie.titre_vh_retenu} x {manuelle}"
        if sec.hauteur_cm and saisie.hsp_m is not None:
            out[f"{cols_vb_surf[i]}76"] = saisie.hsp_m - sec.hauteur_cm / 100.0

    return out


# ---------------------------------------------------------------------------
# Bloc 7 — Alertes (F15, C50, C60)
# ---------------------------------------------------------------------------


def collecter_alertes(
    saisie: SaisieLocal,
    flags_branches: Sequence[int],
    lib_vh_mec_present: bool,
) -> List[str]:
    """Équiv. ``F15``, ``C50``, ``C60``."""
    alertes: List[str] = []
    if saisie.nbre_vb is not None and str(saisie.nbre_vb) != "":
        if _mode_est_naturel_naturel(saisie.mode_desenfumage):
            if saisie.nbre_vh != saisie.nbre_vb:
                alertes.append("Attention Autant de VB et de VH")
        elif saisie.nbre_vh is not None and saisie.nbre_vh > saisie.nbre_vb:
            alertes.append("Attention Nbre de VB inssuffisant")

    total_flags = sum(flags_branches)
    if total_flags > 1:
        alertes.append("Attention à l'objet du calcul")
    elif total_flags == 0:
        alertes.append("Rien a calculer")

    somme_vb = sum(x or 0 for x in saisie.pct_vb)
    somme_vh = sum(x or 0 for x in saisie.pct_vh)
    if lib_vh_mec_present and (somme_vb < somme_vh or somme_vb > somme_vh):
        alertes.append("Distribuer les VB sur VH")

    return alertes


# ---------------------------------------------------------------------------
# Visibilité des lignes (colonne A)
# ---------------------------------------------------------------------------


def determiner_visibilite_lignes(saisie: SaisieLocal) -> Dict[int, int]:
    """Retourne {num_ligne: 1} pour les lignes à afficher."""
    regles = {
        "circulation": saisie.type_local == TYPE_CIRCULATION,
        "local": saisie.type_local == TYPE_LOCAL,
        "circ_rect": (
            saisie.type_local == TYPE_CIRCULATION
            and saisie.forme_circulation == CIRC_RECTILIGNE
        ),
        "circ_non_rect": (
            saisie.type_local == TYPE_CIRCULATION
            and saisie.forme_circulation == CIRC_NON_RECTILIGNE
        ),
        "naturel_naturel": _mode_est_naturel_naturel(saisie.mode_desenfumage),
        "mecanique": not _mode_est_naturel_naturel(saisie.mode_desenfumage)
        and bool(saisie.mode_desenfumage),
    }
    visible: Dict[int, int] = {}
    for ligne, cle in LIGNES_VISIBILITE:
        if regles.get(cle, False):
            visible[ligne] = 1
    return visible


# ---------------------------------------------------------------------------
# Orchestrateur
# ---------------------------------------------------------------------------


def recalculer_local(saisie: SaisieLocal) -> ResultatLocal:
    """
    Recalcule toutes les cellules dérivées d'une feuille local.

    Équiv. ensemble des formules de la feuille « Vierge » (hors récap).
    """
    out: Dict[str, ValeurCellule] = {}
    resultat = ResultatLocal()

    volume, g20 = calculer_volume_local(
        saisie.type_local, saisie.dim_local_1, saisie.dim_local_2
    )
    out["D20"] = volume
    out["G20"] = g20

    up_rect, g26 = calculer_up_rectiligne(
        saisie.type_local, saisie.forme_circulation, saisie.largeur_circul
    )
    out["D26"] = up_rect
    out["G26"] = g26
    if saisie.longueur_circul is not None:
        out["E24"] = _pluriel_metre(saisie.longueur_circul)
        out["E25"] = _pluriel_metre(saisie.largeur_circul)

    up_moyen, up_nr, g32 = calculer_up_non_rectiligne(
        saisie.type_local,
        saisie.forme_circulation,
        saisie.longueur_circul,
        saisie.surface_circul,
    )
    if up_moyen is not None:
        out["D31"] = up_moyen
        out["E29"] = _pluriel_metre(saisie.longueur_circul)
        out["E31"] = _pluriel_metre(up_moyen)
    out["D32"] = up_nr
    out["G32"] = g32

    flags = [g20, g26, g32]

    if _mode_est_naturel_naturel(saisie.mode_desenfumage):
        d36, d37, d38 = calculer_naturel_naturel(
            saisie.coef_surface_up, up_rect, up_nr
        )
        out["D36"] = d36
        out["D37"] = d37
        out["D38"] = d38

        lib_vb = _libelles_trappes("VB", saisie.nbre_vb)
        lib_vh = _libelles_trappes("VH", saisie.nbre_vh)
        for i, col in enumerate(COLONNES_TRAPPES):
            if lib_vb[i]:
                out[f"{col}53"] = lib_vb[i]
                out[f"{col}54"] = d37
                out[f"{col}55"] = d38
            if lib_vh[i]:
                out[f"{col}56"] = lib_vh[i]
                out[f"{col}57"] = d37
                out[f"{col}58"] = d38

    if not _mode_est_naturel_naturel(saisie.mode_desenfumage) and saisie.mode_desenfumage:
        coef, lib_coef = coefficient_debit(saisie.type_local)
        out["D41"] = coef
        out["E41"] = lib_coef
        debit_brut = calculer_debit_brut(
            saisie.type_local, coef, volume, up_rect, up_nr
        )
        if debit_brut is not None:
            out["D42"] = debit_brut
        debit_ret = calculer_debit_retenu(
            debit_brut, saisie.type_local, saisie.dim_local_1
        )
        if debit_ret is not None:
            out["D43"] = debit_ret
        surf_mec = calculer_surface_mecanique(debit_ret)
        if surf_mec is not None:
            out["D44"] = surf_mec
            out["D45"] = dimension_gaine_rectangulaire(
                surf_mec, _nombre(out.get("D37"))
            )
        surf_alt, dim_alt = calculer_surface_alternative(
            debit_brut, saisie.debit_unitaire
        )
        if surf_alt is not None:
            out["D47"] = surf_alt
            out["D48"] = dim_alt

        out.update(
            calculer_trappes_mecaniques(
                saisie,
                surf_mec,
                debit_ret,
                _nombre(out.get("D37")),
            )
        )

    alerte_principale = ""
    if saisie.nbre_vb is not None:
        if _mode_est_naturel_naturel(saisie.mode_desenfumage):
            if saisie.nbre_vh != saisie.nbre_vb:
                alerte_principale = "Attention Autant de VB et de VH"
        elif saisie.nbre_vh is not None and saisie.nbre_vh > saisie.nbre_vb:
            alerte_principale = "Attention Nbre de VB inssuffisant"
    out["F15"] = alerte_principale

    lib_vh_mec = any(out.get(f"{c}69") for c in COLONNES_TRAPPES)
    alertes = collecter_alertes(saisie, flags, lib_vh_mec)
    if sum(flags) > 1:
        out["C50"] = "Attention à l'objet du calcul"
    elif sum(flags) == 0:
        out["C50"] = "Rien a calculer"
    else:
        out["C50"] = ""
    for msg in alertes:
        if msg.startswith("Distribuer"):
            out["C60"] = msg
            break
    else:
        out["C60"] = ""

    visible = determiner_visibilite_lignes(saisie)
    for ligne, flag in visible.items():
        out[f"A{ligne}"] = flag

    resultat.cellules = out
    resultat.alertes = [a for a in alertes if a]
    if alerte_principale:
        resultat.alertes.insert(0, alerte_principale)
    return resultat
