# -*- coding: utf-8 -*-
"""Tests unitaires pour calculs_desenfumage.py (hors LibreOffice)."""

from __future__ import annotations

import unittest

from calculs_desenfumage import (
    CIRC_RECTILIGNE,
    MODE_NATUREL_NATUREL,
    MODE_NATUREL_MECANIQUE,
    TYPE_CIRCULATION,
    TYPE_LOCAL,
    SaisieLocal,
    calculer_up_depuis_largeur,
    calculer_volume_local,
    dimension_gaine_rectangulaire,
    recalculer_local,
)


class TestVolume(unittest.TestCase):
    def test_volume_local(self):
        vol, flag = calculer_volume_local(TYPE_LOCAL, 10.0, 20.0)
        self.assertEqual(vol, 200.0)
        self.assertEqual(flag, 1)

    def test_volume_circulation(self):
        vol, flag = calculer_volume_local(TYPE_CIRCULATION, 10.0, 20.0)
        self.assertEqual(vol, "Sans Objet")
        self.assertEqual(flag, 0)


class TestUP(unittest.TestCase):
    def test_largeur_14_deux_up(self):
        self.assertEqual(calculer_up_depuis_largeur(1.5), 2)

    def test_largeur_18_divise(self):
        self.assertAlmostEqual(calculer_up_depuis_largeur(1.8), 3.0)

    def test_largeur_2m_divise(self):
        self.assertAlmostEqual(calculer_up_depuis_largeur(2.0), 2.0 / 0.6)

    def test_sans_objet(self):
        self.assertEqual(calculer_up_depuis_largeur(0.5), "Sans objet")


class TestRecalculCirculationRect(unittest.TestCase):
    def test_circulation_rectiligne(self):
        saisie = SaisieLocal(
            type_local=TYPE_CIRCULATION,
            forme_circulation=CIRC_RECTILIGNE,
            largeur_circul=1.5,
            longueur_circul=10.0,
            mode_desenfumage=MODE_NATUREL_NATUREL,
            coef_surface_up=1.0,
            nbre_vb=1,
            nbre_vh=1,
        )
        res = recalculer_local(saisie)
        self.assertEqual(res.cellules["D26"], 2)
        self.assertEqual(res.cellules["G26"], 1)
        self.assertEqual(res.cellules["D36"], 2.0)
        self.assertIn("D53", res.cellules)
        self.assertEqual(res.cellules["D53"], "VB1")


class TestRecalculMecanique(unittest.TestCase):
    def test_debit_circulation(self):
        saisie = SaisieLocal(
            type_local=TYPE_CIRCULATION,
            forme_circulation=CIRC_RECTILIGNE,
            largeur_circul=1.5,
            mode_desenfumage=MODE_NATUREL_MECANIQUE,
            nbre_vb=1,
            nbre_vh=1,
            pct_vb=(1.0, None, None),
            pct_vh=(1.0, None, None),
            vitesses_vh=(5.0, None, None),
        )
        res = recalculer_local(saisie)
        self.assertAlmostEqual(res.cellules["D42"], 0.5 * 2 * 3600)
        self.assertIn("D44", res.cellules)
        self.assertIn("D63", res.cellules)


class TestGaine(unittest.TestCase):
    def test_dimension(self):
        dim = dimension_gaine_rectangulaire(1.0)
        self.assertIn(" x ", dim)


if __name__ == "__main__":
    unittest.main()
