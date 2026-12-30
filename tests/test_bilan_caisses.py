import base64
from contextlib import redirect_stderr, redirect_stdout
from dataclasses import replace
from datetime import date
from io import StringIO
import re
import subprocess
import sys
import tempfile
import unittest
import zlib
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import bilan_caisses
from bilans.configuration import ConfigurationBilan
from bilan_caisses import (
    ONGLET_ARGENT,
    ONGLET_FINANCES,
    creer_pdf,
    euros,
    extraire_bilan,
    main,
)


class BilanTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.chemin = Path(self.temp.name) / "classeur.xlsx"
        self.classeur = Workbook()
        self.finances = self.classeur.active
        self.finances.title = ONGLET_FINANCES
        self.argent = self.classeur.create_sheet(ONGLET_ARGENT)
        self.argent["B4"] = "Reliquat retraite"
        self.argent["O4"] = 12.345
        self.argent["B5"] = "Autre RELIQUAT"
        self.finances["O13"] = -20.25
        self.finances["O25"] = -30
        self.config = ConfigurationBilan(
            ONGLET_FINANCES, ONGLET_ARGENT, ["O13"], ["O25"], ["O23", "O28"],
            [("Reliquat retraite", ["O4"]), ("Autre RELIQUAT", ["O5"])],
        )
        self.config_path = Path(self.temp.name) / "config.ini"
        self.config_path.write_text(
            "[bilan_caisses]\nfeuille_finances = FINANCES GROUPE TOUT\n"
            "feuille_argent = ARGENT_GARDE_CHEZ_MOI\n"
            "[bilan_caisses 2025]\ncontributions = O13\ncentre_finances = O25\n"
            "centre_argent = O23, O28\n[bilan_caisses_reliquats 2025]\n"
            "Reliquat retraite = O4\nAutre RELIQUAT = O5\n",
            encoding="utf-8",
        )

    def enregistrer(self):
        self.classeur.save(self.chemin)

    def extraire(self):
        return extraire_bilan(self.chemin, self.config)

    def test_script_depuis_un_autre_dossier(self):
        racine = Path(__file__).resolve().parent.parent
        self.assertEqual(bilan_caisses.DOSSIER, racine)
        resultat = subprocess.run(
            [sys.executable, str(racine / "src" / "bilan_caisses.py"), "--help"],
            cwd=self.temp.name, capture_output=True, text=True,
        )
        self.assertEqual(resultat.returncode, 0, resultat.stderr)

    def test_calcul_et_pdf(self):
        self.enregistrer()
        lignes = self.extraire()
        self.assertEqual([ligne.montant for ligne in lignes], [
            Decimal("12.35"), Decimal("0.00"), Decimal("20.25"), Decimal("30.00"),
        ])
        self.assertEqual(euros(sum(l.montant for l in lignes)), "62,60 €")
        pdf = Path(self.temp.name) / "bilan.pdf"
        creer_pdf(lignes, pdf)
        self.assertTrue(pdf.read_bytes().startswith(b"%PDF-"))

    def test_formule_sans_valeur_enregistree(self):
        self.argent["O4"] = "=SUM(C4:N4)"
        self.enregistrer()
        with self.assertRaisesRegex(ValueError, "formule sans résultat enregistré"):
            self.extraire()

    def test_detection_automatique_desactivee(self):
        self.argent["B23"] = "RELIQUAT CENTRE"
        self.argent["O23"] = 5
        self.enregistrer()
        lignes = self.extraire()
        self.assertEqual(len(lignes), 4)
        self.assertEqual(lignes[-1].montant, Decimal("35.00"))

    def test_sommes_configurees_et_montants_signes(self):
        self.argent["O5"] = 1.20
        self.argent["O23"] = 10.10
        self.argent["O28"] = -2.25
        self.finances["O14"] = -4.75
        self.finances["O26"] = 5
        self.config = replace(
            self.config, contributions=["O13", "O14"], centre_finances=["O25", "O26"],
            reliquats=[("Reliquats regroupés", ["O4", "O5"])],
        )
        self.enregistrer()
        lignes = self.extraire()
        self.assertEqual([ligne.montant for ligne in lignes],
                         [Decimal("13.55"), Decimal("25.00"), Decimal("32.85")])

    def test_formule_centre_sans_cache_bloque(self):
        self.argent["O23"] = "=1+2"
        self.enregistrer()
        with self.assertRaisesRegex(ValueError, "O23.*formule sans résultat enregistré"):
            self.extraire()

    def test_erreur_excel_centre_bloque(self):
        self.argent["O28"] = "#DIV/0!"
        self.enregistrer()
        with self.assertRaisesRegex(ValueError, "O28.*montant invalide"):
            self.extraire()

    def test_annee_obligatoire_pour_excel(self):
        with patch.object(sys, "argv", ["bilan_caisses.py", "--excel", str(self.chemin)]), \
             redirect_stderr(StringIO()), self.assertRaises(SystemExit) as erreur:
            main()
        self.assertEqual(erreur.exception.code, 2)

    def test_total_financier_vide(self):
        self.finances["O25"] = None
        self.enregistrer()
        with self.assertRaisesRegex(ValueError, "total non renseigné"):
            self.extraire()

    def test_absence_de_reliquat(self):
        self.argent["B4"] = None
        self.argent["B5"] = None
        self.config = replace(self.config, reliquats=[])
        self.enregistrer()
        self.assertEqual([ligne.montant for ligne in self.extraire()],
                         [Decimal("20.25"), Decimal("30.00")])

    def test_classeur_annuel_et_protection_du_rendu(self):
        racine = Path(self.temp.name)
        dossier = racine / "2025"
        dossier.mkdir()
        self.chemin = dossier / "FINANCE GROUPE PAROLE DE DIEU_GROUPE_FRANCE_2025.xlsx"
        self.enregistrer()
        (dossier / "autre_classeur.xlsx").touch()
        sortie = racine / "Rendu" / "2025" / "etat_general_caisses_30-12-2026.pdf"
        with patch("bilan_caisses.DOSSIER", racine), \
             patch.object(bilan_caisses, "date") as date_du_jour, \
             patch.object(sys, "argv", ["bilan_caisses.py", "2025"]), \
             redirect_stdout(StringIO()), redirect_stderr(StringIO()) as erreurs:
            date_du_jour.today.return_value = date(2026, 12, 30)
            self.assertEqual(main(), 0)
            self.assertTrue(sortie.read_bytes().startswith(b"%PDF-"))
            self.assertEqual(main(), 1)
            self.assertIn("--ecraser", erreurs.getvalue())
            with patch.object(sys, "argv", ["bilan_caisses.py", "2025", "--ecraser"]):
                self.assertEqual(main(), 0)
            precedent = sortie.read_bytes()
            date_du_jour.today.return_value = date(2026, 12, 31)
            self.assertEqual(main(), 0)
            self.assertTrue((sortie.parent / "etat_general_caisses_31-12-2026.pdf").is_file())
            self.assertEqual(sortie.read_bytes(), precedent)

    def test_sortie_personnalisee(self):
        self.enregistrer()
        racine = Path(self.temp.name)
        sortie = racine / "Rendu" / "personnalise.pdf"
        with patch("bilan_caisses.DOSSIER", racine), \
             patch.object(sys, "argv", ["bilan_caisses.py", "2025", "--excel", str(self.chemin),
                                        "--sortie", str(sortie)]), redirect_stdout(StringIO()):
            self.assertEqual(main(), 0)
        self.assertTrue(sortie.read_bytes().startswith(b"%PDF-"))

    def test_sortie_hors_rendu_refusee(self):
        self.enregistrer()
        racine = Path(self.temp.name)
        with patch("bilan_caisses.DOSSIER", racine), \
             patch.object(sys, "argv", ["bilan_caisses.py", "2025", "--excel", str(self.chemin),
                                        "--sortie", str(racine / "interdit.pdf")]), \
             redirect_stderr(StringIO()) as erreurs:
            self.assertEqual(main(), 1)
            self.assertIn("doit se trouver dans", erreurs.getvalue())
        self.assertFalse((racine / "interdit.pdf").exists())

    def test_classeur_annuel_absent(self):
        racine = Path(self.temp.name)
        (racine / "2026").mkdir()
        with patch("bilan_caisses.DOSSIER", racine), \
             patch.object(sys, "argv", ["bilan_caisses.py", "2026"]), \
             redirect_stderr(StringIO()) as erreurs:
            self.assertEqual(main(), 1)
            self.assertIn("0 classeur(s) financier(s)", erreurs.getvalue())

    def test_annee_non_configuree_sans_sortie(self):
        racine = Path(self.temp.name)
        dossier = racine / "2026"
        dossier.mkdir()
        self.chemin = dossier / "FINANCE GROUPE PAROLE DE DIEU_GROUPE_FRANCE_2026.xlsx"
        self.enregistrer()
        with patch("bilan_caisses.DOSSIER", racine), \
             patch.object(sys, "argv", ["bilan_caisses.py", "2026"]), \
             redirect_stderr(StringIO()) as erreurs:
            self.assertEqual(main(), 1)
            self.assertIn("bilan_caisses 2026", erreurs.getvalue())
        self.assertFalse((racine / "Rendu" / "2026").exists())

    def test_pdf_masque_les_montants_nuls(self):
        self.argent["B6"] = "Reliquat negatif"
        self.argent["O6"] = -1
        self.config = replace(self.config, reliquats=self.config.reliquats + [("Reliquat negatif", ["O6"])])
        self.finances["O13"] = 0
        self.enregistrer()
        pdf = Path(self.temp.name) / "bilan.pdf"
        creer_pdf(self.extraire(), pdf)
        flux = re.search(rb"stream\r?\n(.*?)endstream", pdf.read_bytes(), re.S)
        self.assertIsNotNone(flux)
        contenu = zlib.decompress(base64.a85decode(b"<~" + flux.group(1).strip(), adobe=True))
        self.assertIn(b"Reliquat retraite", contenu)
        self.assertIn(b"Reliquat negatif", contenu)
        self.assertIn(b"Contribution Centre de retraite", contenu)
        self.assertNotIn(b"Autre RELIQUAT", contenu)
        self.assertNotIn(b"Contribution mensuelles", contenu)
        self.assertIn(b"41,35", contenu)

    def test_pdf_toutes_rubriques_nulles(self):
        self.argent["O4"] = 0
        self.finances["O13"] = 0
        self.finances["O25"] = 0
        self.enregistrer()
        pdf = Path(self.temp.name) / "bilan.pdf"
        creer_pdf(self.extraire(), pdf)
        flux = re.search(rb"stream\r?\n(.*?)endstream", pdf.read_bytes(), re.S)
        self.assertIsNotNone(flux)
        contenu = zlib.decompress(base64.a85decode(b"<~" + flux.group(1).strip(), adobe=True))
        self.assertNotIn(b"Reliquat retraite", contenu)
        self.assertNotIn(b"Contribution", contenu)
        self.assertIn(b"TOTAL", contenu)
        self.assertIn(b"0,00", contenu)


if __name__ == "__main__":
    unittest.main()
