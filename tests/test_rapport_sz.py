import contextlib
from datetime import date
from io import StringIO
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from xml.dom import minidom

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
from rapport_sz.configuration import charger_configuration
from rapport_sz.generation import generer
from rapport_sz.classeur import FORMULES_FRANCE, FORMULES_RETRAITES, modifier_chaine
from rapport_sz import rapport_france


ROOT = Path(__file__).resolve().parent.parent


class RapportSZTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.dossier = self.root / "2026"
        self.dossier.mkdir()
        self.config_path = self.root / "config.ini"
        self.config_path.write_text((ROOT / "config.ini").read_text(encoding="utf-8"), encoding="utf-8")
        self.source = self.dossier / "FINANCE GROUPE PAROLE DE DIEU_GROUPE_FRANCE_2026.xlsx"
        self.modele = self.dossier / rapport_france.MODELE
        self.sortie = self.root / "Rendu" / "2026" / "rapport_test.xlsx"

        source = Workbook()
        finances = source.active
        finances.title = "FINANCES GROUPE TOUT"
        for cellule, valeur in {
            "O150": 100, "O152": 40, "O151": 20, "O153": 25, "O123": 70,
            "O120": 30, "O173": 50, "O185": 11, "O182": 10,
        }.items():
            finances[cellule] = valeur
        argent = source.create_sheet("ARGENT_GARDE_CHEZ_MOI")
        for cellule, valeur in {
            "O14": 1, "O16": 2, "O18": 3, "O20": 4, "O21": 5,
            "O23": 12, "O24": 6, "O25": 7, "O26": 8, "O27": 9,
            "O28": 13, "O30": 10, "O31": 20,
        }.items():
            argent[cellule] = valeur
        source.save(self.source)
        source.close()

        modele = Workbook()
        modele.active.title = "France"
        modele["France"]["B22"] = 7
        modele["France"]["B56"] = "=SUM(B7,B14,B22,B31,B40)"
        modele.create_sheet("Retraites SZ EA")["B19"] = "=SUM(B7,B16)"
        modele.create_sheet("Autre")["A1"] = "conserver"
        modele.save(self.modele)
        modele.close()

    def config(self):
        return charger_configuration(self.config_path, "2026")

    def test_remplissage_totaux_et_preservation(self):
        avant_source = self.source.read_bytes()
        avant_modele = self.modele.read_bytes()
        generer(self.source, self.modele, self.sortie, self.config(), False)
        classeur = load_workbook(self.sortie, data_only=True)
        self.addCleanup(classeur.close)
        france = classeur["France"]
        attendus = {
            "B4": 0, "B5": 100, "B6": 40, "B7": 60,
            "B11": 0, "B12": 20, "B13": 25, "B14": -5,
            "B28": 0, "B29": 70, "B30": 30, "B31": 40,
            "B37": 50, "B38": 11, "B39": 10, "B40": 51,
            "B45": 22, "B46": 15, "B47": 11, "B53": 48, "B56": 201,
        }
        for cellule, valeur in attendus.items():
            self.assertEqual(france[cellule].value, valeur, cellule)
        retraites = classeur["Retraites SZ EA"]
        for cellule, valeur in {
            "B4": 0, "B5": 25, "B6": 0, "B7": 25,
            "B13": 0, "B14": 20, "B15": 0, "B16": 20, "B19": 45,
        }.items():
            self.assertEqual(retraites[cellule].value, valeur, cellule)
        self.assertEqual([france[f"B{ligne}"].value for ligne in (49, 50, 51)], [None] * 3)
        self.assertEqual(classeur["Autre"]["A1"].value, "conserver")
        self.assertEqual(self.source.read_bytes(), avant_source)
        self.assertEqual(self.modele.read_bytes(), avant_modele)
        with ZipFile(self.modele) as modele, ZipFile(self.sortie) as resultat:
            self.assertEqual(set(modele.namelist()), set(resultat.namelist()))
            for nom in modele.namelist():
                if nom not in ("xl/workbook.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"):
                    self.assertEqual(modele.read(nom), resultat.read(nom), nom)
        formules = load_workbook(self.sortie, data_only=False)
        self.addCleanup(formules.close)
        self.assertEqual(formules["France"]["B53"].value, "=SUM(B45:B47)")
        self.assertEqual(formules["France"]["B56"].value, "=SUM(B7,B14,B22,B31,B40,B53)")
        self.assertEqual(formules["Retraites SZ EA"]["B7"].value, "=B4+B5-B6")
        self.assertEqual(formules["Retraites SZ EA"]["B16"].value, "=B13+B14-B15")
        self.assertEqual(formules["Retraites SZ EA"]["B19"].value, "=SUM(B7,B16)")

    def test_sorties_retraites_configurables(self):
        with self.config_path.open("a", encoding="utf-8") as fichier:
            fichier.write("\n[rapport_sz_retraites 2026]\nb6 = O14, O16\nb15 = O25\n")
        generer(self.source, self.modele, self.sortie, self.config(), False)
        classeur = load_workbook(self.sortie, data_only=True)
        self.addCleanup(classeur.close)
        feuille = classeur["Retraites SZ EA"]
        for cellule, valeur in {"B6": 3, "B7": 22, "B15": 7, "B16": 13, "B19": 35}.items():
            self.assertEqual(feuille[cellule].value, valeur, cellule)
        self.assertEqual(classeur["France"]["B7"].value, 60)

    def test_onglet_retraites_manquant_preserve_resultat(self):
        generer(self.source, self.modele, self.sortie, self.config(), False)
        precedent = self.sortie.read_bytes()
        modele = load_workbook(self.modele)
        del modele["Retraites SZ EA"]
        modele.save(self.modele)
        modele.close()
        with self.assertRaisesRegex(ValueError, "onglet manquant : Retraites SZ EA"):
            generer(self.source, self.modele, self.sortie, self.config(), True)
        self.assertEqual(self.sortie.read_bytes(), precedent)

    def test_ajout_cellule_surcharge_annuelle_et_ecrasement(self):
        with self.config_path.open("a", encoding="utf-8") as fichier:
            fichier.write("\n[rapport_sz_argent 2026]\nb45 = O18, O20, O24, O27, O30\n")
        generer(self.source, self.modele, self.sortie, self.config(), False)
        with self.assertRaisesRegex(ValueError, "--ecraser"):
            generer(self.source, self.modele, self.sortie, self.config(), False)
        generer(self.source, self.modele, self.sortie, self.config(), True)
        classeur = load_workbook(self.sortie, data_only=True)
        self.addCleanup(classeur.close)
        self.assertEqual(classeur["France"]["B45"].value, 32)
        self.assertEqual(classeur["France"]["B53"].value, 58)
        self.assertEqual(classeur["France"]["B56"].value, 211)

    def test_vide_et_formule_sans_cache(self):
        classeur = load_workbook(self.source)
        classeur["FINANCES GROUPE TOUT"]["O151"] = None
        classeur.save(self.source)
        classeur.close()
        avertissements = StringIO()
        with contextlib.redirect_stderr(avertissements):
            generer(self.source, self.modele, self.sortie, self.config(), False)
        self.assertIn("FINANCES GROUPE TOUT!O151", avertissements.getvalue())
        classeur = load_workbook(self.source)
        classeur["FINANCES GROUPE TOUT"]["O151"] = "=1+2"
        classeur.save(self.source)
        classeur.close()
        precedent = self.sortie.read_bytes()
        with self.assertRaisesRegex(ValueError, "formule sans résultat enregistré"):
            generer(self.source, self.modele, self.sortie, self.config(), True)
        self.assertEqual(self.sortie.read_bytes(), precedent)

    def test_configuration_invalide_et_onglet_manquant(self):
        texte = self.config_path.read_text(encoding="utf-8")
        for invalide in ("O18, ", "XFE1", "O18, O18"):
            with self.subTest(invalide=invalide):
                self.config_path.write_text(texte.replace("b45 = O18, O20, O24, O27",
                                                         f"b45 = {invalide}"), encoding="utf-8")
                with self.assertRaises(ValueError):
                    self.config()
        self.config_path.write_text(texte, encoding="utf-8")
        for remplacement in ("b5 =", "b5 = O23,"):
            self.config_path.write_text(texte.replace("b5 = O23, O28", remplacement), encoding="utf-8")
            with self.assertRaises(ValueError):
                self.config()
        self.config_path.write_text(texte, encoding="utf-8")
        classeur = load_workbook(self.source)
        del classeur["ARGENT_GARDE_CHEZ_MOI"]
        classeur.save(self.source)
        classeur.close()
        with self.assertRaisesRegex(ValueError, "onglet manquant"):
            generer(self.source, self.modele, self.sortie, self.config(), False)
        self.assertFalse(self.sortie.exists())

    def test_commande_et_protection(self):
        with patch.object(rapport_france, "RACINE", self.root), \
             patch.object(rapport_france, "date") as date_du_jour, \
             patch.object(sys, "argv", ["rapport_france.py", "2026"]), \
             contextlib.redirect_stdout(StringIO()), contextlib.redirect_stderr(StringIO()):
            date_du_jour.today.return_value = date(2026, 12, 30)
            self.assertEqual(rapport_france.main(), 0)
            premier = self.root / "Rendu" / "2026" / "PDD_Vorlage_Etat_financier_EA_v2_France_30-12-2026.xlsx"
            self.assertTrue(premier.is_file())
            self.assertEqual(rapport_france.main(), 1)
            with patch.object(sys, "argv", ["rapport_france.py", "2026", "--ecraser"]):
                self.assertEqual(rapport_france.main(), 0)
            date_du_jour.today.return_value = date(2026, 12, 31)
            self.assertEqual(rapport_france.main(), 0)
            self.assertTrue((premier.parent / "PDD_Vorlage_Etat_financier_EA_v2_France_31-12-2026.xlsx").is_file())
            self.assertTrue(premier.is_file())

    def test_chaine_de_calcul_et_feuilles_implicites(self):
        xml = (b'<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
               b'<c r="B56" i="2"/><c r="C1"/><c r="B54" i="3"/></calcChain>')
        chaine = modifier_chaine(xml, "2", {"B7": 0, "B53": 0, "B56": 0}, FORMULES_FRANCE)
        chaine = modifier_chaine(chaine, "3", {"B7": 0, "B16": 0, "B19": 0}, FORMULES_RETRAITES)
        cellules = minidom.parseString(chaine).getElementsByTagNameNS("*", "c")
        donnees = [(c.getAttribute("r"), c.getAttribute("i")) for c in cellules]
        self.assertEqual(donnees[:6], [(c, "2") for c in ("B7", "B14", "B31", "B40", "B53", "B56")])
        self.assertEqual(donnees[6:], [("C1", "2"), ("B54", "3"),
                                       ("B7", "3"), ("B16", "3"), ("B19", "3")])


if __name__ == "__main__":
    unittest.main()
