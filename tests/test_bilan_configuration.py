from pathlib import Path
import sys
import tempfile
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
from bilans.configuration import charger_configuration


ROOT = Path(__file__).resolve().parent.parent


class ConfigurationBilanTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.chemin = Path(self.temp.name) / "config.ini"
        self.texte = (
            "[bilan_caisses]\nfeuille_finances = FINANCES GROUPE TOUT\n"
            "feuille_argent = ARGENT_GARDE_CHEZ_MOI\n"
            "[bilan_caisses 2026]\ncontributions = O152\ncentre_finances = O127\n"
            "centre_argent = O23, O28\n[bilan_caisses_reliquats 2026]\n"
            "Premier reliquat = O24, O25\nDeuxième reliquat = O26\n"
        )
        self.chemin.write_text(self.texte, encoding="utf-8")

    def test_configurations_annuelles_reelles(self):
        for annee, contribution, centre, nombre in (
            ("2025", "O140", "O118", 0), ("2026", "O152", "O127", 4),
            ("2027", "O149", "O122", 5),
        ):
            with self.subTest(annee=annee):
                config = charger_configuration(ROOT / "config.ini", annee)
                self.assertEqual(config.contributions, [contribution])
                self.assertEqual(config.centre_finances, [centre])
                self.assertEqual(config.centre_argent, ["O23", "O28"])
                self.assertEqual(len(config.reliquats), nombre)
                self.assertFalse(any("O23" in adresses for _, adresses in config.reliquats))

    def test_listes_et_libelles_preserves(self):
        config = charger_configuration(self.chemin, "2026")
        self.assertEqual(config.reliquats, [
            ("Premier reliquat", ["O24", "O25"]), ("Deuxième reliquat", ["O26"])
        ])
        self.chemin.write_text(self.texte.replace("centre_argent = O23, O28", "centre_argent ="),
                               encoding="utf-8")
        self.assertEqual(charger_configuration(self.chemin, "2026").centre_argent, [])

    def test_annee_et_sections_obligatoires(self):
        with self.assertRaisesRegex(ValueError, r"bilan_caisses 2027.*manquante"):
            charger_configuration(self.chemin, "2027")
        self.chemin.write_text(self.texte.replace("[bilan_caisses_reliquats 2026]",
                                                  "[autre]"), encoding="utf-8")
        with self.assertRaisesRegex(ValueError, r"bilan_caisses_reliquats 2026.*manquante"):
            charger_configuration(self.chemin, "2026")

    def test_cellules_invalides_et_doubles_comptes(self):
        cas = (
            ("centre_argent = O23, O28", "centre_argent = O23,"),
            ("centre_finances = O127", "centre_finances = XFE1"),
            ("contributions = O152", "contributions = O127"),
            ("centre_argent = O23, O28", "centre_argent = O23, O23"),
            ("Premier reliquat = O24, O25", "Premier reliquat = O23"),
            ("Deuxième reliquat = O26", "Deuxième reliquat = O25"),
        )
        for original, invalide in cas:
            with self.subTest(invalide=invalide):
                self.chemin.write_text(self.texte.replace(original, invalide), encoding="utf-8")
                with self.assertRaises(ValueError):
                    charger_configuration(self.chemin, "2026")


if __name__ == "__main__":
    unittest.main()
