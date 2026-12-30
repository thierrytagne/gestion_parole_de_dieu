import sys
import tempfile
from pathlib import Path
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
from communs.config import charger_config, libelle_annee
from communs.modeles import RapportError


class ConfigurationEvenementsTests(unittest.TestCase):
    def test_config_surcharge_par_annee_et_libelle_annee(self):
        with tempfile.TemporaryDirectory() as temporaire:
            chemin = Path(temporaire) / "config.ini"
            chemin.write_text("[finance]\ncentre_retraite = P24\n[finance 2027]\ncentre_retraite = q30\n", encoding="utf-8")
            self.assertEqual(charger_config(2026, chemin)["centre_retraite"], "P24")
            self.assertEqual(charger_config(2027, chemin)["centre_retraite"], "Q30")
            chemin.write_text("[finance]\ncentre_retraite = xx\n", encoding="utf-8")
            with self.assertRaisesRegex(RapportError, "référence de cellule invalide"):
                charger_config(2026, chemin)
            chemin.write_text("[finance]\ninconnu = 1\n", encoding="utf-8")
            with self.assertRaisesRegex(RapportError, "paramètre inconnu"):
                charger_config(2026, chemin)
            chemin.write_text("[orthographe]\nmots_proteges = Tagne, Terme\n", encoding="utf-8")
            self.assertEqual(charger_config(2026, chemin)["mots_proteges"], ["Tagne", "Terme"])
            chemin.write_text("[orthographe]\ninconnu = 1\n", encoding="utf-8")
            with self.assertRaisesRegex(RapportError, "paramètre inconnu"):
                charger_config(2026, chemin)
        self.assertEqual(libelle_annee(2026), "Année 2026 (Septembre 2025 à Août 2026)")


if __name__ == "__main__":
    unittest.main()
