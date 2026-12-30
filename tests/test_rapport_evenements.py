import sys
import unittest
from contextlib import redirect_stderr, redirect_stdout
from decimal import Decimal
from io import StringIO
from pathlib import Path
import tempfile
from unittest.mock import patch
import xml.etree.ElementTree as ET
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from evenements.extraction import extraire_evenement, extraire_synthese
from evenements.lignes import lignes_evenement
from communs.modeles import Cellule, RapportError
from evenements.orthographe import Correcteur
from rapport_evenements import main
from evenements.rendu_word import WORD


def cellule(valeur=None, formule=False):
    return Cellule(valeur, formule)


def feuilles():
    return {
        "Suivi des inscriptions": {"C2": cellule("100", True), "F2": cellule("200", True)},
        "Suivi du budget de la journée": {
            "B5": cellule("Service"), "C5": cellule("Réalisé"),
            "B6": cellule("Cuisine"), "C6": cellule("12.5"),
            "B7": cellule("Total des sorties"), "C7": cellule("12.5", True),
            "B9": cellule("centre de retraite espèces"), "C9": cellule("10"),
            "B10": cellule("centre de retraite CB et Paypal"), "C10": cellule("7.5"),
            "B11": cellule("Quête messe"), "C11": cellule("50"),
            "B12": cellule("Ventes"), "C12": cellule("100"),
            "B13": cellule("Demande de messe"), "C13": cellule("30"),
        },
    }


def feuilles_financieres():
    return {"FINANCES PAROISSE": {
        "P16": cellule("3237.4", True), "P23": cellule("24271.76"), "P30": cellule("45884.61", True),
        "P60": cellule("43252.29", True), "P62": cellule("2632.32", True),
    }}


class RapportTests(unittest.TestCase):
    def setUp(self):
        self.chemin = Path("14-12-2025-RETRAITE.xlsx")

    def test_quete_messe_ajoutee_ventes_et_demandes_ignorees(self):
        evenement, avertissements = extraire_evenement(self.chemin, feuilles())
        self.assertEqual(evenement.entrees, Decimal("150.00"))
        self.assertEqual(evenement.quete_messe, Decimal("50.00"))
        self.assertEqual(evenement.sorties, Decimal("12.50"))
        self.assertEqual(evenement.details, [("Cuisine", Decimal("12.50"))])
        self.assertEqual(evenement.centre, Decimal("17.50"))
        self.assertIn(("quete", ("Dont quête de messe", "50,00 €")), lignes_evenement(evenement))
        self.assertIn(("solde", ("Solde", "137,50 €")), lignes_evenement(evenement))
        self.assertEqual(avertissements, [])

    def test_centre_vide_ou_absent_non_affiche(self):
        donnees = feuilles()
        donnees["Suivi du budget de la journée"]["C9"] = cellule()
        donnees["Suivi du budget de la journée"]["C10"] = cellule()
        evenement, _ = extraire_evenement(self.chemin, donnees)
        self.assertIsNone(evenement.centre)
        self.assertFalse(any(genre == "centre" for genre, _ in lignes_evenement(evenement)))
        del donnees["Suivi du budget de la journée"]["B9"]
        del donnees["Suivi du budget de la journée"]["B10"]
        evenement, _ = extraire_evenement(self.chemin, donnees)
        self.assertIsNone(evenement.centre)
        self.assertFalse(any(genre == "centre" for genre, _ in lignes_evenement(evenement)))

    def test_quete_vide_ne_modifie_pas_les_entrees(self):
        donnees = feuilles()
        donnees["Suivi du budget de la journée"]["C11"] = cellule()
        evenement, _ = extraire_evenement(self.chemin, donnees)
        self.assertEqual(evenement.entrees, Decimal("100.00"))
        self.assertFalse(any(genre == "quete" for genre, _ in lignes_evenement(evenement)))

    def test_quete_formule_sans_valeur_enregistree_bloque(self):
        donnees = feuilles()
        donnees["Suivi du budget de la journée"]["C11"] = cellule(formule=True)
        with self.assertRaisesRegex(RapportError, "Budget C11.*formule sans valeur"):
            extraire_evenement(self.chemin, donnees)

    def test_solde_negatif(self):
        donnees = feuilles()
        donnees["Suivi des inscriptions"]["C2"] = cellule("10")
        donnees["Suivi du budget de la journée"]["C11"] = cellule()
        evenement, _ = extraire_evenement(self.chemin, donnees)
        self.assertIn(("solde", ("Solde", "-2,50 €")), lignes_evenement(evenement))

    def test_formule_sans_valeur_enregistree_bloque(self):
        donnees = feuilles()
        donnees["Suivi des inscriptions"]["C2"] = cellule(formule=True)
        with self.assertRaisesRegex(RapportError, "Inscriptions C2.*formule sans valeur"):
            extraire_evenement(self.chemin, donnees)

    def test_cellule_c2_absente_bloque_meme_si_f2_est_renseignee(self):
        donnees = feuilles()
        del donnees["Suivi des inscriptions"]["C2"]
        with self.assertRaisesRegex(RapportError, "Inscriptions C2.*montant manquant"):
            extraire_evenement(self.chemin, donnees)

    def test_total_incoherent_bloque(self):
        donnees = feuilles()
        donnees["Suivi du budget de la journée"]["C7"] = cellule("13", True)
        with self.assertRaisesRegex(RapportError, "différent du détail"):
            extraire_evenement(self.chemin, donnees)

    def test_quete_classee_comme_sortie_bloque(self):
        donnees = feuilles()
        donnees["Suivi du budget de la journée"]["B6"] = cellule("Quête messe")
        with self.assertRaisesRegex(RapportError, "vérifier son classement"):
            extraire_evenement(self.chemin, donnees)

    def test_montant_hors_section_non_identifie_est_signale(self):
        donnees = feuilles()
        donnees["Suivi du budget de la journée"]["B14"] = cellule("Livret Adoration")
        donnees["Suivi du budget de la journée"]["C14"] = cellule("5")
        _, avertissements = extraire_evenement(self.chemin, donnees)
        self.assertEqual(len(avertissements), 1)
        self.assertIn("Livret Adoration", avertissements[0])

    def test_synthese_financiere_et_calcul_des_70_pour_cent(self):
        synthese = extraire_synthese(feuilles_financieres())
        self.assertEqual(synthese.sous_zone, Decimal("3237.40"))
        self.assertEqual(synthese.contributions, Decimal("4624.86"))
        self.assertEqual(synthese.entrees, Decimal("45884.61"))
        self.assertEqual(synthese.sorties, Decimal("43252.29"))
        self.assertEqual(synthese.solde, Decimal("2632.32"))
        self.assertEqual(synthese.centre_retraite, Decimal("24271.76"))

    def test_correcteur_accents_fautes_et_mots_proteges(self):
        correcteur = Correcteur(["Cuisinne"])
        self.assertEqual(correcteur.corriger("Fete de noel en ete, Cuisinne et EDF 123"),
                         "Fête de noël en été, Cuisinne et EDF 123")
        correcteur = Correcteur()
        self.assertEqual(correcteur.corriger("ofrande"), "offrande")
        self.assertEqual(correcteur.corriger("singles marmittes Déco crêches"),
                         "singles marmittes Déco crêches")

    def test_correction_appliquee_aux_rapports_sans_modifier_les_montants(self):
        with tempfile.TemporaryDirectory() as temporaire:
            racine = Path(temporaire)
            dossier = racine / "2026"
            dossier.mkdir()
            (dossier / "05-10-2025-FETE.xlsx").touch()
            donnees = feuilles()
            donnees["Suivi du budget de la journée"]["B6"] = cellule("ofrande")
            messages = StringIO()
            with patch("rapport_evenements.ROOT", racine), \
                 patch("rapport_evenements.lire_classeur", return_value=donnees), \
                 redirect_stdout(StringIO()), redirect_stderr(messages):
                for format in ("pdf", "word"):
                    with patch("sys.argv", ["rapport_evenements.py", "2026", "--format", format]):
                        main()
            rendu = racine / "Rendu" / "2026"
            pdf = (rendu / "rapport_evenements_2026.pdf").read_bytes()
            for attendu in ("Fête", "offrande", "12,50 €"):
                self.assertIn(attendu.encode("cp1252"), pdf)
            with zipfile.ZipFile(rendu / "rapport_evenements_2026.docx") as archive:
                document = ET.fromstring(archive.read("word/document.xml"))
            textes = [element.text for element in document.iter(WORD + "t")]
            for attendu in ("Fête", "offrande", "12,50 €"):
                self.assertTrue(any(attendu in (texte or "") for texte in textes), attendu)
            self.assertIn("« Fete » → « Fête »", messages.getvalue())
            self.assertIn("« ofrande » → « offrande »", messages.getvalue())

    def test_synthese_financiere_incoherente_bloque(self):
        donnees = feuilles_financieres()
        donnees["FINANCES PAROISSE"]["P62"] = cellule("2632.33")
        with self.assertRaisesRegex(RapportError, "solde France P62"):
            extraire_synthese(donnees)

    def test_synthese_financiere_formule_sans_valeur_bloque(self):
        donnees = feuilles_financieres()
        donnees["FINANCES PAROISSE"]["P16"] = cellule(formule=True)
        with self.assertRaisesRegex(RapportError, "P16.*formule sans valeur"):
            extraire_synthese(donnees)

    def test_formats_generes_dans_rendu(self):
        with tempfile.TemporaryDirectory() as temporaire:
            racine = Path(temporaire)
            (racine / "2026").mkdir()
            (racine / "2026" / "14-12-2025-RETRAITE.xlsx").touch()
            (racine / "2026" / "PDD_Vorlage_Etat_financier_EA_v2.xlsx").touch()
            avertissements = StringIO()
            with patch("rapport_evenements.ROOT", racine), \
                 patch("rapport_evenements.lire_classeur", return_value=feuilles()), \
                 redirect_stdout(StringIO()), redirect_stderr(avertissements):
                for arguments, extension in (([], "pdf"), (["--format", "pdf"], "pdf"),
                                              (["--format", "word"], "docx"), (["--format", "docx"], "docx")):
                    with self.subTest(arguments=arguments), patch("sys.argv", ["rapport_evenements.py", "2026", *arguments]):
                        main()
                        resultat = racine / "Rendu" / "2026" / f"rapport_evenements_2026.{extension}"
                        self.assertTrue(resultat.is_file())
                        self.assertFalse((racine / resultat.name).exists())
                        if extension == "pdf":
                            self.assertTrue(resultat.read_bytes().startswith(b"%PDF-"))
                        else:
                            with zipfile.ZipFile(resultat) as archive:
                                document = ET.fromstring(archive.read("word/document.xml"))
                            textes = [element.text for element in document.iter(WORD + "t")]
                            for attendu in ("Retraite", "BILAN FINANCIER  |  14/12/2025", "150,00 €",
                                            "Dont quête de messe", "50,00 €", "12,50 €",
                                            "Solde", "137,50 €", "Cuisine", "Centre de retraite", "17,50 €"):
                                self.assertTrue(any(attendu in (texte or "") for texte in textes), attendu)
            self.assertIn("absent", avertissements.getvalue())

    def test_synthese_france_ajoutee_separement_aux_formats(self):
        with tempfile.TemporaryDirectory() as temporaire:
            racine = Path(temporaire)
            dossier = racine / "2026"
            dossier.mkdir()
            (dossier / "14-12-2025-RETRAITE.xlsx").touch()
            (dossier / "FINANCE GROUPE PAROLE DE DIEU_GROUPE_FRANCE_2026.xlsx").touch()

            def lire_fictif(chemin):
                return feuilles_financieres() if chemin.name.startswith("FINANCE GROUPE") else feuilles()

            with patch("rapport_evenements.ROOT", racine), \
                 patch("rapport_evenements.lire_classeur", side_effect=lire_fictif), \
                 redirect_stdout(StringIO()), redirect_stderr(StringIO()):
                for format in ("pdf", "word"):
                    with patch("sys.argv", ["rapport_evenements.py", "2026", "--format", format]):
                        main()
            with zipfile.ZipFile(racine / "Rendu" / "2026" / "rapport_evenements_2026.docx") as archive:
                document = ET.fromstring(archive.read("word/document.xml"))
            tableaux = document.findall(".//" + WORD + "tbl")
            self.assertEqual(len(tableaux), 2)
            textes = [element.text for element in tableaux[0].iter(WORD + "t")]
            for attendu in ("4 624,86 €", "3 237,40 €", "45 884,61 €", "43 252,29 €", "2 632,32 €"):
                self.assertIn(attendu, textes)
            pdf = (racine / "Rendu" / "2026" / "rapport_evenements_2026.pdf").read_bytes()
            self.assertIn("4 624,86 €".encode("cp1252"), pdf)
            self.assertIn("2 632,32 €".encode("cp1252"), pdf)


if __name__ == "__main__":
    unittest.main()
