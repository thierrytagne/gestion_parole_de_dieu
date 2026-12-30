#!/usr/bin/env python3
"""Génération du rapport financier France et retraites pour une année."""

import argparse
from datetime import date
from pathlib import Path
import re
import sys
from xml.parsers.expat import ExpatError
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from rapport_sz.configuration import charger_configuration
from rapport_sz.generation import generer


RACINE = Path(__file__).resolve().parents[2]
MODELE = "PDD_Vorlage_Etat_financier_EA_v2.xlsx"
RESULTAT = "PDD_Vorlage_Etat_financier_EA_v2_France_{date}.xlsx"


def main() -> int:
    parser = argparse.ArgumentParser(description="Remplir les onglets France et Retraites SZ EA du modèle financier.")
    parser.add_argument("annee", help="Année du dossier, par exemple 2026.")
    parser.add_argument("--ecraser", action="store_true", help="Autoriser le remplacement du résultat.")
    args = parser.parse_args()
    if not re.fullmatch(r"[0-9]{4}", args.annee):
        parser.error("l'année doit comporter quatre chiffres.")
    try:
        dossier = RACINE / args.annee
        source = dossier / f"FINANCE GROUPE PAROLE DE DIEU_GROUPE_FRANCE_{args.annee}.xlsx"
        modele = dossier / MODELE
        sortie = RACINE / "Rendu" / args.annee / RESULTAT.format(date=date.today().strftime("%d-%m-%Y"))
        config = charger_configuration(RACINE / "config.ini", args.annee)
        generer(source, modele, sortie, config, args.ecraser)
        print(f"Rapport France créé : {sortie}")
        return 0
    except (OSError, ValueError, BadZipFile, InvalidFileException, ExpatError) as exc:
        print(f"Erreur : {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
