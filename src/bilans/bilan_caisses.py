#!/usr/bin/env python3
"""Génération d'un état général des caisses depuis un classeur annuel."""

import argparse
from datetime import date
from pathlib import Path
import re
import sys
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from bilans.configuration import charger_configuration
from bilans.bilan_extraction import (
    CENTIME, ONGLET_ARGENT, ONGLET_FINANCES, Ligne, extraire_bilan, montant_cellule,
)
from bilans.bilan_pdf import creer_pdf, euros


DOSSIER = Path(__file__).resolve().parents[2]


def choisir_classeur(annee: str) -> Path:
    dossier = DOSSIER / annee
    if not dossier.is_dir():
        raise ValueError(f"Dossier annuel introuvable : {dossier}.")
    nom = f"FINANCE GROUPE PAROLE DE DIEU_GROUPE_FRANCE_{annee}.xlsx".casefold()
    fichiers = [p for p in dossier.iterdir() if p.is_file() and p.name.casefold() == nom]
    if len(fichiers) != 1:
        raise ValueError(f"{len(fichiers)} classeur(s) financier(s) trouvé(s) pour {annee} dans {dossier} : {nom}.")
    return fichiers[0]


def main() -> int:
    parser = argparse.ArgumentParser(description="Générer l'état général des caisses en PDF.")
    parser.add_argument("annee", help="Année du dossier, par exemple 2026.")
    parser.add_argument("--excel", type=Path, help="Classeur Excel à utiliser à la place du classeur annuel.")
    parser.add_argument("--sortie", type=Path, help="Chemin du PDF à créer, dans Rendu.")
    parser.add_argument("--ecraser", action="store_true", help="Autoriser le remplacement du PDF existant.")
    args = parser.parse_args()
    if not re.fullmatch(r"[0-9]{4}", args.annee):
        parser.error("l'année doit comporter quatre chiffres.")
    try:
        classeur = args.excel if args.excel is not None else choisir_classeur(args.annee)
        rendu = DOSSIER / "Rendu"
        defaut = rendu / args.annee / f"etat_general_caisses_{date.today():%d-%m-%Y}.pdf"
        sortie = args.sortie if args.sortie is not None else defaut
        if not sortie.resolve().is_relative_to(rendu.resolve()):
            raise ValueError(f"Le fichier de sortie doit se trouver dans {rendu}.")
        if classeur.resolve() == sortie.resolve():
            raise ValueError("Le fichier de sortie ne peut pas être le fichier Excel.")
        if sortie.exists() and not args.ecraser:
            raise ValueError(f"Le fichier {sortie} existe déjà. Utilisez --ecraser pour le remplacer.")
        config = charger_configuration(DOSSIER / "config.ini", args.annee)
        lignes = extraire_bilan(classeur, config)
        sortie.parent.mkdir(parents=True, exist_ok=True)
        creer_pdf(lignes, sortie)
        print(f"PDF créé : {sortie.resolve()}")
        return 0
    except (OSError, ValueError, BadZipFile, InvalidFileException) as exc:
        print(f"Erreur : {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
