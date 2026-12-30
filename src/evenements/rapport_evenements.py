#!/usr/bin/env python3
"""Génère un rapport PDF ou Word à partir des classeurs d'un dossier annuel."""

import argparse
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from communs.config import charger_config
from evenements.extraction import extraire_evenement, extraire_synthese
from communs.modeles import RapportError
from evenements.orthographe import Correcteur
from evenements.rendu_pdf import produire_pdf
from evenements.rendu_word import produire_word
from communs.xlsx import lire_classeur


ROOT = Path(__file__).resolve().parents[2]


def main():
    parser = argparse.ArgumentParser(description="Générer le rapport PDF ou Word des événements d'un dossier annuel.")
    parser.add_argument("annee", type=int, help="nom du dossier annuel, par exemple 2026")
    parser.add_argument("-f", "--format", type=str.lower, choices=("pdf", "word", "docx"), default="pdf",
                        help="format du rapport : pdf (par défaut), word ou docx")
    args = parser.parse_args()
    dossier = ROOT / str(args.annee)
    config = charger_config(args.annee, ROOT / "config.ini")
    if not dossier.is_dir():
        raise RapportError(f"Dossier introuvable : {dossier}")
    fichiers = sorted(p for p in dossier.glob("*.xlsx")
                      if re.match(r"^\d{2}-\d{2}-\d{4}-", p.name))
    if not fichiers:
        raise RapportError(f"Aucun classeur d'événement trouvé dans {dossier}.")
    evenements, erreurs = [], []
    for fichier in fichiers:
        try:
            evenement, avertissements = extraire_evenement(fichier, lire_classeur(fichier))
            evenements.append(evenement)
            for avertissement in avertissements:
                print(f"Attention — {fichier.name} : {avertissement}", file=sys.stderr)
        except (RapportError, OSError, zipfile.BadZipFile, ET.ParseError, KeyError, ValueError, IndexError) as exc:
            erreurs.append(f"{fichier.name} : {exc}")
    if erreurs:
        raise RapportError("Rapport non généré. Vérifier les fichiers suivants :\n- " + "\n- ".join(erreurs))
    evenements.sort(key=lambda e: (e.date, e.nom))
    nom_finance = f"FINANCE GROUPE PAROLE DE DIEU_GROUPE_FRANCE_{args.annee}.XLSX"
    classeurs_finance = [p for p in dossier.glob("*.xlsx") if p.name.upper() == nom_finance]
    if len(classeurs_finance) > 1:
        raise RapportError(f"Plusieurs classeurs financiers correspondent à l'année {args.annee}.")
    synthese = None
    if classeurs_finance:
        fichier_finance = classeurs_finance[0]
        try:
            synthese = extraire_synthese(lire_classeur(fichier_finance), config)
        except (RapportError, OSError, zipfile.BadZipFile, ET.ParseError, KeyError, ValueError, IndexError) as exc:
            raise RapportError(f"{fichier_finance.name} : {exc}") from exc
    else:
        print(f"Attention — classeur financier {nom_finance} absent : rapport généré sans synthèse France.", file=sys.stderr)
    correcteur = Correcteur(config["mots_proteges"])
    evenements_corriges = []
    for evenement in evenements:
        evenement_corrige, changements = correcteur.corriger_evenement(evenement)
        evenements_corriges.append(evenement_corrige)
        for original, correction in changements:
            print(f"Orthographe — {evenement.fichier} : « {original} » → « {correction} »", file=sys.stderr)
    evenements = evenements_corriges
    rendu = ROOT / "Rendu" / str(args.annee)
    rendu.mkdir(parents=True, exist_ok=True)
    extension = "pdf" if args.format == "pdf" else "docx"
    sortie = rendu / f"rapport_evenements_{args.annee}.{extension}"
    if extension == "pdf":
        produire_pdf(sortie, args.annee, evenements, synthese, config["mois"])
    else:
        produire_word(sortie, args.annee, evenements, synthese, config["mois"])
    print(f"Rapport créé : {sortie} ({len(evenements)} événements)")


if __name__ == "__main__":
    try:
        main()
    except (RapportError, OSError) as exc:
        print(f"Erreur : {exc}", file=sys.stderr)
        sys.exit(1)
