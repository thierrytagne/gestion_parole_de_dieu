"""Extraction des montants du bilan des caisses."""

from dataclasses import dataclass
from decimal import Decimal
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from bilans.configuration import ConfigurationBilan
from communs.montants import CENTIME, montant_cellule


ONGLET_FINANCES = "FINANCES GROUPE TOUT"
ONGLET_ARGENT = "ARGENT_GARDE_CHEZ_MOI"


@dataclass(frozen=True)
class Ligne:
    libelle: str
    montant: Decimal


def extraire_bilan(chemin: Path, config: ConfigurationBilan) -> list[Ligne]:
    # Les deux lectures doivent utiliser le même instantané du fichier.
    contenu = chemin.read_bytes()
    formules = load_workbook(BytesIO(contenu), data_only=False)
    valeurs = load_workbook(BytesIO(contenu), data_only=True)
    try:
        for nom in (config.feuille_finances, config.feuille_argent):
            if nom not in formules.sheetnames:
                raise ValueError(f"Onglet manquant : {nom}.")

        def somme(nom: str, adresses: list[str], obligatoire: bool = False) -> Decimal:
            total = Decimal("0.00")
            for adresse in adresses:
                if obligatoire and formules[nom][adresse].value is None:
                    raise ValueError(f"{nom}!{adresse} : total non renseigné.")
                total += montant_cellule(formules[nom], valeurs[nom], adresse)
            return total

        lignes = [
            Ligne(libelle, somme(config.feuille_argent, adresses))
            for libelle, adresses in config.reliquats
        ]
        contributions = abs(somme(config.feuille_finances, config.contributions, obligatoire=True))
        centre = abs(somme(config.feuille_finances, config.centre_finances, obligatoire=True))
        centre += somme(config.feuille_argent, config.centre_argent)
        lignes.append(Ligne("Contribution mensuelles", contributions))
        lignes.append(Ligne("Contribution Centre de retraite", centre))
        return lignes
    finally:
        formules.close()
        valeurs.close()
