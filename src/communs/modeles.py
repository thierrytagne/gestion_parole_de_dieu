"""Erreurs, structures de données et fonctions partagées."""

from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
import unicodedata


CENT = Decimal("0.01")
ZERO = Decimal("0.00")


class RapportError(Exception):
    pass


@dataclass
class Cellule:
    valeur: object = None
    formule: bool = False
    erreur: bool = False


@dataclass
class Evenement:
    date: datetime
    nom: str
    fichier: str
    entrees: Decimal
    quete_messe: Decimal
    sorties: Decimal
    details: list
    centre: object


@dataclass
class SyntheseFinanciere:
    contributions: Decimal
    sous_zone: Decimal
    entrees: Decimal
    sorties: Decimal
    solde: Decimal
    centre_retraite: Decimal = ZERO


def normaliser(texte):
    texte = unicodedata.normalize("NFKD", str(texte or ""))
    return " ".join("".join(c for c in texte if not unicodedata.combining(c)).lower().split())


def euros(valeur):
    entier, centimes = f"{valeur:.2f}".split(".")
    signe = "-" if entier.startswith("-") else ""
    entier = entier.lstrip("-")
    groupes = []
    while entier:
        groupes.append(entier[-3:])
        entier = entier[:-3]
    return f"{signe}{' '.join(reversed(groupes))},{centimes} €"
