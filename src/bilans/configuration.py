"""Paramètres annuels de l'état général des caisses."""

import configparser
from dataclasses import dataclass
from pathlib import Path

from communs.cellules import lire_liste_cellules


@dataclass(frozen=True)
class ConfigurationBilan:
    feuille_finances: str
    feuille_argent: str
    contributions: list[str]
    centre_finances: list[str]
    centre_argent: list[str]
    reliquats: list[tuple[str, list[str]]]


def charger_configuration(chemin: Path, annee: str) -> ConfigurationBilan:
    analyseur = configparser.ConfigParser(interpolation=None)
    analyseur.optionxform = str
    try:
        with chemin.open(encoding="utf-8") as fichier:
            analyseur.read_file(fichier)
    except configparser.Error as exc:
        raise ValueError(f"{chemin} : configuration invalide : {exc}") from exc

    def valeurs_section(nom: str, cles: tuple[str, ...]) -> dict[str, str]:
        if not analyseur.has_section(nom):
            raise ValueError(f"{chemin} : section [{nom}] manquante.")
        valeurs = dict(analyseur.items(nom))
        inconnues = valeurs.keys() - set(cles)
        if inconnues:
            raise ValueError(f"{chemin} : paramètres inconnus dans [{nom}] : {', '.join(sorted(inconnues))}.")
        for cle in cles:
            if cle not in valeurs or (not valeurs[cle].strip() and cle != "centre_argent"):
                raise ValueError(f"{chemin} : paramètre {cle} manquant dans [{nom}].")
        return {cle: valeur.strip() for cle, valeur in valeurs.items()}

    feuilles = valeurs_section("bilan_caisses", ("feuille_finances", "feuille_argent"))
    if feuilles["feuille_finances"].casefold() == feuilles["feuille_argent"].casefold():
        raise ValueError(f"{chemin} : les onglets finances et argent doivent être distincts.")
    nom = f"bilan_caisses {annee}"
    valeurs = valeurs_section(nom, ("contributions", "centre_finances", "centre_argent"))
    listes = {
        cle: lire_liste_cellules(valeur, f"{chemin} : [{nom}] {cle}", cle == "centre_argent")
        for cle, valeur in valeurs.items()
    }
    if set(listes["contributions"]) & set(listes["centre_finances"]):
        raise ValueError(f"{chemin} : une cellule financière est utilisée dans plusieurs rubriques du bilan.")
    section = f"bilan_caisses_reliquats {annee}"
    if not analyseur.has_section(section):
        raise ValueError(f"{chemin} : section [{section}] manquante.")
    utilisees = set(listes["centre_argent"])
    reliquats = []
    for libelle, valeur in analyseur.items(section):
        libelle = libelle.strip()
        if not libelle:
            raise ValueError(f"{chemin} : libellé vide dans [{section}].")
        adresses = lire_liste_cellules(valeur, f"{chemin} : [{section}] {libelle}")
        doublons = utilisees.intersection(adresses)
        if doublons:
            raise ValueError(f"{chemin} : cellules comptées plusieurs fois dans {section} : {', '.join(sorted(doublons))}.")
        utilisees.update(adresses)
        reliquats.append((libelle, adresses))
    return ConfigurationBilan(**feuilles, **listes, reliquats=reliquats)
