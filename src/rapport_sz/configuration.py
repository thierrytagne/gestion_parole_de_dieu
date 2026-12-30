"""Paramétrage des cellules sources du rapport SZ."""

import configparser
from pathlib import Path
from communs.cellules import lire_liste_cellules


FINANCES = ("b5", "b6", "b12", "b13", "b29", "b30", "b37", "b38", "b39")
ARGENT = ("b45", "b46", "b47")
RETRAITES = ("b5", "b6", "b14", "b15")
FEUILLES = ("feuille_finances", "feuille_argent", "feuille_destination", "feuille_retraites")


def charger_configuration(chemin: Path, annee: str) -> dict:
    analyseur = configparser.ConfigParser(interpolation=None)
    try:
        with chemin.open(encoding="utf-8") as fichier:
            analyseur.read_file(fichier)
    except configparser.Error as exc:
        raise ValueError(f"{chemin} : configuration invalide : {exc}") from exc

    def section(nom, cles, vides_autorises=()):
        if not analyseur.has_section(nom):
            raise ValueError(f"{chemin} : section [{nom}] manquante.")
        valeurs = {}
        for bloc in (nom, f"{nom} {annee}"):
            if analyseur.has_section(bloc):
                for cle, valeur in analyseur.items(bloc):
                    if cle not in cles:
                        raise ValueError(f"{chemin} : paramètre inconnu {cle} dans [{bloc}].")
                    valeurs[cle] = valeur.strip()
        for cle in cles:
            if cle not in valeurs or (not valeurs[cle] and cle not in vides_autorises):
                raise ValueError(f"{chemin} : paramètre {cle} manquant dans [{nom}].")
        return valeurs

    feuilles = section("rapport_sz", FEUILLES)
    resultats = {}
    for nom, cles, vides in (("rapport_sz_finances", FINANCES, ()),
                              ("rapport_sz_argent", ARGENT, ()),
                              ("rapport_sz_retraites", RETRAITES, ("b6", "b15"))):
        resultats[nom] = {}
        for cible, valeur in section(nom, cles, vides).items():
            resultats[nom][cible.upper()] = lire_liste_cellules(
                valeur, f"{chemin} : {nom}.{cible}", vide_autorise=cible in vides
            )
    return {"feuilles": feuilles, **resultats}
