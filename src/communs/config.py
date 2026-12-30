"""Lecture de config.ini et libellé de l'année Parole de Dieu."""

import configparser
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
from communs.modeles import RapportError


CONFIG_DEFAUT = {
    "feuille": "FINANCES PAROISSE",
    "contributions_membres": "P16",
    "centre_retraite": "P23",
    "total_entrees": "P30",
    "total_sorties": "P60",
    "solde": "P62",
    "part_sous_zone": "0.70",
    "mois_debut_annee": "9",
}
MOIS = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet",
        "Août", "Septembre", "Octobre", "Novembre", "Décembre"]


def charger_config(annee, chemin):
    """Valeurs par défaut, puis section [finance], puis section [finance <année>] de config.ini."""
    config = dict(CONFIG_DEFAUT)
    mots_proteges = []
    chemin = Path(chemin)
    if chemin.is_file():
        analyseur = configparser.ConfigParser(interpolation=None)
        try:
            analyseur.read(chemin, encoding="utf-8")
        except configparser.Error as exc:
            raise RapportError(f"{chemin.name} illisible : {exc}") from exc
        for section in ("finance", f"finance {annee}"):
            if analyseur.has_section(section):
                for cle, valeur in analyseur.items(section):
                    if cle not in config:
                        raise RapportError(f"{chemin.name} : paramètre inconnu « {cle} » dans [{section}].")
                    config[cle] = valeur.strip()
        if analyseur.has_section("orthographe"):
            for cle, valeur in analyseur.items("orthographe"):
                if cle != "mots_proteges":
                    raise RapportError(f"{chemin.name} : paramètre inconnu « {cle} » dans [orthographe].")
                mots_proteges = [mot.strip() for mot in valeur.split(",") if mot.strip()]
    config["mots_proteges"] = mots_proteges
    for cle in ("contributions_membres", "centre_retraite", "total_entrees", "total_sorties", "solde"):
        config[cle] = config[cle].upper()
        if not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*", config[cle]):
            raise RapportError(f"config.ini : référence de cellule invalide pour {cle} : « {config[cle]} ».")
    try:
        config["part"] = Decimal(config["part_sous_zone"])
        config["mois"] = int(config["mois_debut_annee"])
    except (InvalidOperation, ValueError) as exc:
        raise RapportError("config.ini : part_sous_zone ou mois_debut_annee invalide.") from exc
    if not Decimal("0") < config["part"] <= Decimal("1") or not 1 <= config["mois"] <= 12:
        raise RapportError("config.ini : part_sous_zone doit être entre 0 et 1 et mois_debut_annee entre 1 et 12.")
    return config


def libelle_annee(annee, mois_debut=9):
    if mois_debut == 1:
        return f"Année {annee} ({MOIS[0]} à {MOIS[11]} {annee})"
    fin = MOIS[mois_debut - 2]
    return f"Année {annee} ({MOIS[mois_debut - 1]} {annee - 1} à {fin} {annee})"
