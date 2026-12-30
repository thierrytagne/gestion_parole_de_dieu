"""Remplissage des onglets France et Retraites SZ EA."""

from decimal import Decimal
from io import BytesIO
from pathlib import Path
import os
import sys
import tempfile

from openpyxl import load_workbook

from communs.montants import montant_cellule
from rapport_sz.classeur import FORMULES_FRANCE, FORMULES_RETRAITES, ecrire_modele


def generer(source: Path, modele: Path, sortie: Path, config: dict, ecraser: bool) -> None:
    if sortie.exists() and not ecraser:
        raise ValueError(f"Le fichier {sortie} existe déjà. Utilisez --ecraser pour le remplacer.")
    contenu = source.read_bytes()
    formules = load_workbook(BytesIO(contenu), data_only=False, read_only=True)
    valeurs = load_workbook(BytesIO(contenu), data_only=True, read_only=True)
    try:
        montants = {"france": {}, "retraites": {}}
        vides = set()
        for groupe, nom, destination in (
            ("rapport_sz_finances", config["feuilles"]["feuille_finances"], "france"),
            ("rapport_sz_argent", config["feuilles"]["feuille_argent"], "france"),
            ("rapport_sz_retraites", config["feuilles"]["feuille_argent"], "retraites"),
        ):
            if nom not in formules.sheetnames:
                raise ValueError(f"{source.name} : onglet manquant : {nom}.")
            for cible, adresses in config[groupe].items():
                total = Decimal("0.00")
                for adresse in adresses:
                    total += montant_cellule(formules[nom], valeurs[nom], adresse)
                    if formules[nom][adresse].value is None:
                        vides.add(f"{nom}!{adresse}")
                montants[destination][cible] = total
        if vides:
            print("Attention : cellules vides traitées comme zéro : " + ", ".join(sorted(vides)),
                  file=sys.stderr)
    finally:
        formules.close()
        valeurs.close()

    contenu_modele = modele.read_bytes()
    classeur = load_workbook(BytesIO(contenu_modele), read_only=True)
    cache = load_workbook(BytesIO(contenu_modele), data_only=True, read_only=True)
    try:
        nom = config["feuilles"]["feuille_destination"]
        nom_retraites = config["feuilles"]["feuille_retraites"]
        if nom == nom_retraites:
            raise ValueError("Les onglets France et retraites doivent être distincts.")
        for feuille in (nom, nom_retraites):
            if feuille not in classeur.sheetnames:
                raise ValueError(f"{modele.name} : onglet manquant : {feuille}.")
        frais_retraite = montant_cellule(classeur[nom], cache[nom], "B22")
        france = montants["france"]
        for cellule in ("B4", "B11", "B28"):
            france[cellule] = Decimal("0.00")
        for ouverture, entree, sortie_cellule, solde in (
            ("B4", "B5", "B6", "B7"), ("B11", "B12", "B13", "B14"),
            ("B28", "B29", "B30", "B31"), ("B37", "B38", "B39", "B40"),
        ):
            france[solde] = france[ouverture] + france[entree] - france[sortie_cellule]
        france["B53"] = sum((france[c] for c in ("B45", "B46", "B47")), Decimal("0.00"))
        france["B56"] = frais_retraite + sum(
            (france[c] for c in ("B7", "B14", "B31", "B40", "B53")), Decimal("0.00")
        )
        retraites = montants["retraites"]
        retraites["B4"] = retraites["B13"] = Decimal("0.00")
        retraites["B7"] = retraites["B4"] + retraites["B5"] - retraites["B6"]
        retraites["B16"] = retraites["B13"] + retraites["B14"] - retraites["B15"]
        retraites["B19"] = retraites["B7"] + retraites["B16"]
        sortie.parent.mkdir(parents=True, exist_ok=True)
        fd, temporaire = tempfile.mkstemp(prefix=".rapport_sz_", suffix=".xlsx", dir=sortie.parent)
        os.close(fd)
        try:
            ecrire_modele(contenu_modele, temporaire, {
                nom: (france, FORMULES_FRANCE), nom_retraites: (retraites, FORMULES_RETRAITES),
            })
            if ecraser:
                os.replace(temporaire, sortie)
            else:
                try:
                    os.link(temporaire, sortie)
                except FileExistsError as exc:
                    raise ValueError(f"Le fichier {sortie} existe déjà. Utilisez --ecraser.") from exc
        finally:
            if os.path.exists(temporaire):
                os.unlink(temporaire)
    finally:
        classeur.close()
        cache.close()
