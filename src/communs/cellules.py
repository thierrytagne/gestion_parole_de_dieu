"""Validation des listes de cellules Excel utilisées dans la configuration."""

import re
from openpyxl.utils.cell import column_index_from_string


def lire_liste_cellules(valeur: str, contexte: str, vide_autorise: bool = False) -> list[str]:
    if not valeur.strip():
        if vide_autorise:
            return []
        raise ValueError(f"{contexte} : liste de cellules vide.")
    adresses = [element.strip().upper() for element in valeur.split(",")]
    for adresse in adresses:
        match = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]*)", adresse)
        if not match or column_index_from_string(match[1]) > 16384 or int(match[2]) > 1048576:
            raise ValueError(f"{contexte} : cellule invalide « {adresse} ».")
    if len(adresses) != len(set(adresses)):
        raise ValueError(f"{contexte} : cellule répétée.")
    return adresses
