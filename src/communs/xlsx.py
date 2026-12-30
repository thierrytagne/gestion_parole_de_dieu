"""Lecture des classeurs XLSX sans dépendance externe."""

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import PurePosixPath
import xml.etree.ElementTree as ET
import zipfile
from communs.modeles import CENT, Cellule, RapportError


MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
DOC_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def texte_xml(element):
    return "".join(node.text or "" for node in element.iter(MAIN + "t"))


def lire_classeur(chemin):
    with zipfile.ZipFile(chemin) as archive:
        noms = set(archive.namelist())
        partages = []
        if "xl/sharedStrings.xml" in noms:
            racine = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            partages = [texte_xml(si) for si in racine.findall(MAIN + "si")]

        relations = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        cibles = {r.attrib["Id"]: r.attrib["Target"] for r in relations.findall(PKG_REL + "Relationship")}
        classeur = ET.fromstring(archive.read("xl/workbook.xml"))
        feuilles = {}
        for feuille in classeur.findall(f"{MAIN}sheets/{MAIN}sheet"):
            cible = cibles[feuille.attrib[DOC_REL + "id"]]
            fichier = str(PurePosixPath(cible.lstrip("/")) if cible.startswith("/") else PurePosixPath("xl") / cible)
            racine = ET.fromstring(archive.read(fichier))
            cellules = {}
            for cellule in racine.iter(MAIN + "c"):
                type_cellule = cellule.get("t")
                valeur = cellule.find(MAIN + "v")
                contenu = valeur.text if valeur is not None else None
                if type_cellule == "s" and contenu is not None:
                    contenu = partages[int(contenu)]
                elif type_cellule == "inlineStr":
                    contenu = texte_xml(cellule)
                cellules[cellule.attrib["r"]] = Cellule(
                    contenu, cellule.find(MAIN + "f") is not None, type_cellule == "e"
                )
            feuilles[feuille.attrib["name"]] = cellules
        return feuilles


def montant(cellule, emplacement, obligatoire=False):
    if cellule.erreur:
        raise RapportError(f"{emplacement} contient une erreur Excel : {cellule.valeur}")
    if cellule.valeur is None or cellule.valeur == "":
        if cellule.formule:
            raise RapportError(f"{emplacement} : formule sans valeur enregistrée ; recalculer et enregistrer le classeur dans Excel.")
        if obligatoire:
            raise RapportError(f"{emplacement} : montant manquant.")
        return None
    try:
        valeur = Decimal(str(cellule.valeur))
        if not valeur.is_finite():
            raise InvalidOperation
        return valeur.quantize(CENT, rounding=ROUND_HALF_UP)
    except InvalidOperation as exc:
        raise RapportError(f"{emplacement} : montant non numérique ({cellule.valeur}).") from exc
