"""Modification ciblée du XML XLSX en conservant les autres composants."""

from io import BytesIO
import posixpath
from xml.dom import minidom
import zipfile

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, get_column_letter, range_boundaries


MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
FORMULES_FRANCE = {
    "B7": "B4+B5-B6",
    "B14": "B11+B12-B13",
    "B31": "B28+B29-B30",
    "B40": "B37+B38-B39",
    "B53": "SUM(B45:B47)",
    "B56": "SUM(B7,B14,B22,B31,B40,B53)",
}
FORMULES_RETRAITES = {"B7": "B4+B5-B6", "B16": "B13+B14-B15", "B19": "SUM(B7,B16)"}


def element(parent, nom):
    prefixe = parent.ownerDocument.documentElement.prefix
    return parent.ownerDocument.createElementNS(MAIN, f"{prefixe}:{nom}" if prefixe else nom)


def modifier_chaine(contenu: bytes, sheet_id: str, montants: dict, formules: dict) -> bytes:
    document = minidom.parseString(contenu)
    racine = document.documentElement
    cellules = [c for c in racine.childNodes if c.nodeType == c.ELEMENT_NODE and c.localName == "c"]
    courant = None
    premiere = None
    for cellule in cellules:
        courant = cellule.getAttribute("i") or courant
        if not courant:
            raise ValueError("Chaîne de calcul invalide : identifiant de feuille manquant.")
        cellule.setAttribute("i", courant)
        if courant == sheet_id and cellule.getAttribute("r") in montants:
            if premiere is None:
                premiere = cellule
    for adresse in formules:
        cellule = element(racine, "c")
        cellule.setAttribute("r", adresse)
        cellule.setAttribute("i", sheet_id)
        racine.insertBefore(cellule, premiere)
    for cellule in cellules:
        if cellule.getAttribute("i") == sheet_id and cellule.getAttribute("r") in montants:
            racine.removeChild(cellule)
    return document.toxml(encoding="UTF-8")


def modifier_feuille(contenu: bytes, montants: dict, formules: dict) -> bytes:
    document = minidom.parseString(contenu)
    zones = document.getElementsByTagNameNS(MAIN, "sheetData")
    if len(zones) != 1:
        raise ValueError("Structure de l'onglet invalide : sheetData manquant ou multiple.")
    donnees = zones[0]
    lignes = {int(ligne.getAttribute("r")): ligne for ligne in donnees.childNodes
              if ligne.nodeType == ligne.ELEMENT_NODE and ligne.localName == "row"}
    for adresse, montant in montants.items():
        colonne = column_index_from_string("".join(c for c in adresse if c.isalpha()))
        numero = int("".join(c for c in adresse if c.isdigit()))
        ligne = lignes.get(numero)
        if ligne is None:
            ligne = element(donnees, "row")
            ligne.setAttribute("r", str(numero))
            suivant = next((lignes[n] for n in sorted(lignes) if n > numero), None)
            donnees.insertBefore(ligne, suivant)
            lignes[numero] = ligne
        cellules = [c for c in ligne.childNodes if c.nodeType == c.ELEMENT_NODE and c.localName == "c"]
        cellule = next((c for c in cellules if c.getAttribute("r") == adresse), None)
        if cellule is None:
            cellule = element(ligne, "c")
            cellule.setAttribute("r", adresse)
            suivant = next((c for c in cellules if column_index_from_string(
                "".join(x for x in c.getAttribute("r") if x.isalpha())) > colonne), None)
            ligne.insertBefore(cellule, suivant)
        if cellule.hasAttribute("t"):
            cellule.removeAttribute("t")
        for enfant in list(cellule.childNodes):
            if enfant.nodeType == enfant.ELEMENT_NODE and enfant.localName in ("f", "v", "is"):
                cellule.removeChild(enfant)
        suivant = next((enfant for enfant in cellule.childNodes
                        if enfant.nodeType == enfant.ELEMENT_NODE and enfant.localName == "extLst"), None)
        if adresse in formules:
            formule = element(cellule, "f")
            formule.appendChild(document.createTextNode(formules[adresse]))
            cellule.insertBefore(formule, suivant)
        valeur = element(cellule, "v")
        valeur.appendChild(document.createTextNode(str(montant)))
        cellule.insertBefore(valeur, suivant)
    dimensions = document.getElementsByTagNameNS(MAIN, "dimension")
    if dimensions:
        dim = dimensions[0]
        min_col, min_row, max_col, max_row = range_boundaries(dim.getAttribute("ref"))
        for adresse in montants:
            colonne, ligne = coordinate_from_string(adresse)
            colonne = column_index_from_string(colonne)
            min_col, min_row = min(min_col, colonne), min(min_row, ligne)
            max_col, max_row = max(max_col, colonne), max(max_row, ligne)
        dim.setAttribute("ref", f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}")
    return document.toxml(encoding="UTF-8")


def ecrire_modele(contenu: bytes, sortie, modifications: dict) -> None:
    with zipfile.ZipFile(BytesIO(contenu)) as source, zipfile.ZipFile(sortie, "w") as destination:
        noms = source.namelist()
        if len(noms) != len(set(noms)):
            raise ValueError("Le modèle contient des entrées ZIP en double.")
        classeur = minidom.parseString(source.read("xl/workbook.xml"))
        relations = minidom.parseString(source.read("xl/_rels/workbook.xml.rels"))
        onglets = {}
        for nom_feuille, (montants, formules) in modifications.items():
            feuilles = [s for s in classeur.getElementsByTagNameNS(MAIN, "sheet")
                        if s.getAttribute("name") == nom_feuille]
            if len(feuilles) != 1:
                raise ValueError(f"Onglet manquant ou ambigu dans le modèle : {nom_feuille}.")
            identifiant = feuilles[0].getAttributeNS(REL, "id")
            candidats = [r for r in relations.getElementsByTagNameNS(PKG, "Relationship")
                         if r.getAttribute("Id") == identifiant
                         and r.getAttribute("Type") == REL + "/worksheet"]
            if len(candidats) != 1 or candidats[0].getAttribute("TargetMode") == "External":
                raise ValueError(f"Relation de l'onglet {nom_feuille} invalide.")
            cible = candidats[0].getAttribute("Target")
            chemin = posixpath.normpath(cible.lstrip("/") if cible.startswith("/") else "xl/" + cible)
            if chemin not in noms or not chemin.startswith("xl/") or chemin in onglets:
                raise ValueError(f"Fichier XML de l'onglet {nom_feuille} introuvable ou partagé.")
            onglets[chemin] = (feuilles[0].getAttribute("sheetId"), montants, formules)
        chaines = [r for r in relations.getElementsByTagNameNS(PKG, "Relationship")
                   if r.getAttribute("Type") == REL + "/calcChain"]
        if len(chaines) > 1:
            raise ValueError("Plusieurs chaînes de calcul dans le modèle.")
        chaine = None
        if chaines:
            cible_chaine = chaines[0].getAttribute("Target")
            chaine = posixpath.normpath(cible_chaine.lstrip("/") if cible_chaine.startswith("/")
                                        else "xl/" + cible_chaine)
            if chaines[0].getAttribute("TargetMode") == "External" or chaine not in noms:
                raise ValueError("Chaîne de calcul introuvable ou externe dans le modèle.")
        calculs = classeur.getElementsByTagNameNS(MAIN, "calcPr")
        if calculs:
            calculs[0].setAttribute("fullCalcOnLoad", "1")
            calculs[0].setAttribute("forceFullCalc", "1")
        for entree in source.infolist():
            donnees = source.read(entree)
            if entree.filename in onglets:
                _, montants, formules = onglets[entree.filename]
                donnees = modifier_feuille(donnees, montants, formules)
            elif entree.filename == chaine:
                for sheet_id, montants, formules in onglets.values():
                    donnees = modifier_chaine(donnees, sheet_id, montants, formules)
            elif entree.filename == "xl/workbook.xml" and calculs:
                donnees = classeur.toxml(encoding="UTF-8")
            destination.writestr(entree, donnees)
