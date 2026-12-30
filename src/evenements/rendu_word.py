"""Écriture du rapport au format Word."""

import xml.etree.ElementTree as ET
import zipfile
from communs.config import libelle_annee
from evenements.lignes import lignes_evenement, lignes_synthese
from communs.xlsx import montant


WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def word_element(parent, nom, **attributs):
    return ET.SubElement(parent, WORD + nom, {WORD + cle: str(valeur) for cle, valeur in attributs.items()})


def word_paragraphe(parent, texte, taille=20, couleur="19335C", gras=False, alignement=None, fond=None, garder=False):
    paragraphe = word_element(parent, "p")
    proprietes = word_element(paragraphe, "pPr")
    if garder:
        word_element(proprietes, "keepNext")
    if alignement:
        word_element(proprietes, "jc", val=alignement)
    if fond:
        word_element(proprietes, "shd", val="clear", fill=fond)
        word_element(proprietes, "ind", left=180, right=180)
    word_element(proprietes, "spacing", before=0, after=0)
    texte_run = word_element(paragraphe, "r")
    style = word_element(texte_run, "rPr")
    word_element(style, "rFonts", ascii="Arial", hAnsi="Arial")
    if gras:
        word_element(style, "b")
    word_element(style, "color", val=couleur)
    word_element(style, "sz", val=taille)
    mot = word_element(texte_run, "t")
    mot.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    mot.text = texte
    return paragraphe


def word_ligne(tableau, texte, montant=None, fond="FFFFFF", couleur="19335C", gras=False, taille=20, garder=False):
    ligne = word_element(tableau, "tr")
    word_element(word_element(ligne, "trPr"), "cantSplit")
    valeurs = [(texte, 7000, None)] if montant is None else [(texte, 7000, None), (montant, 1800, "right")]
    for valeur, largeur, alignement in valeurs:
        cellule = word_element(ligne, "tc")
        proprietes = word_element(cellule, "tcPr")
        word_element(proprietes, "tcW", w=8800 if montant is None else largeur, type="dxa")
        if montant is None:
            word_element(proprietes, "gridSpan", val=2)
        word_element(proprietes, "shd", val="clear", fill=fond)
        word_paragraphe(cellule, valeur, taille, couleur, gras, alignement, garder=garder)


def produire_word(chemin, annee, evenements, synthese=None, mois_debut=9):
    libelle = libelle_annee(annee, mois_debut)
    ET.register_namespace("w", WORD[1:-1])
    document = ET.Element(WORD + "document")
    corps = word_element(document, "body")
    word_paragraphe(corps, "RAPPORT ANNUEL DES ÉVÉNEMENTS", 32, "FFFFFF", True, fond="0D1F40", garder=True)
    word_paragraphe(corps, f"{libelle}  |  {len(evenements)} événements", 20, "F2D395", fond="0D1F40", garder=True)
    word_paragraphe(corps, "", taille=12)

    blocs = [lignes_synthese(synthese, libelle)] if synthese is not None else []
    blocs.extend(lignes_evenement(evenement) for evenement in evenements)
    for lignes in blocs:
        tableau = word_element(corps, "tbl")
        proprietes = word_element(tableau, "tblPr")
        word_element(proprietes, "tblW", w=8800, type="dxa")
        word_element(proprietes, "tblLayout", type="fixed")
        bordures = word_element(proprietes, "tblBorders")
        word_element(bordures, "left", val="single", sz=16, color="C99A40")
        marges = word_element(proprietes, "tblCellMar")
        for cote, valeur in (("top", 60), ("bottom", 60), ("left", 150), ("right", 150)):
            word_element(marges, cote, w=valeur, type="dxa")
        grille = word_element(tableau, "tblGrid")
        word_element(grille, "gridCol", w=7000)
        word_element(grille, "gridCol", w=1800)

        numero_detail = 0
        for index, (genre, contenu) in enumerate(lignes):
            garder = index < len(lignes) - 1
            if genre == "titre":
                word_ligne(tableau, contenu, fond="19335C", couleur="FFFFFF", gras=True, taille=26, garder=garder)
            elif genre == "date":
                word_ligne(tableau, "BILAN FINANCIER  |  " + contenu, fond="19335C", couleur="F2D395", gras=True, taille=18, garder=garder)
            elif genre == "sous_titre":
                word_ligne(tableau, contenu, fond="19335C", couleur="F2D395", gras=True, taille=18, garder=garder)
            elif genre in ("montant", "solde", "centre", "quete"):
                fond = "DDF2E8" if genre == "solde" else ("EEF3F6" if genre != "quete" else "FFFFFF")
                couleur = "146E52" if genre == "solde" else "19335C"
                word_ligne(tableau, contenu[0], contenu[1], fond, couleur, genre != "quete", 18 if genre == "quete" else 20, garder)
            elif genre == "section":
                fond = "19335C" if contenu == "DÉTAIL DES SORTIES" else "177A80"
                word_ligne(tableau, contenu, fond=fond, couleur="FFFFFF", gras=True, taille=18, garder=garder)
            elif genre == "colonnes":
                word_ligne(tableau, contenu[0], contenu[1], fond="EEF3F6", gras=True, taille=16, garder=garder)
            elif genre == "detail":
                fond = "F2F6F8" if numero_detail % 2 else "FFFFFF"
                word_ligne(tableau, "• " + contenu[0], contenu[1], fond=fond, couleur="263238", taille=19, garder=garder)
                numero_detail += 1
            elif genre == "total":
                word_ligne(tableau, contenu[0], contenu[1], fond="19335C", couleur="FFFFFF", gras=True, taille=19, garder=garder)
            elif genre == "note":
                word_ligne(tableau, contenu, fond="FFF4DF", couleur="876326", taille=17, garder=garder)
            else:
                word_ligne(tableau, "  " + contenu, couleur="667179", taille=19, garder=garder)
        word_paragraphe(corps, "", taille=12)

    section = word_element(corps, "sectPr")
    word_element(section, "pgSz", w=11906, h=16838)
    word_element(section, "pgMar", top=850, right=1100, bottom=850, left=1100, header=425, footer=425, gutter=0)
    contenu = ET.tostring(document, encoding="utf-8", xml_declaration=True)
    types = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>'''
    relations = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''
    with zipfile.ZipFile(chemin, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", types)
        archive.writestr("_rels/.rels", relations)
        archive.writestr("word/document.xml", contenu)
