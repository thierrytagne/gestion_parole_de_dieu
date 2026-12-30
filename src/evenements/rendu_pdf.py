"""Écriture du rapport au format PDF."""

import re
import xml.etree.ElementTree as ET
from communs.config import libelle_annee
from evenements.lignes import lignes_evenement, lignes_synthese
from communs.modeles import RapportError
from communs.xlsx import montant


def pdf_texte(texte):
    try:
        donnees = str(texte).encode("cp1252")
    except UnicodeEncodeError as exc:
        raise RapportError(f"Caractère non pris en charge dans le PDF : {exc.object[exc.start:exc.end]!r}") from exc
    return b"(" + donnees.replace(b"\\", b"\\\\").replace(b"(", b"\\(").replace(b")", b"\\)") + b")"


class PagePDF:
    def __init__(self):
        self.operations = []

    def rectangle(self, x, y, largeur, hauteur, couleur):
        self.operations.append(f"{couleur} rg {x:.2f} {y:.2f} {largeur:.2f} {hauteur:.2f} re f\n".encode("ascii"))

    def texte(self, x, y, texte, taille=10, couleur="0.13 0.18 0.22", gras=False):
        police = "F2" if gras else "F1"
        self.operations.append(f"BT /{police} {taille} Tf {couleur} rg 1 0 0 1 {x:.2f} {y:.2f} Tm ".encode("ascii") + pdf_texte(texte) + b" Tj ET\n")


def produire_pdf(chemin, annee, evenements, synthese=None, mois_debut=9):
    libelle = libelle_annee(annee, mois_debut)
    pages = []
    page = None
    y = 0

    def nouvelle_page():
        nonlocal page, y
        page = PagePDF()
        pages.append(page)
        page.rectangle(0, 0, 595, 842, "0.97 0.98 0.98")
        page.rectangle(0, 760, 595, 82, "0.08 0.17 0.26")
        page.rectangle(0, 756, 595, 4, "0.09 0.48 0.50")
        page.rectangle(42, 778, 4, 38, "0.85 0.68 0.35")
        page.texte(57, 802, "RAPPORT ANNUEL DES ÉVÉNEMENTS", 17, "1 1 1", True)
        page.texte(57, 783, f"{libelle}  |  {len(evenements)} événements", 10, "0.79 0.83 0.91")
        y = 737

    nouvelle_page()
    blocs = [(lignes_synthese(synthese, libelle), "Synthèse financière — suite")] if synthese is not None else []
    blocs.extend((lignes_evenement(evenement), f"Événement {numero} — suite")
                 for numero, evenement in enumerate(evenements, 1))
    for lignes, titre_suite in blocs:
        hauteurs = {"titre": 20, "date": 22, "sous_titre": 22, "montant": 21, "quete": 18, "solde": 24,
                    "section": 24, "colonnes": 19, "detail": 18, "suite": 18, "total": 25, "centre": 23, "note": 22}
        hauteur_totale = 24 + sum(hauteurs[genre] for genre, _ in lignes)
        if hauteur_totale <= 737 - 58 and hauteur_totale > y - 58:
            nouvelle_page()
        # Fractionner les événements très longs au lieu de perdre leur contenu.
        index = 0
        while index < len(lignes):
            if y < 130:
                nouvelle_page()
            disponibles = y - 58
            hauteur = 24 + (20 if index else 0)
            fin = index
            while fin < len(lignes) and hauteur + hauteurs[lignes[fin][0]] <= disponibles:
                hauteur += hauteurs[lignes[fin][0]]
                fin += 1
            if fin == index:
                nouvelle_page()
                continue
            page.rectangle(42, y - hauteur, 511, hauteur, "1 1 1")
            page.rectangle(42, y - hauteur, 3, hauteur, "0.78 0.60 0.25")
            curseur = y - 23
            if index:
                page.rectangle(45, y - 35, 508, 35, "0.08 0.17 0.26")
                page.texte(58, curseur, titre_suite, 10, "1 1 1", True)
                curseur -= 20
            else:
                hauteur_bandeau = 14 + sum(hauteurs[genre] for genre, _ in lignes if genre in ("titre", "date", "sous_titre"))
                page.rectangle(45, y - hauteur_bandeau, 508, hauteur_bandeau, "0.08 0.17 0.26")
            numero_detail = 0
            for genre, contenu in lignes[index:fin]:
                if genre == "titre":
                    page.texte(58, curseur, contenu, 13, "1 1 1", True)
                elif genre == "date":
                    page.texte(58, curseur, "BILAN FINANCIER  |  " + contenu, 9, "0.92 0.78 0.48", True)
                elif genre == "sous_titre":
                    page.texte(58, curseur, contenu, 9, "0.92 0.78 0.48", True)
                elif genre in ("montant", "solde", "centre", "quete"):
                    couleur_fond = "0.87 0.95 0.91" if genre == "solde" else "0.94 0.96 0.97"
                    if genre != "quete":
                        page.rectangle(56, curseur - 6, 482, 19, couleur_fond)
                    gras = genre != "quete"
                    couleur = "0.08 0.43 0.32" if genre == "solde" else "0.10 0.20 0.36"
                    page.texte(64, curseur, contenu[0], 9 if genre == "quete" else 10, couleur, gras)
                    page.texte(421, curseur, contenu[1], 9 if genre == "quete" else 10, couleur, gras)
                elif genre == "section":
                    couleur_bandeau = "0.08 0.17 0.26" if contenu == "DÉTAIL DES SORTIES" else "0.09 0.48 0.50"
                    page.rectangle(56, curseur - 6, 482, 19, couleur_bandeau)
                    page.texte(64, curseur, contenu, 9 if len(contenu) <= 60 else 6.8, "1 1 1", True)
                elif genre == "colonnes":
                    page.rectangle(56, curseur - 6, 482, 18, "0.94 0.96 0.97")
                    page.texte(64, curseur, contenu[0], 8, "0.08 0.17 0.26", True)
                    page.texte(421, curseur, contenu[1], 8, "0.08 0.17 0.26", True)
                elif genre == "detail":
                    if numero_detail % 2:
                        page.rectangle(56, curseur - 6, 482, 18, "0.95 0.97 0.98")
                    page.texte(68, curseur, "• " + contenu[0], 9)
                    page.texte(421, curseur, contenu[1], 9)
                    numero_detail += 1
                elif genre == "total":
                    page.rectangle(56, curseur - 6, 482, 20, "0.08 0.17 0.26")
                    page.texte(64, curseur, contenu[0], 9, "1 1 1", True)
                    page.texte(421, curseur, contenu[1], 10, "1 1 1", True)
                elif genre == "note":
                    page.rectangle(56, curseur - 6, 482, 19, "1 0.96 0.87")
                    page.texte(64, curseur, contenu, 8, "0.53 0.39 0.15")
                else:
                    page.texte(78, curseur, contenu, 9, "0.40 0.46 0.48")
                curseur -= hauteurs[genre]
            index = fin
            y -= hauteur + 12

    for i, p in enumerate(pages, 1):
        p.texte(42, 29, f"PAROLE DE DIEU  |  {libelle.upper()}", 8, "0.46 0.51 0.52")
        p.texte(510, 29, f"{i} / {len(pages)}", 8, "0.46 0.51 0.52")

    objets = [None, None,
              b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
              b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"]
    references = []
    for p in pages:
        flux = b"".join(p.operations)
        contenu_id = len(objets) + 1
        objets.append(b"<< /Length " + str(len(flux)).encode() + b" >>\nstream\n" + flux + b"endstream")
        page_id = len(objets) + 1
        objets.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents {contenu_id} 0 R >>".encode())
        references.append(f"{page_id} 0 R")
    objets[0] = b"<< /Type /Catalog /Pages 2 0 R >>"
    objets[1] = f"<< /Type /Pages /Count {len(pages)} /Kids [{' '.join(references)}] >>".encode()
    contenu = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    positions = [0]
    for i, objet in enumerate(objets, 1):
        positions.append(len(contenu))
        contenu.extend(f"{i} 0 obj\n".encode() + objet + b"\nendobj\n")
    xref = len(contenu)
    contenu.extend(f"xref\n0 {len(objets) + 1}\n0000000000 65535 f \n".encode())
    for position in positions[1:]:
        contenu.extend(f"{position:010} 00000 n \n".encode())
    contenu.extend(f"trailer\n<< /Size {len(objets) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode())
    chemin.write_bytes(contenu)
