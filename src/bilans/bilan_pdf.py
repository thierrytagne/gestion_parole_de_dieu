"""Mise en forme PDF du bilan des caisses."""

from decimal import Decimal
from pathlib import Path
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle

from bilans.bilan_extraction import Ligne


def euros(montant: Decimal) -> str:
    nombre = f"{montant:,.2f}".replace(",", " ").replace(".", ",")
    return f"{nombre} €"


def creer_pdf(lignes: list[Ligne], sortie: Path) -> None:
    lignes = [ligne for ligne in lignes if ligne.montant != 0]
    document = SimpleDocTemplate(
        str(sortie), pagesize=landscape(A4),
        leftMargin=15 * mm, rightMargin=15 * mm,
        topMargin=15 * mm, bottomMargin=15 * mm,
        title="État général des caisses",
    )
    style_libelle = ParagraphStyle(
        "libelle", fontName="Helvetica-Bold", fontSize=11, leading=14, alignment=TA_LEFT,
    )
    style_montant = ParagraphStyle(
        "montant", parent=style_libelle, alignment=TA_RIGHT,
    )
    donnees = [[Paragraph(escape(ligne.libelle), style_libelle),
                Paragraph(euros(ligne.montant), style_montant)] for ligne in lignes]
    donnees.insert(0, ["ÉTAT GÉNÉRAL DES CAISSES", ""])
    donnees.append(["TOTAL", Paragraph(euros(sum((ligne.montant for ligne in lignes), Decimal(0))), style_montant)])
    tableau = Table(donnees, colWidths=[document.width * 0.79, document.width * 0.21], repeatRows=1)
    tableau.setStyle(TableStyle([
        ("SPAN", (0, 0), (1, 0)),
        ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#3d75d0")),
        ("FONTNAME", (0, 0), (0, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (0, 0), 14),
        ("ALIGN", (0, 0), (0, 0), "CENTER"),
        ("BACKGROUND", (0, 1), (0, -2), colors.HexColor("#e99532")),
        ("BACKGROUND", (1, 1), (1, -2), colors.HexColor("#f8c99a")),
        ("BACKGROUND", (0, -1), (0, -1), colors.HexColor("#6aa84f")),
        ("BACKGROUND", (1, -1), (1, -1), colors.HexColor("#93c47d")),
        ("FONTNAME", (0, -1), (0, -1), "Helvetica-Bold"),
        ("ALIGN", (0, -1), (0, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, 0), 14),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 14),
    ]))
    document.build([tableau])
