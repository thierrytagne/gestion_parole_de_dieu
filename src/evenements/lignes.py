"""Mise en forme commune des blocs du rapport."""

import textwrap
from communs.modeles import ZERO, euros
from communs.xlsx import montant


def lignes_evenement(evenement):
    lignes = [("titre", ligne) for ligne in textwrap.wrap(evenement.nom, width=58, break_long_words=True)]
    lignes.append(("date", evenement.date.strftime("%d/%m/%Y")))
    lignes.append(("section", "SYNTHÈSE FINANCIÈRE"))
    lignes.append(("montant", ("Entrées", euros(evenement.entrees))))
    if evenement.quete_messe != ZERO:
        lignes.append(("quete", ("Dont quête de messe", euros(evenement.quete_messe))))
    lignes.extend([("montant", ("Sorties", euros(evenement.sorties))),
                   ("solde", ("Solde", euros(evenement.entrees - evenement.sorties))),
                   ("section", "DÉTAIL DES SORTIES"),
                   ("colonnes", ("POSTE DE DÉPENSE", "MONTANT"))])
    if evenement.details:
        for libelle, valeur in evenement.details:
            morceaux = textwrap.wrap(libelle, width=58, break_long_words=True) or [""]
            lignes.append(("detail", (morceaux[0], euros(valeur))))
            lignes.extend(("suite", morceau) for morceau in morceaux[1:])
    else:
        lignes.append(("suite", "Aucune sortie renseignée."))
    lignes.append(("total", ("TOTAL DES SORTIES", euros(evenement.sorties))))
    if evenement.centre is not None and evenement.centre != ZERO:
        lignes.append(("section", "INFORMATION COMPLÉMENTAIRE"))
        lignes.append(("centre", ("Centre de retraite", euros(evenement.centre))))
        lignes.append(("note", "Le centre de retraite est affiché à part, sans déduction du solde."))
    return lignes


def lignes_synthese(synthese, libelle):
    return [
        ("titre", "Synthèse financière France"),
        ("sous_titre", libelle.upper()),
        ("section", "CONTRIBUTIONS"),
        ("montant", ("Contributions mensuelles des membres", euros(synthese.contributions))),
        ("quete", ("Dont caisse de la sous-zone EAA", euros(synthese.sous_zone))),
        ("montant", ("Contribution centre de retraite Parole de Dieu", euros(synthese.centre_retraite))),
        ("section", "SYNTHÈSE FINANCIÈRE FRANCE (dont contrib centre de retraite et contrib mensuelles, et reliquat des retraites nationales)"),
        ("montant", ("Total des entrées France", euros(synthese.entrees))),
        ("montant", ("Total des sorties France", euros(synthese.sorties))),
        ("solde", ("Solde général France en caisse", euros(synthese.solde))),
        ("note", "Synthèse du classeur financier, distincte des bilans par événement."),
    ]
