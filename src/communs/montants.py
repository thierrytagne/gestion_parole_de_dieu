"""Lecture fiable des montants enregistrés dans Excel."""

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

CENTIME = Decimal("0.01")


def montant_cellule(formules, valeurs, adresse: str) -> Decimal:
    formule = formules[adresse]
    cellule = valeurs[adresse]
    valeur = cellule.value
    if valeur is None:
        if formule.data_type == "f":
            raise ValueError(
                f"{formules.title}!{adresse} : formule sans résultat enregistré. "
                "Ouvrez le classeur dans Excel, recalculez-le et enregistrez-le."
            )
        return Decimal("0.00")
    if cellule.data_type == "e" or isinstance(valeur, bool):
        raise ValueError(f"{formules.title}!{adresse} : montant invalide ({valeur}).")
    try:
        nombre = Decimal(str(valeur))
        if not nombre.is_finite():
            raise InvalidOperation
        return nombre.quantize(CENTIME, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError):
        raise ValueError(f"{formules.title}!{adresse} : montant invalide ({valeur}).") from None
