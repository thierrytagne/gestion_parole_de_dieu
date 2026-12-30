"""Extraction des événements et de la synthèse France."""

from datetime import datetime
from decimal import ROUND_HALF_UP
import re
from communs.config import charger_config
from communs.modeles import CENT, Cellule, Evenement, RapportError, SyntheseFinanciere, ZERO, euros, normaliser
from communs.xlsx import montant


def extraire_evenement(chemin, feuilles):
    match = re.fullmatch(r"(\d{2}-\d{2}-\d{4})-(.+)\.xlsx", chemin.name, re.IGNORECASE)
    if not match:
        raise RapportError("nom attendu : JJ-MM-AAAA-NOM DE L'EVENEMENT.xlsx")
    try:
        date = datetime.strptime(match.group(1), "%d-%m-%Y")
    except ValueError as exc:
        raise RapportError("date invalide dans le nom du fichier.") from exc

    try:
        inscriptions = feuilles["Suivi des inscriptions"]
        budget = feuilles["Suivi du budget de la journée"]
    except KeyError as exc:
        raise RapportError(f"onglet absent : {exc.args[0]}") from exc

    entrees = montant(inscriptions.get("C2", Cellule()), "Inscriptions C2", obligatoire=True)
    lignes = sorted(
        int(position[1:]) for position in budget
        if re.fullmatch(r"B\d+", position)
    )
    services = [r for r in lignes if normaliser(budget[f"B{r}"].valeur) == "service"
                and normaliser(budget.get(f"C{r}", Cellule()).valeur) == "realise"]
    totaux = [r for r in lignes if normaliser(budget[f"B{r}"].valeur) == "total des sorties"]
    if len(services) != 1 or len(totaux) != 1 or services[0] >= totaux[0]:
        raise RapportError("section des sorties introuvable ou ambiguë (en-tête Service/Réalisé et total attendus).")

    details = []
    for r in range(services[0] + 1, totaux[0]):
        libelle = str(budget.get(f"B{r}", Cellule()).valeur or "").strip()
        valeur = montant(budget.get(f"C{r}", Cellule()), f"Budget C{r}")
        if valeur is not None and valeur != ZERO:
            if not libelle:
                raise RapportError(f"Budget B{r} : libellé absent pour une sortie.")
            if any(mot in normaliser(libelle) for mot in ("centre de retraite", "quete", "demande de messe", "vente")):
                raise RapportError(f"Budget B{r} : « {libelle} » figure dans la section des sorties ; vérifier son classement.")
            details.append((" ".join(libelle.split()), valeur))
    sorties = montant(budget.get(f"C{totaux[0]}", Cellule()), f"Budget C{totaux[0]}", obligatoire=True)
    total_details = sum((valeur for _, valeur in details), ZERO)
    if total_details != sorties:
        raise RapportError(f"total des sorties ({sorties}) différent du détail ({total_details}) ; vérifier et recalculer le classeur.")

    quetes = [r for r in lignes if normaliser(budget[f"B{r}"].valeur) in ("quete messe", "quete de messe")]
    quete_messe = sum(
        (montant(budget.get(f"C{r}", Cellule()), f"Budget C{r}") or ZERO for r in quetes),
        ZERO,
    )
    entrees += quete_messe

    centres = [r for r in lignes if "centre de retraite" in normaliser(budget[f"B{r}"].valeur)]
    valeurs_centre = [montant(budget.get(f"C{r}", Cellule()), f"Budget C{r}") for r in centres]
    centre = sum((v for v in valeurs_centre if v is not None), ZERO) if any(v is not None for v in valeurs_centre) else None

    avertissements = []
    for r in lignes:
        if r <= totaux[0] or r in centres:
            continue
        libelle = str(budget[f"B{r}"].valeur or "").strip()
        libelle_normal = normaliser(libelle)
        if not libelle or any(mot in libelle_normal for mot in ("total", "reste", "quete", "messe", "vente", "especes", "paypal")):
            continue
        valeur = montant(budget.get(f"C{r}", Cellule()), f"Budget C{r}")
        if valeur is not None and valeur != ZERO:
            avertissements.append(f"Budget B{r}/C{r} : « {libelle} » ({euros(valeur)}) hors des sorties, non inclus.")

    nom = " ".join(match.group(2).split()).capitalize()
    return Evenement(date, nom, chemin.name, entrees, quete_messe, sorties, details, centre), avertissements


def extraire_synthese(feuilles, config=None):
    config = config or charger_config(0, "absent.ini")
    cible = normaliser(config["feuille"])
    onglets = [feuille for nom, feuille in feuilles.items() if normaliser(nom) in (cible, cible.replace("finances", "finance"))]
    if len(onglets) != 1:
        raise RapportError(f"onglet « {config['feuille']} » absent ou ambigu.")
    feuille = onglets[0]
    valeurs = {cle: montant(feuille.get(config[cle], Cellule()), f"{config['feuille']} {config[cle]}", obligatoire=True)
               for cle in ("contributions_membres", "centre_retraite", "total_entrees", "total_sorties", "solde")}
    if valeurs["total_entrees"] - valeurs["total_sorties"] != valeurs["solde"]:
        raise RapportError(f"le solde France {config['solde']} ne correspond pas aux entrées {config['total_entrees']} "
                           f"moins les sorties {config['total_sorties']} ; vérifier et recalculer le classeur.")
    contributions = (valeurs["contributions_membres"] / config["part"]).quantize(CENT, rounding=ROUND_HALF_UP)
    return SyntheseFinanciere(contributions, valeurs["contributions_membres"], valeurs["total_entrees"],
                              valeurs["total_sorties"], valeurs["solde"], valeurs["centre_retraite"])
