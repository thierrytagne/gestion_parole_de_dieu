"""Correction locale des textes provenant des événements."""

from dataclasses import replace
import re
import unicodedata

from communs.modeles import RapportError


MOTS = re.compile(r"(?<!\w)[^\W\d_]+(?!\w)", re.UNICODE)


def sans_accents(texte):
    return "".join(c for c in unicodedata.normalize("NFD", texte) if unicodedata.category(c) != "Mn")


class Correcteur:
    def __init__(self, mots_proteges=()):
        try:
            from spellchecker import SpellChecker
        except ImportError as exc:
            raise RapportError("Correcteur français absent : installer les dépendances avec "
                               "py -m pip install -r requirements.txt.") from exc
        self.dictionnaire = SpellChecker(language="fr", distance=1)
        self.proteges = {mot.casefold() for mot in mots_proteges}
        self.accents = {}
        for mot in self.dictionnaire.word_frequency:
            base = sans_accents(mot)
            if base != mot:
                self.accents.setdefault(base, []).append(mot)

    def corriger(self, texte):
        def remplacer(match):
            original = match.group()
            mot = original.lower()
            if (mot.casefold() in self.proteges or len(mot) <= 2 or mot in self.dictionnaire
                    or (original.isupper() and len(original) > 1)
                    or not (original.islower() or original.istitle())):
                return original
            variantes = self.accents.get(mot, ())
            if variantes:
                correction = min(variantes, key=lambda variante: (-self.dictionnaire.word_frequency[variante], variante))
            elif len(mot) >= 4:
                candidats = self.dictionnaire.candidates(mot)
                if not candidats or len(candidats) != 1:
                    return original
                correction = next(iter(candidats))
            else:
                return original
            if not correction:
                return original
            return correction.capitalize() if original.istitle() else correction

        return MOTS.sub(remplacer, texte)

    def corriger_evenement(self, evenement):
        changements = []

        def corriger_texte(texte):
            resultat = self.corriger(texte)
            if resultat != texte:
                changements.append((texte, resultat))
            return resultat

        nom = corriger_texte(evenement.nom)
        details = [(corriger_texte(libelle), valeur) for libelle, valeur in evenement.details]
        return replace(evenement, nom=nom, details=details), changements
