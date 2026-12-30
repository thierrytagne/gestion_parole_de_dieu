#!/usr/bin/env python3
"""Point d'entrée conservé pour le rapport des événements."""

import sys
from communs.modeles import RapportError
from evenements import rapport_evenements

if __name__ == "__main__":
    try:
        rapport_evenements.main()
    except (RapportError, OSError) as exc:
        print(f"Erreur : {exc}", file=sys.stderr)
        sys.exit(1)
else:
    sys.modules[__name__] = rapport_evenements
