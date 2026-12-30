#!/usr/bin/env python3
"""Point d'entrée conservé pour l'état général des caisses."""

import sys
from bilans import bilan_caisses

if __name__ == "__main__":
    sys.exit(bilan_caisses.main())
else:
    sys.modules[__name__] = bilan_caisses
