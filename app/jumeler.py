"""Pair the tablet once (not needed if config.json points to the remarkable.json of agent-taches).

    .venv\\Scripts\\python -m app.jumeler
"""
from __future__ import annotations

import sys
import webbrowser

from . import remarkable
from .imprimer import DATA


def main() -> int:
    print(f"Ouverture de {remarkable.CONNECT_URL} : copiez le code à 8 caractères affiché.")
    webbrowser.open(remarkable.CONNECT_URL)
    code = input("Code : ").strip()
    try:
        remarkable.pair(DATA, code)
    except remarkable.RemarkableError as e:
        print(f"Échec : {e}")
        return 1
    print("Tablette jumelée.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
