"""Génère le fichier Excel vierge (CV_template.xlsx) que l'utilisateur remplit.

Usage:
    python create_template.py [chemin_de_sortie.xlsx]
"""
import sys
from pathlib import Path

from cvgen.create_template_lib import create_template


def main():
    out_path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("CV_template.xlsx")
    create_template(out_path)
    print(f"Modèle créé : {out_path.resolve()}")


if __name__ == "__main__":
    main()
