# PDFStudio

Créer un CV PDF d’une page à partir d’un modèle Excel.

[Télécharger pour Windows](https://github.com/RZU-IT/PDFStudio/releases/tag/v0.1.0-beta.1)

## Utilisation

Créer le modèle dans l’application, le remplir, puis choisir le classeur et le dossier de sortie. Les couleurs se règlent dans la feuille Infos. Les données saisies sont rendues comme du texte.

## Compiler

python -m pip install -r scripts/requirements.txt pyinstaller

```sh
python build.py
```

## Validation

Bêta testée sur un PC Windows 11. Génération d’un PDF d’une page avec des données fictives, traitement littéral des balises et refus d’un fichier absent. Vérification des champs vides dans l’interface.
Les six programmes ont également été ouverts puis fermés sur un bureau Windows isolé, sans basculer le bureau actif. Ce contrôle de démarrage ne remplace pas un test de chaque fonction sur d’autres PC.

Copyright 2026 RZU Informatique. Les dépendances conservent leurs licences respectives.
