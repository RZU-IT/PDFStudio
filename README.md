<img src="docs/icon.png" width="64" height="64" alt="">

# PDFStudio

Créer un CV en PDF à partir d’un modèle Excel.

![Interface](docs/interface.png)

[Téléchargements](https://github.com/RZU-IT/PDFStudio/releases)

## Utilisation

Créer le modèle, le remplir puis choisir « Générer le PDF ». Le document tient sur une page.

Exemple fictif avec portrait synthétique :

![CV généré](docs/cv-example.png)

## Compiler

```sh
python -m pip install -r requirements.txt pyinstaller
python build.py
```

Développé par RZU Informatique. Voir [LICENSE](LICENSE).
