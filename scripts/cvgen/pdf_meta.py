"""Métadonnées PDF neutres.

Par défaut, reportlab inscrit "ReportLab PDF Library" dans le champ Producer
du PDF (et un Creator par défaut) — visible dans les propriétés du fichier et
détectable par n'importe quel outil qui inspecte les métadonnées. BaseDocTemplate
réapplique ces valeurs juste après la création du canvas (voir _makeCanvas),
donc il faut les neutraliser via les arguments du constructeur plutôt que sur
le canvas lui-même. Passer explicitement une chaîne vide (et non None, qui
redéclenche la valeur par défaut de reportlab) supprime le champ sans jamais
fabriquer une fausse provenance (on ne prétend pas que le PDF vient de Word,
par exemple).
"""

NEUTRAL_DOC_KWARGS = {
    "creator": "",
    "producer": "",
}
