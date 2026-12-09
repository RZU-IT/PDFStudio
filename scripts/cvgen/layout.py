"""Cell locations shared by the workbook reader and template writer."""

SHEET_INFOS = "Infos"
SHEET_EXPERIENCES = "Experiences"
SHEET_FORMATIONS = "Formations"
SHEET_COMPETENCES = "Competences"
SHEET_LANGUES = "Langues"
SHEET_INTERETS = "Interets"
SHEET_DECORATIONS = "Decorations"

INFOS_FIELD_ROWS = {
    "prenom": 3,
    "nom": 4,
    "titre": 5,
    "email": 6,
    "telephone": 7,
    "ville": 8,
    "permis": 9,
    "age": 10,
    "linkedin": 11,
    "photo": 12,
}
INFOS_PROFIL_LABEL_ROW = 14
INFOS_PROFIL_VALUE_ROW = 15
INFOS_VALUE_COL = 2
THEME_FIELD_ROWS = {
    "accent": 20,
    "accent_light": 21,
    "text": 22,
    "text_muted": 23,
    "sidebar_bg": 24,
}

TABLE_HEADER_ROW = 3


def table_first_data_row(help_row: bool = True) -> int:
    return TABLE_HEADER_ROW + 2 if help_row else TABLE_HEADER_ROW + 1


COUNTER_LABEL = "Lignes remplies :"
