"""Construction du fichier Excel vierge (modèle) rempli par l'utilisateur.

Utilisé à la fois par le script CLI `create_template.py` (racine du projet)
et par le bouton « Créer un modèle Excel vierge » de l'application GUI.
Les limites de saisie (validation Excel) reflètent celles appliquées côté
générateur (cvgen/config.py) : l'Excel avertit tôt, mais c'est le générateur
Python qui a le dernier mot (cvgen/excel_reader.py).
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from . import config as cfg
from . import layout as lay

ACCENT = "2C4A6E"
ACCENT_LIGHT = "DCE6F0"
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
LABEL_FONT = Font(name="Calibri", size=10, bold=True)
HELP_FONT = Font(name="Calibri", size=9, italic=True, color="7F7F7F")
NORMAL_FONT = Font(name="Calibri", size=10)
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color=ACCENT)

HEADER_FILL = PatternFill("solid", fgColor=ACCENT)
LIGHT_FILL = PatternFill("solid", fgColor=ACCENT_LIGHT)
INPUT_FILL = PatternFill("solid", fgColor="FFFFFF")
THIN = Side(style="thin", color="D0D0D0")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _style_header_row(ws, row, last_col):
    for col in range(1, last_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True)
        cell.border = BOX
    ws.row_dimensions[row].height = 22


def _add_counter(ws, row, col, label, count_range, max_value):
    ws.cell(row=row, column=col, value=label).font = HELP_FONT
    formula_col = col + 1
    cell = ws.cell(row=row, column=formula_col, value=f'=COUNTA({count_range})&" / {max_value}"')
    cell.font = Font(name="Calibri", size=9, bold=True)
    rule_cell = ws.cell(row=row, column=formula_col + 1, value=f'=COUNTA({count_range})')
    rule_cell.font = Font(size=9, color="FFFFFF")
    ws.column_dimensions[get_column_letter(formula_col + 1)].hidden = True
    ws.conditional_formatting.add(
        rule_cell.coordinate,
        CellIsRule(operator="greaterThan", formula=[str(max_value)],
                   fill=PatternFill("solid", fgColor="F4CCCC")),
    )
    ws.conditional_formatting.add(
        rule_cell.coordinate,
        CellIsRule(operator="lessThanOrEqual", formula=[str(max_value)],
                   fill=PatternFill("solid", fgColor="D9EAD3")),
    )
    return rule_cell.coordinate


def _build_instructions(wb):
    ws = wb.active
    ws.title = "Instructions"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 100
    ws["A1"] = "Générateur de CV — Mode d'emploi"
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color=ACCENT)

    lines = [
        "",
        "1. Remplissez les feuilles ci-dessous, une section par onglet en bas de l'écran.",
        "2. Pour la photo, collez le chemin complet du fichier image dans la feuille « Infos »",
        "   (exemple : C:\\Images\\photo.jpg). Laissez vide pour un document sans photo.",
        "3. Chaque section a un nombre maximum de lignes et chaque champ une longueur maximale.",
        "   C'est volontaire : au-delà, le CV deviendrait moche ou ne tiendrait plus sur une page.",
        "   Un petit compteur « rempli / maximum » apparaît sous chaque tableau (vert = OK, rouge = trop).",
        "4. Une fois le fichier complété, ouvrez l'application « Générateur de CV », choisissez ce",
        "   fichier Excel, puis cliquez sur « Générer le CV ». Le PDF s'ouvre automatiquement.",
        "5. Si une limite est dépassée, la génération est bloquée avec un message qui indique",
        "   précisément quoi raccourcir. Corrigez puis relancez la génération.",
        "",
        "Limites actuelles :",
        f"   • Expériences : {cfg.MAX_EXPERIENCES} maximum, {cfg.MAX_BULLETS_PER_EXPERIENCE} points de description par expérience",
        f"   • Formations : {cfg.MAX_FORMATIONS} maximum",
        f"   • Compétences : {cfg.MAX_COMPETENCES} maximum",
        f"   • Langues : {cfg.MAX_LANGUES} maximum",
        f"   • Centres d'intérêt : {cfg.MAX_INTERETS} maximum",
        f"   • Distinctions / décorations (optionnel) : {cfg.MAX_DECORATIONS} maximum",
    ]
    for i, text in enumerate(lines, start=2):
        c = ws.cell(row=i, column=1, value=text)
        c.font = NORMAL_FONT
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return ws


def _build_infos(wb):
    ws = wb.create_sheet(lay.SHEET_INFOS)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 55
    ws.column_dimensions["C"].width = 45

    ws["A1"] = "Informations personnelles"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A1:C1")

    fields = [
        ("prenom", "Prénom *", f"Obligatoire — {cfg.MAX_CHARS_PRENOM} caractères max"),
        ("nom", "Nom *", f"Obligatoire — {cfg.MAX_CHARS_NOM} caractères max"),
        ("titre", "Titre / poste recherché", f"Ex : « Technicien de maintenance » — {cfg.MAX_CHARS_TITRE} caractères max"),
        ("email", "Email", f"{cfg.MAX_CHARS_EMAIL} caractères max"),
        ("telephone", "Téléphone", f"{cfg.MAX_CHARS_TELEPHONE} caractères max"),
        ("ville", "Ville", f"{cfg.MAX_CHARS_VILLE} caractères max"),
        ("permis", "Permis (optionnel)", f"Ex : Permis A et B — {cfg.MAX_CHARS_PERMIS} caractères max"),
        ("age", "Âge (optionnel)", f"Ex : 46 ans — {cfg.MAX_CHARS_AGE} caractères max"),
        ("linkedin", "LinkedIn (optionnel)", f"{cfg.MAX_CHARS_LINKEDIN} caractères max"),
        ("photo", "Photo (chemin du fichier)", "Chemin complet vers un .jpg/.png — laisser vide si pas de photo"),
    ]
    for key, label, help_text in fields:
        row = lay.INFOS_FIELD_ROWS[key]
        ws.cell(row=row, column=1, value=label).font = LABEL_FONT
        val_cell = ws.cell(row=row, column=lay.INFOS_VALUE_COL, value="")
        val_cell.font = NORMAL_FONT
        val_cell.border = BOX
        val_cell.fill = INPUT_FILL
        ws.cell(row=row, column=3, value=help_text).font = HELP_FONT

    label_row = lay.INFOS_PROFIL_LABEL_ROW
    value_row = lay.INFOS_PROFIL_VALUE_ROW
    ws.cell(row=label_row, column=1, value="Profil / résumé (2-3 phrases)").font = LABEL_FONT
    ws.cell(row=label_row, column=3, value=f"{cfg.MAX_CHARS_PROFIL} caractères max").font = HELP_FONT
    profil_cell = ws.cell(row=value_row, column=lay.INFOS_VALUE_COL, value="")
    profil_cell.font = NORMAL_FONT
    profil_cell.alignment = Alignment(wrap_text=True, vertical="top")
    profil_cell.border = BOX
    profil_cell.fill = INPUT_FILL
    ws.merge_cells(start_row=value_row, start_column=2, end_row=value_row + 3, end_column=3)
    ws.row_dimensions[value_row].height = 20 * 4

    dv = DataValidation(type="textLength", operator="lessThanOrEqual",
                         formula1=str(cfg.MAX_CHARS_PROFIL),
                         showErrorMessage=True, errorTitle="Texte trop long",
                         error=f"Le profil doit faire {cfg.MAX_CHARS_PROFIL} caractères maximum.")
    ws.add_data_validation(dv)
    dv.add(profil_cell)

    ws.cell(row=18, column=1, value="Couleurs du PDF").font = TITLE_FONT
    theme_fields = [
        ("accent", "Couleur principale", cfg.COLOR_ACCENT),
        ("accent_light", "Couleur secondaire", cfg.COLOR_ACCENT_LIGHT),
        ("text", "Texte principal", cfg.COLOR_TEXT),
        ("text_muted", "Texte discret", cfg.COLOR_TEXT_MUTED),
        ("sidebar_bg", "Fond de la colonne", cfg.COLOR_SIDEBAR_BG),
    ]
    for key, label, value in theme_fields:
        row = lay.THEME_FIELD_ROWS[key]
        ws.cell(row=row, column=1, value=label).font = LABEL_FONT
        cell = ws.cell(row=row, column=2, value=value)
        cell.font = NORMAL_FONT
        cell.border = BOX
        cell.fill = PatternFill("solid", fgColor=value.lstrip("#"))
        ws.cell(row=row, column=3, value="Format hexadécimal, par exemple #2C4A6E").font = HELP_FONT
    return ws


def _build_table_sheet(wb, title, headers, col_widths, max_rows, char_limits,
                        dropdowns=None, help_row=True):
    ws = wb.create_sheet(title)
    ws.sheet_view.showGridLines = False
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.cell(row=1, column=1, value=title)
    ws["A1"].font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))

    header_row = lay.TABLE_HEADER_ROW
    for i, h in enumerate(headers, start=1):
        ws.cell(row=header_row, column=i, value=h)
    _style_header_row(ws, header_row, len(headers))

    if help_row:
        help_row_idx = header_row + 1
        for i, limit in enumerate(char_limits, start=1):
            if limit:
                ws.cell(row=help_row_idx, column=i, value=f"{limit} caractères max").font = HELP_FONT

    first_data_row = lay.table_first_data_row(help_row)
    last_data_row = first_data_row + max_rows - 1
    for r in range(first_data_row, last_data_row + 1):
        for i in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=i)
            cell.border = BOX
            cell.fill = INPUT_FILL
            cell.font = NORMAL_FONT
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 30

    for i, limit in enumerate(char_limits, start=1):
        if not limit:
            continue
        col_letter = get_column_letter(i)
        dv = DataValidation(type="textLength", operator="lessThanOrEqual", formula1=str(limit),
                             showErrorMessage=True, errorTitle="Texte trop long",
                             error=f"Cette colonne accepte {limit} caractères maximum.")
        ws.add_data_validation(dv)
        dv.add(f"{col_letter}{first_data_row}:{col_letter}{last_data_row}")

    if dropdowns:
        for col_idx, options in dropdowns.items():
            col_letter = get_column_letter(col_idx)
            formula = '"' + ",".join(options) + '"'
            dv = DataValidation(type="list", formula1=formula, showErrorMessage=True,
                                 errorTitle="Valeur invalide",
                                 error="Choisissez une valeur dans la liste déroulante.")
            ws.add_data_validation(dv)
            dv.add(f"{col_letter}{first_data_row}:{col_letter}{last_data_row}")

    counter_row = last_data_row + 2
    first_col_letter = get_column_letter(1)
    _add_counter(ws, counter_row, 1, lay.COUNTER_LABEL,
                 f"{first_col_letter}{first_data_row}:{first_col_letter}{last_data_row}",
                 max_rows)

    return ws, first_data_row, last_data_row


def create_template(out_path) -> Path:
    """Construit le classeur modèle et l'enregistre à out_path. Renvoie le Path."""
    out_path = Path(out_path)

    wb = Workbook()
    _build_instructions(wb)
    _build_infos(wb)

    _build_table_sheet(
        wb, lay.SHEET_EXPERIENCES,
        headers=["Poste", "Entreprise", "Ville", "Début (MM/AAAA)", "Fin (MM/AAAA ou Actuel)",
                 "Description (points séparés par ;)"],
        col_widths=[22, 22, 16, 16, 18, 50],
        max_rows=cfg.MAX_EXPERIENCES,
        char_limits=[cfg.MAX_CHARS_POSTE, cfg.MAX_CHARS_ENTREPRISE, cfg.MAX_CHARS_EXP_VILLE,
                     cfg.MAX_CHARS_DATES, cfg.MAX_CHARS_DATES,
                     cfg.MAX_BULLETS_PER_EXPERIENCE * (cfg.MAX_CHARS_BULLET + 2)],
    )

    _build_table_sheet(
        wb, lay.SHEET_FORMATIONS,
        headers=["Diplôme", "Établissement", "Ville", "Année"],
        col_widths=[30, 30, 18, 14],
        max_rows=cfg.MAX_FORMATIONS,
        char_limits=[cfg.MAX_CHARS_DIPLOME, cfg.MAX_CHARS_ETABLISSEMENT,
                     cfg.MAX_CHARS_FORMATION_VILLE, cfg.MAX_CHARS_ANNEE],
    )

    _build_table_sheet(
        wb, lay.SHEET_COMPETENCES,
        headers=["Compétence", "Niveau (1 à 5)"],
        col_widths=[35, 18],
        max_rows=cfg.MAX_COMPETENCES,
        char_limits=[cfg.MAX_CHARS_COMPETENCE, None],
        dropdowns={2: cfg.NIVEAUX_COMPETENCE},
    )

    _build_table_sheet(
        wb, lay.SHEET_LANGUES,
        headers=["Langue", "Niveau"],
        col_widths=[25, 22],
        max_rows=cfg.MAX_LANGUES,
        char_limits=[cfg.MAX_CHARS_LANGUE, None],
        dropdowns={2: cfg.NIVEAUX_LANGUE},
    )

    _build_table_sheet(
        wb, lay.SHEET_INTERETS,
        headers=["Centre d'intérêt"],
        col_widths=[35],
        max_rows=cfg.MAX_INTERETS,
        char_limits=[cfg.MAX_CHARS_INTERET],
        help_row=False,
    )

    _build_table_sheet(
        wb, lay.SHEET_DECORATIONS,
        headers=["Distinction / décoration (optionnel)"],
        col_widths=[45],
        max_rows=cfg.MAX_DECORATIONS,
        char_limits=[cfg.MAX_CHARS_DECORATION],
        help_row=False,
    )

    wb.active = 1
    wb.save(out_path)
    return out_path
