"""Read workbook fields and validate their format and length."""
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from openpyxl import load_workbook

from . import config as cfg
from . import layout as lay


class ValidationError(Exception):
    """Collect workbook errors in one report."""

    def __init__(self, problems: list[str]):
        self.problems = problems
        super().__init__("\n".join(problems))


@dataclass
class Experience:
    poste: str = ""
    entreprise: str = ""
    ville: str = ""
    debut: str = ""
    fin: str = ""
    bullets: list[str] = field(default_factory=list)


@dataclass
class Formation:
    diplome: str = ""
    etablissement: str = ""
    ville: str = ""
    annee: str = ""


@dataclass
class Competence:
    nom: str = ""
    niveau: int = 3


@dataclass
class Langue:
    nom: str = ""
    niveau: str = ""


@dataclass
class CVData:
    prenom: str = ""
    nom: str = ""
    titre: str = ""
    email: str = ""
    telephone: str = ""
    ville: str = ""
    permis: str = ""
    age: str = ""
    linkedin: str = ""
    photo_path: Optional[str] = None
    profil: str = ""
    experiences: list[Experience] = field(default_factory=list)
    formations: list[Formation] = field(default_factory=list)
    competences: list[Competence] = field(default_factory=list)
    langues: list[Langue] = field(default_factory=list)
    interets: list[str] = field(default_factory=list)
    decorations: list[str] = field(default_factory=list)
    colors: dict[str, str] = field(default_factory=dict)


def _cell(ws, row, col):
    val = ws.cell(row=row, column=col).value
    if val is None:
        return ""
    return str(val).strip()


def _check_len(problems, sheet, field_name, value, max_len):
    if max_len and len(value) > max_len:
        problems.append(
            f"[{sheet}] « {field_name} » fait {len(value)} caractères (max {max_len}) : "
            f"« {value[:40]}... »" if len(value) > 40 else
            f"[{sheet}] « {field_name} » fait {len(value)} caractères (max {max_len})."
        )


def _read_infos(wb, data: CVData, problems: list[str]):
    if lay.SHEET_INFOS not in wb.sheetnames:
        problems.append(f"Feuille « {lay.SHEET_INFOS} » introuvable dans le fichier.")
        return
    ws = wb[lay.SHEET_INFOS]
    col = lay.INFOS_VALUE_COL

    data.prenom = _cell(ws, lay.INFOS_FIELD_ROWS["prenom"], col)
    data.nom = _cell(ws, lay.INFOS_FIELD_ROWS["nom"], col)
    data.titre = _cell(ws, lay.INFOS_FIELD_ROWS["titre"], col)
    data.email = _cell(ws, lay.INFOS_FIELD_ROWS["email"], col)
    data.telephone = _cell(ws, lay.INFOS_FIELD_ROWS["telephone"], col)
    data.ville = _cell(ws, lay.INFOS_FIELD_ROWS["ville"], col)
    data.permis = _cell(ws, lay.INFOS_FIELD_ROWS["permis"], col)
    data.age = _cell(ws, lay.INFOS_FIELD_ROWS["age"], col)
    data.linkedin = _cell(ws, lay.INFOS_FIELD_ROWS["linkedin"], col)
    photo = _cell(ws, lay.INFOS_FIELD_ROWS["photo"], col)
    data.photo_path = photo or None
    data.profil = _cell(ws, lay.INFOS_PROFIL_VALUE_ROW, col)
    defaults = {
        "accent": cfg.COLOR_ACCENT,
        "accent_light": cfg.COLOR_ACCENT_LIGHT,
        "text": cfg.COLOR_TEXT,
        "text_muted": cfg.COLOR_TEXT_MUTED,
        "sidebar_bg": cfg.COLOR_SIDEBAR_BG,
    }
    for key, row in lay.THEME_FIELD_ROWS.items():
        value = _cell(ws, row, col) or defaults[key]
        if not value.startswith("#"):
            value = f"#{value}"
        if len(value) != 7 or any(c not in "0123456789abcdefABCDEF" for c in value[1:]):
            problems.append(f"[{lay.SHEET_INFOS}] Couleur invalide pour « {key} » : {value}.")
        else:
            data.colors[key] = value

    if not data.prenom:
        problems.append(f"[{lay.SHEET_INFOS}] Le prénom est obligatoire.")
    if not data.nom:
        problems.append(f"[{lay.SHEET_INFOS}] Le nom est obligatoire.")

    _check_len(problems, lay.SHEET_INFOS, "Prénom", data.prenom, cfg.MAX_CHARS_PRENOM)
    _check_len(problems, lay.SHEET_INFOS, "Nom", data.nom, cfg.MAX_CHARS_NOM)
    _check_len(problems, lay.SHEET_INFOS, "Titre", data.titre, cfg.MAX_CHARS_TITRE)
    _check_len(problems, lay.SHEET_INFOS, "Email", data.email, cfg.MAX_CHARS_EMAIL)
    _check_len(problems, lay.SHEET_INFOS, "Téléphone", data.telephone, cfg.MAX_CHARS_TELEPHONE)
    _check_len(problems, lay.SHEET_INFOS, "Ville", data.ville, cfg.MAX_CHARS_VILLE)
    _check_len(problems, lay.SHEET_INFOS, "Permis", data.permis, cfg.MAX_CHARS_PERMIS)
    _check_len(problems, lay.SHEET_INFOS, "Âge", data.age, cfg.MAX_CHARS_AGE)
    _check_len(problems, lay.SHEET_INFOS, "LinkedIn", data.linkedin, cfg.MAX_CHARS_LINKEDIN)
    _check_len(problems, lay.SHEET_INFOS, "Profil", data.profil, cfg.MAX_CHARS_PROFIL)

    if photo:
        p = Path(photo)
        if not p.exists():
            problems.append(f"[{lay.SHEET_INFOS}] Le chemin de la photo n'existe pas : « {photo} ».")
        elif p.suffix.lower() not in (".jpg", ".jpeg", ".png"):
            problems.append(
                f"[{lay.SHEET_INFOS}] La photo doit être un .jpg ou .png (trouvé : « {p.suffix} »)."
            )


def _read_experiences(wb, data: CVData, problems: list[str]):
    if lay.SHEET_EXPERIENCES not in wb.sheetnames:
        return
    ws = wb[lay.SHEET_EXPERIENCES]
    first = lay.table_first_data_row(help_row=True)
    rows_used = 0
    for r in range(first, first + 200):
        poste = _cell(ws, r, 1)
        if poste == lay.COUNTER_LABEL:
            break
        entreprise = _cell(ws, r, 2)
        if not poste and not entreprise:
            continue
        rows_used += 1
        ville = _cell(ws, r, 3)
        debut = _cell(ws, r, 4)
        fin = _cell(ws, r, 5)
        desc = _cell(ws, r, 6)
        bullets = [b.strip() for b in desc.split(";") if b.strip()]

        _check_len(problems, lay.SHEET_EXPERIENCES, f"Poste (ligne {r})", poste, cfg.MAX_CHARS_POSTE)
        _check_len(problems, lay.SHEET_EXPERIENCES, f"Entreprise (ligne {r})", entreprise, cfg.MAX_CHARS_ENTREPRISE)
        _check_len(problems, lay.SHEET_EXPERIENCES, f"Ville (ligne {r})", ville, cfg.MAX_CHARS_EXP_VILLE)
        _check_len(problems, lay.SHEET_EXPERIENCES, f"Début (ligne {r})", debut, cfg.MAX_CHARS_DATES)
        _check_len(problems, lay.SHEET_EXPERIENCES, f"Fin (ligne {r})", fin, cfg.MAX_CHARS_DATES)

        if len(bullets) > cfg.MAX_BULLETS_PER_EXPERIENCE:
            problems.append(
                f"[{lay.SHEET_EXPERIENCES}] Ligne {r} : {len(bullets)} points de description "
                f"(max {cfg.MAX_BULLETS_PER_EXPERIENCE}). Séparez les points par un point-virgule ';'."
            )
        for b in bullets:
            _check_len(problems, lay.SHEET_EXPERIENCES, f"Point de description (ligne {r})", b,
                       cfg.MAX_CHARS_BULLET)

        data.experiences.append(Experience(poste, entreprise, ville, debut, fin, bullets))

    if rows_used > cfg.MAX_EXPERIENCES:
        problems.append(
            f"[{lay.SHEET_EXPERIENCES}] {rows_used} expériences remplies, maximum {cfg.MAX_EXPERIENCES}. "
            f"Supprimez les moins importantes."
        )


def _read_formations(wb, data: CVData, problems: list[str]):
    if lay.SHEET_FORMATIONS not in wb.sheetnames:
        return
    ws = wb[lay.SHEET_FORMATIONS]
    first = lay.table_first_data_row(help_row=True)
    rows_used = 0
    for r in range(first, first + 200):
        diplome = _cell(ws, r, 1)
        if diplome == lay.COUNTER_LABEL:
            break
        etablissement = _cell(ws, r, 2)
        if not diplome and not etablissement:
            continue
        rows_used += 1
        ville = _cell(ws, r, 3)
        annee = _cell(ws, r, 4)

        _check_len(problems, lay.SHEET_FORMATIONS, f"Diplôme (ligne {r})", diplome, cfg.MAX_CHARS_DIPLOME)
        _check_len(problems, lay.SHEET_FORMATIONS, f"Établissement (ligne {r})", etablissement,
                   cfg.MAX_CHARS_ETABLISSEMENT)
        _check_len(problems, lay.SHEET_FORMATIONS, f"Ville (ligne {r})", ville, cfg.MAX_CHARS_FORMATION_VILLE)
        _check_len(problems, lay.SHEET_FORMATIONS, f"Année (ligne {r})", annee, cfg.MAX_CHARS_ANNEE)

        data.formations.append(Formation(diplome, etablissement, ville, annee))

    if rows_used > cfg.MAX_FORMATIONS:
        problems.append(
            f"[{lay.SHEET_FORMATIONS}] {rows_used} formations remplies, maximum {cfg.MAX_FORMATIONS}."
        )


def _read_competences(wb, data: CVData, problems: list[str]):
    if lay.SHEET_COMPETENCES not in wb.sheetnames:
        return
    ws = wb[lay.SHEET_COMPETENCES]
    first = lay.table_first_data_row(help_row=True)
    rows_used = 0
    for r in range(first, first + 200):
        nom = _cell(ws, r, 1)
        if nom == lay.COUNTER_LABEL:
            break
        if not nom:
            continue
        rows_used += 1
        niveau_raw = _cell(ws, r, 2)
        try:
            niveau = int(niveau_raw) if niveau_raw else 3
        except ValueError:
            niveau = 3
        niveau = max(1, min(5, niveau))

        _check_len(problems, lay.SHEET_COMPETENCES, f"Compétence (ligne {r})", nom, cfg.MAX_CHARS_COMPETENCE)
        data.competences.append(Competence(nom, niveau))

    if rows_used > cfg.MAX_COMPETENCES:
        problems.append(
            f"[{lay.SHEET_COMPETENCES}] {rows_used} compétences remplies, maximum {cfg.MAX_COMPETENCES}. "
            f"Gardez les plus pertinentes pour le poste visé."
        )


def _read_langues(wb, data: CVData, problems: list[str]):
    if lay.SHEET_LANGUES not in wb.sheetnames:
        return
    ws = wb[lay.SHEET_LANGUES]
    first = lay.table_first_data_row(help_row=True)
    rows_used = 0
    for r in range(first, first + 200):
        nom = _cell(ws, r, 1)
        if nom == lay.COUNTER_LABEL:
            break
        if not nom:
            continue
        rows_used += 1
        niveau = _cell(ws, r, 2)
        _check_len(problems, lay.SHEET_LANGUES, f"Langue (ligne {r})", nom, cfg.MAX_CHARS_LANGUE)
        data.langues.append(Langue(nom, niveau))

    if rows_used > cfg.MAX_LANGUES:
        problems.append(f"[{lay.SHEET_LANGUES}] {rows_used} langues remplies, maximum {cfg.MAX_LANGUES}.")


def _read_interets(wb, data: CVData, problems: list[str]):
    if lay.SHEET_INTERETS not in wb.sheetnames:
        return
    ws = wb[lay.SHEET_INTERETS]
    first = lay.table_first_data_row(help_row=False)
    rows_used = 0
    for r in range(first, first + 200):
        nom = _cell(ws, r, 1)
        if nom == lay.COUNTER_LABEL:
            break
        if not nom:
            continue
        rows_used += 1
        _check_len(problems, lay.SHEET_INTERETS, f"Centre d'intérêt (ligne {r})", nom, cfg.MAX_CHARS_INTERET)
        data.interets.append(nom)

    if rows_used > cfg.MAX_INTERETS:
        problems.append(
            f"[{lay.SHEET_INTERETS}] {rows_used} centres d'intérêt remplis, maximum {cfg.MAX_INTERETS}."
        )


def _read_decorations(wb, data: CVData, problems: list[str]):
    if lay.SHEET_DECORATIONS not in wb.sheetnames:
        return
    ws = wb[lay.SHEET_DECORATIONS]
    first = lay.table_first_data_row(help_row=False)
    rows_used = 0
    for r in range(first, first + 200):
        nom = _cell(ws, r, 1)
        if nom == lay.COUNTER_LABEL:
            break
        if not nom:
            continue
        rows_used += 1
        _check_len(problems, lay.SHEET_DECORATIONS, f"Distinction (ligne {r})", nom,
                   cfg.MAX_CHARS_DECORATION)
        data.decorations.append(nom)

    if rows_used > cfg.MAX_DECORATIONS:
        problems.append(
            f"[{lay.SHEET_DECORATIONS}] {rows_used} distinctions remplies, maximum {cfg.MAX_DECORATIONS}."
        )


def load_and_validate(xlsx_path: str) -> CVData:
    """Lit le fichier Excel, applique toutes les règles, et renvoie les
    données prêtes pour la génération du PDF. Lève ValidationError si une
    limite est dépassée ou si un champ obligatoire manque."""
    path = Path(xlsx_path)
    if not path.exists():
        raise ValidationError([f"Fichier introuvable : {xlsx_path}"])

    try:
        wb = load_workbook(path, data_only=True)
    except Exception as exc:
        raise ValidationError([f"Impossible d'ouvrir le fichier Excel : {exc}"])

    data = CVData()
    problems: list[str] = []

    _read_infos(wb, data, problems)
    _read_experiences(wb, data, problems)
    _read_formations(wb, data, problems)
    _read_competences(wb, data, problems)
    _read_langues(wb, data, problems)
    _read_interets(wb, data, problems)
    _read_decorations(wb, data, problems)

    if problems:
        raise ValidationError(problems)

    return data
