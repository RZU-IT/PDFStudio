"""Build a one-page CV and reject content that exceeds the layout."""
import io
from pathlib import Path

from PIL import Image as PILImage
from reportlab.lib.colors import HexColor
from reportlab.lib.enums import TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    BaseDocTemplate, Frame, FrameBreak, HRFlowable, Image, PageTemplate,
    Spacer, Table, TableStyle,
)

from . import config as cfg
from .excel_reader import CVData
from .pdf_meta import NEUTRAL_DOC_KWARGS
from .pdf_text import text_paragraph


class PdfOverflowError(Exception):
    """Levée si le contenu ne tient pas sur une page malgré les limites
    déjà appliquées côté Excel. Le message indique quelle colonne déborde
    et de combien, pour guider la correction."""


def _color(hexval):
    return HexColor(hexval)


def _styles(data):
    accent = data.colors.get("accent", cfg.COLOR_ACCENT)
    text = data.colors.get("text", cfg.COLOR_TEXT)
    muted = data.colors.get("text_muted", cfg.COLOR_TEXT_MUTED)
    return {
        "name": ParagraphStyle("name", fontName=cfg.FONT_MAIN_BOLD, fontSize=21, leading=24,
                                textColor=_color(text)),
        "titre": ParagraphStyle("titre", fontName=cfg.FONT_MAIN, fontSize=12.5, leading=15,
                                 textColor=_color(accent)),
        "section": ParagraphStyle("section", fontName=cfg.FONT_MAIN_BOLD, fontSize=10.5, leading=13,
                                   textColor=_color(accent), spaceAfter=2),
        "sidebar_section": ParagraphStyle("sidebar_section", fontName=cfg.FONT_MAIN_BOLD, fontSize=10,
                                           leading=12, textColor=_color(accent), spaceAfter=2),
        "body": ParagraphStyle("body", fontName=cfg.FONT_MAIN, fontSize=9.3, leading=12.5,
                                textColor=_color(text)),
        "muted": ParagraphStyle("muted", fontName=cfg.FONT_MAIN, fontSize=8.6, leading=11,
                                 textColor=_color(muted)),
        "muted_right": ParagraphStyle("muted_right", fontName=cfg.FONT_MAIN, fontSize=8.6, leading=11,
                                       textColor=_color(muted), alignment=TA_RIGHT),
        "job_title": ParagraphStyle("job_title", fontName=cfg.FONT_MAIN_BOLD, fontSize=9.6, leading=12.5,
                                     textColor=_color(text)),
        "bullet": ParagraphStyle("bullet", fontName=cfg.FONT_MAIN, fontSize=8.9, leading=11.5,
                                  textColor=_color(text), leftIndent=8, bulletIndent=0),
        "sidebar_body": ParagraphStyle("sidebar_body", fontName=cfg.FONT_MAIN, fontSize=8.8, leading=11.5,
                                        textColor=_color(text)),
    }


def _prepare_photo(path: str, size_px: int = 500):
    img = PILImage.open(path)
    img = img.convert("RGB")
    w, h = img.size
    side = min(w, h)
    left, top = (w - side) // 2, (h - side) // 2
    img = img.crop((left, top, left + side, top + side)).resize((size_px, size_px), PILImage.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def _level_bar(niveau: int, accent: str, segments: int = 5, seg_w_mm: float = 3.6, seg_h_mm: float = 2.6):
    data = [[""] * segments]
    t = Table(data, colWidths=[seg_w_mm * mm] * segments, rowHeights=[seg_h_mm * mm])
    styles = []
    for i in range(segments):
        fill = accent if i < niveau else "#FFFFFF"
        styles.append(("BACKGROUND", (i, 0), (i, 0), _color(fill)))
        styles.append(("BOX", (i, 0), (i, 0), 0.6, _color(accent)))
    t.setStyle(TableStyle(styles))
    return t


def _section_rule(width, color=None):
    return HRFlowable(width=width, thickness=0.9, color=_color(color or cfg.COLOR_RULE),
                       spaceBefore=1, spaceAfter=5)


def _build_sidebar(data: CVData, styles, content_width, warnings: list[str]):
    flow = []
    if data.photo_path:
        try:
            buf = _prepare_photo(data.photo_path)
            img = Image(buf, width=cfg.PHOTO_SIZE_MM * mm, height=cfg.PHOTO_SIZE_MM * mm)
            img.hAlign = "CENTER"
            flow.append(img)
            flow.append(Spacer(1, 8))
        except Exception:
            warnings.append("La photo n'a pas pu être lue (fichier corrompu ou format non supporté) : "
                             "le CV a été généré sans photo.")

    contact_lines = []
    if data.ville:
        contact_lines.append(data.ville)
    if data.telephone:
        contact_lines.append(data.telephone)
    if data.email:
        contact_lines.append(data.email)
    if data.age:
        contact_lines.append(data.age)
    if data.permis:
        contact_lines.append(data.permis)
    if data.linkedin:
        contact_lines.append(data.linkedin)
    if contact_lines:
        flow.append(text_paragraph("CONTACT", styles["sidebar_section"]))
        flow.append(_section_rule(content_width))
        for line in contact_lines:
            flow.append(text_paragraph(line, styles["sidebar_body"]))
        flow.append(Spacer(1, 10))

    if data.competences:
        flow.append(text_paragraph("COMPÉTENCES", styles["sidebar_section"]))
        flow.append(_section_rule(content_width))
        for c in data.competences:
            flow.append(text_paragraph(c.nom, styles["sidebar_body"]))
            flow.append(_level_bar(c.niveau, data.colors.get("accent", cfg.COLOR_ACCENT)))
            flow.append(Spacer(1, 4))
        flow.append(Spacer(1, 6))

    if data.langues:
        flow.append(text_paragraph("LANGUES", styles["sidebar_section"]))
        flow.append(_section_rule(content_width))
        for l in data.langues:
            label = f"{l.nom} — {l.niveau}" if l.niveau else l.nom
            flow.append(text_paragraph(label, styles["sidebar_body"]))
        flow.append(Spacer(1, 10))

    if data.interets:
        flow.append(text_paragraph("CENTRES D'INTÉRÊT", styles["sidebar_section"]))
        flow.append(_section_rule(content_width))
        flow.append(text_paragraph(" · ".join(data.interets), styles["sidebar_body"]))
        flow.append(Spacer(1, 10))

    if data.decorations:
        flow.append(text_paragraph("DISTINCTIONS", styles["sidebar_section"]))
        flow.append(_section_rule(content_width))
        for d in data.decorations:
            flow.append(text_paragraph(d, styles["sidebar_body"]))

    return flow


def _build_main(data: CVData, styles, content_width):
    flow = []
    full_name = f"{data.prenom} {data.nom}".strip().upper()
    flow.append(text_paragraph(full_name, styles["name"]))
    if data.titre:
        flow.append(text_paragraph(data.titre, styles["titre"]))
    flow.append(Spacer(1, 4))
    flow.append(_section_rule(content_width, color=data.colors.get("accent", cfg.COLOR_ACCENT)))
    flow.append(Spacer(1, 4))

    if data.profil:
        flow.append(text_paragraph("PROFIL", styles["section"]))
        flow.append(text_paragraph(data.profil, styles["body"]))
        flow.append(Spacer(1, 10))

    if data.experiences:
        flow.append(text_paragraph("EXPÉRIENCE PROFESSIONNELLE", styles["section"]))
        flow.append(_section_rule(content_width))
        for i, exp in enumerate(data.experiences):
            header_left = f"{exp.poste}" + (f" — {exp.entreprise}" if exp.entreprise else "")
            dates = " – ".join([d for d in [exp.debut, exp.fin] if d])
            row = Table(
                [[text_paragraph(header_left, styles["job_title"]), text_paragraph(dates, styles["muted_right"])]],
                colWidths=[content_width * 0.68, content_width * 0.32],
            )
            row.setStyle(TableStyle([
                ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]))
            flow.append(row)
            if exp.ville:
                flow.append(text_paragraph(exp.ville, styles["muted"]))
            for b in exp.bullets:
                flow.append(text_paragraph(f"•  {b}", styles["bullet"]))
            if i < len(data.experiences) - 1:
                flow.append(Spacer(1, 7))
        flow.append(Spacer(1, 10))

    if data.formations:
        flow.append(text_paragraph("FORMATION", styles["section"]))
        flow.append(_section_rule(content_width))
        for i, f in enumerate(data.formations):
            header_left = f.diplome + (f" — {f.etablissement}" if f.etablissement else "")
            row = Table(
                [[text_paragraph(header_left, styles["job_title"]), text_paragraph(f.annee, styles["muted_right"])]],
                colWidths=[content_width * 0.68, content_width * 0.32],
            )
            row.setStyle(TableStyle([
                ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]))
            flow.append(row)
            if f.ville:
                flow.append(text_paragraph(f.ville, styles["muted"]))
            if i < len(data.formations) - 1:
                flow.append(Spacer(1, 5))

    return flow


def _measure_height(flowables, width):
    total = 0.0
    for f in flowables:
        try:
            _, h = f.wrap(width, 100000)
        except Exception:
            h = 0
        total += h
    return total


def build_pdf(data: CVData, output_path: str) -> list[str]:
    """Génère le PDF. Renvoie une liste d'avertissements non bloquants
    (ex: photo illisible). Lève PdfOverflowError si le contenu ne tient
    pas sur une page."""
    warnings: list[str] = []
    styles = _styles(data)

    page_w, page_h = A4
    margin = cfg.MARGIN_MM * mm
    sidebar_w = cfg.SIDEBAR_WIDTH_MM * mm
    gutter = cfg.GUTTER_MM * mm
    content_h = page_h - 2 * margin
    sidebar_pad = 8
    main_x = margin + sidebar_w + gutter
    main_w = page_w - 2 * margin - sidebar_w - gutter

    sidebar_content_w = sidebar_w - 2 * sidebar_pad
    sidebar_flow = _build_sidebar(data, styles, sidebar_content_w, warnings)
    main_flow = _build_main(data, styles, main_w)

    sidebar_h = _measure_height(sidebar_flow, sidebar_content_w)
    main_h = _measure_height(main_flow, main_w)

    overflow_msgs = []
    if sidebar_h > content_h - 2 * sidebar_pad:
        over_mm = (sidebar_h - (content_h - 2 * sidebar_pad)) / mm
        overflow_msgs.append(
            f"La colonne de gauche dépasse d'environ {over_mm:.0f} mm. "
            f"Réduisez le nombre de compétences/langues/centres d'intérêt."
        )
    if main_h > content_h:
        over_mm = (main_h - content_h) / mm
        overflow_msgs.append(
            f"La colonne principale dépasse d'environ {over_mm:.0f} mm. "
            f"Raccourcissez le profil, réduisez le nombre d'expériences ou de points de description."
        )
    if overflow_msgs:
        raise PdfOverflowError(" ".join(overflow_msgs))

    full_name = f"{data.prenom} {data.nom}".strip()
    doc = BaseDocTemplate(output_path, pagesize=A4, topMargin=margin, bottomMargin=margin,
                           leftMargin=margin, rightMargin=margin,
                           title=f"CV - {full_name}" if full_name else "CV",
                           author=full_name, subject="Curriculum Vitae", **NEUTRAL_DOC_KWARGS)
    sidebar_frame = Frame(margin, margin, sidebar_w, content_h, id="sidebar",
                           leftPadding=sidebar_pad, rightPadding=sidebar_pad,
                           topPadding=sidebar_pad, bottomPadding=sidebar_pad, showBoundary=0)
    main_frame = Frame(main_x, margin, main_w, content_h, id="main",
                        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, showBoundary=0)

    def draw_background(canvas, _doc):
        canvas.saveState()
        canvas.setFillColor(_color(data.colors.get("sidebar_bg", cfg.COLOR_SIDEBAR_BG)))
        canvas.rect(margin, margin, sidebar_w, content_h, fill=1, stroke=0)
        canvas.restoreState()

    doc.addPageTemplates([PageTemplate(id="cv", frames=[sidebar_frame, main_frame], onPage=draw_background)])
    story = list(sidebar_flow) + [FrameBreak()] + list(main_flow)
    doc.build(story)

    try:
        from pypdf import PdfReader
        page_count = len(PdfReader(output_path).pages)
    except Exception:
        page_count = 1

    if page_count > 1:
        Path(output_path).unlink(missing_ok=True)
        raise PdfOverflowError(
            "Le CV généré dépasse une page malgré les vérifications. "
            "Raccourcissez le profil, les descriptions d'expérience, ou réduisez le nombre de lignes "
            "dans les sections compétences/expériences/formations."
        )

    return warnings
