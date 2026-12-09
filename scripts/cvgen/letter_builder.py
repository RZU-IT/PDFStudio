"""Construction d'une lettre de motivation en PDF (mise en page courrier classique).

Réutilise les couleurs/polices de cvgen/config.py pour rester cohérent avec
le CV, mais avec une mise en page simple à une colonne (pas de sidebar).
"""
from reportlab.lib.colors import HexColor
from reportlab.lib.enums import TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import BaseDocTemplate, Frame, PageTemplate, Spacer

from . import config as cfg
from .pdf_meta import NEUTRAL_DOC_KWARGS
from .pdf_text import text_paragraph


def _color(hexval):
    return HexColor(hexval)


def _styles():
    return {
        "sender": ParagraphStyle("sender", fontName=cfg.FONT_MAIN, fontSize=9.5, leading=13,
                                  textColor=_color(cfg.COLOR_TEXT)),
        "recipient": ParagraphStyle("recipient", fontName=cfg.FONT_MAIN, fontSize=9.5, leading=13,
                                     textColor=_color(cfg.COLOR_TEXT), alignment=TA_RIGHT),
        "date": ParagraphStyle("date", fontName=cfg.FONT_MAIN, fontSize=9.5, leading=13,
                                textColor=_color(cfg.COLOR_TEXT), alignment=TA_RIGHT),
        "objet": ParagraphStyle("objet", fontName=cfg.FONT_MAIN_BOLD, fontSize=10.5, leading=14,
                                 textColor=_color(cfg.COLOR_ACCENT)),
        "appel": ParagraphStyle("appel", fontName=cfg.FONT_MAIN, fontSize=10.5, leading=15,
                                 textColor=_color(cfg.COLOR_TEXT)),
        "body": ParagraphStyle("body", fontName=cfg.FONT_MAIN, fontSize=10.5, leading=15.5,
                                textColor=_color(cfg.COLOR_TEXT), alignment=TA_JUSTIFY,
                                spaceAfter=10),
        "signature": ParagraphStyle("signature", fontName=cfg.FONT_MAIN_BOLD, fontSize=10.5,
                                     leading=14, textColor=_color(cfg.COLOR_TEXT),
                                     alignment=TA_RIGHT),
    }


def build_letter_pdf(sender_lines, recipient_lines, date_str, objet, appel,
                      paragraphs, signature_name, output_path):
    """sender_lines / recipient_lines : listes de lignes (str).
    paragraphs : liste de paragraphes (str) du corps de la lettre."""
    styles = _styles()
    page_w, page_h = A4
    margin = 22 * mm
    content_w = page_w - 2 * margin
    content_h = page_h - 2 * margin

    doc = BaseDocTemplate(output_path, pagesize=A4, topMargin=margin, bottomMargin=margin,
                           leftMargin=margin, rightMargin=margin,
                           title=f"Lettre de motivation - {signature_name}",
                           author=signature_name, subject="Lettre de motivation",
                           **NEUTRAL_DOC_KWARGS)
    frame = Frame(margin, margin, content_w, content_h, id="body",
                   leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, showBoundary=0)
    doc.addPageTemplates([PageTemplate(id="letter", frames=[frame])])

    story = []
    for line in sender_lines:
        story.append(text_paragraph(line, styles["sender"]))
    story.append(Spacer(1, 14))
    for line in recipient_lines:
        story.append(text_paragraph(line, styles["recipient"]))
    story.append(Spacer(1, 10))
    story.append(text_paragraph(date_str, styles["date"]))
    story.append(Spacer(1, 16))
    story.append(text_paragraph(objet, styles["objet"]))
    story.append(Spacer(1, 14))
    story.append(text_paragraph(appel, styles["appel"]))
    story.append(Spacer(1, 10))
    for p in paragraphs:
        story.append(text_paragraph(p, styles["body"]))
    story.append(Spacer(1, 8))
    story.append(text_paragraph(signature_name, styles["signature"]))

    doc.build(story)
