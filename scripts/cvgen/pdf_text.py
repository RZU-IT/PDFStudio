from xml.sax.saxutils import escape

from reportlab.platypus import Paragraph


def text_paragraph(text, style):
    return Paragraph(escape(str(text)), style)
