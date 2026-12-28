"""Build the revised exam as PDF, Word, HTML or plain text."""
import html
import io
import re
import unicodedata
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from fpdf import FPDF

FONTS = Path(__file__).parent / "fonts"
ARABIC_RUN = re.compile(r"([\u0600-\u06FF\u0750-\u077F][\u0600-\u06FF\u0750-\u077F\s]*)")
CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")

LABELS = {
    "ar": {"answer": "الإجابة", "why": "الشرح", "ref": "المرجع",
           "unsure": "⚠ غير مؤكد إن كان مطلوباً", "low": "⚠ راجع هذه الإجابة",
           "note": "امتحان معدّل بواسطة ExamsMate. الإجابات مولّدة بالذكاء الاصطناعي، راجعها."},
    "en": {"answer": "Answer", "why": "Explanation", "ref": "Reference",
           "unsure": "⚠ Not sure this is required", "low": "⚠ Double-check this answer",
           "note": "Revised by ExamsMate. Answers are AI-generated; please verify them."},
}


def clean(value) -> str:
    return CONTROL.sub("", str(value or "")).replace("\r\n", "\n").strip()


def is_rtl(text: str) -> bool:
    """Direction of the first strong letter."""
    for char in text:
        kind = unicodedata.bidirectional(char)
        if kind in ("R", "AL"):
            return True
        if kind == "L":
            return False
    return False


def labelled(key: str, content: str, language_of: str = "") -> str:
    """Label in the same language as the content, so punctuation stays in place."""
    return f"{LABELS['ar' if is_rtl(language_of or content) else 'en'][key]}: {content}"


def build_lines(exam: dict, ui_lang: str, explanations: bool) -> list:
    """One shared list of (style, text) so all formats have the same content."""
    text = LABELS.get(ui_lang, LABELS["en"])
    lines = [("title", clean(exam.get("title")) or "ExamsMate"), ("note", text["note"])]
    if exam.get("demo"):
        lines.append(("warn", "DEMO - بيانات تجريبية / Sample data"))
    kept = [q for q in exam.get("questions", []) if q.get("status") != "removed"]
    for number, q in enumerate(kept, 1):
        if clean(q.get("context")):
            lines.append(("context", clean(q.get("context"))))
        lines.append(("question", f"{number}) {clean(q.get('question'))}"))
        lines += [("option", f"• {clean(o)}") for o in q.get("options") or [] if clean(o)]
        if q.get("status") == "uncertain":
            lines.append(("warn", text["unsure"]))
        lines.append(("answer", labelled("answer", clean(q.get("answer")), clean(q.get("question")))))
        if q.get("confidence") == "low":
            note = clean(q.get("check_note"))
            lines.append(("warn", f"{text['low']}{': ' + note if note else ''}"))
        if explanations and clean(q.get("explanation")):
            lines.append(("body", labelled("why", clean(q.get("explanation")))))
        if explanations and clean(q.get("reference")):
            lines.append(("note", labelled("ref", clean(q.get("reference")))))
    return lines


# style: (size, bold, RGB)
STYLES = {
    "title": (18, True, (20, 40, 90)),
    "note": (9, False, (110, 110, 110)),
    "context": (11, False, (60, 60, 60)),
    "question": (13, True, (0, 0, 0)),
    "option": (12, False, (30, 30, 30)),
    "answer": (12, True, (0, 110, 60)),
    "warn": (11, False, (170, 80, 0)),
    "body": (11, False, (40, 40, 40)),
}


def to_txt(lines) -> bytes:
    out = []
    for style, text in lines:
        if style in ("question", "context"):
            out.append("")
        # U+200F keeps Arabic lines right-to-left in most editors.
        out += [("\u200f" if is_rtl(row) else "") + row for row in text.split("\n")]
    return "\r\n".join(out).encode("utf-8-sig")


def to_html(lines) -> bytes:
    rows = []
    for style, text in lines:
        size, bold, rgb = STYLES[style]
        rows.append(
            f'<p dir="{"rtl" if is_rtl(text) else "ltr"}" style="font-size:{size}pt;'
            f'font-weight:{700 if bold else 400};color:rgb{rgb}">{html.escape(text)}</p>'
        )
    return (
        '<!doctype html><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1"><title>ExamsMate</title>'
        "<style>body{max-width:800px;margin:auto;padding:16px;font-family:Arial,sans-serif}"
        "p{white-space:pre-wrap;margin:6px 0}</style>" + "".join(rows)
    ).encode("utf-8")


def to_docx(lines) -> bytes:
    doc = Document()
    for style, text in lines:
        size, bold, rgb = STYLES[style]
        for row in text.split("\n"):
            paragraph = doc.add_paragraph()
            paragraph.paragraph_format.space_after = Pt(4)
            if is_rtl(row):
                paragraph._p.get_or_add_pPr().insert_element_before(
                    OxmlElement("w:bidi"), "w:jc", "w:rPr", "w:sectPr", "w:pPrChange"
                )
            # Separate runs so only Arabic is marked right-to-left.
            for piece in filter(None, ARABIC_RUN.split(row)):
                run = paragraph.add_run(piece)
                run.font.name = "Arial"
                run.font.size = Pt(size)
                run.font.bold = bold
                run.font.color.rgb = RGBColor(*rgb)
                props = run._r.get_or_add_rPr()
                props.get_or_add_rFonts().set(qn("w:cs"), "Arial")
                if bold:
                    props.get_or_add_b().addnext(OxmlElement("w:bCs"))
                complex_size = OxmlElement("w:szCs")
                complex_size.set(qn("w:val"), str(size * 2))
                props.find(qn("w:sz")).addnext(complex_size)
                if ARABIC_RUN.fullmatch(piece):
                    props.append(OxmlElement("w:rtl"))
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def to_pdf(lines) -> bytes:
    pdf = FPDF(format="A4")
    pdf.set_margins(16, 16, 16)
    pdf.set_auto_page_break(True, margin=16)
    pdf.add_font("amiri", "", FONTS / "Amiri-Regular.ttf")
    pdf.add_font("amiri", "B", FONTS / "Amiri-Bold.ttf")
    pdf.add_font("dejavu", "", FONTS / "DejaVuSans.ttf")
    pdf.set_fallback_fonts(["dejavu"], exact_match=False)  # math and symbols
    pdf.add_page()
    for style, text in lines:
        size, bold, rgb = STYLES[style]
        pdf.set_font("amiri", "B" if bold else "", size)
        pdf.set_text_color(*rgb)
        if style in ("question", "context"):
            pdf.ln(3)
        for row in text.split("\n"):
            rtl = is_rtl(row)
            pdf.set_text_shaping(True, direction="rtl" if rtl else "ltr")
            pdf.multi_cell(
                0, size * 0.62, row or " ", align="R" if rtl else "L",
                new_x="LMARGIN", new_y="NEXT", wrapmode="WORD",
            )
    return bytes(pdf.output())


FORMATS = {
    "pdf": (to_pdf, "application/pdf"),
    "docx": (to_docx, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
    "html": (to_html, "text/html; charset=utf-8"),
    "txt": (to_txt, "text/plain; charset=utf-8"),
}
