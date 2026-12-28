"""Turn uploaded files into parts the AI model can read."""
import io
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

NATIVE = {
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".heic": "image/heic",
    ".heif": "image/heif",
}
TEXT = {".txt", ".md", ".csv"}
OFFICE = {".docx", ".pptx"}
ALLOWED = sorted(set(NATIVE) | TEXT | OFFICE)
IMAGE_TYPES = {"image/png", "image/jpeg", "image/webp"}


class UserError(Exception):
    """An error that is safe to show to the user, in both languages."""

    def __init__(self, ar: str, en: str):
        super().__init__(en)
        self.ar, self.en = ar, en


def _decode(data: bytes) -> str:
    # UTF-16 only with a BOM; cp1256 covers old Arabic Windows files.
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16")
    for encoding in ("utf-8-sig", "cp1256"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def _read_docx(data: bytes):
    doc = Document(io.BytesIO(data))
    lines = []
    # Walk the XML so tables, text boxes and equations are included in order.
    for paragraph in doc.element.body.iter(qn("w:p")):
        pieces = [n.text or "" for n in paragraph.iter(qn("w:t"), qn("m:t"))]
        if pieces:
            lines.append("".join(pieces))
    images = [
        (rel.target_part.blob, rel.target_part.content_type)
        for rel in doc.part.rels.values()
        if "image" in rel.reltype and not rel.is_external
    ]
    return "\n".join(lines), images


def _walk(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _walk(shape.shapes)
        else:
            yield shape


def _read_pptx(data: bytes):
    lines, images = [], []
    for number, slide in enumerate(Presentation(io.BytesIO(data)).slides, 1):
        lines.append(f"--- Slide {number} ---")
        for shape in _walk(slide.shapes):
            if shape.has_text_frame:
                lines.append(shape.text_frame.text)
            elif getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    lines.append(" | ".join(cell.text for cell in row.cells))
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    images.append((shape.image.blob, shape.image.content_type))
                except (ValueError, KeyError, AttributeError):
                    pass  # linked or broken picture
    return "\n".join(lines), images


def read_upload(filename: str, data: bytes, label: str) -> list:
    """Return a list of ("text", str) and ("file", bytes, mime) tuples."""
    ext = Path(filename).suffix.lower()
    if ext not in ALLOWED:
        raise UserError(
            f"نوع الملف غير مدعوم: {filename} (احفظه بصيغة PDF)",
            f"Unsupported file type: {filename} (save it as PDF)",
        )
    if not data:
        raise UserError(f"الملف فارغ: {filename}", f"Empty file: {filename}")

    parts = [("text", f"=== {label}: {filename} ===")]
    if ext in NATIVE:
        parts.append(("file", data, NATIVE[ext]))
    elif ext in TEXT:
        parts.append(("text", _decode(data)))
    else:
        try:
            text, images = (_read_docx if ext == ".docx" else _read_pptx)(data)
        except Exception as exc:
            raise UserError(
                f"تعذّرت قراءة الملف: {filename}", f"Could not read: {filename}"
            ) from exc
        parts.append(("text", text))
        parts += [("file", blob, mime) for blob, mime in images if mime in IMAGE_TYPES]
    return parts
