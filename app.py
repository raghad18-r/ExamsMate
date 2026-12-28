import io
import json
import os
import re
import shutil
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from bidi.algorithm import get_display
from docx import Document
from dotenv import load_dotenv
from flask import (
    Flask,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from fpdf import FPDF
from google import genai
from google.genai import types
from pptx import Presentation
from pypdf import PdfReader
from werkzeug.utils import secure_filename
import arabic_reshaper

load_dotenv()

app = Flask(__name__)
app.secret_key = os.getenv("SECRET_KEY", "examsmate-mme-secret-key-2026")

# تهيئة عميل Gemini API
API_KEY = os.getenv("GEMINI_API_KEY")
client = genai.Client(api_key=API_KEY) if API_KEY else None
MODEL_NAME = "gemini-3.5-flash-lite"

ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD", "mme2026")

LIBRARY_DIR = Path("library")
PENDING_DIR = Path("library_pending")
EDITS_PENDING_DIR = PENDING_DIR / "_edits"
EDITS_FILES_DIR = EDITS_PENDING_DIR / "files"
FONTS_DIR = Path("fonts")
LIBRARY_DIR.mkdir(exist_ok=True)
PENDING_DIR.mkdir(exist_ok=True)
EDITS_PENDING_DIR.mkdir(exist_ok=True)
EDITS_FILES_DIR.mkdir(exist_ok=True)

ALLOWED_EXTS = {".pdf", ".docx", ".pptx", ".txt"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp"}
VALID_CATEGORIES = {"slides", "books", "summaries", "exams"}
STUDY_CATEGORIES = {"slides", "books", "summaries"}
LIBRARY_CATEGORIES = ("slides", "books", "summaries", "exams")

# تخزين آخر نتيجة للتحميل
LAST_RESULT_TEXT = ""


def sanitize_course_name(name: str) -> str:
    name = (name or "").strip()
    name = re.sub(r'[<>:"/\\|?*]', "", name)
    name = re.sub(r"\s+", " ", name).strip(" .")
    return name[:80]


def safe_segment(name: str, fallback: str = "عام") -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "", (name or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned[:60] if cleaned else fallback


def safe_filename(filename: str) -> str:
    raw = os.path.basename(filename or "file")
    ext = Path(raw).suffix.lower()
    stem = secure_filename(Path(raw).stem) or f"file_{int(time.time())}"
    return f"{stem}{ext}"


def list_course_tree(course: str) -> dict:
    course_dir = LIBRARY_DIR / sanitize_course_name(course)
    tree = {cat: {} for cat in LIBRARY_CATEGORIES}
    if not course_dir.exists():
        return tree
    for cat in LIBRARY_CATEGORIES:
        cat_dir = course_dir / cat
        if not cat_dir.is_dir():
            continue
        for item in sorted(cat_dir.iterdir()):
            if item.is_dir():
                files = [
                    f.name
                    for f in sorted(item.iterdir())
                    if f.is_file() and f.suffix.lower() in ALLOWED_EXTS
                ]
                if files:
                    tree[cat][item.name] = files
            elif item.is_file() and item.suffix.lower() in ALLOWED_EXTS:
                tree[cat].setdefault("عام", []).append(item.name)
    return tree


def get_course_structure(base_dir: Path) -> list:
    items = []
    if not base_dir.exists():
        return items
    for course_dir in sorted(base_dir.iterdir()):
        if not course_dir.is_dir() or course_dir.name.startswith("_"):
            continue

        file_meta = {}

        def read_cat(cat_name: str) -> list:
            cat_dir = course_dir / cat_name
            if not cat_dir.is_dir():
                return []
            files = []
            for p in sorted(cat_dir.rglob("*")):
                if p.is_file() and p.suffix.lower() in ALLOWED_EXTS:
                    rel = p.relative_to(cat_dir).as_posix()
                    files.append(rel)
                    file_meta[f"{cat_name}/{rel}"] = p.name
            return files

        slides = read_cat("slides")
        books = read_cat("books")
        summaries = read_cat("summaries")
        exams = read_cat("exams")
        if slides or books or summaries or exams:
            items.append({
                "course": course_dir.name,
                "slides": slides,
                "books": books,
                "summaries": summaries,
                "exams": exams,
                "file_meta": file_meta,
            })
    return items


def get_single_course(base_dir: Path, course_name: str):
    for c in get_course_structure(base_dir):
        if c["course"] == course_name:
            return c
    return None


def list_pending_edits() -> list:
    edits = []
    if not EDITS_PENDING_DIR.exists():
        return edits
    for p in sorted(EDITS_PENDING_DIR.glob("*.json")):
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
            data["id"] = p.name
            edits.append(data)
        except Exception:
            continue
    return edits


def resolve_arabic_font_path():
    candidates = [
        FONTS_DIR / "NotoNaskhArabic-Regular.ttf",
        FONTS_DIR / "NotoNaskhArabic.ttf",
        FONTS_DIR / "DejaVuSans.ttf",
        Path("C:/Windows/Fonts/arial.ttf"),
        Path("C:/Windows/Fonts/tahoma.ttf"),
    ]
    for p in candidates:
        if p.is_file():
            return p
    return None


def fix_arabic_pdf(text: str) -> str:
    if not text:
        return ""
    reshaped = arabic_reshaper.reshape(text)
    return get_display(reshaped)


def extract_text_from_bytes(filename: str, raw_bytes: bytes) -> str:
    fname = (filename or "").lower()
    stream = io.BytesIO(raw_bytes)
    extracted = []

    try:
        if fname.endswith(".pdf"):
            reader = PdfReader(stream)
            for idx, page in enumerate(reader.pages, start=1):
                text = page.extract_text() or ""
                if text.strip():
                    extracted.append(f"[صفحة {idx}]\n{text.strip()}")

        elif fname.endswith(".docx"):
            doc = Document(stream)
            for para in doc.paragraphs:
                if para.text.strip():
                    extracted.append(para.text.strip())

        elif fname.endswith(".pptx"):
            prs = Presentation(stream)
            for idx, slide in enumerate(prs.slides, start=1):
                slide_texts = []
                for shape in slide.shapes:
                    if hasattr(shape, "text") and shape.text.strip():
                        slide_texts.append(shape.text.strip())
                if slide_texts:
                    extracted.append(f"[صفحة {idx}]\n" + "\n".join(slide_texts))

        elif fname.endswith(".txt"):
            text = raw_bytes.decode("utf-8", errors="ignore")
            if text.strip():
                extracted.append(text.strip())
    except Exception:
        return ""

    return "\n\n".join(extracted)


def is_material_relevant(exam_text: str, material_text: str, min_overlap: int = 3) -> bool:
    if not exam_text.strip() or not material_text.strip():
        return True

    stop_words = {
        "the", "and", "for", "that", "this", "with", "from", "are", "was", "were",
        "have", "has", "not", "but", "what", "when", "where", "which", "who", "how",
        "find", "calculate", "following", "given", "question", "answer", "page",
        "على", "من", "في", "إلى", "عن", "مع", "هذا", "هذه", "التي", "الذي", "هل",
    }

    def get_keywords(text: str) -> set:
        words = re.findall(r"[A-Za-z\u0600-\u06FF]{3,}", text.lower())
        return {w for w in words if w not in stop_words}

    return len(get_keywords(exam_text).intersection(get_keywords(material_text))) >= min_overlap


def build_rag_chunks(material_text: str, chunk_size: int = 800) -> list:
    if not material_text.strip():
        return []

    paragraphs = re.split(r"\n\s*\n", material_text)
    chunks = []
    current_chunk = ""
    current_page = ""

    for para in paragraphs:
        p = para.strip()
        if not p:
            continue

        page_match = re.search(r"\[صفحة\s+\d+\]", p)
        if page_match:
            current_page = page_match.group(0)

        if len(current_chunk) + len(p) <= chunk_size:
            current_chunk += ("\n" if current_chunk else "") + p
        else:
            if current_chunk:
                chunks.append(current_chunk)
            prefix = f"{current_page}\n" if current_page and not page_match else ""
            current_chunk = prefix + p

    if current_chunk:
        chunks.append(current_chunk)

    return chunks


def retrieve_relevant_context(exam_text: str, chunks: list, top_k: int = 12) -> str:
    if not chunks:
        return ""

    if len(chunks) <= top_k:
        return "\n\n---\n\n".join(chunks)

    exam_words = set(re.findall(r"[A-Za-z0-9\u0600-\u06FF]{3,}", exam_text.lower()))
    scored = []

    for idx, chunk in enumerate(chunks):
        chunk_words = set(re.findall(r"[A-Za-z0-9\u0600-\u06FF]{3,}", chunk.lower()))
        score = len(exam_words.intersection(chunk_words))
        scored.append((score, idx, chunk))

    scored.sort(key=lambda x: (-x[0], x[1]))
    top_chunks = sorted(scored[:top_k], key=lambda x: x[1])
    return "\n\n---\n\n".join(c[2] for c in top_chunks)


def proofread_arabic_output(text: str) -> str:
    if not text.strip() or not client:
        return text

    proofread_prompt = f"""أنت مدقق لغوي عربي محترف.
صحّح أي أخطاء إملائية أو مطبعية أو نحوية في الكلمات العربية داخل النص التالي فقط.
ممنوع منعاً باتاً:
- تغيير أي رقم أو معادلة أو رمز رياضي.
- تغيير أي كلمة أو مصطلح باللغة الإنجليزية.
- تغيير أو حذف أي علامة تنسيق مثل [[DIVIDER]] أو العناوين أو ترتيب الأسطر.
- إضافة أي مقدمة أو تعليق أو خاتمة.

أعد النص نفسه فقط بعد التصحيح اللغوي والإملائي:

{text}"""

    try:
        resp = client.models.generate_content(
            model=MODEL_NAME,
            contents=[proofread_prompt],
            config=types.GenerateContentConfig(
                temperature=0.0,
                max_output_tokens=16384,
            ),
        )
        corrected = (resp.text or "").strip()
        return corrected if corrected else text
    except Exception:
        return text


def clean_output_text(text: str, lang: str = "ar") -> str:
    if not text:
        return ""

    text = re.sub(r"#{1,6}\s*", "", text)
    text = text.replace("**", "").replace("__", "")
    text = re.sub(r"^\s*[-*_]{3,}\s*$", "", text, flags=re.MULTILINE)
    text = text.replace("$", "")
    text = re.sub(r"\\text\{([^}]*)\}", r"\1", text)
    text = re.sub(r"\\frac\{([^}]*)\}\{([^}]*)\}", r"(\1 / \2)", text)
    text = re.sub(r"\\sqrt\{([^}]*)\}", r"√(\1)", text)

    latex_map = {
        r"\\cup": "∪", r"\\cap": "∩", r"\\neq": "≠", r"\\leq": "≤",
        r"\\geq": "≥", r"\\times": "×", r"\\div": "÷", r"\\approx": "≈",
        r"\\pm": "±", r"\\infty": "∞",
    }
    for pattern, symbol in latex_map.items():
        text = re.sub(pattern, symbol, text)

    if lang == "en":
        for header in [
            "Required Questions:", "Excluded Questions:", "Question:",
            "Answer:", "Solution Steps:", "Rules & Source:",
        ]:
            text = re.sub(rf"(?<!^)\s*{re.escape(header)}", f"\n{header}", text, flags=re.MULTILINE)

        text = re.sub(
            r"\n+(?=(?:Form\s+\S+\s*-\s*)?Question\s+\d+)",
            "\n\n[[DIVIDER]]\n\n",
            text,
        )
        text = re.sub(r"(Excluded Questions:)\s*(?=\n|$)", r"\1 None", text)
    else:
        for header in [
            "الأسئلة المطلوبة:", "الأسئلة غير المطلوبة:", "ترجمة السؤال:",
            "الإجابة:", "طريقة الحل:", "القوانين المستخدمة ومصدرها:",
        ]:
            text = re.sub(rf"(?<!^)\s*{re.escape(header)}", f"\n{header}", text, flags=re.MULTILINE)

        text = re.sub(
            r"\n+(?=(?:النموذج\s+\S+\s*-\s*)?السؤال\s+\d+(?:\s*-\s*فرع|\s*:|\s*$|\s*\())",
            "\n\n[[DIVIDER]]\n\n",
            text,
        )
        text = re.sub(r"(الأسئلة غير المطلوبة:)\s*(?=\n|$)", r"\1 لا يوجد", text)

    text = re.sub(
        r"((?:الأسئلة المطلوبة:|الأسئلة غير المطلوبة:|Required Questions:|Excluded Questions:)[^\n]*)\n+\[\[DIVIDER\]\]\n+",
        r"\1\n\n",
        text,
    )

    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def process_material_file(item):
    filename, raw_bytes = item
    part = extract_text_from_bytes(filename, raw_bytes)
    if part:
        return ("text", filename, part)
    elif filename.lower().endswith(".pdf"):
        return ("pdf", filename, raw_bytes)
    return ("empty", filename, None)


def _save_uploaded_list(files, target_dir: Path):
    saved_names = []
    duplicate_names = []
    if not files:
        return saved_names, duplicate_names

    for f in files:
        if not f or not f.filename:
            continue
        if Path(f.filename).suffix.lower() not in ALLOWED_EXTS:
            continue

        target_dir.mkdir(parents=True, exist_ok=True)
        fname = safe_filename(f.filename)
        dest = target_dir / fname

        if dest.exists():
            duplicate_names.append(fname)
            continue

        f.save(dest)
        saved_names.append(fname)

    return saved_names, duplicate_names


def _resolve_safe_rel_path(base_dir: Path, rel_path: str):
    parts = [safe_segment(p, "") for p in Path(rel_path or "").parts if p not in ("", ".", "..")]
    if not parts:
        return None
    target = (base_dir / Path(*parts)).resolve()
    base_resolved = base_dir.resolve()
    if target == base_resolved or not str(target).startswith(str(base_resolved)):
        return None
    return target


def _find_file_in_category(cat_dir: Path, filename: str):
    if not cat_dir.is_dir() or not filename:
        return None
    direct = _resolve_safe_rel_path(cat_dir, filename)
    if direct and direct.is_file():
        return direct
    target_name = safe_filename(filename)
    for p in cat_dir.rglob("*"):
        if p.is_file() and p.name == target_name:
            return p
    return None


def _collect_course_study_files(course_name: str, selected_entries: list = None, kind_filter: str = "all") -> list:
    items = []
    course_root = (LIBRARY_DIR / sanitize_course_name(course_name)).resolve()
    if not course_root.is_dir():
        return items

    if selected_entries:
        for entry in selected_entries:
            if ":" not in entry:
                continue
            cat, rel = entry.split(":", 1)
            cat = cat.strip().lower()
            if cat not in STUDY_CATEGORIES:
                continue
            target = _resolve_safe_rel_path(course_root / cat, rel.strip())
            if target and target.is_file() and target.suffix.lower() in ALLOWED_EXTS:
                items.append((f"[{cat}] {target.name}", target.read_bytes()))
        if items:
            return items

    cats = STUDY_CATEGORIES if kind_filter == "all" else ((kind_filter,) if kind_filter in STUDY_CATEGORIES else STUDY_CATEGORIES)
    for cat in cats:
        cat_dir = course_root / cat
        if cat_dir.is_dir():
            for f in sorted(cat_dir.rglob("*")):
                if f.is_file() and f.suffix.lower() in ALLOWED_EXTS:
                    items.append((f"[{cat}] {f.name}", f.read_bytes()))
    return items


def _extract_uploaded_items(files, allow_images: bool = False):
    items = []
    allowed = ALLOWED_EXTS | IMAGE_EXTS if allow_images else ALLOWED_EXTS
    for f in files or []:
        if not f or not f.filename:
            continue
        ext = Path(f.filename).suffix.lower()
        if ext in allowed:
            items.append((f.filename, f.read()))
    return items


@app.context_processor
def inject_globals():
    return {"is_admin": bool(session.get("is_admin"))}


@app.route("/")
def index():
    courses = get_course_structure(LIBRARY_DIR)
    preselect_course = (request.args.get("course") or "").strip()
    preselect_exam = (request.args.get("exam") or "").strip()
    return render_template(
        "index.html",
        library_courses=courses,
        preselect_course=preselect_course,
        preselect_exam=preselect_exam,
    )


@app.route("/library")
def library_page():
    return render_template("library.html", courses=get_course_structure(LIBRARY_DIR))


@app.route("/library/<course>")
def course_page(course):
    course_data = get_single_course(LIBRARY_DIR, course)
    if not course_data:
        return redirect(url_for("library_page"))
    return render_template(
        "course.html",
        course_data=course_data,
        course_tree=list_course_tree(course),
        is_admin=bool(session.get("is_admin")),
    )


@app.route("/library/file/<course>/<category>/<path:filename>")
def library_download(course, category, filename):
    if category not in VALID_CATEGORIES:
        return jsonify({"error": "فئة غير صالحة"}), 400
    cat_dir = LIBRARY_DIR / sanitize_course_name(course) / category
    target = _resolve_safe_rel_path(cat_dir, filename)
    if not target or not target.is_file():
        return jsonify({"error": "الملف غير موجود"}), 404
    return send_file(target, as_attachment=True, download_name=target.name)


@app.route("/api/library")
def api_library():
    return jsonify({"courses": get_course_structure(LIBRARY_DIR)})


@app.route("/suggest-material", methods=["POST"])
def suggest_material():
    lang = (request.form.get("lang") or "ar").lower()
    selected_course = (request.form.get("existing_course") or "").strip()
    new_course_name = sanitize_course_name(request.form.get("new_course_name", ""))
    category = (request.form.get("category") or "slides").strip().lower()
    if category not in VALID_CATEGORIES:
        category = "slides"

    instructor_raw = (request.form.get("instructor") or "").strip()
    instructor = safe_segment(instructor_raw, fallback="عام") if instructor_raw else "عام"
    course_name = new_course_name if selected_course == "__new__" else sanitize_course_name(selected_course)
    files = request.files.getlist("files")

    if not course_name:
        msg = "Please select or enter a course name." if lang == "en" else "يرجى اختيار مادة من القائمة أو كتابة اسم المادة الجديدة."
        return jsonify({"error": msg}), 400

    valid_files = [
        f for f in files if f and f.filename and Path(f.filename).suffix.lower() in ALLOWED_EXTS
    ]
    if not valid_files:
        msg = "Please upload at least one valid file." if lang == "en" else "يرجى رفع ملف واحد على الأقل بصيغة PDF أو DOCX أو PPTX أو TXT."
        return jsonify({"error": msg}), 400

    target_dir = PENDING_DIR / course_name / category / instructor
    target_dir.mkdir(parents=True, exist_ok=True)
    saved_count = 0
    for f in valid_files:
        f.save(target_dir / safe_filename(f.filename))
        saved_count += 1

    msg = (
        f"Thank you! {saved_count} file(s) sent for review under ({instructor})."
        if lang == "en"
        else f"شكراً لمساهمتك! تم إرسال {saved_count} ملف للمراجعة ضمن ({instructor}) وسيظهر في مكتبة ({course_name}) بعد موافقة الأدمن."
    )
    return jsonify({"message": msg})


@app.route("/suggest-edit", methods=["POST"])
def suggest_edit():
    original_course = sanitize_course_name(request.form.get("original_course", ""))
    course_name = sanitize_course_name(request.form.get("course_name", "")) or original_course
    instructor_raw = (request.form.get("instructor") or "").strip()
    instructor = safe_segment(instructor_raw, fallback="عام") if instructor_raw else "عام"
    category = (request.form.get("category") or "slides").strip().lower()
    if category not in VALID_CATEGORIES:
        category = "slides"

    orig_file = (request.form.get("original_filename") or "").strip()
    new_file = (request.form.get("new_filename") or "").strip()

    replacement_stored = ""
    repl = request.files.get("replacement_file")
    if repl and repl.filename and Path(repl.filename).suffix.lower() in ALLOWED_EXTS:
        EDITS_FILES_DIR.mkdir(parents=True, exist_ok=True)
        safe_repl = safe_filename(repl.filename)
        replacement_stored = f"{int(time.time() * 1000)}_{safe_repl}"
        repl.save(EDITS_FILES_DIR / replacement_stored)
        if not new_file:
            new_file = safe_repl

    payload = {
        "action": "edit",
        "original_course": original_course,
        "course_name": course_name,
        "instructor": instructor,
        "category": category,
        "original_filename": orig_file,
        "new_filename": safe_filename(new_file) if new_file else "",
        "replacement_file": replacement_stored,
        "created_at": int(time.time()),
    }
    EDITS_PENDING_DIR.mkdir(parents=True, exist_ok=True)
    out = EDITS_PENDING_DIR / f"{int(time.time() * 1000)}.json"
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return jsonify({"message": "تم إرسال اقتراح التعديل للمراجعة ولن يُطبق إلا بعد موافقة الأدمن."})


@app.route("/suggest-delete", methods=["POST"])
def suggest_delete():
    course = sanitize_course_name(request.form.get("course", ""))
    category = (request.form.get("category") or "slides").strip().lower()
    if category not in VALID_CATEGORIES:
        category = "slides"
    filename = (request.form.get("filename") or "").strip()
    reason = (request.form.get("reason") or "").strip()[:300]

    if not course or not filename:
        return jsonify({"error": "بيانات الملف غير مكتملة."}), 400

    src_course = (LIBRARY_DIR / course).resolve()
    if src_course.parent != LIBRARY_DIR.resolve() or not src_course.is_dir():
        return jsonify({"error": "المادة غير موجودة."}), 404

    target = _find_file_in_category(src_course / category, filename)
    if not target:
        return jsonify({"error": "الملف غير موجود."}), 404

    payload = {
        "action": "delete",
        "original_course": course,
        "course_name": course,
        "category": category,
        "original_filename": filename,
        "reason": reason,
        "created_at": int(time.time()),
    }
    EDITS_PENDING_DIR.mkdir(parents=True, exist_ok=True)
    out = EDITS_PENDING_DIR / f"{int(time.time() * 1000)}_del.json"
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return jsonify({"message": "تم إرسال طلب الحذف للأدمن ولن يُحذف الملف إلا بعد موافقته."})


@app.route("/admin", methods=["GET", "POST"])
def admin_panel():
    error = None
    if request.method == "POST":
        if request.form.get("password", "") == ADMIN_PASSWORD:
            session["is_admin"] = True
            return redirect(url_for("admin_panel"))
        error = "كلمة السر غير صحيحة."

    if not session.get("is_admin"):
        return render_template("admin.html", logged_in=False, error=error)

    return render_template(
        "admin.html",
        logged_in=True,
        pending=get_course_structure(PENDING_DIR),
        approved=get_course_structure(LIBRARY_DIR),
        pending_edits=list_pending_edits(),
    )


@app.route("/admin/logout", methods=["GET", "POST"])
def admin_logout():
    session.pop("is_admin", None)
    return redirect(url_for("admin_panel"))


@app.route("/admin/upload", methods=["POST"])
def admin_upload():
    if not session.get("is_admin"):
        return redirect(url_for("admin_panel"))

    existing_course = sanitize_course_name(request.form.get("existing_course", ""))
    new_course_name = sanitize_course_name(request.form.get("new_course_name", ""))
    legacy_course = sanitize_course_name(request.form.get("course_name", ""))
    instructor_raw = (request.form.get("instructor") or "").strip()
    instructor = safe_segment(instructor_raw, fallback="عام") if instructor_raw else "عام"

    course_name = (
        existing_course
        if (existing_course and existing_course != "__new__")
        else (new_course_name or legacy_course)
    )
    if not course_name:
        flash("يرجى اختيار مادة أو إدخال اسم مادة جديدة.", "error")
        return redirect(url_for("admin_panel"))

    saved_all, dup_all = [], []
    for field_name, cat in [
        ("slides_files", "slides"),
        ("books_files", "books"),
        ("summaries_files", "summaries"),
        ("exams_files", "exams"),
    ]:
        s, d = _save_uploaded_list(
            request.files.getlist(field_name),
            LIBRARY_DIR / course_name / cat / instructor,
        )
        saved_all.extend([f"{cat}/{instructor}/{x}" for x in s])
        dup_all.extend([f"{cat}/{instructor}/{x}" for x in d])

    legacy_category = (request.form.get("category") or "slides").strip().lower()
    if legacy_category in VALID_CATEGORIES:
        s, d = _save_uploaded_list(
            request.files.getlist("files"),
            LIBRARY_DIR / course_name / legacy_category / instructor,
        )
        saved_all.extend([f"{legacy_category}/{instructor}/{x}" for x in s])
        dup_all.extend([f"{legacy_category}/{instructor}/{x}" for x in d])

    if saved_all:
        flash(f"تم رفع {len(saved_all)} ملف جديد إلى ({course_name}).", "success")
    if dup_all:
        flash("تنبيه: الملفات التالية موجودة مسبقاً ولم يتم استبدالها: " + "، ".join(dup_all), "warning")
    if not saved_all and not dup_all:
        flash("لم يتم اختيار أي ملف صالح للرفع.", "error")

    return redirect(url_for("admin_panel"))


@app.route("/admin/edit-material", methods=["POST"])
def admin_edit_material():
    if not session.get("is_admin"):
        return jsonify({"error": "غير مصرح."}), 403

    original_course = sanitize_course_name(request.form.get("original_course", ""))
    new_course = sanitize_course_name(request.form.get("course_name", "")) or original_course
    instructor_raw = (request.form.get("instructor") or "").strip()
    instructor = safe_segment(instructor_raw, fallback="عام") if instructor_raw else "عام"
    orig_cat = (request.form.get("original_category") or "slides").strip().lower()
    new_cat = (request.form.get("category") or "slides").strip().lower()
    if orig_cat not in VALID_CATEGORIES:
        orig_cat = "slides"
    if new_cat not in VALID_CATEGORIES:
        new_cat = "slides"

    orig_file = (request.form.get("original_filename") or "").strip()
    new_file = (request.form.get("new_filename") or "").strip()
    repl = request.files.get("replacement_file")

    src_course_dir = (LIBRARY_DIR / original_course).resolve()
    if src_course_dir.parent != LIBRARY_DIR.resolve() or not src_course_dir.is_dir():
        return jsonify({"error": "المادة غير موجودة."}), 404

    if orig_file:
        found = _find_file_in_category(src_course_dir / orig_cat, orig_file)
        if not found:
            return jsonify({"error": "الملف غير موجود."}), 404
        dst_dir = LIBRARY_DIR / new_course / new_cat / instructor
        dst_dir.mkdir(parents=True, exist_ok=True)
        if repl and repl.filename and Path(repl.filename).suffix.lower() in ALLOWED_EXTS:
            target_name = safe_filename(new_file) if new_file else safe_filename(repl.filename)
            repl.save(dst_dir / target_name)
            if found.resolve() != (dst_dir / target_name).resolve() and found.exists():
                found.unlink()
        else:
            target_name = safe_filename(new_file) if new_file else found.name
            shutil.move(str(found), str(dst_dir / target_name))
        return jsonify({"message": "تم تحديث الملف بنجاح."})

    dst_course_dir = LIBRARY_DIR / new_course
    if dst_course_dir != src_course_dir:
        if dst_course_dir.exists():
            return jsonify({"error": "يوجد مادة بنفس الاسم الجديد مسبقاً."}), 409
        shutil.move(str(src_course_dir), str(dst_course_dir))
    return jsonify({"message": "تم تحديث اسم المادة بنجاح."})


@app.route("/admin/edits/approve", methods=["POST"])
def admin_approve_edit():
    if not session.get("is_admin"):
        return redirect(url_for("admin_panel"))
    edit_id = safe_filename(request.form.get("id", ""))
    edit_file = (EDITS_PENDING_DIR / edit_id).resolve()
    if edit_file.parent != EDITS_PENDING_DIR.resolve() or not edit_file.is_file():
        flash("اقتراح التعديل غير موجود.", "error")
        return redirect(url_for("admin_panel"))

    data = json.loads(edit_file.read_text(encoding="utf-8"))
    orig_course = sanitize_course_name(data.get("original_course", ""))
    new_course = sanitize_course_name(data.get("course_name", "")) or orig_course
    instructor = safe_segment(data.get("instructor", ""), fallback="عام")
    orig_cat = (data.get("category") or "slides").strip().lower()
    if orig_cat not in VALID_CATEGORIES:
        orig_cat = "slides"
    orig_file = (data.get("original_filename") or "").strip()
    new_file = (data.get("new_filename") or "").strip()
    repl_name = (data.get("replacement_file") or "").strip()

    if data.get("action") == "delete":
        src_course = (LIBRARY_DIR / orig_course).resolve()
        if src_course.parent == LIBRARY_DIR.resolve() and src_course.is_dir() and orig_file:
            found = _find_file_in_category(src_course / orig_cat, orig_file)
            if found and found.exists():
                found.unlink()
        edit_file.unlink(missing_ok=True)
        flash("تم اعتماد وحذف الملف.", "success")
        return redirect(url_for("admin_panel"))

    repl_path = (EDITS_FILES_DIR / safe_filename(repl_name)) if repl_name else None
    src_course = (LIBRARY_DIR / orig_course).resolve()

    if src_course.parent == LIBRARY_DIR.resolve() and src_course.is_dir():
        if orig_file:
            found = _find_file_in_category(src_course / orig_cat, orig_file)
            if found:
                dst_dir = LIBRARY_DIR / new_course / orig_cat / instructor
                dst_dir.mkdir(parents=True, exist_ok=True)
                if repl_path and repl_path.is_file():
                    target_name = safe_filename(new_file) if new_file else safe_filename(repl_name.split("_", 1)[-1])
                    shutil.move(str(repl_path), str(dst_dir / target_name))
                    if found.resolve() != (dst_dir / target_name).resolve() and found.exists():
                        found.unlink()
                else:
                    target_name = safe_filename(new_file) if new_file else found.name
                    shutil.move(str(found), str(dst_dir / target_name))
        elif new_course != orig_course and not (LIBRARY_DIR / new_course).exists():
            shutil.move(str(src_course), str(LIBRARY_DIR / new_course))

    if repl_path and repl_path.exists():
        repl_path.unlink(missing_ok=True)
    edit_file.unlink(missing_ok=True)
    flash("تم اعتماد وتطبيق اقتراح التعديل.", "success")
    return redirect(url_for("admin_panel"))


@app.route("/admin/edits/reject", methods=["POST"])
def admin_reject_edit():
    if not session.get("is_admin"):
        return redirect(url_for("admin_panel"))
    edit_id = safe_filename(request.form.get("id", ""))
    edit_file = (EDITS_PENDING_DIR / edit_id).resolve()
    if edit_file.parent == EDITS_PENDING_DIR.resolve() and edit_file.is_file():
        try:
            data = json.loads(edit_file.read_text(encoding="utf-8"))
            repl_name = (data.get("replacement_file") or "").strip()
            if repl_name:
                repl_path = EDITS_FILES_DIR / safe_filename(repl_name)
                if repl_path.exists():
                    repl_path.unlink(missing_ok=True)
        except Exception:
            pass
        edit_file.unlink()
        flash("تم رفض اقتراح التعديل.", "success")
    return redirect(url_for("admin_panel"))


@app.route("/admin/approve/<course>", methods=["POST"])
def admin_approve(course):
    if not session.get("is_admin"):
        return redirect(url_for("admin_panel"))
    src = (PENDING_DIR / sanitize_course_name(course)).resolve()
    dst = (LIBRARY_DIR / sanitize_course_name(course)).resolve()
    if src.parent == PENDING_DIR.resolve() and src.is_dir():
        for cat in LIBRARY_CATEGORIES:
            cat_src = src / cat
            if cat_src.is_dir():
                for item in cat_src.rglob("*"):
                    if item.is_file() and item.suffix.lower() in ALLOWED_EXTS:
                        rel = item.relative_to(cat_src)
                        cat_dst = (dst / cat / rel).resolve()
                        if str(cat_dst).startswith(str((dst / cat).resolve())):
                            cat_dst.parent.mkdir(parents=True, exist_ok=True)
                            shutil.move(str(item), str(cat_dst))
        shutil.rmtree(src, ignore_errors=True)
    return redirect(url_for("admin_panel"))


@app.route("/admin/reject/<course>", methods=["POST"])
def admin_reject(course):
    if not session.get("is_admin"):
        return redirect(url_for("admin_panel"))
    target = (PENDING_DIR / sanitize_course_name(course)).resolve()
    if target.parent == PENDING_DIR.resolve() and target.is_dir():
        shutil.rmtree(target, ignore_errors=True)
    return redirect(url_for("admin_panel"))


@app.route("/admin/delete/<course>", methods=["POST"])
def admin_delete(course):
    if not session.get("is_admin"):
        return redirect(url_for("admin_panel"))
    target = (LIBRARY_DIR / sanitize_course_name(course)).resolve()
    if target.parent == LIBRARY_DIR.resolve() and target.is_dir():
        shutil.rmtree(target, ignore_errors=True)
    return redirect(url_for("admin_panel"))


@app.route("/admin/delete-file/<course>/<category>/<path:filename>", methods=["POST"])
def admin_delete_file(course, category, filename):
    if not session.get("is_admin"):
        return redirect(url_for("admin_panel"))

    if category not in VALID_CATEGORIES:
        return redirect(url_for("course_page", course=course))

    cat_dir = LIBRARY_DIR / sanitize_course_name(course) / category
    target = _resolve_safe_rel_path(cat_dir, filename)
    if target and target.is_file():
        target.unlink()

    return redirect(url_for("course_page", course=course))


@app.route("/summarize", methods=["POST"])
def summarize():
    global LAST_RESULT_TEXT

    if not client:
        return jsonify({"error": "مفتاح GEMINI_API_KEY غير موجود في ملف .env"}), 500

    lang = request.form.get("lang", "ar").lower()
    if lang not in ("ar", "en"):
        lang = "ar"

    library_course = (request.form.get("library_course") or "").strip()
    kind_filter = (request.form.get("library_kind") or "all").strip().lower()
    selected_entries = request.form.getlist("library_materials")
    material_files = request.files.getlist("material_files")

    mf_items = [(mf.filename, mf.read()) for mf in material_files if mf and mf.filename]
    if library_course:
        mf_items.extend(_collect_course_study_files(library_course, selected_entries, kind_filter))

    if not mf_items:
        err = "Please select material files or upload slides/books first." if lang == "en" else "يرجى تحديد ملفات من المكتبة أو رفع سلايدات/كتاب أولاً."
        return jsonify({"error": err}), 400

    try:
        material_parts = []
        raw_material_pdfs = []
        with ThreadPoolExecutor(max_workers=2) as executor:
            for kind, fname, payload in executor.map(process_material_file, mf_items):
                if kind == "text":
                    material_parts.append(f"=== ملف: {fname} ===\n{payload}")
                elif kind == "pdf":
                    raw_material_pdfs.append((fname, payload))

        material_text = "\n\n".join(material_parts)
        if not material_text.strip() and not raw_material_pdfs:
            err = "Could not extract text from the course material." if lang == "en" else "لم يتم استخراج نص من ملفات المادة."
            return jsonify({"error": err}), 400

        if len(material_text) > 25000:
            material_text = material_text[:25000]

        if lang == "en":
            sys_instruction = "You are an expert academic tutor. Summarize clearly in English using ONLY the provided course material."
            prompt = f"""Summarize the following course material clearly and concisely WITHOUT Markdown (** or #) or LaTeX ($).
Structure it strictly as:
1) Core Concepts & Definitions (with exact page numbers)
2) Key Formulas & Rules (with exact page numbers)
3) Important Exam Tips & Common Pitfalls

=== Course Material ===
{material_text if material_text.strip() else "Read the attached PDF files."}
"""
        else:
            sys_instruction = "أنت خبير أكاديمي. لخّص المادة بلغة عربية فصحى سليمة مع الحفاظ على المصطلحات الإنجليزية والقوانين وأرقام الصفحات حرفياً كما في المادة."
            prompt = f"""لخّص مادة المساق التالية بوضوح وإيجاز دون رموز Markdown (** أو #) أو LaTeX ($).
نظّم الملخص في الأقسام التالية فقط:
1) المفاهيم والتعريفات الأساسية (مع رقم الصفحة الفعلي)
2) القوانين والقواعد الرئيسية (بالإنجليزي كما في المادة مع شرح بسيط ورقم الصفحة)
3) نقاط مهمة متوقعة في الامتحان وأخطاء شائعة

=== مادة المساق ===
{material_text if material_text.strip() else "اقرأ ملفات الـ PDF المرفقة."}
"""

        contents = [prompt]
        for _, fbytes in raw_material_pdfs[:2]:
            contents.append(types.Part.from_bytes(data=fbytes, mime_type="application/pdf"))

        max_retries = 3
        response = None
        for attempt in range(max_retries):
            try:
                response = client.models.generate_content(
                    model=MODEL_NAME,
                    contents=contents,
                    config=types.GenerateContentConfig(
                        system_instruction=sys_instruction,
                        temperature=0.0,
                        max_output_tokens=16384,
                    ),
                )
                break
            except Exception as api_err:
                err_str = str(api_err)
                if any(code in err_str for code in ["503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED"]):
                    if attempt < max_retries - 1:
                        time.sleep(2)
                        continue
                    msg = "Server is currently busy, please try again in 3 seconds." if lang == "en" else "الخادم مشغول حالياً، يرجى المحاولة مرة أخرى بعد 3 ثوانٍ."
                    return jsonify({"error": msg}), 503
                raise api_err

        cleaned = clean_output_text(response.text or "", lang=lang)
        LAST_RESULT_TEXT = cleaned
        return jsonify({"result": cleaned})

    except Exception:
        msg = "Server is busy, please try again in a few seconds." if lang == "en" else "الخادم مشغول حالياً، يرجى المحاولة مرة أخرى بعد ثوانٍ."
        return jsonify({"error": msg}), 503


@app.route("/generate-exam", methods=["POST"])
def generate_exam():
    global LAST_RESULT_TEXT

    if not client:
        return jsonify({"error": "مفتاح GEMINI_API_KEY غير موجود في ملف .env"}), 500

    lang = request.form.get("lang", "ar").lower()
    if lang not in ("ar", "en"):
        lang = "ar"

    library_course = (request.form.get("library_course") or "").strip()
    kind_filter = (request.form.get("library_kind") or "all").strip().lower()
    selected_entries = request.form.getlist("library_materials")
    material_files = request.files.getlist("material_files")

    mf_items = [(mf.filename, mf.read()) for mf in material_files if mf and mf.filename]
    if library_course:
        mf_items.extend(_collect_course_study_files(library_course, selected_entries, kind_filter))

    if not mf_items:
        err = "Please select material files or upload slides/books first." if lang == "en" else "يرجى تحديد ملفات من المكتبة أو رفع سلايدات/كتاب أولاً."
        return jsonify({"error": err}), 400

    try:
        material_parts = []
        raw_material_pdfs = []
        with ThreadPoolExecutor(max_workers=2) as executor:
            for kind, fname, payload in executor.map(process_material_file, mf_items):
                if kind == "text":
                    material_parts.append(f"=== ملف: {fname} ===\n{payload}")
                elif kind == "pdf":
                    raw_material_pdfs.append((fname, payload))

        material_text = "\n\n".join(material_parts)[:25000]
        if not material_text.strip() and not raw_material_pdfs:
            err = "Could not extract text from the course material." if lang == "en" else "لم يتم استخراج نص من ملفات المادة."
            return jsonify({"error": err}), 400

        if lang == "en":
            prompt = (
                "Create a 6-question practice exam (3 MCQs + 3 problem-solving questions) strictly from this material. "
                "No Markdown (** or #) or LaTeX ($). Write questions first, then a separate Answers & Solutions section:\n\n"
                + (material_text if material_text.strip() else "Read the attached PDF files.")
            )
        else:
            prompt = (
                "أنشئ امتحاناً تجريبياً من 6 أسئلة (3 اختيار من متعدد + 3 أسئلة حل) بناءً على المادة التالية فقط. "
                "بدون Markdown (** أو #) أو LaTeX ($). اكتب الأسئلة أولاً ثم قسماً منفصلاً بعنوان (الإجابات والحلول التفصيلية):\n\n"
                + (material_text if material_text.strip() else "اقرأ ملفات الـ PDF المرفقة.")
            )

        contents = [prompt] + [
            types.Part.from_bytes(data=raw, mime_type="application/pdf")
            for _, raw in raw_material_pdfs[:2]
        ]

        resp = client.models.generate_content(
            model=MODEL_NAME,
            contents=contents,
            config=types.GenerateContentConfig(temperature=0.2, max_output_tokens=4096),
        )
        result_text = clean_output_text((resp.text or "").strip(), lang=lang)
        LAST_RESULT_TEXT = result_text
        return jsonify({"result": result_text})
    except Exception as e:
        return jsonify({"error": f"تعذر توليد الامتحان: {e}"}), 500


@app.route("/analyze", methods=["POST"])
def analyze():
    global LAST_RESULT_TEXT

    if not client:
        return jsonify({"error": "مفتاح GEMINI_API_KEY غير موجود في ملف .env"}), 500

    lang = request.form.get("lang", "ar").lower()
    if lang not in ("ar", "en"):
        lang = "ar"

    exam_file = request.files.get("exam_file")
    material_files = request.files.getlist("material_files")
    library_course = (request.form.get("library_course") or "").strip()
    library_exam = (request.form.get("library_exam") or "").strip()
    kind_filter = (request.form.get("library_kind") or "all").strip().lower()
    selected_entries = request.form.getlist("library_materials")

    if "::" in library_exam and not library_course:
        maybe_course, maybe_exam = library_exam.split("::", 1)
        library_course = sanitize_course_name(maybe_course)
        library_exam = maybe_exam.strip()

    exam_filename = ""
    exam_bytes = b""
    if exam_file and exam_file.filename:
        exam_filename = exam_file.filename
        exam_bytes = exam_file.read()
    elif library_course and library_exam:
        exam_path = _resolve_safe_rel_path(LIBRARY_DIR / library_course / "exams", library_exam)
        if exam_path and exam_path.is_file():
            exam_filename = exam_path.name
            exam_bytes = exam_path.read_bytes()

    if not exam_bytes:
        err = "Please upload the exam form / past paper." if lang == "en" else "يرجى رفع ملف الفورم / الامتحان السابق أو اختياره من المكتبة."
        return jsonify({"error": err}), 400

    mf_items = [(mf.filename, mf.read()) for mf in material_files if mf and mf.filename]
    if library_course:
        mf_items.extend(_collect_course_study_files(library_course, selected_entries, kind_filter))

    if not mf_items:
        err = "Please upload at least one course slide or textbook file." if lang == "en" else "يرجى رفع ملف واحد على الأقل من سلايدات أو كتاب المادة أو تحديده من المكتبة."
        return jsonify({"error": err}), 400

    try:
        exam_text = extract_text_from_bytes(exam_filename, exam_bytes)
        raw_exam_pdf = exam_bytes if not exam_text.strip() and exam_filename.lower().endswith(".pdf") else None

        if not exam_text.strip() and not raw_exam_pdf:
            err = "Could not extract text from the exam file." if lang == "en" else "لم يتم استخراج نص من ملف الفورم."
            return jsonify({"error": err}), 400

        material_parts = []
        raw_material_pdfs = []

        with ThreadPoolExecutor(max_workers=2) as executor:
            for kind, fname, payload in executor.map(process_material_file, mf_items):
                if kind == "text":
                    material_parts.append(f"=== ملف: {fname} ===\n{payload}")
                elif kind == "pdf":
                    raw_material_pdfs.append((fname, payload))

        material_text = "\n\n".join(material_parts)

        if not material_text.strip() and not raw_material_pdfs:
            err = "Could not extract text from the course material files." if lang == "en" else "لم يتم استخراج نص من ملفات المادة."
            return jsonify({"error": err}), 400

        if exam_text.strip() and material_text.strip() and not raw_material_pdfs:
            if not is_material_relevant(exam_text, material_text, min_overlap=3):
                if lang == "en":
                    msg = (
                        "Required Questions: None\n"
                        "Excluded Questions: All questions (The uploaded material does not match this exam form)"
                    )
                else:
                    msg = (
                        "الأسئلة المطلوبة: لا يوجد\n"
                        "الأسئلة غير المطلوبة: جميع الأسئلة (الملف المرفق لا يحتوي على سلايدات أو مادة هذا الفورم)"
                    )
                LAST_RESULT_TEXT = msg
                return jsonify({"result": msg})

        chunks = build_rag_chunks(material_text) if material_text.strip() else []
        relevant_context = (
            retrieve_relevant_context(exam_text, chunks, top_k=12)
            if chunks
            else "Course material files are attached as PDFs directly in the request. Read them completely."
        )

        exam_section = (
            exam_text
            if exam_text.strip()
            else "The exam form is attached as a PDF directly in the request. Read all its questions."
        )

        if lang == "en":
            sys_instruction = (
                "You are an expert academic exam analyst. Write strictly in clear, grammatically accurate English. "
                "Preserve exact mathematical terms, symbols, and page numbers from the provided material."
            )
            prompt = f"""
Compare all questions and parts of the exam form ONLY against the attached course material — never answer from memory if the material does not match!
Never duplicate any question, sub-part, or list item, and preserve the exact exam numbering.

Step 1 (Check Relevance):
If the attached file does not contain the material for this exam form, do not solve any question and output only:
Required Questions: None
Excluded Questions: All questions (The uploaded material does not match this exam form)

Step 2 (If Relevant):
Strictly follow this exact template in ENGLISH ONLY, with no introductions, conclusions, Markdown, or LaTeX symbols:

Required Questions: [SHORT list of question numbers/parts ONLY, no explanations. Example: 1 (a, c), 2 (b) or Form 1 (1, 2) | Form 2 (1, 3)]
Excluded Questions: [SHORT list of excluded/removed question numbers/parts ONLY, no explanations. MUST NOT be empty — write None if nothing is excluded]

(Show every single question and every sub-part separately with full details until the very last part:)

[If two forms: Form 1 - Question 1 - Part a, otherwise: Question 1 - Part a]
Question: [Clear and accurate statement of the question]
Answer: [Direct final answer matching the solution steps, or "Not required in the course material"]
Solution Steps: [Clear, concise step-by-step solution]
Rules & Source:
1) [Exact rule/concept/theorem name as written in the slides]: Page [actual page number]

=== Course Material Context ===
{relevant_context}

=== Exam Form / Past Paper ===
{exam_section}
"""
        else:
            sys_instruction = (
                "أنت خبير أكاديمي ومدقق لغوي عربي محترف. اكتب بلغة عربية فصحى سليمة 100% خالية من أي أخطاء إملائية أو مطبعية أو نحوية "
                "(مثال: اكتب الكلمات بدقة مثل 'الحدثان' و'ليسا متنافيين' و'ليسا مستقلين'). "
                "حافظ على المصطلحات الإنجليزية والرموز الرياضية وأرقام الصفحات حرفياً كما وردت في المادة."
            )
            prompt = f"""
قارن جميع أسئلة وأفرع الفورم بمادة المساق المرفقة فقط — ممنوع الحل من ذاكرتك إذا كانت المادة غير مطابقة!
ممنوع تكرار أي سؤال أو فرع أو عنصر في القوائم، والتزم بترقيم الفورم كما ورد حرفياً.

الخطوة 1 (تحقق من تطابق الملف):
إذا لم يحتوِ الملف المرفق على مادة هذا الفورم، لا تحل أي سؤال واكتب فقط:
الأسئلة المطلوبة: لا يوجد
الأسئلة غير المطلوبة: جميع الأسئلة (الملف المرفق لا يحتوي على سلايدات أو مادة هذا الفورم)

الخطوة 2 (إذا كانت المادة مطابقة):
التزم حرفياً بالقالب التالي بدون أي مقدمات أو خواتيم أو رموز Markdown أو LaTeX:

الأسئلة المطلوبة: [قائمة مختصرة جداً لأرقام الأسئلة والأفرع فقط بدون أي شرح أو فلسفة، مثال: السؤال 1 (a، c)، السؤال 2 (b) أو النموذج 1 (1، 2) | النموذج 2 (1، 3)]
الأسئلة غير المطلوبة: [قائمة مختصرة جداً لأرقام الأسئلة والأفرع المحذوفة فقط، واكتب "لا يوجد" إذا لم يُحذف شيء]

(اعرض كل سؤال وكل فرع بشكل مستقل ومفصل حتى آخر فرع:)

[إذا كان هناك نموذجان: النموذج 1 - السؤال 1 - فرع أ، وإلا: السؤال 1 - فرع أ]
ترجمة السؤال: [نص السؤال بوضوح ودقة]
الإجابة: [النتيجة النهائية المباشرة المطابقة لخطوات الحل، أو "غير مطلوب في مادة المساق"]
طريقة الحل: [خطوات حل واضحة ومختصرة]
القوانين المستخدمة ومصدرها:
1) [اسم القانون أو المفهوم كما ورد في السلايدات]: صفحة [رقم الصفحة الفعلي]

=== سياق مادة المساق ===
{relevant_context}

=== الفورم / الامتحان السابق ===
{exam_section}
"""

        contents = [prompt]
        if raw_exam_pdf:
            contents.append(types.Part.from_bytes(data=raw_exam_pdf, mime_type="application/pdf"))
        for _, fbytes in raw_material_pdfs[:2]:
            contents.append(types.Part.from_bytes(data=fbytes, mime_type="application/pdf"))

        response = client.models.generate_content(
            model=MODEL_NAME,
            contents=contents,
            config=types.GenerateContentConfig(
                system_instruction=sys_instruction,
                temperature=0.0,
                max_output_tokens=16384,
            ),
        )

        cleaned = clean_output_text(response.text or "", lang=lang)
        LAST_RESULT_TEXT = cleaned
        return jsonify({"result": cleaned})

    except Exception as e:
        msg = f"تعذر تحليل الفورم: {e}" if lang == "ar" else f"Failed to analyze exam: {e}"
        return jsonify({"error": msg}), 500


@app.route("/analyze-batch", methods=["POST"])
def analyze_batch():
    global LAST_RESULT_TEXT

    if not client:
        return jsonify({"error": "مفتاح GEMINI_API_KEY غير موجود في ملف .env"}), 500

    lang = request.form.get("lang", "ar").lower()
    if lang not in ("ar", "en"):
        lang = "ar"

    mode = (request.form.get("mode") or request.form.get("action") or "analyze").strip().lower()
    library_course = (request.form.get("library_course") or request.form.get("course") or "").strip()
    kind_filter = (request.form.get("library_kind") or request.form.get("kind") or "all").strip().lower()
    selected_entries = request.form.getlist("library_materials") or request.form.getlist("selected_materials")

    material_items = []
    for field in ("material_files", "book_files", "files"):
        material_items.extend(_extract_uploaded_items(request.files.getlist(field), allow_images=False))
    if library_course:
        material_items.extend(_collect_course_study_files(library_course, selected_entries, kind_filter))

    exam_items = []
    for field in ("exam_files", "exams", "exam_file", "exam"):
        exam_items.extend(_extract_uploaded_items(request.files.getlist(field), allow_images=True))

    library_exam = (request.form.get("library_exam") or "").strip()
    if not exam_items and library_course and library_exam:
        exam_path = _resolve_safe_rel_path(LIBRARY_DIR / library_course / "exams", library_exam)
        if exam_path and exam_path.is_file():
            exam_items.append((exam_path.name, exam_path.read_bytes()))

    exam_text_parts = []
    exam_images = []
    exam_pdfs = []
    for fname, raw in exam_items:
        txt = extract_text_from_bytes(fname, raw)
        if txt:
            exam_text_parts.append(f"=== نموذج: {fname} ===\n{txt}")
        elif Path(fname).suffix.lower() in IMAGE_EXTS:
            exam_images.append((fname, raw))
        elif fname.lower().endswith(".pdf"):
            exam_pdfs.append((fname, raw))

    exam_text = "\n\n".join(exam_text_parts)

    material_parts = []
    raw_material_pdfs = []
    if material_items:
        with ThreadPoolExecutor(max_workers=2) as executor:
            for kind, fname, payload in executor.map(process_material_file, material_items):
                if kind == "text":
                    material_parts.append(f"=== ملف: {fname} ===\n{payload}")
                elif kind == "pdf":
                    raw_material_pdfs.append((fname, payload))

    material_text = "\n\n".join(material_parts)
    chunks = build_rag_chunks(material_text) if material_text.strip() else []
    relevant_context = (
        retrieve_relevant_context(exam_text or material_text[:2500], chunks, top_k=10)
        if chunks
        else "Attach/read the provided PDF materials if present."
    )

    if mode in ("summarize", "summary"):
        if lang == "en":
            sys_instruction = "You are an expert academic tutor. Summarize clearly in English using ONLY the provided course material."
            prompt = f"Summarize the following course material clearly WITHOUT Markdown or LaTeX:\n\n{relevant_context[:25000]}"
        else:
            sys_instruction = "أنت خبير أكاديمي. لخّص المادة بلغة عربية فصحى سليمة مع الحفاظ على المصطلحات وأرقام الصفحات."
            prompt = f"لخّص مادة المساق التالية بوضوح دون Markdown أو LaTeX:\n\n{relevant_context[:25000]}"
    elif mode in ("rank", "evaluate"):
        if lang == "en":
            sys_instruction = "You are an expert academic evaluator. Rank the exam forms clearly."
            prompt = f"Evaluate and rank the following exam forms by difficulty, coverage, and clarity:\n\n{exam_text[:20000]}\n\nMaterial:\n{relevant_context[:12000]}"
        else:
            sys_instruction = "أنت مقوّم أكاديمي خبير. رتّب نماذج الامتحانات بدقة."
            prompt = f"قيّم ورتّب نماذج الامتحان التالية من حيث الصعوبة والشمولية والوضوح مع ذكر السبب:\n\n{exam_text[:20000]}\n\nالمادة:\n{relevant_context[:12000]}"
    else:
        if lang == "en":
            sys_instruction = "You are an expert academic exam analyst. Analyze all exam forms strictly against the provided course material."
            prompt = f"Analyze all exam forms and provide answers, steps, and sources without Markdown or LaTeX:\n\nMaterial:\n{relevant_context[:20000]}\n\nExams:\n{exam_text[:15000]}"
        else:
            sys_instruction = "أنت خبير أكاديمي. حلّل جميع نماذج الامتحان بالاعتماد على مادة المساق المرفقة فقط."
            prompt = f"حلّل جميع نماذج الامتحان وقدّم الإجابة الصحيحة وخطوات الحل والقوانين ومصدرها دون Markdown أو LaTeX:\n\nالمادة:\n{relevant_context[:20000]}\n\nالنماذج:\n{exam_text[:15000]}"

    contents = [prompt]
    for _, fbytes in exam_pdfs[:2]:
        contents.append(types.Part.from_bytes(data=fbytes, mime_type="application/pdf"))
    for _, fbytes in raw_material_pdfs[:2]:
        contents.append(types.Part.from_bytes(data=fbytes, mime_type="application/pdf"))
    for fname, raw in exam_images[:4]:
        mime = "image/jpeg" if fname.lower().endswith((".jpg", ".jpeg")) else "image/png"
        contents.append(types.Part.from_bytes(data=raw, mime_type=mime))

    try:
        response = client.models.generate_content(
            model=MODEL_NAME,
            contents=contents,
            config=types.GenerateContentConfig(
                system_instruction=sys_instruction,
                temperature=0.0,
                max_output_tokens=16384,
            ),
        )
        cleaned = clean_output_text(response.text or "", lang=lang)
        LAST_RESULT_TEXT = cleaned
        return jsonify({"result": cleaned})
    except Exception as e:
        msg = f"تعذر تحليل الفورم: {e}" if lang == "ar" else f"Failed to analyze batch: {e}"
        return jsonify({"error": msg}), 500


@app.route("/download/txt")
def download_txt():
    text = LAST_RESULT_TEXT or "لا توجد نتيجة محفوظة بعد."
    buf = io.BytesIO(text.encode("utf-8"))
    return send_file(buf, as_attachment=True, download_name="examsmate_result.txt", mimetype="text/plain; charset=utf-8")


@app.route("/download/docx")
def download_docx():
    text = LAST_RESULT_TEXT or "لا توجد نتيجة محفوظة بعد."
    doc = Document()
    for block in text.split("\n\n"):
        if block.strip():
            doc.add_paragraph(block.strip())
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name="examsmate_result.docx",
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/download/pdf")
def download_pdf():
    text = LAST_RESULT_TEXT or "لا توجد نتيجة محفوظة بعد."
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=12)

    font_path = resolve_arabic_font_path()
    if font_path:
        pdf.add_font("ArabicFont", "", str(font_path), uni=True)
        pdf.set_font("ArabicFont", "", 12)
        for line in text.splitlines():
            pdf.multi_cell(0, 8, fix_arabic_pdf(line) if line.strip() else " ")
    else:
        pdf.set_font("Helvetica", "", 11)
        safe_ascii = text.encode("latin-1", errors="replace").decode("latin-1")
        pdf.multi_cell(0, 7, safe_ascii)

    raw_pdf = pdf.output(dest="S")
    raw_bytes = raw_pdf.encode("latin-1") if isinstance(raw_pdf, str) else bytes(raw_pdf)
    return send_file(io.BytesIO(raw_bytes), as_attachment=True, download_name="examsmate_result.pdf", mimetype="application/pdf")


if __name__ == "__main__":
    app.run(debug=False, host="0.0.0.0", port=int(os.getenv("PORT", "5000")))
