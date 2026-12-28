import io
import json
import os
import re
import time
from dotenv import load_dotenv
from google import genai
from google.genai import types

load_dotenv(override=True)

INLINE_LIMIT = 15 * 1024 * 1024  # 15 MB

CLEAN_FORMAT_RULES = """
التزم بهذه القواعد بصرامة في كل إجابة:
- ادخل في الإجابة فوراً بدون أي مقدمات ترحيبية (مثل "أهلاً بك") أو خواتيم.
- لا تستخدم رموز Markdown نهائياً: ممنوع ### أو ** أو * أو --- أو ```.
- لا تستخدم رموز LaTeX نهائياً: ممنوع $ أو \\text{} أو \\cup أو \\neq أو \\times أو \\implies.
- اكتب المعادلات الرياضية برموز بسيطة ومقروءة مباشرة، مثل: P(A1 ∪ A2) و P(A1 ∩ A2) و ≠ و × و =.
- اكتب كل سؤال أو نقطة في سطر جديد واضح ومنظم، باختصار شديد وبدون حشو أو تكرار.
- التزم بلغة واحدة واضحة في كل جملة (العربي للعناوين والشرح، والإنجليزي للمعادلات أو نص السؤال فقط).
"""

SYSTEM_INSTRUCTION = f"""
أنت نظام تحليل امتحانات ضمن منصة ExamsMate.
التزم حرفياً بالقالب التالي، ولا تكتب أي مقدمات أو خواتيم أو كلام زيادة خارج القالب:

الأسئلة المطلوبة: [اكتب أرقام الأسئلة فقط، مثلاً: 1، 2، 3]
الأسئلة غير المطلوبة: [اكتب أرقام الأسئلة أو كلمة "لا يوجد"]

(لكل سؤال مطلوب كرّر هذا القالب بالضبط:)

السؤال [الرقم]
ترجمة السؤال: [ترجمة دقيقة ومختصرة للسؤال بالعربي]
الإجابة: [الجواب النهائي المباشر فقط]
طريقة الحل: [خطوات الحل المختصرة والواضحة]
القوانين المستخدمة ومصدرها:
1) [اسم القانون]: صفحة [رقم الصفحة من السلايدات أو الكتاب]

{CLEAN_FORMAT_RULES}
"""


def clean_output_text(text: str) -> str:
    if not text:
        return ""
    text = text.replace(r"\cup", "∪").replace(r"\cap", "∩")
    text = text.replace(r"\neq", "≠").replace(r"\times", "×")
    text = text.replace(r"\implies", "⇒").replace(r"\leq", "≤").replace(r"\geq", "≥")
    text = re.sub(r"\\text\{\s*(.*?)\s*\}", r"\1", text)
    text = re.sub(r"\\frac\{([^}]+)\}\{([^}]+)\}", r"(\1 / \2)", text)
    text = re.sub(r"\\mid", "|", text)
    text = text.replace("$", "")
    text = re.sub(r"^#{1,6}\s*", "", text, flags=re.MULTILINE)
    text = re.sub(r"^-{3,}\s*$", "", text, flags=re.MULTILINE)
    text = text.replace("**", "").replace("`", "")
    text = re.sub(r"^\s*\*\s+", "• ", text, flags=re.MULTILINE)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def get_client():
    api_key = (os.getenv("GEMINI_API_KEY") or "").strip()
    if not api_key:
        raise ValueError("مفتاح GEMINI_API_KEY غير موجود في ملف .env")
    return genai.Client(api_key=api_key)


def _to_contents(client, parts, uploaded):
    contents = []
    for part in parts:
        if isinstance(part, str):
            contents.append(part)
            continue

        data, mime = part
        if len(data) <= INLINE_LIMIT:
            contents.append(types.Part.from_bytes(data=data, mime_type=mime))
            continue

        handle = client.files.upload(file=io.BytesIO(data), config={"mime_type": mime})
        uploaded.append(handle.name)
        for _ in range(60):
            if not handle.state or handle.state.name != "PROCESSING":
                break
            time.sleep(2)
            handle = client.files.get(name=handle.name)
        contents.append(types.Part.from_uri(file_uri=handle.uri, mime_type=mime))
    return contents


def _cleanup_uploaded(client, uploaded):
    for name in uploaded:
        try:
            client.files.delete(name=name)
        except Exception:
            pass


def _ask(client, contents, instruction, schema):
    models = [
        "gemini-3.5-flash-lite",
    ]
    full_instruction = f"{instruction}\n\n{CLEAN_FORMAT_RULES}"
    config = types.GenerateContentConfig(
        system_instruction=full_instruction,
        response_mime_type="application/json",
        response_json_schema=schema,
        max_output_tokens=65536,
    )
    last = None
    for model in models:
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=model, contents=contents, config=config
                )
                return json.loads(response.text or ""), model
            except Exception as exc:
                last = exc
                time.sleep(1.5)
    raise last


def analyze_exam(form_parts, material_parts, schema=None, instruction=SYSTEM_INSTRUCTION):
    """دالة مساعدة تستدعي Gemini API وترجع النتيجة مع تنظيف الملفات المؤقتة."""
    client = get_client()
    uploaded = []
    try:
        contents = []
        contents.append("ملف الفورم / الامتحان السابق:")
        contents.extend(_to_contents(client, form_parts, uploaded))
        contents.append("مادة المساق المرفقة (سلايدات أو كتاب):")
        contents.extend(_to_contents(client, material_parts, uploaded))

        return _ask(client, contents, instruction, schema)
    finally:
        _cleanup_uploaded(client, uploaded)