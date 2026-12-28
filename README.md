# ExamsMate

## التشغيل (Python 3.10+)
    python -m venv .venv
    .venv\Scripts\activate          # Windows  (Mac/Linux: source .venv/bin/activate)
    pip install -r requirements.txt
    copy .env.example .env          # Mac/Linux: cp .env.example .env
ضع مفتاح Gemini في ملف `.env` (مجاني: https://aistudio.google.com/apikey) ثم:

    python app.py

وافتح http://127.0.0.1:5000

- بدون مفتاح: يعمل وضع تجريبي ببيانات ثابتة.
- لا ترفع ملف `.env` على GitHub أو Drive.
- الملفات المدعومة: PDF, PNG, JPG, WEBP, HEIC, DOCX, PPTX, TXT, MD, CSV (ملفات DOC و PPT القديمة تُحفظ PDF أولاً).
- الحد الأقصى 50MB لكل طلب. للكتاب الكبير ارفع الفصول المطلوبة فقط.

## الإفصاح (قانون 6 في الهاكاثون)
- AI: Google Gemini API (التحليل والحل)، و Claude (المساعدة في كتابة الكود).
- مكتبات: Flask, fpdf2, uharfbuzz, python-docx, python-pptx, google-genai, python-dotenv.
- خطوط: Amiri (SIL OFL، الملف fonts/OFL.txt) و DejaVu Sans.
