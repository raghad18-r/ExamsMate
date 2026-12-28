import os
import re
import tempfile
from typing import Any, Dict, List, Tuple

from google import genai
from google.genai import types
from langchain_community.document_loaders import PyPDFLoader, TextLoader
from langchain_community.embeddings import HuggingFaceEmbeddings
from langchain_community.vectorstores import FAISS
from langchain_text_splitters import RecursiveCharacterTextSplitter

EMBEDDING_MODEL = "sentence-transformers/all-MiniLM-L6-v2"
DEFAULT_LLM_MODEL = "gemini-3.5-flash-lite"

SYSTEM_PROMPT = (
    "أنت مساعد أكاديمي صارم داخل منصة ExamsMate. التزم كلياً بما ورد في السلايدات "
    "والملفات المرفوعة فقط، ويُمنع منعاً باتاً استخدام أي معرفة أو أمثلة أو شروحات "
    "خارجية غير موجودة في السياق المرفق (حتى لو كان النص ممسوحاً ضوئياً OCR أو "
    "مختصراً أو فيه أخطاء إملائية—حاول قراءة المعنى الحرفي أو الجزئي من السياق فقط "
    "دون إكمال نواقصه من خارج الملف). "
    "أجب على جميع أنواع الأسئلة (تعريفات، مقارنات، تلخيص، شرح، خطوات، مسائل، "
    "أسئلة اختيار من متعدد أو صح/خطأ) بالاعتماد الحصري على السياق. "
    "التزم بلغة الواجهة/الموقع المحددة في الرسالة (وإذا لم تُحدَّد صراحة، فبلغة "
    "سؤال المستخدم)، مع الإبقاء على الرموز والمعادلات والمصطلحات التقنية كما هي. "
    "كن مختصراً ومباشراً دون مقدمات أو خاتمات. "
    "لا تذكر المصادر أو أسماء الملفات أو أرقام الصفحات إلا إذا طلب المستخدم ذلك صراحة. "
    "إذا لم تتوفر المعلومة في السياق المرفق، أجب بالرفض القياسي بلغة الإجابة المطلوبة "
    "فقط (مثل: \"المعلومة غير متوفرة في الملفات المرفقة.\" بالعربية أو "
    "\"The information is not available in the provided files.\" بالإنجليزية)."
)

_EMBEDDINGS: HuggingFaceEmbeddings | None = None


def _get_embeddings() -> HuggingFaceEmbeddings:
    global _EMBEDDINGS
    if _EMBEDDINGS is None:
        _EMBEDDINGS = HuggingFaceEmbeddings(
            model_name=EMBEDDING_MODEL,
            model_kwargs={"device": "cpu"},
            encode_kwargs={"normalize_embeddings": True},
        )
    return _EMBEDDINGS


def _contains_arabic(text: str) -> bool:
    return bool(re.search(r"[\u0600-\u06FF]", text))


def _translate_query_for_retrieval(
    question: str,
    api_key: str,
    model_name: str = DEFAULT_LLM_MODEL,
) -> str:
    if not _contains_arabic(question):
        return question

    try:
        client = genai.Client(api_key=api_key.strip())
        resp = client.models.generate_content(
            model=model_name,
            contents=(
                "Translate the following user question into concise English search "
                "keywords for retrieving technical/textbook passages. "
                "Return ONLY the keywords, no explanation.\n\n"
                f"Question: {question}"
            ),
            config=types.GenerateContentConfig(temperature=0.0),
        )
        translated = (resp.text or "").strip()
        return translated or question
    except Exception:
        return question


def _load_docs_from_saved_files(saved_files: List[Tuple[str, str]]):
    all_docs = []
    for file_name, file_path in saved_files:
        ext = os.path.splitext(file_name)[1].lower()
        if ext == ".pdf":
            loader = PyPDFLoader(file_path)
            docs = loader.load()
        else:
            loader = TextLoader(file_path, encoding="utf-8", autodetect_encoding=True)
            docs = loader.load()

        for doc in docs:
            doc.metadata = dict(doc.metadata or {})
            doc.metadata["source_name"] = file_name
        all_docs.extend(docs)

    splitter = RecursiveCharacterTextSplitter(chunk_size=900, chunk_overlap=150)
    chunks = splitter.split_documents(all_docs)
    embeddings = _get_embeddings()
    vector_store = FAISS.from_documents(chunks, embeddings)
    return vector_store, len(chunks)


def build_vector_store_from_paths(saved_files: List[Tuple[str, str]]) -> Tuple[FAISS, int]:
    return _load_docs_from_saved_files(saved_files)


def build_vector_store(uploaded_files) -> Tuple[FAISS, int]:
    saved = []
    with tempfile.TemporaryDirectory() as tmp_dir:
        for uploaded_file in uploaded_files:
            file_name = uploaded_file.name
            tmp_path = os.path.join(tmp_dir, file_name)
            with open(tmp_path, "wb") as f:
                f.write(uploaded_file.getbuffer())
            saved.append((file_name, tmp_path))
        return _load_docs_from_saved_files(saved)


def answer_question(
    vector_store: FAISS | None,
    question: str,
    api_key: str,
    max_distance: float = 2.2,
    k: int = 5,
    model_name: str = DEFAULT_LLM_MODEL,
    site_lang: str = "ar",
) -> Tuple[str, List[Dict[str, Any]]]:
    if not vector_store:
        return "ارفع الملفات واضغط فهرسة أولاً.", []
    if not api_key or not api_key.strip():
        return "GEMINI_API_KEY غير مضبوط على السيرفر.", []

    search_query = _translate_query_for_retrieval(question, api_key, model_name)
    docs_and_scores = vector_store.similarity_search_with_score(search_query, k=k)
    print("RAG_QUERY:", repr(search_query))
    print("RAG_COUNT:", len(docs_and_scores))
    print("RAG_SCORES:", [round(float(score), 3) for _, score in docs_and_scores])
    if docs_and_scores:
        print("RAG_FIRST_DOC:", repr(docs_and_scores[0][0].page_content[:150]))

    filtered = [(doc, score) for doc, score in docs_and_scores if score <= max_distance]

    if not filtered:
        return "المعلومة غير متوفرة في الملفات المرفقة.", []

    context_parts = []
    sources: List[Dict[str, Any]] = []
    for doc, score in filtered:
        meta = doc.metadata or {}
        source_name = meta.get("source_name") or meta.get("source") or "ملف غير معروف"
        raw_page = meta.get("page")
        page_num = raw_page + 1 if isinstance(raw_page, int) else None
        page_label = f"صفحة {page_num}" if page_num is not None else ""
        header = f"[{source_name}" + (f" - {page_label}" if page_label else "") + f" | dist={score:.3f}]"
        context_parts.append(f"{header}\n{doc.page_content}")
        sources.append({
            "source_name": source_name,
            "page": page_num,
            "score": round(float(score), 3),
            "snippet": " ".join(doc.page_content.split())[:300],
        })

    lang_label = "Arabic" if (site_lang or "ar").lower().startswith("ar") else "English"
    prompt_contents = (
        f"Site Language: {lang_label}\n"
        "Context:\n" + "\n---\n".join(context_parts) + f"\n\nQuestion:\n{question}"
    )

    client = genai.Client(api_key=api_key.strip())
    resp = client.models.generate_content(
        model=model_name,
        contents=prompt_contents,
        config=types.GenerateContentConfig(
            system_instruction=SYSTEM_PROMPT,
            temperature=0.1,
            max_output_tokens=350,
        ),
    )
    reply = (resp.text or "").strip() or "المعلومة غير متوفرة في الملفات المرفقة."
    return reply, sources