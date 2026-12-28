"use strict";
const T = {
  ar: { headline:"ادرس من نماذج صحيحة", sub:"ارفع النموذج ومادة المقرر: نحدد المطلوب والمحذوف، ونحل الأسئلة، ونجهز لك نسخة معدلة.",
    demo:"وضع تجريبي: لا يوجد مفتاح API، فالنتيجة المعروضة مثال ثابت ولا تُقرأ ملفاتك.",
    exam:"نموذج الامتحان", examHint:"PDF أو صورة أو Word أو PowerPoint أو نص", material:"مادة المقرر", materialHint:"السلايدات أو الكتاب (الفصول المطلوبة)",
    explLang:"لغة الشرح: ", auto:"حسب لغة السؤال", double:"تدقيق ثانٍ للإجابات", go:"حلّل النموذج",
    privacy:"تُرسل ملفاتك إلى Google Gemini لتحليلها. لا ترفع معلومات شخصية.",
    working:"جاري التحليل… قد يستغرق عدة دقائق", done:"راجع النتائج وعدّلها قبل التحميل", needFiles:"ارفع نموذج الامتحان ومادة المقرر",
    network:"تعذّر الاتصال بالخادم", download:"تحميل النموذج المعدل", withExpl:"مع الشرح والمرجع",
    required:"مطلوب", removed:"محذوف", uncertain:"غير مؤكد", answer:"الإجابة (يمكنك تعديلها)", wrong:"الحل الأصلي كان خطأ: ",
    low:"راجع هذه الإجابة", total:"الأسئلة", fixedCount:"إجابات صُححت", notChecked:"لم يتم التدقيق الثاني", explanation:"الشرح: ", reference:"المرجع: " },
  en: { headline:"Study from exams you can trust", sub:"Upload an exam form and the course material: see what is required or removed, get solutions, and download a clean copy.",
    demo:"Demo mode: no API key, so the result is a fixed sample and your files are not read.",
    exam:"Exam form", examHint:"PDF, image, Word, PowerPoint or text", material:"Course material", materialHint:"Slides or book (required chapters)",
    explLang:"Explanation language: ", auto:"Same as question", double:"Double-check answers", go:"Analyse exam",
    privacy:"Your files are sent to Google Gemini for analysis. Don't upload personal data.",
    working:"Analysing… this can take a few minutes", done:"Review and edit before downloading", needFiles:"Upload the exam form and the course material",
    network:"Could not reach the server", download:"Download revised exam", withExpl:"Include explanations and references",
    required:"Required", removed:"Removed", uncertain:"Uncertain", answer:"Answer (editable)", wrong:"Original answer was wrong: ",
    low:"Double-check this answer", total:"Questions", fixedCount:"Answers corrected", notChecked:"Second check did not run", explanation:"Explanation: ", reference:"Reference: " }
};
const $ = s => document.querySelector(s);
let lang = "ar", exam = null, status = null;

function el(tag, className, text) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;  // never innerHTML: content comes from files
  return node;
}
// message is a key of T, or an object {ar, en}
function setStatus(message, isError) {
  status = message;
  const box = $("#status");
  box.textContent = !message ? "" : typeof message === "string" ? T[lang][message] : message[lang];
  box.classList.toggle("error", !!isError);
}
function setLanguage(value) {
  lang = value;
  document.documentElement.lang = lang;
  document.documentElement.dir = lang === "ar" ? "rtl" : "ltr";
  $("#lang").textContent = lang === "ar" ? "English" : "العربية";
  document.querySelectorAll("[data-t]").forEach(n => n.textContent = T[lang][n.dataset.t]);
  setStatus(status, $("#status").classList.contains("error"));
  if (exam) render();
}
// label in the content's language, so punctuation stays in place
const labelled = (key, text) => T[/^[^A-Za-z\u0590-\u08FF]*[\u0590-\u08FF]/.test(text) ? "ar" : "en"][key] + text;
function renderSummary() {
  const t = T[lang], qs = exam.questions, box = $("#summary");
  box.replaceChildren();
  const count = s => qs.filter(q => q.status === s).length;
  [[t.total, qs.length], [t.required, count("required")], [t.removed, count("removed")],
   [t.uncertain, count("uncertain")], [t.fixedCount, qs.filter(q => q.was_wrong).length]]
    .forEach(([k, v]) => box.append(el("span", "", `${k}: ${v}`)));
  if (!exam.checked && !exam.demo) box.append(el("span", "warn", t.notChecked));
}
function render() {
  const t = T[lang];
  renderSummary();
  $("#questions").replaceChildren(...exam.questions.map(q => {
    const card = el("article", "q " + q.status);
    const select = el("select");
    ["required", "uncertain", "removed"].forEach(s => select.add(new Option(t[s], s)));
    select.value = q.status;
    select.onchange = () => { q.status = select.value; card.className = "q " + q.status; renderSummary(); };
    card.append(select);
    if (q.context) card.append(el("div", "context", q.context));
    card.append(el("div", "qtext", `${q.number}. ${q.question}`));
    (q.options || []).forEach(o => card.append(el("div", "opt", o)));
    if (q.reason) card.append(el("div", "info warn", q.reason));
    if (q.was_wrong) card.append(el("div", "info fixed", t.wrong + q.original_answer));
    const label = el("label", "", t.answer), area = el("textarea");
    area.dir = "auto"; area.rows = 2; area.value = q.answer;
    area.oninput = () => q.answer = area.value;
    label.append(area); card.append(label);
    if (q.confidence === "low") card.append(el("div", "info warn", `⚠ ${t.low} ${q.check_note || ""}`));
    if (q.explanation) card.append(el("div", "info", labelled("explanation", q.explanation)));
    if (q.reference) card.append(el("div", "info", labelled("reference", q.reference)));
    return card;
  }));
  $("#results").hidden = false;
}
async function errorFrom(response) {
  try { return (await response.json()).error || "network"; } catch { return "network"; }
}

$("#lang").onclick = () => setLanguage(lang === "ar" ? "en" : "ar");

document.querySelectorAll(".drop").forEach(zone => {
  const input = zone.querySelector("input"), list = zone.querySelector(".files");
  input.onchange = () => list.textContent = [...input.files].map(f => f.name).join("، ");
  zone.ondragover = e => { e.preventDefault(); zone.classList.add("over"); };
  zone.ondragleave = () => zone.classList.remove("over");
  zone.ondrop = e => { e.preventDefault(); zone.classList.remove("over"); input.files = e.dataTransfer.files; input.onchange(); };
});

$("#form").onsubmit = async event => {
  event.preventDefault();
  const form = event.target;
  const missing = [...form.querySelectorAll("input[type=file]")].some(i => !i.files.length);
  if (document.body.dataset.demo === "0" && missing) return setStatus("needFiles", true);
  const body = new FormData(form);
  $("#go").disabled = true; $("#results").hidden = true; exam = null;
  setStatus("working");
  try {
    const response = await fetch("/api/analyse", { method: "POST", body });
    if (!response.ok) return setStatus(await errorFrom(response), true);
    exam = await response.json();
    render(); setStatus("done");
  } catch { setStatus("network", true); }
  finally { $("#go").disabled = false; }
};

document.querySelectorAll("[data-fmt]").forEach(button => button.onclick = async () => {
  button.disabled = true;
  try {
    const response = await fetch("/api/export/" + button.dataset.fmt, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ exam, lang, explanations: $("#explanations").checked })
    });
    if (!response.ok) return setStatus(await errorFrom(response), true);
    const link = el("a");
    link.href = URL.createObjectURL(await response.blob());
    link.download = "ExamsMate." + button.dataset.fmt;
    document.body.append(link); link.click(); link.remove();
    setTimeout(() => URL.revokeObjectURL(link.href), 10000);
  } catch { setStatus("network", true); }
  finally { button.disabled = false; }
});

setLanguage("ar");
