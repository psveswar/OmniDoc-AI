import io
import re
import csv
import json
import urllib.request
import urllib.error
from collections import Counter
from datetime import datetime
from html import escape

import streamlit as st
from pypdf import PdfReader
from docx import Document
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet

st.set_page_config(page_title="OmniDoc AI", page_icon="📑", layout="wide")

STOPWORDS = {
    "the", "and", "is", "in", "it", "of", "to", "for", "with", "on", "that",
    "this", "by", "an", "be", "as", "at", "from", "are", "was", "were", "or",
    "will", "would", "can", "has", "have", "had", "which", "its", "their",
    "about", "into", "more"
}

def extract_text(uploaded_file):
    name = uploaded_file.name.lower()
    data = uploaded_file.getvalue()
    if name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(data))
        pages = [page.extract_text() or "" for page in reader.pages]
        text = "\n".join(pages)
        if not text.strip():
            raise ValueError("No selectable text found. This may be a scanned PDF; OCR is not included.")
        return text
    if name.endswith(".docx"):
        doc = Document(io.BytesIO(data))
        return "\n".join(p.text for p in doc.paragraphs if p.text)
    if name.endswith(".txt"):
        return data.decode("utf-8", errors="ignore")
    raise ValueError("Supported formats: PDF, DOCX and TXT.")

def summarize(document_text, count=4):
    sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+", document_text) if len(s.strip()) > 20]
    if not sentences:
        return "Document text is too brief to generate a summary."
    words = re.findall(r"\b[a-zA-Z]{3,}\b", document_text.lower())
    freq = Counter(w for w in words if w not in STOPWORDS)
    ranked = []
    for sentence in sentences:
        sw = re.findall(r"\b[a-zA-Z]{3,}\b", sentence.lower())
        score = sum(freq.get(w, 0) for w in sw) / (len(sw) + 1)
        ranked.append((score, sentence))
    top = sorted(ranked, key=lambda x: x[0], reverse=True)[:count]
    top.sort(key=lambda x: document_text.find(x[1]))
    return "\n\n".join("• " + item[1] for item in top)

def extract_entities(document_text):
    emails = list(dict.fromkeys(re.findall(r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+", document_text)))
    dates = list(dict.fromkeys(re.findall(
        r"\b(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]* \d{1,2},? \d{4})\b",
        document_text, re.IGNORECASE)))
    money = list(dict.fromkeys(re.findall(r"(?:₹|\$|€|INR|USD)\s?\d+(?:,\d+)*(?:\.\d+)?", document_text)))
    words = re.findall(r"\b[a-zA-Z]{4,}\b", document_text.lower())
    terms = [w.capitalize() for w, _ in Counter(w for w in words if w not in STOPWORDS).most_common(10)]
    return {"Emails": emails[:10], "Dates": dates[:10], "Monetary values": money[:10], "Key terms": terms}

def answer_question(question, document_text, api_key=""):
    if api_key.strip():
        endpoint = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=" + api_key.strip()
        prompt = (
            "You are OmniDoc AI, a careful document research assistant. Answer using the supplied document. "
            "If the document does not contain the answer, say so clearly.\n\n"
            "DOCUMENT TEXT:\n" + document_text[:9000] + "\n\nQUESTION:\n" + question
        )
        payload = {"contents": [{"role": "user", "parts": [{"text": prompt}]}],
                   "generationConfig": {"temperature": 0.3, "maxOutputTokens": 1500}}
        req = urllib.request.Request(endpoint, data=json.dumps(payload).encode("utf-8"),
                                     headers={"Content-Type": "application/json"}, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=30) as response:
                result = json.loads(response.read().decode("utf-8"))
            return result["candidates"][0]["content"]["parts"][0]["text"], "Gemini AI"
        except Exception as exc:
            st.warning(f"Gemini request failed; using document keyword matching instead. ({exc})")

    query_words = {w for w in re.findall(r"\b[a-zA-Z]{3,}\b", question.lower()) if w not in STOPWORDS}
    ranked = []
    for sentence in re.split(r"(?<=[.!?])\s+", document_text):
        sentence = sentence.strip()
        if len(sentence) < 15:
            continue
        sentence_words = set(re.findall(r"\b[a-zA-Z]{3,}\b", sentence.lower()))
        overlap = len(query_words & sentence_words)
        if overlap:
            ranked.append((overlap, sentence))
    ranked.sort(key=lambda x: x[0], reverse=True)
    if ranked:
        return "\n\n".join(f"> {s}" for _, s in ranked[:3]), "Offline NLP"
    return ("No direct matching passage was found. Try using keywords from the document, "
            "or add a Gemini API key in the sidebar for AI-generated answers."), "Offline NLP"

def make_pdf_report(filename, document_text):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter)
    styles = getSampleStyleSheet()
    story = [
        Paragraph("OmniDoc AI - Document Analysis Report", styles["Title"]),
        Paragraph(f"File: {escape(filename)} | Generated: {datetime.now():%d-%b-%Y %H:%M}", styles["Normal"]),
        Spacer(1, 14),
        Paragraph("Executive Summary", styles["Heading2"]),
        Paragraph(escape(summarize(document_text)).replace("\n\n", "<br/><br/>").replace("•", "&#8226;"), styles["BodyText"]),
        Spacer(1, 14),
        Paragraph("Extracted Entities and Insights", styles["Heading2"]),
    ]
    entities = extract_entities(document_text)
    rows = [["Category", "Detected values"]]
    rows += [[k, ", ".join(v) if v else "None detected"] for k, v in entities.items()]
    table = Table(rows, colWidths=[130, 370])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4f46e5")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e1")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    story.append(table)
    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()

if "history" not in st.session_state:
    st.session_state.history = []
if "document_text" not in st.session_state:
    st.session_state.document_text = ""
if "document_name" not in st.session_state:
    st.session_state.document_name = ""

st.markdown("""
<style>
.block-container {padding-top: 2rem; max-width: 1200px;}
.hero {padding: 1.4rem 1.6rem; border-radius: 16px; background: linear-gradient(120deg,#111827,#3730a3); color: white;}
.hero h1 {color:white; margin-bottom:.2rem;}
.small-muted {color:#64748b;}
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="hero"><h1>📑 OmniDoc AI</h1><p>Intelligent Document Analysis & PDF Q&A Workstation</p></div>', unsafe_allow_html=True)
st.write("Upload a PDF, Word document, or text file to summarize it, inspect key details, and ask questions.")

with st.sidebar:
    st.header("⚙️ AI Settings")
    api_key = st.text_input("Gemini API key (optional)", type="password",
                            help="Used only for this session. Do not paste your key into public source code.")
    st.caption("Without a key, OmniDoc AI uses its built-in offline keyword-matching engine.")
    st.divider()
    st.caption("Supported files: PDF, DOCX, TXT")

uploaded = st.file_uploader("Choose a document", type=["pdf", "docx", "txt"])
if uploaded is not None:
    if st.button("Analyze document", type="primary"):
        try:
            extracted = extract_text(uploaded)
            st.session_state.document_text = extracted
            st.session_state.document_name = uploaded.name
            st.session_state.history = []
            st.success(f"Loaded {uploaded.name} — {len(extracted):,} characters.")
        except Exception as exc:
            st.error(f"Could not read this file: {exc}")

doc_text = st.session_state.document_text
if doc_text:
    words = re.findall(r"\b[a-zA-Z]{2,}\b", doc_text)
    unique_words = len(set(w.lower() for w in words))
    sentences = [s for s in re.split(r"(?<=[.!?])\s+", doc_text) if len(s.strip()) > 5]
    st.caption(f"Current document: **{st.session_state.document_name}**")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total words", f"{len(words):,}")
    c2.metric("Unique words", f"{unique_words:,}")
    c3.metric("Sentences", f"{len(sentences):,}")
    c4.metric("Characters", f"{len(doc_text):,}")

    tabs = st.tabs(["💬 Document Q&A", "📝 Executive Summary", "📌 Key Entities", "📄 Reader & Search", "📊 Analytics", "📜 History & Export"])
    with tabs[0]:
        st.subheader("Ask questions about your document")
        question = st.text_input("Your question", placeholder="What are the main points in this document?")
        if st.button("Ask OmniDoc AI", type="primary", disabled=not question.strip()):
            with st.spinner("Analyzing your document..."):
                answer, mode = answer_question(question, doc_text, api_key)
            st.session_state.history.append({"question": question, "answer": answer, "mode": mode,
                                              "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
            st.markdown(answer)
            st.caption(f"Answer source: {mode}")
        if st.session_state.history:
            st.markdown("#### Recent answers")
            for item in reversed(st.session_state.history[-5:]):
                with st.expander(item["question"]):
                    st.markdown(item["answer"])
                    st.caption(f'{item["mode"]} · {item["time"]}')
    with tabs[1]:
        st.subheader("Automatic executive summary")
        st.markdown(summarize(doc_text))
        st.info("This is an extractive summary: it selects important sentences from the uploaded text.")
    with tabs[2]:
        st.subheader("Extracted dates, contacts, values and topics")
        entities = extract_entities(doc_text)
        for label, values in entities.items():
            st.markdown(f"**{label}**")
            st.write(", ".join(values) if values else "None detected")
    with tabs[3]:
        st.subheader("Document reader")
        search_term = st.text_input("Find text in this document")
        if search_term:
            matches = [m.start() for m in re.finditer(re.escape(search_term), doc_text, re.IGNORECASE)]
            st.write(f"Found **{len(matches)}** match(es).")
            if matches:
                pos = matches[0]
                st.text_area("First matching passage", doc_text[max(0, pos-350):pos+650], height=160)
        with st.expander("Show extracted document text"):
            st.text_area("Extracted text", doc_text, height=400)
    with tabs[4]:
        st.subheader("Vocabulary analytics")
        meaningful = [w.lower() for w in words if w.lower() not in STOPWORDS and len(w) > 3]
        common = Counter(meaningful).most_common(10)
        if common:
            st.bar_chart({"Occurrences": {word: count for word, count in common}})
            st.write("Top terms:", ", ".join(word for word, _ in common))
        else:
            st.info("Not enough text for a word-frequency chart.")
    with tabs[5]:
        st.subheader("Q&A audit history")
        if st.session_state.history:
            st.dataframe(st.session_state.history, use_container_width=True)
            csv_buffer = io.StringIO()
            writer = csv.DictWriter(csv_buffer, fieldnames=["question", "answer", "mode", "time"])
            writer.writeheader()
            writer.writerows(st.session_state.history)
            st.download_button("Download Q&A history (CSV)", csv_buffer.getvalue(),
                               file_name="omnidoc_qa_history.csv", mime="text/csv")
        else:
            st.info("Questions you ask in this session will appear here.")
        st.download_button("Download analysis report (PDF)", make_pdf_report(st.session_state.document_name, doc_text),
                           file_name="OmniDoc_AI_Report.pdf", mime="application/pdf")
else:
    st.info("Upload a document and click **Analyze document** to get started.")
