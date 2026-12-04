import os
import sys
import re
import csv
import json
import sqlite3
import hashlib
import threading
import urllib.request
import urllib.error
from datetime import datetime
from collections import Counter
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext

# Graceful imports for document parsing
try:
    from pypdf import PdfReader
    HAS_PYPDF = True
except ImportError:
    try:
        from PyPDF2 import PdfReader
        HAS_PYPDF = True
    except ImportError:
        HAS_PYPDF = False

try:
    import docx
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import matplotlib
    matplotlib.use("TkAgg")
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    from matplotlib.figure import Figure
    HAS_MATPLOTLIB = True
except ImportError:
    HAS_MATPLOTLIB = False

try:
    from reportlab.lib.pagesizes import letter
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False


class ThemeStyles:
    """Modern enterprise design system tokens for high-contrast, polished UI."""
    BG_DARK = "#0f172a"        # Slate 900
    SIDEBAR_BG = "#1e293b"     # Slate 800
    SIDEBAR_ACTIVE = "#334155" # Slate 700
    BG_LIGHT = "#f8fafc"       # Slate 50
    CARD_BG = "#ffffff"        # Pure white
    PRIMARY = "#4f46e5"        # Indigo 600
    PRIMARY_HOVER = "#4338ca"  # Indigo 700
    SUCCESS = "#059669"        # Emerald 600
    SUCCESS_HOVER = "#047857"  # Emerald 700
    DANGER = "#dc2626"         # Red 600
    WARNING = "#d97706"        # Amber 600
    TEXT_MAIN = "#0f172a"      # Slate 900
    TEXT_MUTED = "#64748b"     # Slate 500
    BORDER = "#e2e8f0"         # Slate 200

    FONT_FAMILY = "Segoe UI" if sys.platform == "win32" else "Helvetica"
    FONT_TITLE = (FONT_FAMILY, 15, "bold")
    FONT_HEADER = (FONT_FAMILY, 12, "bold")
    FONT_BODY = (FONT_FAMILY, 10)
    FONT_SMALL = (FONT_FAMILY, 9)
    FONT_STAT = (FONT_FAMILY, 18, "bold")
    FONT_CODE = ("Consolas", 10)


class DatabaseManager:
    """Manages SQLite storage for ingested documents, chat sessions, and audit histories."""
    def __init__(self, db_path="omnidoc_ai.db"):
        self.db_path = db_path
        self.initialize_schema()

    def get_conn(self):
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def initialize_schema(self):
        """Creates tables for document records, Q&A interactions, and configuration settings."""
        with self.get_conn() as conn:
            cur = conn.cursor()
            # Documents Catalog
            cur.execute("""
                CREATE TABLE IF NOT EXISTS documents (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    file_name TEXT NOT NULL,
                    file_path TEXT NOT NULL,
                    file_type TEXT NOT NULL,
                    char_count INTEGER NOT NULL,
                    word_count INTEGER NOT NULL,
                    extracted_text TEXT NOT NULL,
                    created_at TEXT NOT NULL
                )
            """)

            # Q&A History
            cur.execute("""
                CREATE TABLE IF NOT EXISTS qa_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    doc_id INTEGER NOT NULL,
                    question TEXT NOT NULL,
                    answer TEXT NOT NULL,
                    source_mode TEXT NOT NULL, -- 'LIVE_GEMINI' or 'COGNITIVE_NLP'
                    timestamp TEXT NOT NULL,
                    FOREIGN KEY (doc_id) REFERENCES documents(id) ON DELETE CASCADE
                )
            """)

            # User App Settings
            cur.execute("""
                CREATE TABLE IF NOT EXISTS app_settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                )
            """)
            conn.commit()

    def get_setting(self, key, default=""):
        with self.get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT value FROM app_settings WHERE key = ?", (key,))
            row = cur.fetchone()
            return row["value"] if row else default

    def set_setting(self, key, value):
        with self.get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO app_settings (key, value) VALUES (?, ?)
                ON CONFLICT(key) DO UPDATE SET value = excluded.value
            """, (key, value))
            conn.commit()


class DocumentParser:
    """Safely extracts text from PDF, DOCX, and TXT with fallbacks."""
    @staticmethod
    def extract_text(file_path):
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"File does not exist: {file_path}")

        ext = os.path.splitext(file_path)[1].lower()

        if ext == ".txt":
            try:
                with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
                    return f.read()
            except Exception as e:
                raise IOError(f"Failed to read TXT file: {e}")

        elif ext == ".pdf":
            if not HAS_PYPDF:
                # Built-in fallback string extraction if pypdf is not installed
                try:
                    with open(file_path, "rb") as f:
                        raw = f.read().decode("latin1", errors="ignore")
                    lines = [l.strip() for l in raw.splitlines() if len(l.strip()) > 3 and any(c.isalpha() for c in l)]
                    if lines:
                        return "\n".join(lines[:600])
                except Exception:
                    pass
                raise ImportError("PDF Reader requires 'pypdf' library.\nRun: pip install pypdf")

            try:
                reader = PdfReader(file_path)
                pages = []
                for idx, page in enumerate(reader.pages):
                    t = page.extract_text()
                    if t:
                        pages.append(t)
                full = "\n".join(pages)
                if not full.strip():
                    raise ValueError("The PDF document does not contain selectable text (may be scanned image).")
                return full
            except Exception as e:
                raise IOError(f"Could not parse PDF: {e}")

        elif ext in [".docx", ".doc"]:
            if not HAS_DOCX:
                raise ImportError("Word document parser requires 'python-docx'.\nRun: pip install python-docx")
            try:
                d = docx.Document(file_path)
                return "\n".join([p.text for p in d.paragraphs if p.text])
            except Exception as e:
                raise IOError(f"Could not parse DOCX: {e}")

        else:
            raise ValueError(f"Unsupported file extension: '{ext}'. Supported: .pdf, .docx, .txt")


class CognitiveAIEngine:
    """Combines local extractive NLP reasoning with live Gemini API generation."""
    STOPWORDS = set([
        "the", "and", "is", "in", "it", "of", "to", "for", "with", "on", "that", "this",
        "by", "an", "be", "as", "at", "from", "are", "was", "were", "or", "will", "would",
        "can", "has", "have", "had", "which", "its", "their", "about", "into", "more"
    ])

    @staticmethod
    def extractive_summary(text, num_sentences=4):
        """Generates statistical extractive summary using TF-IDF sentence weighting."""
        sentences = re.split(r"(?<=[.!?])\s+", text)
        sentences = [s.strip() for s in sentences if len(s.strip()) > 20]
        if not sentences:
            return "Document text is too brief to generate an extractive summary."

        words = re.findall(r"\b[a-zA-Z]{3,}\b", text.lower())
        meaningful_words = [w for w in words if w not in CognitiveAIEngine.STOPWORDS]
        word_freq = Counter(meaningful_words)

        scored_sentences = []
        for s in sentences:
            s_words = re.findall(r"\b[a-zA-Z]{3,}\b", s.lower())
            score = sum(word_freq.get(w, 0) for w in s_words)
            scored_sentences.append((score / (len(s_words) + 1), s))

        scored_sentences.sort(key=lambda x: x[0], reverse=True)
        top = scored_sentences[:num_sentences]
        top_sorted = sorted(top, key=lambda x: text.find(x[1]))
        return "\n\n".join([f"• {item[1]}" for item in top_sorted])

    @staticmethod
    def extract_entities_and_insights(text):
        """Extracts dates, emails, numerical metrics, and key topics."""
        emails = list(set(re.findall(r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+", text)))
        dates = list(set(re.findall(r"\b(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]* \d{1,2},? \d{4})\b", text, re.IGNORECASE)))
        monetary = list(set(re.findall(r"(?:₹|\$|€|INR|USD)\s?\d+(?:,\d+)*(?:\.\d+)?", text)))

        words = re.findall(r"\b[a-zA-Z]{4,}\b", text.lower())
        meaningful = [w for w in words if w not in CognitiveAIEngine.STOPWORDS]
        top_terms = [item[0].capitalize() for item in Counter(meaningful).most_common(10)]

        return {
            "emails": emails[:5],
            "dates": dates[:6],
            "monetary": monetary[:6],
            "top_terms": top_terms
        }

    @staticmethod
    def answer_query(query, doc_text, api_key=""):
        """Performs Live Gemini QA or falls back to Semantic sentence retrieval."""
        cleaned_key = api_key.strip()

        # 1. Live Google Gemini API Integration if key is configured
        if cleaned_key:
            try:
                endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={cleaned_key}"
                system_prompt = (
                    "You are OmniDoc AI, an expert research analyst and document QA system. "
                    "Analyze the user-provided document text carefully and provide a factual, articulate, and well-structured answer.\n\n"
                    f"--- DOCUMENT TEXT BEGIN ---\n{doc_text[:9000]}\n--- DOCUMENT TEXT END ---"
                )

                payload = {
                    "contents": [{"role": "user", "parts": [{"text": query}]}],
                    "systemInstruction": {"parts": [{"text": system_prompt}]},
                    "generationConfig": {"temperature": 0.3, "maxOutputTokens": 1500}
                }

                req = urllib.request.Request(
                    endpoint,
                    data=json.dumps(payload).encode("utf-8"),
                    headers={"Content-Type": "application/json"},
                    method="POST"
                )

                with urllib.request.urlopen(req, timeout=25) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                    answer = data["candidates"][0]["content"]["parts"][0]["text"]
                    return answer, "LIVE_GEMINI"
            except Exception as e:
                print(f"[Gemini API Note] Switching to Cognitive Local Engine: {e}")

        # 2. Local Cognitive Engine: Semantic Keyword & Sentence Retrieval
        query_words = set(re.findall(r"\b[a-zA-Z]{3,}\b", query.lower()))
        filtered_q = [w for w in query_words if w not in CognitiveAIEngine.STOPWORDS]

        sentences = re.split(r"(?<=[.!?])\s+", doc_text)
        ranked = []
        for s in sentences:
            s_clean = s.strip()
            if len(s_clean) < 15:
                continue
            s_words = set(re.findall(r"\b[a-zA-Z]{3,}\b", s_clean.lower()))
            overlap = len(filtered_q.intersection(s_words))
            if overlap > 0:
                ranked.append((overlap, s_clean))

        ranked.sort(key=lambda x: x[0], reverse=True)

        if ranked:
            best_snippets = [r[1] for r in ranked[:3]]
            reply = (
                f"### 📑 Analysis Findings for Query:\n\n"
                f"**Direct Document Evidence:**\n"
                + "\n\n".join([f"> \"{snip}\"" for snip in best_snippets]) +
                f"\n\n*💡 Identified {len(ranked)} relevant references matching your query terms ({', '.join(filtered_q)}).*"
            )
            return reply, "COGNITIVE_NLP"
        else:
            return (
                "### 🔍 No Direct Match Found\n"
                "The requested query terms did not directly correlate with specific paragraphs in this document.\n\n"
                "Suggestions:\n"
                "• Try keywords related to sections, names, numbers, or dates.\n"
                "• Click **'Executive Summary'** to view the overall document overview.\n"
                "• Configure your Gemini API key in **⚙️ Settings** for open-domain reasoning.",
                "COGNITIVE_NLP"
            )


class OmniDocApp(tk.Tk):
    """Flagship Desktop Document AI Workstation."""
    def __init__(self):
        super().__init__()
        self.title("OmniDoc AI - Intelligent Document Analysis & PDF Q&A Workstation")
        self.geometry("1280x840")
        self.minsize(1060, 680)
        self.configure(bg=ThemeStyles.BG_LIGHT)

        self.db = DatabaseManager()
        self.active_doc = None  # Dict of loaded document metadata & text

        self.setup_layout()
        self.show_qa_workspace()

    def setup_layout(self):
        """Constructs left sidebar navigation and dynamic content workspace."""
        self.main_container = tk.Frame(self, bg=ThemeStyles.BG_LIGHT)
        self.main_container.pack(fill=tk.BOTH, expand=True)

        # Sidebar
        self.sidebar = tk.Frame(self.main_container, bg=ThemeStyles.SIDEBAR_BG, width=240)
        self.sidebar.pack(side=tk.LEFT, fill=tk.Y)
        self.sidebar.pack_propagate(False)

        # Brand header
        brand = tk.Frame(self.sidebar, bg=ThemeStyles.SIDEBAR_BG, padx=16, pady=20)
        brand.pack(fill=tk.X)
        tk.Label(brand, text="📑 OmniDoc AI", font=ThemeStyles.FONT_TITLE, fg="white", bg=ThemeStyles.SIDEBAR_BG).pack(anchor="w")
        tk.Label(brand, text="Document & PDF Q&A Suite", font=ThemeStyles.FONT_SMALL, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.SIDEBAR_BG).pack(anchor="w")

        tk.Frame(self.sidebar, bg=ThemeStyles.SIDEBAR_ACTIVE, height=1).pack(fill=tk.X, padx=12, pady=6)

        # Nav Buttons
        self.nav_buttons = {}
        nav_items = [
            ("qa", "💬  Document Q&A", self.show_qa_workspace),
            ("reader", "📄  Document Reader", self.show_reader_view),
            ("analytics", "📊  Visual Analytics", self.show_analytics_view),
            ("history", "📜  Audit History", self.show_history_view),
            ("export", "📥  Export PDF & CSV", self.show_export_view),
        ]

        nav_frame = tk.Frame(self.sidebar, bg=ThemeStyles.SIDEBAR_BG, pady=8)
        nav_frame.pack(fill=tk.BOTH, expand=True)

        for key, text, cmd in nav_items:
            btn = tk.Button(nav_frame, text=text, font=ThemeStyles.FONT_BODY, fg="white",
                            bg=ThemeStyles.SIDEBAR_BG, activebackground=ThemeStyles.SIDEBAR_ACTIVE,
                            activeforeground="white", relief="flat", anchor="w", padx=18, pady=10,
                            cursor="hand2", command=cmd)
            btn.pack(fill=tk.X, pady=2)
            self.nav_buttons[key] = btn

        # Footer Actions
        footer = tk.Frame(self.sidebar, bg=ThemeStyles.SIDEBAR_BG, padx=14, pady=14)
        footer.pack(side=tk.BOTTOM, fill=tk.X)

        tk.Button(footer, text="⚙️ AI Settings (API Key)", font=ThemeStyles.FONT_SMALL,
                  bg=ThemeStyles.SIDEBAR_ACTIVE, fg="white", relief="flat", cursor="hand2",
                  command=self.open_settings_modal).pack(fill=tk.X, ipady=4, pady=(0, 6))

        tk.Label(footer, text="Status: Ready (Desktop Engine)", font=(ThemeStyles.FONT_FAMILY, 8),
                 fg=ThemeStyles.SUCCESS, bg=ThemeStyles.SIDEBAR_BG).pack(anchor="w")

        # Main Dynamic Area
        self.content_frame = tk.Frame(self.main_container, bg=ThemeStyles.BG_LIGHT)
        self.content_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

    def set_active_nav(self, active_key):
        for k, btn in self.nav_buttons.items():
            btn.configure(bg=ThemeStyles.PRIMARY if k == active_key else ThemeStyles.SIDEBAR_BG)

    def clear_workspace(self):
        for w in self.content_frame.winfo_children():
            w.destroy()


    def show_qa_workspace(self):
        """Primary workspace with Document Ingestion, Instant Action Toolkit, and AI Chat."""
        self.set_active_nav("qa")
        self.clear_workspace()

        container = tk.Frame(self.content_frame, bg=ThemeStyles.BG_LIGHT, padx=22, pady=18)
        container.pack(fill=tk.BOTH, expand=True)

        # Header Title
        top = tk.Frame(container, bg=ThemeStyles.BG_LIGHT)
        top.pack(fill=tk.X, pady=(0, 10))

        tk.Label(top, text="Intelligent Document Q&A & Analysis", font=ThemeStyles.FONT_TITLE,
                 fg=ThemeStyles.TEXT_MAIN, bg=ThemeStyles.BG_LIGHT).pack(anchor="w")
        tk.Label(top, text="Upload PDF or Word documents to extract insights, generate executive summaries, and ask deep contextual questions.",
                 font=ThemeStyles.FONT_SMALL, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.BG_LIGHT).pack(anchor="w")

        # Ingestion Bar
        bar = tk.Frame(container, bg=ThemeStyles.CARD_BG, padx=14, pady=10, relief="solid", bd=1)
        bar.pack(fill=tk.X, pady=(0, 10))

        tk.Button(bar, text="📁 Choose PDF / Word Doc", font=ThemeStyles.FONT_HEADER,
                  bg=ThemeStyles.PRIMARY, fg="white", activebackground=ThemeStyles.PRIMARY_HOVER,
                  relief="flat", cursor="hand2", padx=14, pady=6, command=self.browse_document).pack(side=tk.LEFT, padx=(0, 10))

        self.lbl_doc_badge = tk.Label(bar, text="No document loaded. Click to select a PDF or DOCX file.",
                                      font=ThemeStyles.FONT_SMALL, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.CARD_BG)
        self.lbl_doc_badge.pack(side=tk.LEFT, padx=6)

        if self.active_doc:
            self.lbl_doc_badge.config(
                text=f"Loaded: 📄 {self.active_doc['file_name']} ({self.active_doc['char_count']:,} chars | {self.active_doc['word_count']:,} words)",
                fg=ThemeStyles.SUCCESS
            )

        # Quick AI Actions Bar
        actions_card = tk.Frame(container, bg=ThemeStyles.CARD_BG, padx=12, pady=8, relief="solid", bd=1)
        actions_card.pack(fill=tk.X, pady=(0, 10))

        tk.Label(actions_card, text="Quick AI Actions:", font=ThemeStyles.FONT_SMALL,
                 fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.CARD_BG).pack(side=tk.LEFT, padx=(4, 10))

        quick_btns = [
            ("📝 Executive Summary", self.quick_action_summary),
            ("📌 Key Entities & Dates", self.quick_action_entities),
            ("🎯 Action Points", self.quick_action_actionables),
            ("📊 Word Frequency", self.show_analytics_view)
        ]

        for lbl, fn in quick_btns:
            tk.Button(actions_card, text=lbl, font=ThemeStyles.FONT_SMALL, bg=ThemeStyles.BG_LIGHT,
                      fg=ThemeStyles.TEXT_MAIN, relief="solid", bd=1, cursor="hand2", padx=10, pady=3,
                      command=fn).pack(side=tk.LEFT, padx=3)

        # Chat stream view
        chat_card = tk.Frame(container, bg=ThemeStyles.CARD_BG, relief="solid", bd=1)
        chat_card.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        self.chat_display = scrolledtext.ScrolledText(chat_card, font=ThemeStyles.FONT_BODY, wrap=tk.WORD,
                                                      bg=ThemeStyles.CARD_BG, fg=ThemeStyles.TEXT_MAIN,
                                                      relief="flat", padx=12, pady=12)
        self.chat_display.pack(fill=tk.BOTH, expand=True)
        self.chat_display.config(state=tk.DISABLED)

        # Input Prompt Bar
        input_card = tk.Frame(container, bg=ThemeStyles.CARD_BG, padx=10, pady=8, relief="solid", bd=1)
        input_card.pack(fill=tk.X)

        self.ent_query = tk.Entry(input_card, font=ThemeStyles.FONT_BODY, relief="flat")
        self.ent_query.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=6, padx=(6, 8))
        self.ent_query.bind("<Return>", lambda e: self.submit_query())
        self.ent_query.insert(0, "Type a question about the document... (Press Enter)")
        self.ent_query.bind("<FocusIn>", lambda e: self.ent_query.delete(0, tk.END) if "Type a question" in self.ent_query.get() else None)

        send_btn = tk.Button(input_card, text="Ask AI 🚀", font=ThemeStyles.FONT_HEADER,
                             bg=ThemeStyles.PRIMARY, fg="white", activebackground=ThemeStyles.PRIMARY_HOVER,
                             relief="flat", cursor="hand2", padx=16, pady=6, command=self.submit_query)
        send_btn.pack(side=tk.RIGHT)

        # Populate welcoming text if empty
        if not hasattr(self, "has_greeted"):
            self.has_greeted = True
            self.append_chat_message("OmniDoc AI", "👋 Welcome to **OmniDoc AI** Workstation!\n\n1. Click **'📁 Choose PDF / Word Doc'** above to load your document.\n2. Ask any question in the prompt box or use the **Quick AI Actions** to extract instantaneous summaries and key entities.")


    def browse_document(self):
        """Opens file dialog, extracts contents, and stores in SQLite database."""
        path = filedialog.askopenfilename(
            title="Select PDF or Word Document",
            filetypes=[("Documents", "*.pdf;*.docx;*.txt"), ("PDF Files", "*.pdf"), ("Word Documents", "*.docx"), ("Text Files", "*.txt")]
        )
        if not path:
            return

        try:
            extracted_text = DocumentParser.extract_text(path)
        except Exception as e:
            messagebox.showerror("Extraction Error", str(e))
            return

        words = re.findall(r"\b\w+\b", extracted_text)
        doc_record = {
            "file_name": os.path.basename(path),
            "file_path": path,
            "file_type": os.path.splitext(path)[1].lower(),
            "char_count": len(extracted_text),
            "word_count": len(words),
            "extracted_text": extracted_text,
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }

        with self.db.get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO documents (file_name, file_path, file_type, char_count, word_count, extracted_text, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (doc_record["file_name"], doc_record["file_path"], doc_record["file_type"],
                  doc_record["char_count"], doc_record["word_count"], doc_record["extracted_text"], doc_record["created_at"]))
            doc_record["id"] = cur.lastrowid
            conn.commit()

        self.active_doc = doc_record

        if hasattr(self, "lbl_doc_badge") and self.lbl_doc_badge.winfo_exists():
            self.lbl_doc_badge.config(
                text=f"Loaded: 📄 {doc_record['file_name']} ({doc_record['char_count']:,} chars | {doc_record['word_count']:,} words)",
                fg=ThemeStyles.SUCCESS
            )

        self.append_chat_message(
            "System",
            f"✅ **Document Ingested Successfully!**\n"
            f"• File: `{doc_record['file_name']}`\n"
            f"• Word Volume: {doc_record['word_count']:,} words\n"
            f"• Status: Ready for contextual questions, automated summaries, or entity retrieval."
        )


    def submit_query(self):
        """Submits user query to Gemini API or Cognitive Local Engine."""
        if not self.active_doc:
            messagebox.showwarning("No Document", "Please load a PDF or Word document first using the '📁 Choose PDF / Word Doc' button.")
            return

        query = self.ent_query.get().strip()
        if not query or "Type a question" in query:
            return

        self.ent_query.delete(0, tk.END)
        self.append_chat_message("You", query)

        api_key = self.db.get_setting("gemini_api_key", "")

        # Process query in thread to keep GUI fluid
        def worker():
            answer, mode = CognitiveAIEngine.answer_query(query, self.active_doc["extracted_text"], api_key)
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            with self.db.get_conn() as conn:
                cur = conn.cursor()
                cur.execute("""
                    INSERT INTO qa_history (doc_id, question, answer, source_mode, timestamp)
                    VALUES (?, ?, ?, ?, ?)
                """, (self.active_doc["id"], query, answer, mode, now_str))
                conn.commit()

            self.after(0, lambda: self.append_chat_message(f"OmniDoc AI ({mode})", answer))

        threading.Thread(target=worker, daemon=True).start()

    def append_chat_message(self, sender, text):
        """Appends formatted message bubble into scrolled text view."""
        if not hasattr(self, "chat_display") or not self.chat_display.winfo_exists():
            return

        self.chat_display.config(state=tk.NORMAL)
        time_str = datetime.now().strftime("%H:%M")
        self.chat_display.insert(tk.END, f"\n[{time_str}] {sender}:\n", ("bold_sender",))
        self.chat_display.insert(tk.END, f"{text}\n")
        self.chat_display.insert(tk.END, "-" * 75 + "\n")

        self.chat_display.tag_config("bold_sender", font=ThemeStyles.FONT_HEADER,
                                     foreground=ThemeStyles.PRIMARY if "You" not in sender else ThemeStyles.TEXT_MAIN)
        self.chat_display.see(tk.END)
        self.chat_display.config(state=tk.DISABLED)


    def quick_action_summary(self):
        if not self.active_doc:
            messagebox.showwarning("No Document", "Please load a document first.")
            return
        summary = CognitiveAIEngine.extractive_summary(self.active_doc["extracted_text"], num_sentences=5)
        self.append_chat_message("OmniDoc AI (Executive Summary)", f"### 📝 Key Highlights & Executive Summary:\n\n{summary}")

    def quick_action_entities(self):
        if not self.active_doc:
            messagebox.showwarning("No Document", "Please load a document first.")
            return
        data = CognitiveAIEngine.extract_entities_and_insights(self.active_doc["extracted_text"])
        msg = (
            f"### 📌 Identified Key Entities & Data Points:\n\n"
            f"• **Top Domain Terms:** {', '.join(data['top_terms']) if data['top_terms'] else 'None'}\n"
            f"• **Dates Identified:** {', '.join(data['dates']) if data['dates'] else 'None'}\n"
            f"• **Email References:** {', '.join(data['emails']) if data['emails'] else 'None'}\n"
            f"• **Monetary Metrics:** {', '.join(data['monetary']) if data['monetary'] else 'None'}"
        )
        self.append_chat_message("OmniDoc AI (Entities)", msg)

    def quick_action_actionables(self):
        if not self.active_doc:
            messagebox.showwarning("No Document", "Please load a document first.")
            return
        # Actionable filter heuristic
        sentences = re.split(r"(?<=[.!?])\s+", self.active_doc["extracted_text"])
        action_keywords = ["must", "should", "require", "deadline", "action", "implement", "deliver", "review"]
        actions = [s.strip() for s in sentences if any(k in s.lower() for k in action_keywords) and len(s.strip()) > 20]

        if actions:
            msg = "### 🎯 Action Items & Directives:\n\n" + "\n\n".join([f"• {a}" for a in actions[:6]])
        else:
            msg = "### 🎯 Action Items:\n\nNo strict imperative directives (e.g. 'must', 'deadline', 'require') detected in document."
        self.append_chat_message("OmniDoc AI (Action Items)", msg)


    def show_reader_view(self):
        """Full Document Inspection view with search within document."""
        self.set_active_nav("reader")
        self.clear_workspace()

        container = tk.Frame(self.content_frame, bg=ThemeStyles.BG_LIGHT, padx=22, pady=18)
        container.pack(fill=tk.BOTH, expand=True)

        top = tk.Frame(container, bg=ThemeStyles.BG_LIGHT)
        top.pack(fill=tk.X, pady=(0, 10))
        tk.Label(top, text="Document Reader & Raw Text Inspector", font=ThemeStyles.FONT_TITLE,
                 fg=ThemeStyles.TEXT_MAIN, bg=ThemeStyles.BG_LIGHT).pack(side=tk.LEFT)

        if not self.active_doc:
            tk.Label(container, text="No document currently loaded. Please go to 'Document Q&A' and load a PDF or Word file.",
                     font=ThemeStyles.FONT_BODY, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.BG_LIGHT).pack(expand=True)
            return

        # Search Bar
        search_bar = tk.Frame(container, bg=ThemeStyles.CARD_BG, padx=12, pady=8, relief="solid", bd=1)
        search_bar.pack(fill=tk.X, pady=(0, 10))

        tk.Label(search_bar, text="Find in Text:", font=ThemeStyles.FONT_SMALL, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.CARD_BG).pack(side=tk.LEFT, padx=(0, 6))
        self.doc_search_ent = tk.Entry(search_bar, font=ThemeStyles.FONT_BODY, relief="solid", bd=1, width=28)
        self.doc_search_ent.pack(side=tk.LEFT, ipady=3, padx=(0, 8))
        self.doc_search_ent.bind("<Return>", lambda e: self.highlight_in_reader())

        tk.Button(search_bar, text="Find Next", font=ThemeStyles.FONT_SMALL, bg=ThemeStyles.PRIMARY,
                  fg="white", relief="flat", cursor="hand2", padx=10, pady=4, command=self.highlight_in_reader).pack(side=tk.LEFT)

        # Document Content Card
        doc_card = tk.Frame(container, bg=ThemeStyles.CARD_BG, relief="solid", bd=1)
        doc_card.pack(fill=tk.BOTH, expand=True)

        self.reader_txt = scrolledtext.ScrolledText(doc_card, font=ThemeStyles.FONT_CODE, wrap=tk.WORD,
                                                    relief="flat", padx=14, pady=14)
        self.reader_txt.pack(fill=tk.BOTH, expand=True)
        self.reader_txt.insert(tk.END, self.active_doc["extracted_text"])
        self.reader_txt.config(state=tk.DISABLED)

    def highlight_in_reader(self):
        kw = self.doc_search_ent.get().strip()
        if not kw:
            return
        self.reader_txt.config(state=tk.NORMAL)
        self.reader_txt.tag_remove("match", "1.0", tk.END)
        idx = "1.0"
        count = 0
        while True:
            idx = self.reader_txt.search(kw, idx, nocase=True, stopindex=tk.END)
            if not idx:
                break
            lastidx = f"{idx}+{len(kw)}c"
            self.reader_txt.tag_add("match", idx, lastidx)
            if count == 0:
                self.reader_txt.see(idx)
            idx = lastidx
            count += 1
        self.reader_txt.tag_config("match", background="#fef08a", foreground="#854d0e")
        self.reader_txt.config(state=tk.DISABLED)


    def show_analytics_view(self):
        """Visual distribution of top word frequencies and vocabulary density."""
        self.set_active_nav("analytics")
        self.clear_workspace()

        container = tk.Frame(self.content_frame, bg=ThemeStyles.BG_LIGHT, padx=22, pady=18)
        container.pack(fill=tk.BOTH, expand=True)

        top = tk.Frame(container, bg=ThemeStyles.BG_LIGHT)
        top.pack(fill=tk.X, pady=(0, 10))
        tk.Label(top, text="Document Visual Analytics & Vocabulary Metrics", font=ThemeStyles.FONT_TITLE,
                 fg=ThemeStyles.TEXT_MAIN, bg=ThemeStyles.BG_LIGHT).pack(anchor="w")

        if not self.active_doc:
            tk.Label(container, text="Load a document in 'Document Q&A' to visualize word frequency and structural charts.",
                     font=ThemeStyles.FONT_BODY, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.BG_LIGHT).pack(expand=True)
            return

        # KPI Stats Row
        kpi_row = tk.Frame(container, bg=ThemeStyles.BG_LIGHT)
        kpi_row.pack(fill=tk.X, pady=(0, 14))

        words = re.findall(r"\b[a-zA-Z]{2,}\b", self.active_doc["extracted_text"])
        unique_words = len(set([w.lower() for w in words]))
        sentences = [s for s in re.split(r"(?<=[.!?])\s+", self.active_doc["extracted_text"]) if len(s.strip()) > 5]

        kpis = [
            ("Total Words", f"{len(words):,}", ThemeStyles.PRIMARY),
            ("Unique Vocabulary", f"{unique_words:,}", ThemeStyles.SUCCESS),
            ("Sentence Count", f"{len(sentences):,}", ThemeStyles.WARNING),
            ("Avg Sentence Length", f"{len(words) // max(1, len(sentences))} words", ThemeStyles.TEXT_MAIN)
        ]

        for i, (title, val, clr) in enumerate(kpis):
            box = tk.Frame(kpi_row, bg=ThemeStyles.CARD_BG, padx=14, pady=12, relief="solid", bd=1)
            box.grid(row=0, column=i, sticky="nsew", padx=4)
            kpi_row.columnconfigure(i, weight=1)
            tk.Label(box, text=title, font=ThemeStyles.FONT_SMALL, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.CARD_BG).pack()
            tk.Label(box, text=val, font=ThemeStyles.FONT_STAT, fg=clr, bg=ThemeStyles.CARD_BG).pack(pady=(2, 0))

        # Matplotlib Charts
        if HAS_MATPLOTLIB:
            chart_card = tk.Frame(container, bg=ThemeStyles.CARD_BG, padx=12, pady=12, relief="solid", bd=1)
            chart_card.pack(fill=tk.BOTH, expand=True)

            meaningful_words = [w.lower() for w in words if w.lower() not in CognitiveAIEngine.STOPWORDS and len(w) > 3]
            common = Counter(meaningful_words).most_common(10)

            fig = Figure(figsize=(8, 4), dpi=95)
            fig.patch.set_facecolor('#ffffff')
            ax = fig.add_subplot(111)

            if common:
                labels = [item[0].capitalize() for item in common]
                counts = [item[1] for item in common]
                bars = ax.bar(labels, counts, color='#4f46e5', width=0.55)
                ax.set_title("Top 10 High-Frequency Concept Terms", fontsize=11, fontweight='bold', pad=10)
                ax.set_ylabel("Occurrences", fontsize=9)
                ax.grid(axis='y', linestyle='--', alpha=0.3)
                for b in bars:
                    h = b.get_height()
                    ax.text(b.get_x() + b.get_width() / 2, h + 0.5, str(h), ha='center', va='bottom', fontsize=8, fontweight='bold')
            else:
                ax.text(0.5, 0.5, "Insufficient text data for chart representation.", ha='center', va='center')

            fig.tight_layout()
            canvas = FigureCanvasTkAgg(fig, master=chart_card)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        else:
            tk.Label(container, text="Install 'matplotlib' to display graphical word charts.\n(Run: pip install matplotlib)",
                     font=ThemeStyles.FONT_BODY, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.CARD_BG).pack(expand=True)


    def show_history_view(self):
        """Audit trail of previous Q&A responses and documents."""
        self.set_active_nav("history")
        self.clear_workspace()

        container = tk.Frame(self.content_frame, bg=ThemeStyles.BG_LIGHT, padx=22, pady=18)
        container.pack(fill=tk.BOTH, expand=True)

        top = tk.Frame(container, bg=ThemeStyles.BG_LIGHT)
        top.pack(fill=tk.X, pady=(0, 10))
        tk.Label(top, text="Document Q&A Audit History", font=ThemeStyles.FONT_TITLE,
                 fg=ThemeStyles.TEXT_MAIN, bg=ThemeStyles.BG_LIGHT).pack(side=tk.LEFT)

        tk.Button(top, text="🗑️ Clear Logs", font=ThemeStyles.FONT_SMALL, bg=ThemeStyles.DANGER,
                  fg="white", relief="flat", cursor="hand2", padx=10, pady=4, command=self.clear_history).pack(side=tk.RIGHT)

        table_card = tk.Frame(container, bg=ThemeStyles.CARD_BG, relief="solid", bd=1)
        table_card.pack(fill=tk.BOTH, expand=True)

        cols = ("id", "doc_name", "query", "answer", "mode", "time")
        self.hist_tree = ttk.Treeview(table_card, columns=cols, show="headings")

        self.hist_tree.heading("id", text="ID")
        self.hist_tree.heading("doc_name", text="Document")
        self.hist_tree.heading("query", text="User Query")
        self.hist_tree.heading("answer", text="AI Response Preview")
        self.hist_tree.heading("mode", text="Engine Mode")
        self.hist_tree.heading("time", text="Timestamp")

        self.hist_tree.column("id", width=40, anchor="center")
        self.hist_tree.column("doc_name", width=160, anchor="w")
        self.hist_tree.column("query", width=220, anchor="w")
        self.hist_tree.column("answer", width=340, anchor="w")
        self.hist_tree.column("mode", width=110, anchor="center")
        self.hist_tree.column("time", width=130, anchor="center")

        sb = ttk.Scrollbar(table_card, orient=tk.VERTICAL, command=self.hist_tree.yview)
        self.hist_tree.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.hist_tree.pack(fill=tk.BOTH, expand=True)

        with self.db.get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT q.id, d.file_name, q.question, q.answer, q.source_mode, q.timestamp
                FROM qa_history q
                JOIN documents d ON q.doc_id = d.id
                ORDER BY q.id DESC LIMIT 100
            """)
            for r in cur.fetchall():
                short_ans = (r[3][:70] + "...") if len(r[3]) > 70 else r[3]
                self.hist_tree.insert("", tk.END, values=(r[0], r[1], r[2], short_ans, r[4], r[5]))

    def clear_history(self):
        if messagebox.askyesno("Confirm", "Clear all saved Q&A interaction records?"):
            with self.db.get_conn() as conn:
                conn.cursor().execute("DELETE FROM qa_history")
                conn.commit()
            self.show_history_view()


    def show_export_view(self):
        """Exports document intelligence findings into PDF or CSV."""
        self.set_active_nav("export")
        self.clear_workspace()

        container = tk.Frame(self.content_frame, bg=ThemeStyles.BG_LIGHT, padx=22, pady=18)
        container.pack(fill=tk.BOTH, expand=True)

        tk.Label(container, text="Data Export & Formal Report Generation", font=ThemeStyles.FONT_TITLE,
                 fg=ThemeStyles.TEXT_MAIN, bg=ThemeStyles.BG_LIGHT).pack(anchor="w", pady=(0, 16))

        grid = tk.Frame(container, bg=ThemeStyles.BG_LIGHT)
        grid.pack(fill=tk.BOTH, expand=True)

        # Card 1: CSV Export
        c1 = tk.Frame(grid, bg=ThemeStyles.CARD_BG, padx=20, pady=20, relief="solid", bd=1)
        c1.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)

        tk.Label(c1, text="📊 Spreadsheet Export (CSV / Excel)", font=ThemeStyles.FONT_HEADER,
                 fg=ThemeStyles.TEXT_MAIN, bg=ThemeStyles.CARD_BG).pack(anchor="w")
        tk.Label(c1, text="Export ingested document metrics and Q&A interaction transcripts into CSV format.",
                 font=ThemeStyles.FONT_SMALL, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.CARD_BG, wraplength=340).pack(anchor="w", pady=(4, 16))

        tk.Button(c1, text="Download Q&A Audit Log (CSV)", font=ThemeStyles.FONT_BODY,
                  bg=ThemeStyles.PRIMARY, fg="white", relief="flat", cursor="hand2", padx=14, pady=7,
                  command=self.export_csv).pack(fill=tk.X, pady=4)

        # Card 2: PDF Export
        c2 = tk.Frame(grid, bg=ThemeStyles.CARD_BG, padx=20, pady=20, relief="solid", bd=1)
        c2.grid(row=0, column=1, sticky="nsew", padx=8, pady=8)

        tk.Label(c2, text="📄 Official AI Document Audit Report (PDF)", font=ThemeStyles.FONT_HEADER,
                 fg=ThemeStyles.TEXT_MAIN, bg=ThemeStyles.CARD_BG).pack(anchor="w")
        tk.Label(c2, text="Generate an executive summary, entity breakdown, and key questions in a formatted PDF statement.",
                 font=ThemeStyles.FONT_SMALL, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.CARD_BG, wraplength=340).pack(anchor="w", pady=(4, 16))

        tk.Button(c2, text="Generate Executive PDF Report", font=ThemeStyles.FONT_BODY,
                  bg=ThemeStyles.SUCCESS, fg="white", relief="flat", cursor="hand2", padx=14, pady=7,
                  command=self.export_pdf).pack(fill=tk.X, pady=4)

        grid.columnconfigure(0, weight=1)
        grid.columnconfigure(1, weight=1)

    def export_csv(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV Spreadsheet", "*.csv")],
            initialfile=f"omnidoc_qa_{datetime.now().strftime('%Y%m%d')}.csv"
        )
        if not path:
            return

        with self.db.get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT q.id, d.file_name, q.question, q.answer, q.source_mode, q.timestamp
                FROM qa_history q JOIN documents d ON q.doc_id = d.id ORDER BY q.id DESC
            """)
            rows = cur.fetchall()

        with open(path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["ID", "Document Name", "Question", "Answer", "Engine Mode", "Timestamp"])
            for r in rows:
                writer.writerow(list(r))

        messagebox.showinfo("Export Successful", f"Q&A history exported to:\n{path}")

    def export_pdf(self):
        if not self.active_doc:
            messagebox.showwarning("No Document", "Please load a document in 'Document Q&A' first.")
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF Document", "*.pdf")],
            initialfile=f"OmniDoc_Audit_{datetime.now().strftime('%Y%m%d')}.pdf"
        )
        if not path:
            return

        if not HAS_REPORTLAB:
            messagebox.showinfo("Notice", "ReportLab is not installed.\nRun: pip install reportlab")
            return

        try:
            doc = SimpleDocTemplate(path, pagesize=letter)
            styles = getSampleStyleSheet()
            elements = []

            elements.append(Paragraph("<b>OmniDoc AI - Document Analysis & Audit Statement</b>", styles['Title']))
            elements.append(Paragraph(f"File: <b>{self.active_doc['file_name']}</b> | Generated: {datetime.now().strftime('%d-%b-%Y %H:%M')}", styles['Normal']))
            elements.append(Spacer(1, 14))

            summary = CognitiveAIEngine.extractive_summary(self.active_doc["extracted_text"], num_sentences=4)
            elements.append(Paragraph("<b>Executive Summary:</b>", styles['Heading2']))
            elements.append(Paragraph(summary.replace("\n\n", "<br/><br/>"), styles['Normal']))
            elements.append(Spacer(1, 14))

            # Table of metrics
            data_metrics = CognitiveAIEngine.extract_entities_and_insights(self.active_doc["extracted_text"])
            table_data = [
                ["Entity Category", "Detected Instances"],
                ["Top Core Concepts", ", ".join(data_metrics["top_terms"]) if data_metrics["top_terms"] else "N/A"],
                ["Date References", ", ".join(data_metrics["dates"]) if data_metrics["dates"] else "None"],
                ["Email Contacts", ", ".join(data_metrics["emails"]) if data_metrics["emails"] else "None"],
                ["Monetary Values", ", ".join(data_metrics["monetary"]) if data_metrics["monetary"] else "None"]
            ]
            t = Table(table_data, colWidths=[150, 350])
            t.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#4f46e5')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#cbd5e1')),
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.HexColor('#f8fafc'), colors.white])
            ]))
            elements.append(t)

            doc.build(elements)
            messagebox.showinfo("Success", f"Official PDF Report generated at:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to build PDF: {str(e)}")


    def open_settings_modal(self):
        """Configuration dialog for setting the optional Google Gemini API Key."""
        modal = tk.Toplevel(self)
        modal.title("AI Configuration & Settings")
        modal.geometry("450x300")
        modal.resizable(False, False)
        modal.configure(bg=ThemeStyles.BG_LIGHT)
        modal.transient(self)
        modal.grab_set()

        frame = tk.Frame(modal, bg=ThemeStyles.CARD_BG, padx=20, pady=20, relief="solid", bd=1)
        frame.pack(fill=tk.BOTH, expand=True, padx=16, pady=16)

        tk.Label(frame, text="⚙️ AI Engine Configuration", font=ThemeStyles.FONT_HEADER,
                 fg=ThemeStyles.TEXT_MAIN, bg=ThemeStyles.CARD_BG).pack(anchor="w", pady=(0, 6))

        tk.Label(frame, text="Enter your Google Gemini API Key below for live cloud reasoning. If left blank, the app runs in built-in Cognitive NLP Offline mode.",
                 font=ThemeStyles.FONT_SMALL, fg=ThemeStyles.TEXT_MUTED, bg=ThemeStyles.CARD_BG, wraplength=380).pack(anchor="w", pady=(0, 12))

        tk.Label(frame, text="Gemini API Key (Optional):", font=ThemeStyles.FONT_SMALL,
                 fg=ThemeStyles.TEXT_MAIN, bg=ThemeStyles.CARD_BG).pack(anchor="w")

        ent_key = tk.Entry(frame, font=ThemeStyles.FONT_BODY, show="•", relief="solid", bd=1)
        ent_key.pack(fill=tk.X, ipady=4, pady=(2, 16))
        current_key = self.db.get_setting("gemini_api_key", "")
        ent_key.insert(0, current_key)

        def save_settings():
            k = ent_key.get().strip()
            self.db.set_setting("gemini_api_key", k)
            modal.destroy()
            messagebox.showinfo("Saved", "AI Engine settings updated successfully!")

        tk.Button(frame, text="Save Configuration", font=ThemeStyles.FONT_HEADER,
                  bg=ThemeStyles.PRIMARY, fg="white", relief="flat", cursor="hand2",
                  command=save_settings).pack(fill=tk.X, ipady=6)


if __name__ == "__main__":
    app = OmniDocApp()
    app.mainloop()