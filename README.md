# OmniDoc AI – Streamlit Web App
## 🚀 Live Demo

Try OmniDoc AI here:

https://omnidoc-ai-qywo5b37ag38rcmdc8eh.streamlit.app/

## Features

- Upload PDF, DOCX and TXT files
- AI-powered document question answering
- Automatic document summaries
- Key information extraction
- Document search and analytics
- Download PDF reports

This folder contains a web version of the OmniDoc AI desktop project. It supports PDF, DOCX and TXT uploads, document summaries, entity extraction, document Q&A, text search, vocabulary analytics, and CSV/PDF exports.

## Run on your computer

1. Install Python 3.10 or newer.
2. Open a terminal in this folder.
3. Install packages:

   ```bash
   pip install -r requirements.txt
   ```

4. Start the app:

   ```bash
   streamlit run app.py
   ```

5. Open the local URL shown in the terminal (usually http://localhost:8501).

## Optional Gemini API key

Enter your Gemini API key in the app's sidebar. It is held in the current app session and is not written into the source code. Without a key, the app uses its built-in offline keyword matching.

## Deploy online with Streamlit Community Cloud

1. Upload `app.py`, `requirements.txt`, and this `README.md` to your GitHub repository.
2. Go to https://share.streamlit.io/ and sign in with GitHub.
3. Choose **Create app**, select your repository, branch `main`, and main file path `app.py`.
4. Click **Deploy**.
5. Streamlit will build the app and provide a public URL.

Note: GitHub Pages cannot run Python applications. Keep GitHub Pages for the project README/portfolio page, and use the Streamlit URL for the working app demo.

## Supported formats and notes

- PDF: selectable text PDFs. Scanned image PDFs need OCR, which is not included.
- DOCX: Word documents.
- TXT: plain text files.
- Q&A uses Gemini when a key is provided; otherwise it uses local keyword-based retrieval.
- Q&A history is stored in the current browser session and resets when the session is cleared.
