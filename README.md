# OmniDoc AI – AI PDF Analysis

## Overview
OmniDoc AI is a Python-based intelligent document analysis application. It allows users to upload PDF, DOCX, and TXT files, extract document content, generate summaries, and ask questions about uploaded documents using AI.

The application supports Google Gemini API integration as well as a built-in offline NLP engine.

## Features
- Upload and analyze PDF, DOCX, and TXT documents.
- AI-powered document question answering using Google Gemini.
- Offline document question answering using NLP.
- Automatic executive summary generation.
- Extract important dates, email addresses, monetary values, and keywords.
- Search and read document contents.
- Visual word frequency analytics.
- Store document records and Q&A history using SQLite.
- Export Q&A history to CSV.
- Generate PDF analysis reports.
- Modern desktop interface using Tkinter.

## Technologies Used
- Python
- Tkinter
- Google Gemini API
- Natural Language Processing (NLP)
- SQLite
- PyPDF
- Python-docx
- Matplotlib
- ReportLab

## Installation

1. Clone this repository:

   ```bash
   git clone YOUR_GITHUB_REPOSITORY_URL
   ```

2. Open the project folder:

   ```bash
   cd OmniDoc-AI
   ```

3. Install the required libraries:

   ```bash
   pip install -r requirements.txt
   ```

## How to Run

Run the following command:

```bash
python omnidoc_ai.py
```

## Gemini API Configuration

Google Gemini API integration is optional.

1. Obtain a Gemini API key.
2. Open OmniDoc AI.
3. Navigate to AI Settings.
4. Enter your API key and save the configuration.

Without an API key, the application uses its built-in offline NLP engine.

## Application Type
Python Desktop Application

## Author
Eswar
