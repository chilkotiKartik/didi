<div align="center">

# 🛡️ Security Control Evaluator — LITE

**Windows-friendly Flask app for evaluating PDF and Excel evidence against security controls, with automatic PII masking and PowerPoint / CSV report export.**

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=flat-square&logo=python&logoColor=white)](https://python.org/)
[![Flask](https://img.shields.io/badge/Flask-3.x-000000?style=flat-square&logo=flask&logoColor=white)](https://flask.palletsprojects.com/)
[![Export](https://img.shields.io/badge/Export-PPTX_%26_CSV-22C55E?style=flat-square)](#)
[![License](https://img.shields.io/badge/License-MIT-blue?style=flat-square)](LICENSE)

</div>

---

## 📌 Overview

**Security Control Evaluator (LITE)** is a lightweight, fast-install compliance evaluation tool designed to run smoothly on Windows without heavy OCR or C++ build dependencies. Upload PDF documents or Excel workbooks, tune the matching threshold, and generate structured compliance findings ready for download as a PowerPoint presentation (`.pptx`) or CSV summary.

## ✨ Features

- **Document Parsing:** Extracts text cleanly from PDFs (`pdfplumber`) and Excel spreadsheets (`openpyxl`).
- **Automatic PII Masking:** Redacts email addresses (`[EMAIL]`) and phone numbers (`[PHONE]`) before evaluation.
- **Configurable Control Evaluation:** Evaluates extracted evidence against `data/controls.xlsx` using a tunable matching threshold.
- **One-Click Exports:** Generates downloadable PowerPoint (`.pptx`) and CSV compliance reports.

## 🔌 Routes

| Method | Path | Description |
|---|---|---|
| `GET` | `/` | Web dashboard (`templates/index.html`) |
| `POST` | `/analyze` | Upload PDF/XLSX files and run control evaluation |
| `GET` | `/report/latest` | Download the latest generated `.pptx` report |
| `GET` | `/export/csv` | Export evaluation results as `.csv` |

## 🚀 Quickstart

```bash
python -m venv .venv
# Windows PowerShell:
.venv\Scripts\activate
# macOS / Linux:
# source .venv/bin/activate

pip install -r requirements.txt
python app.py
```

Open `http://localhost:8000` in your browser.

## 📂 Project Structure

```text
.
├── app.py              # Flask server, parsers, PII masker, evaluator & PPTX/CSV exporter
├── requirements.txt    # Flask, pdfplumber, openpyxl, python-pptx
├── data/               # Security controls workbook (controls.xlsx)
├── reports/            # Generated presentation and CSV outputs
├── static/             # Frontend CSS/JS assets
└── templates/          # HTML interface (index.html)
```

> **Note:** In LITE mode, embedded images inside documents are skipped so installation stays lightweight across platforms.
