<div align="center">

<img src="./assets/hero.svg" width="100%" alt="Overview"/>

<a href="https://github.com/chilkotikartik/didi"><img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=600&size=18&duration=2600&pause=800&color=00FF9C&center=true&vCenter=true&width=780&height=42&lines=Overview%20%E2%80%94%20Python%20%C2%B7%20Flask%3BSecurity%20Control%20Evaluator%20%28LITE%29%20is%20a%20lightweight%2C%20fast-install%20compliance%20evaluation%20tool%20...%3BClean%20Architecture%20%C2%B7%20Automated%20Setup%20%C2%B7%20Production%20Ready" alt="Overview animated summary"/></a>

<img src="https://img.shields.io/badge/Python-0A0E14?style=flat-square&labelColor=0A0E14&color=00FF9C" alt="Python"/> <img src="https://img.shields.io/badge/Flask-0A0E14?style=flat-square&labelColor=0A0E14&color=00FF9C" alt="Flask"/>

</div>

<img src="./assets/divider.svg" width="100%" alt=""/>

## Overview

**Security Control Evaluator (LITE)** is a lightweight, fast-install compliance evaluation tool designed to run smoothly on Windows without heavy OCR or C++ build dependencies. Upload PDF documents or Excel workbooks, tune the matching threshold, and generate structured compliance findings ready for download as a PowerPoint presentation (`.pptx`) or CSV summary.

## Features

- **Document Parsing:** Extracts text cleanly from PDFs (`pdfplumber`) and Excel spreadsheets (`openpyxl`).
- **Automatic PII Masking:** Redacts email addresses (`[EMAIL]`) and phone numbers (`[PHONE]`) before evaluation.
- **Configurable Control Evaluation:** Evaluates extracted evidence against `data/controls.xlsx` using a tunable matching threshold.
- **One-Click Exports:** Generates downloadable PowerPoint (`.pptx`) and CSV compliance reports.

## Routes

| Method | Path | Description |
|---|---|---|
| `GET` | `/` | Web dashboard (`templates/index.html`) |
| `POST` | `/analyze` | Upload PDF/XLSX files and run control evaluation |
| `GET` | `/report/latest` | Download the latest generated `.pptx` report |
| `GET` | `/export/csv` | Export evaluation results as `.csv` |

## Quickstart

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

## Project Structure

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

<div align="center">

<img src="./assets/divider.svg" width="100%" alt=""/>

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:0A0E14,50:00B4FF,100:00FF9C&height=115&section=footer&text=OVERVIEW%20%C2%B7%20KARTIK%20CHILKOTI&fontSize=16&fontColor=E2E8F0&fontAlignY=70&animation=fadeIn" width="100%" alt="Footer"/>

</div>
