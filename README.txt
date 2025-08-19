Windows‑friendly LITE build (no OCR / no C++ builds). Installs fast.

Quick start:
1) python -m venv .venv
2) .venv\Scripts\activate   (Windows PowerShell)
3) pip install -r requirements.txt
4) python app.py
5) Open http://localhost:8000

Upload PDFs / Excel. Images are ignored in LITE. Use threshold to tune strictness and download PPT/CSV after analysis.
Upgrade to FULL app when you need OCR and image support.
