import os, io, time, re, datetime, csv
from pathlib import Path
from flask import Flask, request, render_template, jsonify, send_file
import pdfplumber
from openpyxl import load_workbook
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

BASE = Path(__file__).resolve().parent
UPLOADS = BASE / "uploads"; UPLOADS.mkdir(exist_ok=True)
REPORTS = BASE / "reports"; REPORTS.mkdir(exist_ok=True)
DATA = BASE / "data"; DATA.mkdir(exist_ok=True)

# Auto-copy controls from mounted path if present
try:
    src_controls = Path('/mnt/data/Evidence_005.xlsx')
    if src_controls.exists() and not (DATA/'controls.xlsx').exists():
        (DATA/'controls.xlsx').write_bytes(src_controls.read_bytes())
except Exception:
    pass

CONTROLS_PATH = DATA / "controls.xlsx"

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(r"\+?\d[\d\-\s]{7,}\d")

def mask_text(text:str)->str:
    return PHONE_RE.sub("[PHONE]", EMAIL_RE.sub("[EMAIL]", text))

def extract_text_from_pdf(b:bytes)->str:
    chunks = []
    with pdfplumber.open(io.BytesIO(b)) as pdf:
        for p in pdf.pages:
            t = p.extract_text() or ""
            chunks.append(t)
    return mask_text("\n".join(chunks))

def extract_text_from_xlsx(b:bytes)->str:
    # Ignore data validation warnings
    wb = load_workbook(io.BytesIO(b), data_only=True, read_only=True)
    parts = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            vals = [str(v) if v is not None else "" for v in row]
            parts.append(",".join(vals))
    return mask_text("\n".join(parts))

def load_controls():
    if not CONTROLS_PATH.exists():
        from openpyxl import Workbook
        wb = Workbook(); ws = wb.active
        ws.append(["Control","Description"])
        ws.append(["Data Destruction Certificate","Evidence of destruction method, quantity, serials and sign-off"])
        ws.append(["Network Segmentation (DMZ)","Architecture shows DMZ, VPN gateway, firewall segregation of zones"])
        ws.append(["Biometric Access Control","Physical access uses biometric reader or time attendance logs"])
        wb.save(CONTROLS_PATH)

    wb = load_workbook(CONTROLS_PATH, data_only=True, read_only=True)
    ws = wb.active

    headers = [str(c or "").strip() for c in next(ws.iter_rows(values_only=True))]
    hmap = {h.lower(): idx for idx, h in enumerate(headers)}

    ci = hmap.get("control", 0)
    di = hmap.get("description", 1 if len(headers) > 1 else 0)

    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        control = str(row[ci]) if row[ci] is not None else ""
        desc = str(row[di]) if di < len(row) and row[di] is not None else ""
        if control.strip():
            needle = re.sub(r"[^a-z0-9 ]", " ", desc.lower())
            needle = re.sub(r"\s+", " ", needle).strip()
            rows.append({"Control": control, "Description": desc, "needle": needle})
    return rows

def evaluate(controls, text, threshold=3):
    hay = text.lower()
    out = []
    for r in controls:
        words = set([w for w in r["needle"].split() if len(w) > 3])
        hits = [w for w in words if w in hay]
        status = "Compliant" if len(hits) >= threshold else "Not Found"
        out.append({"control": r["Control"], "status": status, "notes": ", ".join(hits[:10])})
    return out

def build_report(results, dest:Path):
    prs = Presentation()

    # Title slide
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Security Control Evaluation – LITE"
    s.placeholders[1].text = f"Generated: {datetime.datetime.now(datetime.UTC):%Y-%m-%d %H:%M UTC}"

    # Summary slide
    comp = sum(1 for r in results if r["status"] == "Compliant")
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Summary"
    if len(s2.placeholders) > 1:
        s2.placeholders[1].text = f"Total Controls: {len(results)}\nCompliant: {comp}\nOther: {len(results)-comp}"

    # One slide per control
    for r in results:
        d = prs.slides.add_slide(prs.slide_layouts[5])
        d.shapes.title.text = f"Control: {r['control']}"

        # safe body
        if len(d.placeholders) > 1:
            body = d.placeholders[1].text_frame
        else:
            box = d.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(4))
            body = box.text_frame

        # Status with color
        p = body.paragraphs[0]
        run = p.add_run()
        run.text = f"Status: {r['status']}"
        run.font.size = Pt(18)
        if r['status'] == "Compliant":
            run.font.color.rgb = RGBColor(0, 176, 80)   # green
        else:
            run.font.color.rgb = RGBColor(192, 0, 0)    # red

        if r.get("notes"):
            np = body.add_paragraph()
            np.text = f"Matched: {r['notes']}"

    prs.save(dest)

app = Flask(__name__)

@app.route("/", methods=["GET"])
def home():
    return render_template("index.html")

@app.route("/analyze", methods=["POST"])
def analyze():
    t0 = time.time()
    files = request.files.getlist("files")
    if not files:
        return jsonify({"ok": False, "error": "no files"}), 400

    threshold = int(request.form.get("threshold", "3"))
    texts = []
    for f in files:
        data = f.read(); name = (f.filename or "").lower()
        if name.endswith(".pdf"):
            texts.append(extract_text_from_pdf(data))
        elif name.endswith(".xlsx"):
            texts.append(extract_text_from_xlsx(data))
        # ignore others in LITE

    big_text = "\n\n".join(texts)
    controls = load_controls()
    results = evaluate(controls, big_text, threshold=threshold)

    # save report
    ts = datetime.datetime.now(datetime.UTC).strftime("%Y%m%d_%H%M%S")
    report_path = REPORTS / f"Security_Control_Evaluation_LITE_{ts}.pptx"
    build_report(results, report_path)

    # stash CSV
    csv_path = REPORTS / "latest.csv"
    with open(csv_path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(["Control", "Status", "Notes"])
        for r in results:
            w.writerow([r["control"], r["status"], r.get("notes","")])

    took = int((time.time()-t0)*1000)
    return jsonify({
        "ok": True,
        "file_count": len(files),
        "control_count": len(controls),
        "took_ms": took,
        "results": results
    })

@app.route("/report/latest")
def latest_report():
    files = sorted(REPORTS.glob("Security_Control_Evaluation_LITE_*.pptx"))
    if not files:
        return jsonify({"ok":False,"error":"no report yet"}), 404
    return send_file(
        files[-1],
        as_attachment=True,
        download_name=files[-1].name,
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )

@app.route("/export/csv")
def export_csv():
    csv_file = REPORTS / "latest.csv"
    if not csv_file.exists():
        return jsonify({"ok":False,"error":"no csv yet"}), 404
    return send_file(csv_file, as_attachment=True, download_name="results.csv", mimetype="text/csv")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000, debug=True)
