#!/usr/bin/env python3
"""
HVAC BOQ Generator - backend
-----------------------------
Thin Flask API that wires the upload form (index.html) to the extraction
logic in hvac_boq_generator.py. It does no extraction itself - it just
takes the uploaded PDF, calls the same functions the CLI script uses, and
streams the resulting .xlsx back.

SETUP
    pip install flask flask-cors pdfplumber openpyxl

RUN
    python app.py
    -> serves on http://localhost:5000

Then open index.html in a browser (or serve it with any static server).
It talks to this API at http://localhost:5000/api/generate.
"""

import io
import traceback

from flask import Flask, request, send_file, jsonify
from flask_cors import CORS

from hvac_boq_generator1 import extract_words, build_boq_data, build_workbook

app = Flask(__name__)
CORS(app)  # demo/showcase only - lock this down before any real deployment

MAX_UPLOAD_MB = 25
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024


@app.route("/api/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"})


@app.route("/api/generate", methods=["POST"])
def generate():
    if "file" not in request.files or request.files["file"].filename == "":
        return jsonify({"error": "No PDF uploaded."}), 400

    file = request.files["file"]
    if not file.filename.lower().endswith(".pdf"):
        return jsonify({"error": "Only PDF files are supported in this prototype."}), 400

    try:
        assumed_length = float(request.form.get("assumed_length", 3.0))
    except ValueError:
        assumed_length = 3.0

    # Work entirely in memory - no temp files written to disk, which sidesteps
    # the Windows file-lock error you'd otherwise hit when cleaning up a
    # TemporaryDirectory while send_file still has the file open.
    pdf_buffer = io.BytesIO(file.read())

    try:
        words = extract_words(pdf_buffer)
    except Exception as exc:
        traceback.print_exc()
        return jsonify({"error": f"Could not read this PDF: {exc}"}), 500

    if not words:
        return jsonify({
            "error": "No text layer found in this PDF. This prototype only reads "
                     "vector/text PDFs with a real text layer - not scans or "
                     "raster-only drawings."
        }), 422

    try:
        data = build_boq_data(words)
        wb = build_workbook(data, assumed_length)
        out_buffer = io.BytesIO()
        wb.save(out_buffer)
        out_buffer.seek(0)
    except Exception as exc:
        traceback.print_exc()
        return jsonify({"error": f"Extraction failed: {exc}"}), 500

    return send_file(
        out_buffer,
        as_attachment=True,
        download_name="HVAC_BOQ_output.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)