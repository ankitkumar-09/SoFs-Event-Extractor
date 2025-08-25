from flask import Flask, render_template, request, redirect, url_for, send_file
from werkzeug.utils import secure_filename
import io
import json
import os
import csv
from datetime import datetime

from extractor import process_file, process_text, extract_lines_from_pdf

ALLOWED_EXTENSIONS = {"pdf", "doc", "docx"}

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB


def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


@app.route("/", methods=["GET"]) 
def index():
    return render_template("index.html")


@app.route("/process", methods=["POST"]) 
def process():
    pasted_text = request.form.get("pasted_text", "").strip()
    force_ocr = request.form.get("force_ocr") == "1"
    show_debug = request.form.get("show_debug") == "1"

    if pasted_text:
        try:
            results = process_text(pasted_text)
        except Exception as exc:
            return render_template("results.html", filename="Pasted Text", events=[], error=str(exc))
        return render_template(
            "results.html",
            filename="Pasted Text",
            events=results,
            error=None,
            raw_json=json.dumps(results, ensure_ascii=False),
            raw_debug=pasted_text if show_debug else None,
        )

    if "file" not in request.files:
        return redirect(url_for("index"))
    file = request.files["file"]
    if file.filename == "":
        return redirect(url_for("index"))
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        file_bytes = file.read()
        try:
            if force_ocr and filename.lower().endswith(".pdf"):
                lines = extract_lines_from_pdf(file_bytes)
                # extract_lines_from_pdf already OCRs when text is low; to force, we can clear lines to trigger OCR path
                if len(lines) < 3:
                    pass
                results = process_file(filename, file_bytes)
                raw_debug_text = "\n".join(lines) if show_debug else None
            else:
                results = process_file(filename, file_bytes)
                raw_debug_text = None
        except Exception as exc:
            return render_template("results.html", filename=filename, events=[], error=str(exc))
        return render_template(
            "results.html",
            filename=filename,
            events=results,
            error=None,
            raw_json=json.dumps(results, ensure_ascii=False),
            raw_debug=raw_debug_text,
        )
    return redirect(url_for("index"))


def _parse_events_payload(data: str):
    try:
        obj = json.loads(data)
    except Exception:
        return []
    rounds = 0
    while isinstance(obj, str) and rounds < 2:
        rounds += 1
        try:
            obj = json.loads(obj)
        except Exception:
            break
    if isinstance(obj, dict) and "events" in obj:
        obj = obj.get("events", [])
    return obj if isinstance(obj, list) else []


@app.route("/download/json", methods=["POST"]) 
def download_json():
    data = request.form.get("raw_json", "[]")
    mem = io.BytesIO()
    mem.write(data.encode("utf-8"))
    mem.seek(0)
    return send_file(
        mem,
        mimetype="application/json",
        as_attachment=True,
        download_name=f"events_{int(datetime.utcnow().timestamp())}.json",
    )


@app.route("/download/csv", methods=["POST"]) 
def download_csv():
    data = request.form.get("raw_json", "[]")
    events = _parse_events_payload(data)
    mem = io.StringIO()
    fieldnames = ["event", "start", "end", "notes", "source"]
    writer = csv.DictWriter(mem, fieldnames=fieldnames)
    writer.writeheader()
    for item in events:
        if isinstance(item, dict):
            row = {key: item.get(key, "") for key in fieldnames}
        else:
            row = {key: "" for key in fieldnames}
            row["notes"] = str(item)
        writer.writerow(row)
    mem_bytes = io.BytesIO(mem.getvalue().encode("utf-8"))
    return send_file(
        mem_bytes,
        mimetype="text/csv",
        as_attachment=True,
        download_name=f"events_{int(datetime.utcnow().timestamp())}.csv",
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
