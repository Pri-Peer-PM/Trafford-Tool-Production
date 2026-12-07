import io
import json
import os
from datetime import datetime

from flask import Flask, jsonify, render_template, request, send_file

from converter import convert_workbook

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 15 * 1024 * 1024


def read_upload():
    upload = request.files.get("file")
    if not upload or not upload.filename:
        raise ValueError("Please choose an Excel .xlsx input file.")
    if not upload.filename.lower().endswith(".xlsx"):
        raise ValueError("Only .xlsx files are supported.")
    return upload.read(), upload.filename


def request_options():
    keys = ["client_name", "client_key", "site_code", "site_name", "exported_by", "rule_prefix", "status"]
    return {key: request.form.get(key, "") for key in keys}


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/sample-input")
def sample_input():
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "RULE-input-template.xlsx")
    if not os.path.exists(path):
        return jsonify({"error": "RULE-input-template.xlsx was not found next to app.py"}), 404
    return send_file(path, as_attachment=True, download_name="RULE-input-template.xlsx")


@app.post("/api/preview")
def preview():
    try:
        data, filename = read_upload()
        trf, summary = convert_workbook(data, request_options())
        summary["filename"] = filename
        return jsonify(summary)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/generate")
def generate():
    try:
        data, filename = read_upload()
        trf, summary = convert_workbook(data, request_options())
        if not trf["rules"]:
            raise ValueError("No actionable rules were found in the Excel file.")
        payload = json.dumps(trf, indent=2, ensure_ascii=False).encode("utf-8")
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        download_name = "RULES-output-" + stamp + ".trf"
        return send_file(
            io.BytesIO(payload),
            mimetype="application/json",
            as_attachment=True,
            download_name=download_name,
        )
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", "5001")), debug=os.environ.get("FLASK_DEBUG") == "1")
