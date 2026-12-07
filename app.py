import io
import json
import os
from datetime import datetime

from flask import Flask, jsonify, render_template, request, send_file

from converter import convert_workbook
from supabase_client import SupabaseInsertError, SupabaseNotConfigured, insert_export_configuration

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


def load_local_env():
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
    if not os.path.exists(path):
        return
    with open(path, encoding="utf-8") as handle:
        for line in handle:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip().strip('"').strip("'")
            if key and key not in os.environ:
                os.environ[key] = value


load_local_env()


CONFIG_FIELDS = [
    "client_name",
    "client_key",
    "site_code",
    "site_name",
    "rule_prefix",
    "status",
    "exported_by",
]


def validated_export_config(data):
    if not isinstance(data, dict):
        raise ValueError("A JSON configuration object is required.")
    payload = {}
    for field in CONFIG_FIELDS:
        value = str(data.get(field, "")).strip()
        if not value:
            raise ValueError(field.replace("_", " ").title() + " is required.")
        if len(value) > 200:
            raise ValueError(field.replace("_", " ").title() + " must be 200 characters or fewer.")
        payload[field] = value
    return payload


def deployment_environment():
    value = (os.environ.get("APP_ENV") or os.environ.get("VERCEL_ENV") or "development").strip().lower()
    return value if value in {"development", "preview", "production"} else "development"


@app.get("/")
def index():
    return render_template("index.html")


@app.post("/api/export-config")
def save_export_config():
    data = request.get_json(silent=True) or request.form.to_dict()
    try:
        payload = validated_export_config(data)
        payload["environment"] = deployment_environment()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    try:
        record = insert_export_configuration(payload)
    except SupabaseNotConfigured as exc:
        return jsonify({"error": str(exc)}), 503
    except SupabaseInsertError as exc:
        app.logger.error("Supabase export configuration save failed: %s", exc)
        return jsonify({"error": "Unable to save the export configuration."}), 502
    return jsonify({"ok": True, "record": record}), 201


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
