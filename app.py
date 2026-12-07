import io
import json
import os
import re
from datetime import datetime

from flask import Flask, jsonify, redirect, render_template, request, send_file

from color_converter import convert_color_workbook
from converter import convert_workbook
from sap_tasks_converter import convert_sap_tasks_workbook
from supabase_client import (
    SupabaseAccessDenied,
    SupabaseInsertError,
    SupabaseNotConfigured,
    SupabaseReadError,
    SupabaseAdminError,
    fetch_latest_export_configuration,
    insert_export_configuration,
    add_export_configuration_user,
    list_export_configuration_users,
    fetch_current_export_config_user,
    update_export_configuration_user,
    delete_export_configuration_user,
)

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


def bearer_token():
    value = request.headers.get("Authorization", "").strip()
    if not value.startswith("Bearer "):
        return None
    token = value[7:].strip()
    return token or None


def unauthorized():
    return jsonify({"error": "Sign in with an approved Supabase user before saving or restoring configurations."}), 401


@app.get("/api/supabase-browser-config")
def supabase_browser_config():
    key = os.environ.get("SUPABASE_PUBLISHABLE_KEY", "").strip() or os.environ.get("SUPABASE_ANON_KEY", "").strip()
    return jsonify({
        "url": os.environ.get("SUPABASE_URL", "").strip().rstrip("/"),
        "publishableKey": key,
        "configured": bool(key and os.environ.get("SUPABASE_URL", "").strip()),
    })


@app.post("/api/export-config")
def save_export_config():
    access_token = bearer_token()
    if not access_token:
        return unauthorized()
    data = request.get_json(silent=True) or request.form.to_dict()
    try:
        payload = validated_export_config(data)
        payload["environment"] = deployment_environment()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400

    try:
        record = insert_export_configuration(payload, access_token)
    except SupabaseAccessDenied as exc:
        return jsonify({"error": "This Supabase user is not approved to save export configurations."}), 403
    except SupabaseNotConfigured as exc:
        return jsonify({"error": str(exc)}), 503
    except SupabaseInsertError as exc:
        app.logger.error("Supabase export configuration save failed: %s", exc)
        return jsonify({"error": "Unable to save the export configuration."}), 502
    return jsonify({"ok": True, "record": record}), 201


@app.get("/api/export-config/latest")
def latest_export_config():
    access_token = bearer_token()
    if not access_token:
        return unauthorized()
    environment = deployment_environment()
    try:
        record = fetch_latest_export_configuration(environment, access_token)
    except SupabaseAccessDenied:
        return jsonify({"error": "This Supabase user is not approved to restore export configurations."}), 403
    except SupabaseNotConfigured as exc:
        return jsonify({"error": str(exc)}), 503
    except SupabaseReadError as exc:
        app.logger.error("Supabase export configuration restore failed: %s", exc)
        return jsonify({"error": "Unable to restore the export configuration."}), 502
    return jsonify({"record": record})


@app.get("/sample-input")
def sample_input():
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "RULE-input-template.xlsx")
    if not os.path.exists(path):
        return jsonify({"error": "RULE-input-template.xlsx was not found next to app.py"}), 404
    return send_file(path, as_attachment=True, download_name="RULE-input-template.xlsx")


@app.get("/sample-color-input")
def sample_color_input():
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "COLOR-input-template.xlsx")
    if not os.path.exists(path):
        return jsonify({"error": "COLOR-input-template.xlsx was not found next to app.py"}), 404
    return send_file(path, as_attachment=True, download_name="COLOR-input-template.xlsx")


@app.post("/api/color/preview")
def color_preview():
    try:
        data, filename = read_upload()
        trf, summary = convert_color_workbook(data, request_options())
        summary["filename"] = filename
        return jsonify(summary)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/color/generate")
def color_generate():
    try:
        data, filename = read_upload()
        trf, summary = convert_color_workbook(data, request_options())
        if not trf["rules"]:
            raise ValueError("No actionable color rules were found in the Excel file.")
        payload = json.dumps(trf, indent=2, ensure_ascii=False).encode("utf-8")
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        download_name = "COLOR-rules-export-" + stamp + ".trf"
        return send_file(
            io.BytesIO(payload),
            mimetype="application/json",
            as_attachment=True,
            download_name=download_name,
        )
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.get("/sample-sap-tasks-input")
def sample_sap_tasks_input():
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "SAP-Tasks-input-template.xlsx")
    if not os.path.exists(path):
        return jsonify({"error": "SAP-Tasks-input-template.xlsx was not found next to app.py"}), 404
    return send_file(path, as_attachment=True, download_name="SAP-Tasks-input-template.xlsx")


@app.post("/api/sap-tasks/preview")
def sap_tasks_preview():
    try:
        data, filename = read_upload()
        trf, summary = convert_sap_tasks_workbook(data, request_options())
        summary["filename"] = filename
        return jsonify(summary)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/sap-tasks/generate")
def sap_tasks_generate():
    try:
        data, filename = read_upload()
        trf, summary = convert_sap_tasks_workbook(data, request_options())
        if not trf["rules"]:
            raise ValueError("No actionable SAP Tasks rules were found in the Excel file.")
        payload = json.dumps(trf, indent=2, ensure_ascii=False).encode("utf-8")
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        download_name = "SAP-Tasks-Billables-rules-export-" + stamp + ".trf"
        return send_file(
            io.BytesIO(payload),
            mimetype="application/json",
            as_attachment=True,
            download_name=download_name,
        )
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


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


@app.get("/api/export-config/current-user")
def current_export_config_user():
    access_token = bearer_token()
    if not access_token:
        return unauthorized()
    try:
        return jsonify({"user": fetch_current_export_config_user(access_token)})
    except SupabaseAccessDenied:
        return jsonify({"error": "Unable to identify the current Supabase user."}), 403
    except SupabaseNotConfigured as exc:
        return jsonify({"error": str(exc)}), 503
    except SupabaseReadError as exc:
        app.logger.error("Supabase current user lookup failed: %s", exc)
        return jsonify({"error": "Unable to identify the current user role."}), 502


@app.get("/admin")
@app.get("/admin/users")
def admin_page():
    return redirect("/#settings")


@app.route("/api/admin/export-config-users", methods=["GET", "POST", "PUT", "DELETE"])
def admin_export_config_users():
    access_token = bearer_token()
    if not access_token:
        return unauthorized()
    try:
        if request.method == "GET":
            return jsonify({"users": list_export_configuration_users(access_token)})
        data = request.get_json(silent=True) or {}
        email = str(data.get("email", "")).strip().lower()
        if request.method == "POST":
            role = str(data.get("role", "user")).strip().lower() or "user"
            if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
                return jsonify({"error": "A valid email address is required."}), 400
            if role not in {"admin", "user"}:
                return jsonify({"error": "Role must be admin or user."}), 400
            add_export_configuration_user(email, access_token, role)
            return jsonify({"ok": True, "email": email, "role": role}), 201
        if request.method == "PUT":
            old_email = str(data.get("old_email", "")).strip().lower()
            new_email = str(data.get("new_email", "")).strip().lower()
            if not old_email or not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", new_email):
                return jsonify({"error": "A valid existing and replacement email address are required."}), 400
            role = str(data.get("role", "user")).strip().lower() or "user"
            if role not in {"admin", "user"}:
                return jsonify({"error": "Role must be admin or user."}), 400
            update_export_configuration_user(old_email, new_email, access_token, role)
            return jsonify({"ok": True, "email": new_email, "role": role})
        if not email:
            return jsonify({"error": "An email address is required."}), 400
        delete_export_configuration_user(email, access_token)
        return jsonify({"ok": True, "email": email})
    except SupabaseAccessDenied:
        return jsonify({"error": "This Supabase user is not an export configuration admin."}), 403
    except SupabaseNotConfigured as exc:
        return jsonify({"error": str(exc)}), 503
    except SupabaseAdminError as exc:
        app.logger.error("Supabase admin user request failed: %s", exc)
        return jsonify({"error": "Unable to process the admin user request."}), 502


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", "5001")), debug=os.environ.get("FLASK_DEBUG") == "1")
