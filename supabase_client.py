import json
import os
import re
import urllib.error
import urllib.parse
import urllib.request


class SupabaseNotConfigured(RuntimeError):
    pass


class SupabaseAccessDenied(RuntimeError):
    pass


class SupabaseInsertError(RuntimeError):
    pass


class SupabaseReadError(RuntimeError):
    pass


class SupabaseAdminError(RuntimeError):
    pass


def supabase_settings():
    url = os.environ.get("SUPABASE_URL", "").strip().rstrip("/")
    key = (
        os.environ.get("SUPABASE_PUBLISHABLE_KEY", "").strip()
        or os.environ.get("SUPABASE_ANON_KEY", "").strip()
    )
    table = os.environ.get("SUPABASE_TABLE", "export_configurations").strip() or "export_configurations"
    if not url or not key:
        return None
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", table):
        raise SupabaseInsertError("SUPABASE_TABLE contains invalid characters")
    return url, key, table


def supabase_request(method, path, access_token, error_class, payload=None):
    settings = supabase_settings()
    if not settings:
        raise SupabaseNotConfigured("Supabase is not configured on the server")
    url, key, _ = settings
    body = json.dumps(payload).encode("utf-8") if payload is not None else None
    request = urllib.request.Request(
        url + path,
        data=body,
        method=method,
        headers={
            "apikey": key,
            "Authorization": "Bearer " + access_token,
            "Content-Type": "application/json",
            "Prefer": "return=minimal",
        },
    )
    try:
        with urllib.request.urlopen(request, timeout=10) as response:
            return response.read().decode("utf-8")
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", "replace")[:500]
        if exc.code in (401, 403):
            raise SupabaseAccessDenied("Supabase rejected the user token or permissions") from exc
        raise error_class("Supabase request failed with HTTP " + str(exc.code) + ": " + detail) from exc
    except urllib.error.URLError as exc:
        raise error_class("Could not reach Supabase: " + str(exc.reason)) from exc


def insert_export_configuration(payload, access_token):
    settings = supabase_settings()
    if not settings:
        raise SupabaseNotConfigured("Supabase is not configured on the server")
    _, _, table = settings
    supabase_request("POST", "/rest/v1/" + table, access_token, SupabaseInsertError, payload)
    return {}


def fetch_latest_export_configuration(environment, access_token):
    settings = supabase_settings()
    if not settings:
        raise SupabaseNotConfigured("Supabase is not configured on the server")
    _, _, table = settings
    fields = "client_name,client_key,site_code,site_name,rule_prefix,status,exported_by,environment,created_at"
    query = urllib.parse.urlencode({
        "select": fields,
        "environment": "eq." + environment,
        "order": "created_at.desc",
        "limit": "1",
    })
    body = supabase_request("GET", "/rest/v1/" + table + "?" + query, access_token, SupabaseReadError)
    try:
        rows = json.loads(body) if body else []
    except json.JSONDecodeError:
        rows = []
    return rows[0] if isinstance(rows, list) and rows else None


def add_export_configuration_user(email, access_token, role="user"):
    supabase_request(
        "POST",
        "/rest/v1/rpc/upsert_export_config_user",
        access_token,
        SupabaseAdminError,
        {"target_email": email, "user_role": role},
    )


def list_export_configuration_users(access_token):
    body = supabase_request("POST", "/rest/v1/rpc/list_export_config_users_with_roles", access_token, SupabaseAdminError, {})
    try:
        rows = json.loads(body) if body else []
    except json.JSONDecodeError:
        rows = []
    return rows if isinstance(rows, list) else []


def update_export_configuration_user(old_email, new_email, access_token, role="user"):
    supabase_request(
        "POST",
        "/rest/v1/rpc/update_export_config_user_details",
        access_token,
        SupabaseAdminError,
        {"old_email": old_email, "new_email": new_email, "user_role": role},
    )


def delete_export_configuration_user(email, access_token):
    query = urllib.parse.urlencode({"email": "eq." + email})
    supabase_request(
        "DELETE",
        "/rest/v1/export_config_allowed_users?" + query,
        access_token,
        SupabaseAdminError,
    )


def fetch_current_export_config_user(access_token):
    body = supabase_request("POST", "/rest/v1/rpc/get_current_export_config_user", access_token, SupabaseReadError, {})
    try:
        rows = json.loads(body) if body else []
    except json.JSONDecodeError:
        rows = []
    return rows[0] if isinstance(rows, list) and rows else None
