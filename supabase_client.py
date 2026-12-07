import json
import os
import re
import urllib.error
import urllib.request


class SupabaseNotConfigured(RuntimeError):
    pass


class SupabaseInsertError(RuntimeError):
    pass


def supabase_settings():
    url = os.environ.get("SUPABASE_URL", "").strip().rstrip("/")
    key = (
        os.environ.get("SUPABASE_SERVICE_ROLE_KEY", "").strip()
        or os.environ.get("SUPABASE_PUBLISHABLE_KEY", "").strip()
        or os.environ.get("SUPABASE_ANON_KEY", "").strip()
    )
    table = os.environ.get("SUPABASE_TABLE", "export_configurations").strip() or "export_configurations"
    if not url or not key:
        return None
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", table):
        raise SupabaseInsertError("SUPABASE_TABLE contains invalid characters")
    return url, key, table


def insert_export_configuration(payload):
    settings = supabase_settings()
    if not settings:
        raise SupabaseNotConfigured("Supabase is not configured on the server")
    url, key, table = settings
    request = urllib.request.Request(
        url + "/rest/v1/" + table,
        data=json.dumps(payload).encode("utf-8"),
        method="POST",
        headers={
            "apikey": key,
            "Authorization": "Bearer " + key,
            "Content-Type": "application/json",
            "Prefer": "return=minimal",
        },
    )
    try:
        with urllib.request.urlopen(request, timeout=10) as response:
            body = response.read().decode("utf-8")
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", "replace")[:500]
        raise SupabaseInsertError("Supabase insert failed with HTTP " + str(exc.code) + ": " + detail) from exc
    except urllib.error.URLError as exc:
        raise SupabaseInsertError("Could not reach Supabase: " + str(exc.reason)) from exc

    try:
        rows = json.loads(body) if body else []
    except json.JSONDecodeError:
        rows = []
    return rows[0] if isinstance(rows, list) and rows else {}
