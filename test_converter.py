import json
import os
import unittest
from unittest.mock import patch

from app import app
from converter import convert_workbook
from supabase_client import SupabaseNotConfigured


class ConverterSmokeTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with open("RULE-input-template.xlsx", "rb") as handle:
            cls.input_bytes = handle.read()
        cls.trf, cls.preview = convert_workbook(cls.input_bytes, {})

    def test_generates_expected_grouped_rule_count(self):
        self.assertEqual(self.preview["ruleCount"], 5)
        self.assertEqual(self.preview["inputRows"], 12)
        self.assertEqual(self.preview["actionableClauses"], 12)
        self.assertEqual(self.preview["warningCount"], 0)

    def test_trf_is_json_serializable_and_schema_shaped(self):
        encoded = json.dumps(self.trf)
        self.assertGreater(len(encoded), 10000)
        self.assertEqual(self.trf["formatVersion"], "2")
        self.assertEqual(self.trf["ruleCount"], len(self.trf["rules"]))
        self.assertEqual(self.trf["clientNames"], {"exampleclient": "Example Client"})
        self.assertEqual(self.trf["siteNames"], {"0001": "Example Site 0001"})
        required = {
            "ruleId", "version", "status", "details", "appliesTo", "appliesWhen", "actions",
            "priority", "createdBy", "active", "createdAt", "updatedAt", "updatedBy",
            "editApproved", "revisionComments", "reworkComments",
        }
        for rule in self.trf["rules"]:
            self.assertEqual(set(rule.keys()), required)
            config = rule["actions"][0]["config"]
            self.assertEqual(config["hitPolicy"], "FIRST")
            self.assertIn("decisionTable", config)
            self.assertIn("ruleTable", config)

    def test_sample_style_grouping(self):
        names = [rule["details"]["name"] for rule in self.trf["rules"]]
        self.assertIn("TEST 0001 Defaults", names)
        self.assertIn("TEST Project Name, Variant", names)
        self.assertIn("TEST SKU Description, Material Description", names)
        defaults = next(rule for rule in self.trf["rules"] if rule["details"]["name"] == "TEST 0001 Defaults")
        outputs = defaults["actions"][0]["config"]["ruleTable"]["outputFields"]
        self.assertIn("jobs.general.salesOrder.site", outputs)
        self.assertIn("jobs.general.classification.deliverableArt", outputs)
        self.assertIn("jobs.general.serviceOrder.version", outputs)

    def test_executable_feel_conditions_match_sample_dialect(self):
        category = next(rule for rule in self.trf["rules"] if rule["details"]["name"] == "TEST Category")
        rows = category["actions"][0]["config"]["decisionTable"]["rows"]
        self.assertEqual(rows[2]["conditions"]["in_category"], 'FEEL:? != null and matches(?, "^\\\\s*$")')
        self.assertEqual(rows[3]["conditions"]["in_category"], 'FEEL:? != null and not(matches(?, "^\\\\s*$"))')
        exists_results = rows[3]["results"]
        self.assertTrue(any("get value(extracted_data.briefSummary" in value for value in exists_results.values()))

    def test_metadata_is_editable(self):
        trf, _ = convert_workbook(
            self.input_bytes,
            {
                "client_name": "Acme Foods",
                "client_key": "acme",
                "site_code": "9001",
                "site_name": "Acme Site 9001",
                "rule_prefix": "ACME",
                "status": "draft",
                "exported_by": "test@example.com",
            },
        )
        first = trf["rules"][0]
        self.assertEqual(first["details"]["name"], "ACME 9001 Defaults")
        self.assertEqual(first["status"], "draft")
        self.assertEqual(first["appliesTo"]["clients"], ["acme"])
        self.assertEqual(first["appliesTo"]["sites"], ["9001"])


class ExportConfigApiTests(unittest.TestCase):
    def setUp(self):
        app.config["TESTING"] = True
        self.client = app.test_client()
        self.payload = {
            "client_name": "Example Client",
            "client_key": "exampleclient",
            "site_code": "0001",
            "site_name": "Example Site 0001",
            "rule_prefix": "TEST",
            "status": "approved",
            "exported_by": "user@example.com",
        }
        self.auth_headers = {"Authorization": "Bearer test-user-token"}

    def test_save_configuration_success(self):
        payload = dict(self.payload)
        payload["environment"] = "production"
        with patch.dict(os.environ, {"APP_ENV": "", "VERCEL_ENV": ""}), patch(
            "app.insert_export_configuration", return_value={"id": "test-id", **self.payload}
        ) as insert:
            response = self.client.post("/api/export-config", json=payload, headers=self.auth_headers)
        self.assertEqual(response.status_code, 201)
        self.assertTrue(response.get_json()["ok"])
        self.assertEqual(response.get_json()["record"]["client_key"], "exampleclient")
        self.assertEqual(insert.call_args.args[0]["environment"], "development")

    def test_save_configuration_tags_production_environment(self):
        with patch.dict(os.environ, {"APP_ENV": "production"}), patch(
            "app.insert_export_configuration", return_value={}
        ) as insert:
            response = self.client.post("/api/export-config", json=self.payload, headers=self.auth_headers)
        self.assertEqual(response.status_code, 201)
        self.assertEqual(insert.call_args.args[0]["environment"], "production")

    def test_save_configuration_rejects_missing_fields(self):
        payload = dict(self.payload)
        payload["exported_by"] = ""
        with patch("app.insert_export_configuration") as insert:
            response = self.client.post("/api/export-config", json=payload, headers=self.auth_headers)
        self.assertEqual(response.status_code, 400)
        insert.assert_not_called()

    def test_save_configuration_reports_missing_supabase_configuration(self):
        with patch("app.insert_export_configuration", side_effect=SupabaseNotConfigured("Supabase is not configured on the server")):
            response = self.client.post("/api/export-config", json=self.payload, headers=self.auth_headers)
        self.assertEqual(response.status_code, 503)
        self.assertIn("not configured", response.get_json()["error"])



    def test_save_configuration_requires_authentication(self):
        with patch("app.insert_export_configuration") as insert:
            response = self.client.post("/api/export-config", json=self.payload)
        self.assertEqual(response.status_code, 401)
        insert.assert_not_called()

    def test_latest_configuration_requires_authentication(self):
        response = self.client.get("/api/export-config/latest")
        self.assertEqual(response.status_code, 401)

    def test_latest_configuration_returns_record(self):
        record = dict(self.payload)
        record["environment"] = "development"
        with patch("app.fetch_latest_export_configuration", return_value=record) as fetch:
            response = self.client.get("/api/export-config/latest", headers=self.auth_headers)
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.get_json()["record"]["client_key"], "exampleclient")
        self.assertEqual(fetch.call_args.args[1], "test-user-token")



    def test_current_user_requires_authentication(self):
        response = self.client.get("/api/export-config/current-user")
        self.assertEqual(response.status_code, 401)

    def test_current_user_returns_role(self):
        user = {"email": "admin@example.com", "role": "admin"}
        with patch("app.fetch_current_export_config_user", return_value=user) as fetch_user:
            response = self.client.get("/api/export-config/current-user", headers=self.auth_headers)
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.get_json()["user"]["role"], "admin")
        fetch_user.assert_called_once_with("test-user-token")

    def test_admin_page_is_available(self):
        response = self.client.get("/admin")
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response.headers["Location"], "/#settings")

    def test_admin_users_requires_authentication(self):
        response = self.client.get("/api/admin/export-config-users")
        self.assertEqual(response.status_code, 401)

    def test_admin_add_user_success(self):
        with patch("app.add_export_configuration_user") as add_user:
            response = self.client.post(
                "/api/admin/export-config-users",
                json={"email": "NEWUSER@example.com"},
                headers=self.auth_headers,
            )
        self.assertEqual(response.status_code, 201)
        add_user.assert_called_once_with("newuser@example.com", "test-user-token", "user")


    def test_admin_update_user_success(self):
        with patch("app.update_export_configuration_user") as update_user:
            response = self.client.put(
                "/api/admin/export-config-users",
                json={"old_email": "old@example.com", "new_email": "NEW@example.com", "role": "admin"},
                headers=self.auth_headers,
            )
        self.assertEqual(response.status_code, 200)
        update_user.assert_called_once_with("old@example.com", "new@example.com", "test-user-token", "admin")

    def test_admin_delete_user_success(self):
        with patch("app.delete_export_configuration_user") as delete_user:
            response = self.client.delete(
                "/api/admin/export-config-users",
                json={"email": "USER@example.com"},
                headers=self.auth_headers,
            )
        self.assertEqual(response.status_code, 200)
        delete_user.assert_called_once_with("user@example.com", "test-user-token")

    def test_user_management_ui_is_present(self):
        response = self.client.get("/admin/users")
        self.assertEqual(response.status_code, 302)
        response = self.client.get("/")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"User Management", response.data)
        self.assertIn(b"createUserButton", response.data)
        self.assertIn(b"settingsNavLink", response.data)
        self.assertIn(b"settingsView", response.data)
        self.assertIn(b"Rules Hub Tools", response.data)
        with open("static/admin.js", encoding="utf-8") as handle:
            javascript = handle.read()
        self.assertIn("updateUser", javascript)
        self.assertIn("deleteUser", javascript)
        self.assertIn("sendUserPasswordReset", javascript)
        self.assertIn("newUserRole", javascript)
        self.assertIn("loadCurrentUser", javascript)
        self.assertIn(b"currentUserSummary", response.data)
        self.assertIn(b"<th>Role</th>", response.data)

    def test_import_configuration_ui_is_present(self):
        with open("templates/index.html", encoding="utf-8") as handle:
            html = handle.read()
        with open("static/app.js", encoding="utf-8") as handle:
            javascript = handle.read()
        self.assertIn('id="importConfigButton"', html)
        self.assertIn('id="configImportInput"', html)
        self.assertIn('data-import-default', html)
        self.assertIn("data.clientNames", javascript)
        self.assertIn("data.siteNames", javascript)
        self.assertIn("entriesFromConfigObject", javascript)
        self.assertIn("EXPORT_CONFIG_SAVED_KEY", javascript)
        self.assertIn("restoreStoredConfiguration", javascript)
        self.assertIn("validAccessToken", javascript)
        self.assertIn("supabaseAuthRequest", javascript)
        self.assertIn('id="configSignInButton"', html)
        self.assertIn('data-import-default="draft"', html)
        self.assertIn("STATUS_DRAFT_MIGRATION_KEY", javascript)
        self.assertIn('id="configResetPasswordButton"', html)
        self.assertIn('id="passwordResetPanel"', html)
        self.assertIn("consumeRecoveryToken", javascript)
        self.assertIn("updatePasswordFromRecovery", javascript)


if __name__ == "__main__":
    unittest.main()
