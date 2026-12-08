import io
import json
import os
import unittest
from unittest.mock import patch

from openpyxl import Workbook

from app import app
from color_converter import convert_color_workbook
from converter import convert_workbook
from sap_tasks_converter import convert_sap_tasks_workbook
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


class ColorConverterTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with open("COLOR-input-template.xlsx", "rb") as handle:
            cls.input_bytes = handle.read()
        cls.trf, cls.preview = convert_color_workbook(cls.input_bytes, {})

    def test_generates_ten_consistent_color_rules(self):
        self.assertEqual(self.preview["ruleCount"], 10)
        self.assertEqual(self.preview["inputRows"], 66)
        self.assertEqual(self.preview["actionableClauses"], 66)
        self.assertEqual(self.preview["warningCount"], 0)
        self.assertEqual(len(self.trf["rules"]), 10)
        for rule in self.trf["rules"]:
            table = rule["actions"][0]["config"]["decisionTable"]
            self.assertEqual(len(table["rows"]), 66)
        names = [rule["details"]["name"] for rule in self.trf["rules"]]
        self.assertEqual(names[0], "TEST Color10")
        self.assertEqual(names[-1], "TEST Color01")

    def test_color_rule_shape_and_slot_fields(self):
        first = self.trf["rules"][0]
        last = self.trf["rules"][-1]
        first_cfg = first["actions"][0]["config"]
        last_cfg = last["actions"][0]["config"]
        self.assertEqual(first_cfg["ruleTable"]["inputFields"], ["Color10", "Ink 10", "Spot Color10"])
        self.assertEqual(last_cfg["ruleTable"]["inputFields"], ["Color01", "Ink 1", "Spot Color1"])
        self.assertEqual(
            last_cfg["ruleTable"]["outputFields"],
            ["jobs.technical.colorRotation.colorName1", "jobs.technical.colorRotation.colorBook1"],
        )
        self.assertEqual(first_cfg["hitPolicy"], "FIRST")
        rows = last_cfg["decisionTable"]["rows"]
        self.assertIn("CYAN", rows[0]["conditions"]["in_color01"])
        self.assertEqual(rows[0]["results"]["out_color_name1"], 'FEEL:"CYAN"')
        self.assertIn("^(C|M|Y|K)$", rows[-2]["conditions"]["in_spot_color1"])
        self.assertIn('then "CYAN"', rows[-2]["results"]["out_color_name1"])
        self.assertEqual(rows[-1]["results"]["out_color_name1"], "FEEL:null")
        self.assertEqual(rows[-1]["results"]["out_color_book1"], "FEEL:null")

    def test_color_metadata_is_editable(self):
        trf, _ = convert_color_workbook(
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
        self.assertEqual(first["details"]["name"], "ACME Color10")
        self.assertEqual(first["status"], "draft")
        self.assertEqual(first["appliesTo"]["clients"], ["acme"])
        self.assertEqual(first["appliesTo"]["sites"], ["9001"])
        self.assertEqual(trf["clientNames"], {"acme": "Acme Foods"})

    def test_color_preview_api_and_ui_are_present(self):
        app.config["TESTING"] = True
        client = app.test_client()
        response = client.post(
            "/api/color/preview",
            data={"file": (io.BytesIO(self.input_bytes), "COLOR-input-template.xlsx")},
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        payload = response.get_json()
        self.assertEqual(payload["ruleCount"], 10)
        self.assertEqual(payload["inputRows"], 66)

        page = client.get("/")
        self.assertEqual(page.status_code, 200)
        self.assertIn(b"Color Tools", page.data)
        self.assertIn(b"colorNavLink", page.data)
        self.assertIn(b"colorView", page.data)
        self.assertIn(b"colorFileInput", page.data)
        with open("static/color.js", encoding="utf-8") as handle:
            javascript = handle.read()
        self.assertIn("/api/color/preview", javascript)
        self.assertIn("/api/color/generate", javascript)


class SapTasksConverterTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with open("SAP-Tasks-input-template.xlsx", "rb") as handle:
            cls.input_bytes = handle.read()
        cls.trf, cls.preview = convert_sap_tasks_workbook(cls.input_bytes, {})

    def test_generates_one_sap_tasks_rule_with_five_input_states(self):
        self.assertEqual(self.preview["ruleCount"], 1)
        self.assertEqual(self.preview["inputRows"], 3)
        self.assertEqual(self.preview["actionableClauses"], 5)
        self.assertEqual(self.preview["warningCount"], 0)
        self.assertEqual(len(self.trf["rules"]), 1)
        table = self.trf["rules"][0]["actions"][0]["config"]["decisionTable"]
        self.assertEqual(len(table["rows"]), 5)
        self.assertEqual(len(table["outputs"]), 14)

    def test_sap_tasks_conditions_and_outputs_match_expected_shape(self):
        rule = self.trf["rules"][0]
        config = rule["actions"][0]["config"]
        self.assertEqual(config["ruleTable"]["inputFields"], ["Site ID"])
        self.assertEqual(config["ruleTable"]["outputFields"][:2], ["SAP Task 1", "SAP Task 2"])
        self.assertIn("SAP Billable Material 1", config["ruleTable"]["outputFields"])
        self.assertIn("action_taken", [output["field"] for output in config["decisionTable"]["outputs"]])
        rows = config["decisionTable"]["rows"]
        self.assertEqual(rows[0]["conditions"]["in_site_id"], "FEEL:? = null")
        self.assertEqual(rows[1]["conditions"]["in_site_id"], 'FEEL:? = ""')
        self.assertEqual(rows[2]["conditions"]["in_site_id"], 'FEEL:? != null and matches(?, "^\\\\s*$")')
        self.assertEqual(rows[3]["conditions"]["in_site_id"], 'FEEL:? != null and not(matches(?, "^\\\\s*$"))')
        self.assertEqual(rows[4]["conditions"]["in_site_id"], "-")
        first_results = rows[0]["results"]
        self.assertEqual(first_results["out_sap_task_1"], 'FEEL:"Example Task 01"')
        self.assertEqual(first_results["out_sap_billable_material_1"], 'FEEL:"10001"')
        self.assertIn("assigned default SAP tasks and billable material 10001", first_results["out_action_taken"])
        row_descriptions = [row["description"] for row in config["ruleTable"]["rowValues"]]
        self.assertEqual(row_descriptions[0], "When Site ID is empty, assign the standard set of 12 SAP tasks and billable material 10001")
        self.assertEqual(row_descriptions[4], "For any other value of Site ID, assign the standard set of 12 SAP tasks and billable material 10001")

    def test_sap_tasks_metadata_is_editable(self):
        trf, _ = convert_sap_tasks_workbook(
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
        self.assertEqual(first["details"]["name"], "ACME SAP Tasks, Billables")
        self.assertEqual(first["status"], "draft")
        self.assertEqual(first["appliesTo"]["clients"], ["acme"])
        self.assertEqual(first["appliesTo"]["sites"], ["9001"])
        self.assertEqual(trf["clientNames"], {"acme": "Acme Foods"})

    def test_sap_tasks_preview_api_and_ui_are_present(self):
        app.config["TESTING"] = True
        client = app.test_client()
        response = client.post(
            "/api/sap-tasks/preview",
            data={"file": (io.BytesIO(self.input_bytes), "SAP-Tasks-input-template.xlsx")},
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        payload = response.get_json()
        self.assertEqual(payload["ruleCount"], 1)
        self.assertEqual(payload["actionableClauses"], 5)

        page = client.get("/")
        self.assertEqual(page.status_code, 200)
        self.assertIn(b"SAP Task Tools", page.data)
        self.assertIn(b"sapTasksNavLink", page.data)
        self.assertIn(b"sapTasksView", page.data)
        self.assertIn(b"sapTasksFileInput", page.data)
        self.assertEqual(page.data.count(b'id="settingsNavLink"'), 1)
        self.assertIn(b'<div class="top-actions">\n      <button class="nav-link settings-link" id="settingsNavLink"', page.data)
        self.assertIn(b'class="settings-icon"', page.data)
        self.assertEqual(page.data.count(b'class="workflow-step"'), 9)
        self.assertEqual(page.data.count(b'data-tooltip="DOWNLOAD"'), 3)
        self.assertEqual(page.data.count(b'data-tooltip="UPLOAD"'), 3)
        self.assertEqual(page.data.count(b'data-tooltip="GENERATE"'), 3)
        self.assertEqual(page.data.count(b'data-step-target="template"'), 3)
        self.assertEqual(page.data.count(b'data-step-target="file"'), 3)
        self.assertEqual(page.data.count(b'data-step-target="download"'), 3)
        with open("static/styles.css", encoding="utf-8") as handle:
            styles = handle.read()
        self.assertIn("content: attr(data-tooltip)", styles)
        with open("static/app.js", encoding="utf-8") as handle:
            navigation_javascript = handle.read()
        self.assertIn("bindWorkflowStepHighlights", navigation_javascript)
        self.assertIn("step-highlight-", navigation_javascript)
        with open("static/sap_tasks.js", encoding="utf-8") as handle:
            javascript = handle.read()
        self.assertIn("/api/sap-tasks/preview", javascript)
        self.assertIn("/api/sap-tasks/generate", javascript)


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


COLOR_HEADERS = ["Input : Color01", "Input : Ink 1", "Input : Spot Color 1", "OUTPUT : colorName1", "OUTPUT : colorBook1"]
SAP_HEADERS = ["INPUT: Site ID", "OUTPUT (SAP Task 1)", "OUTPUT (SAP Billable Material1)"]


def workbook_bytes(rows):
    wb = Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def with_declared_dimension(data, ref):
    import re
    import zipfile

    source = zipfile.ZipFile(io.BytesIO(data))
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as target:
        for item in source.infolist():
            content = source.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                content = re.sub(rb'<dimension ref="[^"]*"', b'<dimension ref="' + ref.encode() + b'"', content)
            target.writestr(item, content)
    return buffer.getvalue()


def color01_rows(rows):
    _, preview = convert_color_workbook(workbook_bytes([COLOR_HEADERS] + rows), {}, color_count=1)
    return preview, preview["firstRulePreview"]["actions"][0]["config"]["decisionTable"]["rows"]


class ColorReviewFixTests(unittest.TestCase):
    def test_missing_operand_is_skipped_instead_of_wildcard(self):
        preview, rows = color01_rows(
            [
                ["contains", "any value", "any value", "CYAN", "PROCESS"],
                ["equals MAGENTA", "any value", "any value", "MAGENTA", "PROCESS"],
            ]
        )
        self.assertEqual(preview["skippedRows"], 1)
        self.assertEqual(preview["warningCount"], 1)
        self.assertEqual(len(rows), 1)
        self.assertIn("MAGENTA", rows[0]["conditions"]["in_color01"])

    def test_catchall_is_emitted_after_specific_rows(self):
        _, rows = color01_rows(
            [
                ["any other value (evaluate last)", "any other value (evaluate last)", "any other value (evaluate last)", "null", "null"],
                ["equals CYAN", "any value", "any value", "CYAN", "PROCESS"],
                ["equals MAGENTA", "any value", "any value", "MAGENTA", "PROCESS"],
            ]
        )
        self.assertIn("CYAN", rows[0]["conditions"]["in_color01"])
        self.assertIn("MAGENTA", rows[1]["conditions"]["in_color01"])
        self.assertEqual(rows[2]["conditions"]["in_color01"], "-")
        self.assertEqual(rows[2]["results"]["out_color_name1"], "FEEL:null")

    def test_pantone_extraction_trims_input(self):
        _, rows = color01_rows(
            [["starts with P and ends with C", "any value", "any value", "P + space + middle content extracted from Color01 + space + C", "EXAMPLE C"]]
        )
        expression = rows[0]["results"]["out_color_name1"]
        self.assertIn('upper case(replace(', expression)
        self.assertIn('"^\\\\s+|\\\\s+$", ""))', expression)

    def test_prefix_without_exclusions_has_no_implicit_exclusions(self):
        _, rows = color01_rows([["starts with P and ends with C", "any value", "any value", "Color01 (uppercase)", "EXAMPLE C"]])
        condition = rows[0]["conditions"]["in_color01"]
        self.assertNotIn("PANTONE", condition)
        self.assertNotIn("PMS", condition)

    def test_explicit_exclusions_are_compiled(self):
        _, rows = color01_rows(
            [["starts with P (excluding PANTONE and PMS) and ends with C", "any value", "any value", "Color01 (uppercase)", "EXAMPLE C"]]
        )
        condition = rows[0]["conditions"]["in_color01"]
        self.assertIn('not(matches(upper case(replace(?, "^\\\\s+|\\\\s+$", "")), "^PANTONE.*"))', condition)
        self.assertIn('"^PMS.*"', condition)

    def test_spaced_exclusions_are_removed_from_prefix(self):
        _, rows = color01_rows(
            [["starts with P ( excluding PANTONE ) and ends with C", "any value", "any value", "Color01 (uppercase)", "EXAMPLE C"]]
        )
        condition = rows[0]["conditions"]["in_color01"]
        self.assertIn('"^P.*C$"', condition)
        self.assertIn('"^PANTONE.*"', condition)

    def test_multi_character_suffix_is_preserved(self):
        _, rows = color01_rows([["starts with P and ends with 2X", "any value", "any value", "Color01 (uppercase)", "EXAMPLE"]])
        self.assertIn('"^P.*2X$"', rows[0]["conditions"]["in_color01"])

    def test_book_suffix_keeps_compatible_explicit_suffix(self):
        preview, rows = color01_rows([["starts with P and ends with 2C", "any value", "any value", "Color01 (uppercase)", "EXAMPLE C"]])
        self.assertEqual(preview["warningCount"], 0)
        self.assertIn('"^P.*2C$"', rows[0]["conditions"]["in_color01"])

    def test_book_suffix_overrides_conflicting_suffix(self):
        preview, rows = color01_rows([["starts with P and ends with U", "any value", "any value", "Color01 (uppercase)", "EXAMPLE C"]])
        self.assertEqual(preview["warningCount"], 1)
        self.assertIn('"^P.*C$"', rows[0]["conditions"]["in_color01"])

    def test_pantone_extraction_uses_output_suffix(self):
        _, rows = color01_rows(
            [["starts with P and ends with 2C", "any value", "any value", "P + space + middle content extracted from Color01 + space + C", "EXAMPLE C"]]
        )
        self.assertIn('"^P.*2C$"', rows[0]["conditions"]["in_color01"])
        expression = rows[0]["results"]["out_color_name1"]
        self.assertTrue(expression.endswith('"\\\\s*C$", "") + " C"'), expression)

    def test_sparse_workbook_is_rejected(self):
        wb = Workbook()
        ws = wb.active
        ws.append(COLOR_HEADERS)
        ws.cell(1000000, 1).value = "equals CYAN"
        buffer = io.BytesIO()
        wb.save(buffer)
        with self.assertRaises(ValueError):
            convert_color_workbook(buffer.getvalue(), {}, color_count=1)


    def test_understated_dimension_still_reads_all_rows(self):
        rows = [COLOR_HEADERS] + [["equals " + name, "any value", "any value", name, "PROCESS"] for name in ("CYAN", "MAGENTA", "YELLOW")]
        _, preview = convert_color_workbook(with_declared_dimension(workbook_bytes(rows), "A1:E2"), {}, color_count=1)
        self.assertEqual(preview["inputRows"], 3)


class SapTasksReviewFixTests(unittest.TestCase):
    def sap_rows(self, rows):
        _, preview = convert_sap_tasks_workbook(workbook_bytes([SAP_HEADERS] + rows), {})
        return preview["firstRulePreview"]["actions"][0]["config"]["decisionTable"]["rows"]

    def test_combined_empty_or_exists_keeps_both_states(self):
        rows = self.sap_rows([["empty or exists", "Prep", "10001"], ["any other value", "Review", "10002"]])
        conditions = [row["conditions"]["in_site_id"] for row in rows]
        self.assertEqual(conditions[0], "FEEL:? = null")
        self.assertEqual(conditions[1], 'FEEL:? != null and not(matches(?, "^\\\\s*$"))')
        self.assertEqual(conditions[2], "-")
        self.assertEqual(rows[0]["results"]["out_sap_task_1"], 'FEEL:"Prep"')

    def test_negated_state_is_not_emitted(self):
        rows = self.sap_rows([["EXISTS (not empty)", "Prep", "10001"], ["any other value", "Review", "10002"]])
        conditions = [row["conditions"]["in_site_id"] for row in rows]
        self.assertEqual(conditions, ['FEEL:? != null and not(matches(?, "^\\\\s*$"))', "-"])

    def test_negation_words_are_recognized(self):
        from sap_tasks_converter import states_for_condition

        self.assertEqual(states_for_condition("exists and is not blank"), ["exists"])
        self.assertEqual(states_for_condition("exists and isn't empty"), ["exists"])
        self.assertEqual(states_for_condition("non-empty"), ["exists"])
        self.assertEqual(states_for_condition("not empty"), ["exists"])
        self.assertEqual(states_for_condition("is not blank"), ["exists"])
        self.assertEqual(states_for_condition("isn't empty"), ["exists"])
        self.assertEqual(states_for_condition("empty or not empty"), ["null", "exists"])
        self.assertEqual(states_for_condition("not exists"), [])
        self.assertEqual(states_for_condition("whitespace and not empty"), ["whitespace"])
        self.assertEqual(states_for_condition("not exists or not empty"), ["exists"])
        self.assertEqual(states_for_condition("Site No. exists"), ["exists"])
        self.assertEqual(states_for_condition("exists and isn\u2019t blank"), ["exists"])
        self.assertEqual(states_for_condition("Site T exists"), ["exists"])
        self.assertEqual(states_for_condition("Site T exists and isn't empty"), ["exists"])
        self.assertEqual(states_for_condition("empty, blank or whitespace"), ["null", "blank", "whitespace"])

    def test_values_without_output_header_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "Row 2 has a value in column 5"):
            self.sap_rows([["EXISTS", "Prep", "10001", None, "Unlabeled Task"]])

    def test_falsy_values_without_output_header_are_rejected(self):
        for value in (0, False):
            with self.assertRaisesRegex(ValueError, "Row 2 has a value in column 4"):
                self.sap_rows([["EXISTS", "Prep", "10001", value]])

    def test_empty_trailing_header_cells_are_ignored(self):
        wb = Workbook()
        ws = wb.active
        for row in [SAP_HEADERS, ["EXISTS", "Prep", "10001"], ["any other value", "Review", "10002"]]:
            ws.append(row)
        ws.cell(1, 10).number_format = "0.00"
        buffer = io.BytesIO()
        wb.save(buffer)
        _, preview = convert_sap_tasks_workbook(buffer.getvalue(), {})
        self.assertEqual(preview["inputRows"], 2)

    def test_understated_dimension_still_reads_all_rows(self):
        rows = [SAP_HEADERS, ["EXISTS", "Prep", "10001"], ["empty", "Hold", "10003"], ["any other value", "Review", "10002"]]
        _, preview = convert_sap_tasks_workbook(with_declared_dimension(workbook_bytes(rows), "A1:B2"), {})
        self.assertEqual(preview["inputRows"], 3)

    def test_catchall_is_emitted_last(self):
        rows = self.sap_rows([["any other value (PROCESS LAST)", "Review", "10002"], ["EXISTS", "Prep", "10001"]])
        self.assertEqual(rows[0]["results"]["out_sap_task_1"], 'FEEL:"Prep"')
        self.assertEqual(rows[-1]["conditions"]["in_site_id"], "-")
        self.assertEqual(rows[-1]["results"]["out_sap_task_1"], 'FEEL:"Review"')

    def test_wide_sparse_workbook_is_rejected(self):
        wb = Workbook()
        ws = wb.active
        ws.append(SAP_HEADERS)
        ws.cell(2, 16000).value = "x"
        buffer = io.BytesIO()
        wb.save(buffer)
        with self.assertRaises(ValueError):
            convert_sap_tasks_workbook(buffer.getvalue(), {})


if __name__ == "__main__":
    unittest.main()
