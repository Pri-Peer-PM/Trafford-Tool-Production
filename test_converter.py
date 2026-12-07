import io
import json
import os
import re
import time
import unittest
import zipfile
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from app import app
from color_converter import convert_color_workbook, parse_color_workbook
from converter import MAX_WORKBOOK_ROWS, convert_workbook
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


def edited_template(path, edit):
    wb = load_workbook(path)
    edit(wb.active)
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def with_dimension(file_bytes, dimension):
    source = zipfile.ZipFile(io.BytesIO(file_bytes))
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = re.sub(rb'<dimension ref="[^"]*"', b'<dimension ref="' + dimension.encode() + b'"', data)
            target.writestr(item, data)
    return buffer.getvalue()


def color01_rows(trf):
    return trf["rules"][-1]["actions"][0]["config"]["decisionTable"]["rows"]


class ColorConverterTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with open("COLOR-input-template.xlsx", "rb") as handle:
            cls.input_bytes = handle.read()
        cls.trf, cls.preview = convert_color_workbook(cls.input_bytes, {})

    def test_generates_ten_consistent_color_rules(self):
        self.assertEqual(self.preview["ruleCount"], 10)
        self.assertEqual(self.preview["inputRows"], 9)
        self.assertEqual(self.preview["actionableClauses"], 9)
        self.assertEqual(self.preview["warningCount"], 0)
        self.assertEqual(len(self.trf["rules"]), 10)
        for rule in self.trf["rules"]:
            table = rule["actions"][0]["config"]["decisionTable"]
            self.assertEqual(len(table["rows"]), 9)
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
        self.assertEqual(payload["inputRows"], 9)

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


    def test_incomplete_condition_is_skipped_instead_of_wildcard(self):
        def edit(ws):
            ws.cell(2, 1).value = "contains"
            ws.cell(3, 1).value = "starts with P and ends with"

        trf, preview = convert_color_workbook(edited_template("COLOR-input-template.xlsx", edit), {})
        self.assertEqual(preview["actionableClauses"], 7)
        self.assertEqual(preview["warningCount"], 2)
        rows = color01_rows(trf)
        self.assertEqual(len(rows), 7)
        for row in rows[:-1]:
            self.assertNotEqual(set(row["conditions"].values()), {"-"})

    def test_catchall_row_is_emitted_last(self):
        def edit(ws):
            values = [[cell.value for cell in row] for row in ws.iter_rows(min_row=2)]
            values.insert(0, values.pop())
            for row_idx, row in enumerate(values, 2):
                for col_idx, value in enumerate(row, 1):
                    ws.cell(row_idx, col_idx).value = value

        trf, _ = convert_color_workbook(edited_template("COLOR-input-template.xlsx", edit), {})
        rows = color01_rows(trf)
        self.assertIn("CYAN", rows[0]["conditions"]["in_color01"])
        self.assertEqual(set(rows[-1]["conditions"].values()), {"-"})
        rule_rows = trf["rules"][-1]["actions"][0]["config"]["ruleTable"]["rowValues"]
        self.assertTrue(rule_rows[-1]["inputs"][0].startswith("any other value"))

    def test_pantone_extraction_trims_input_and_has_no_implicit_exclusions(self):
        rows = color01_rows(self.trf)
        pantone = next(row for row in rows if "out_color_name1" in row["results"] and row["results"]["out_color_name1"].startswith('FEEL:"P "'))
        self.assertIn('replace(upper case(replace(', pantone["results"]["out_color_name1"])
        self.assertNotIn("PANTONE", pantone["conditions"]["in_color01"])
        self.assertNotIn("PMS", pantone["conditions"]["in_color01"])

    def test_explicit_exclusions_and_full_suffix_are_preserved(self):
        def edit(ws):
            ws.cell(7, 1).value = "starts with P (excluding PANTONE, PMS) and ends with 2X"
            ws.cell(7, 5).value = "EXAMPLE BOOK"

        clauses, _, warnings = parse_color_workbook(edited_template("COLOR-input-template.xlsx", edit))
        clause = next(item for item in clauses if item.row_number == 7)
        self.assertEqual(warnings, [])
        self.assertEqual(clause.prefix, "P")
        self.assertEqual(clause.suffix, "2X")
        self.assertEqual(clause.exclusions, ["PANTONE", "PMS"])
        trf, _ = convert_color_workbook(edited_template("COLOR-input-template.xlsx", edit), {})
        condition = color01_rows(trf)[5]["conditions"]["in_color01"]
        self.assertIn('"^P.*2X$"', condition)
        self.assertIn('not(matches(upper case(replace(?, "^\\\\s+|\\\\s+$", "")), "^PANTONE.*"))', condition)
        self.assertIn('"^PMS.*"', condition)

    def test_understated_dimension_does_not_drop_rows(self):
        _, preview = convert_color_workbook(with_dimension(self.input_bytes, "A1:E2"), {})
        self.assertEqual(preview["inputRows"], 9)

    def test_sparse_workbook_is_bounded(self):
        def edit(ws):
            ws.cell(1000000, 1).value = "contains RED"
            ws.cell(1000000, 4).value = "RED"
            ws.cell(1000000, 5).value = "PROCESS"

        started = time.monotonic()
        _, preview = convert_color_workbook(edited_template("COLOR-input-template.xlsx", edit), {})
        self.assertEqual(preview["inputRows"], 10)
        self.assertLess(time.monotonic() - started, 2)

        wb = Workbook()
        ws = wb.active
        ws.append(["Input : Color01", "Input : Ink 1", "Input : Spot Color 1", "OUTPUT : colorName1", "OUTPUT : colorBook1"])
        for _ in range(MAX_WORKBOOK_ROWS + 1):
            ws.append(["contains RED", "any value", "any value", "RED", "PROCESS"])
        buffer = io.BytesIO()
        wb.save(buffer)
        with self.assertRaises(ValueError):
            convert_color_workbook(buffer.getvalue(), {})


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


    def test_combined_exists_condition_keeps_all_states(self):
        def edit(ws):
            ws.cell(2, 1).value = "empty or exists"
            ws.delete_rows(3)

        trf, preview = convert_sap_tasks_workbook(edited_template("SAP-Tasks-input-template.xlsx", edit), {})
        self.assertEqual(preview["rows"][0]["states"], ["null", "exists"])
        rows = trf["rules"][0]["actions"][0]["config"]["decisionTable"]["rows"]
        self.assertEqual(rows[0]["conditions"]["in_site_id"], "FEEL:? = null")
        self.assertEqual(rows[1]["conditions"]["in_site_id"], 'FEEL:? != null and not(matches(?, "^\\\\s*$"))')
        self.assertEqual(rows[2]["conditions"]["in_site_id"], "-")

    def test_negated_states_are_flagged(self):
        def edit(ws):
            ws.cell(2, 1).value = "empty, blank or whitespace (no value)"
            ws.cell(3, 1).value = "exists and is not blank"

        _, preview = convert_sap_tasks_workbook(edited_template("SAP-Tasks-input-template.xlsx", edit), {})
        self.assertEqual(preview["rows"][0]["states"], ["null", "blank", "whitespace"])
        self.assertEqual(preview["rows"][1]["states"], [])
        self.assertEqual(preview["skippedRows"], 1)
        self.assertEqual(preview["warningCount"], 1)

    def test_negated_alternatives_are_flagged(self):
        from sap_tasks_converter import states_for_condition

        self.assertEqual(states_for_condition("exists and is not (blank or whitespace)"), [])
        self.assertEqual(states_for_condition("whitespace and not blank"), [])
        self.assertEqual(states_for_condition("empty or blank (no value)"), ["null", "blank"])
        self.assertEqual(states_for_condition("empty (no value), blank or whitespace"), ["null", "blank", "whitespace"])
        self.assertEqual(states_for_condition("exists (except 0000) or blank"), [])
        self.assertEqual(states_for_condition("exists except 0000"), [])
        self.assertEqual(states_for_condition("no value exists"), [])
        self.assertEqual(states_for_condition("empty, blank or whitespace (no Site ID provided)"), ["null", "blank", "whitespace"])

    def test_values_without_output_header_are_rejected(self):
        def edit(ws):
            ws.cell(1, 14).value = None

        with self.assertRaises(ValueError):
            convert_sap_tasks_workbook(edited_template("SAP-Tasks-input-template.xlsx", edit), {})

    def test_whitespace_beyond_output_headers_is_ignored(self):
        def edit(ws):
            ws.cell(2, 15).value = "   "

        _, preview = convert_sap_tasks_workbook(edited_template("SAP-Tasks-input-template.xlsx", edit), {})
        self.assertEqual(preview["actionableClauses"], 5)

    def test_sap_catchall_row_is_emitted_last(self):
        def edit(ws):
            fallback = [cell.value for cell in ws[4]]
            ws.delete_rows(4)
            ws.insert_rows(2)
            for col_idx, value in enumerate(fallback, 1):
                ws.cell(2, col_idx).value = value

        trf, _ = convert_sap_tasks_workbook(edited_template("SAP-Tasks-input-template.xlsx", edit), {})
        config = trf["rules"][0]["actions"][0]["config"]
        conditions = [row["conditions"]["in_site_id"] for row in config["decisionTable"]["rows"]]
        self.assertEqual(conditions[0], "FEEL:? = null")
        self.assertEqual(conditions[-1], "-")
        self.assertEqual(config["ruleTable"]["rowValues"][-1]["inputs"], ["any value"])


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
