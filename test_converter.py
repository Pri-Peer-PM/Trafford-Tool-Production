import io
import json
import os
import re
import unittest
import zipfile
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from app import app
from color_converter import convert_color_workbook
from converter import bounded_sheet_rows, convert_workbook
from sap_tasks_converter import convert_sap_tasks_workbook, states_for_condition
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


def workbook_bytes(rows):
    workbook = Workbook()
    sheet = workbook.active
    for row in rows:
        sheet.append(row)
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def template_rows(path):
    return [list(row) for row in load_workbook(path).active.iter_rows(values_only=True)]


def color01_rows(trf):
    return trf["rules"][-1]["actions"][0]["config"]["decisionTable"]["rows"]


class ColorConverterReviewFixTests(unittest.TestCase):
    def setUp(self):
        self.rows = template_rows("COLOR-input-template.xlsx")

    def convert_rows(self, rows):
        return convert_color_workbook(workbook_bytes(rows), {})

    def test_incomplete_condition_is_skipped_instead_of_wildcard(self):
        self.rows[1][0] = "contains"
        trf, preview = self.convert_rows(self.rows)
        self.assertEqual(preview["skippedRows"], 1)
        self.assertTrue(any("could not parse color condition" in warning for warning in preview["warnings"]))
        rows = color01_rows(trf)
        self.assertEqual(len(rows), 8)
        self.assertNotEqual(rows[0]["results"]["out_color_name1"], 'FEEL:"CYAN"')
        wildcard_rows = [row for row in rows if all(value == "-" for value in row["conditions"].values())]
        self.assertEqual(len(wildcard_rows), 1)
        self.assertIs(wildcard_rows[0], rows[-1])

    def test_catchall_row_is_evaluated_last_when_sorted_first(self):
        header, body = self.rows[0], self.rows[1:]
        trf, _ = self.convert_rows([header, body[-1]] + body[:-1])
        rows = color01_rows(trf)
        self.assertTrue(all(value == "-" for value in rows[-1]["conditions"].values()))
        self.assertEqual(rows[-1]["results"]["out_color_name1"], "FEEL:null")
        self.assertIn("CYAN", rows[0]["conditions"]["in_color01"])
        rule_rows = trf["rules"][-1]["actions"][0]["config"]["ruleTable"]["rowValues"]
        self.assertEqual(rule_rows[-1]["outputs"], ["null", "null"])

    def test_pantone_extraction_uses_trimmed_value(self):
        trf, _ = self.convert_rows(self.rows)
        pantone = color01_rows(trf)[5]["results"]["out_color_name1"]
        self.assertIn('replace(replace(upper case(replace(', pantone)
        self.assertIn('"^\\\\s+|\\\\s+$", "")), "^P', pantone)

    def test_prefix_condition_has_no_implicit_exclusions(self):
        trf, _ = self.convert_rows(self.rows)
        condition = color01_rows(trf)[5]["conditions"]["in_color01"]
        self.assertNotIn("PANTONE", condition)
        self.assertNotIn("PMS", condition)

    def test_explicit_prefix_exclusions_are_compiled(self):
        self.rows[6][0] = "starts with P (excluding PANTONE, PMS) and ends with C (case-insensitive)"
        trf, preview = self.convert_rows(self.rows)
        self.assertEqual(preview["warningCount"], 0)
        condition = color01_rows(trf)[5]["conditions"]["in_color01"]
        self.assertIn('not(matches(upper case(replace(?, "^\\\\s+|\\\\s+$", "")), "^PANTONE.*"))', condition)
        self.assertIn('"^PMS.*"', condition)

    def test_multi_character_suffix_is_preserved(self):
        self.rows[6][0] = "starts with P and ends with 2X"
        self.rows[6][4] = "EXAMPLE BOOK"
        trf, _ = self.convert_rows(self.rows)
        row = color01_rows(trf)[5]
        self.assertIn('"^P.*2X$"', row["conditions"]["in_color01"])
        self.assertTrue(row["results"]["out_color_name1"].endswith('+ " 2X"'))

    def test_sparse_workbook_and_row_count_are_bounded(self):
        workbook = Workbook()
        sheet = workbook.active
        for row in self.rows:
            sheet.append(row)
        sheet.cell(1048576, 5).value = None
        sheet.cell(1048576, 5).number_format = "0"
        buffer = io.BytesIO()
        workbook.save(buffer)
        with self.assertRaisesRegex(ValueError, "at most 5000 rows"):
            convert_color_workbook(buffer.getvalue(), {})

        too_many = [self.rows[0]] + [self.rows[1]] * 501
        with self.assertRaisesRegex(ValueError, "at most 500 input rows"):
            self.convert_rows(too_many)


class BoundedSheetRowsTests(unittest.TestCase):
    def test_rows_past_limit_are_rejected_without_dimensions(self):
        class NoDimensionSheet:
            max_row = None

            def reset_dimensions(self):
                pass

            def iter_rows(self, min_row=1, values_only=True, **kwargs):
                for _ in range(min_row, 5003):
                    yield ("value",)

        with self.assertRaisesRegex(ValueError, "at most 5000 rows"):
            list(bounded_sheet_rows(NoDimensionSheet(), "Color Tools", min_row=2))

    def test_rows_past_understated_dimension_are_read(self):
        rows = template_rows("COLOR-input-template.xlsx")
        workbook = Workbook()
        sheet = workbook.active
        for row in rows:
            sheet.append(row)
        buffer = io.BytesIO()
        workbook.save(buffer)
        with zipfile.ZipFile(buffer) as source:
            entries = {name: source.read(name) for name in source.namelist()}
        sheet_xml = entries["xl/worksheets/sheet1.xml"].decode()
        entries["xl/worksheets/sheet1.xml"] = re.sub(r'<dimension ref="[^"]+"', '<dimension ref="A1:E2"', sheet_xml).encode()
        patched = io.BytesIO()
        with zipfile.ZipFile(patched, "w") as target:
            for name, data in entries.items():
                target.writestr(name, data)
        _, preview = convert_color_workbook(patched.getvalue(), {})
        self.assertEqual(preview["inputRows"], 9)


class SapTasksConverterReviewFixTests(unittest.TestCase):
    def setUp(self):
        self.rows = template_rows("SAP-Tasks-input-template.xlsx")

    def convert_rows(self, rows):
        return convert_sap_tasks_workbook(workbook_bytes(rows), {})

    def decision_rows(self, trf):
        return trf["rules"][0]["actions"][0]["config"]["decisionTable"]["rows"]

    def test_combined_empty_or_exists_keeps_both_states(self):
        header, empty_row, _, fallback = self.rows
        combined = ["empty or exists"] + ["Prep"] + empty_row[2:]
        other = ["any other value"] + ["Review"] + fallback[2:]
        trf, preview = self.convert_rows([header, combined, other])
        rows = self.decision_rows(trf)
        self.assertEqual(preview["actionableClauses"], 3)
        self.assertEqual(rows[0]["conditions"]["in_site_id"], "FEEL:? = null")
        self.assertEqual(rows[0]["results"]["out_sap_task_1"], 'FEEL:"Prep"')
        self.assertEqual(rows[1]["conditions"]["in_site_id"], 'FEEL:? != null and not(matches(?, "^\\\\s*$"))')
        self.assertEqual(rows[2]["results"]["out_sap_task_1"], 'FEEL:"Review"')

    def test_condition_states_respect_negation(self):
        cases = {
            "empty, blank or whitespace": ["null", "blank", "whitespace"],
            "EXISTS": ["exists"],
            "empty or exists": ["null", "exists"],
            "exists (not empty)": ["exists"],
            "not empty": ["exists"],
            "non-blank": ["exists"],
            "not exists": [],
            "Site ID is not an empty string": ["exists"],
            "empty, blank or whitespace (Site ID not provided)": ["null", "blank", "whitespace"],
        }
        for text, expected in cases.items():
            self.assertEqual(states_for_condition(text), expected, text)

    def test_values_in_unlabeled_trailing_column_are_rejected(self):
        rows = [list(row) for row in self.rows]
        rows[2] = rows[2] + ["Extra Task"]
        with self.assertRaisesRegex(ValueError, "Row 3 has a value in column 15 but that column has no OUTPUT header"):
            self.convert_rows(rows)

    def test_catchall_row_is_evaluated_last_when_sorted_first(self):
        header, empty_row, exists_row, fallback = self.rows
        trf, _ = self.convert_rows([header, fallback, empty_row, exists_row])
        rows = self.decision_rows(trf)
        self.assertEqual([row["conditions"]["in_site_id"] for row in rows][-1], "-")
        self.assertEqual(rows[0]["conditions"]["in_site_id"], "FEEL:? = null")
        self.assertEqual([row["id"] for row in rows], ["c1", "c2", "c3", "c4", "c5"])

    def test_sparse_columns_and_rows_are_bounded(self):
        workbook = Workbook()
        sheet = workbook.active
        for row in self.rows:
            sheet.append(row)
        sheet.cell(1, 16384).number_format = "0"
        buffer = io.BytesIO()
        workbook.save(buffer)
        _, preview = convert_sap_tasks_workbook(buffer.getvalue(), {})
        self.assertEqual(preview["actionableClauses"], 5)
        sheet.cell(1048576, 1).number_format = "0"
        buffer = io.BytesIO()
        workbook.save(buffer)
        with self.assertRaisesRegex(ValueError, "at most 5000 rows"):
            convert_sap_tasks_workbook(buffer.getvalue(), {})

        wide = [["INPUT: Site ID"] + ["OUTPUT (SAP Task " + str(idx) + ")" for idx in range(1, 102)], ["exists"] + ["x"] * 101]
        with self.assertRaisesRegex(ValueError, "at most 100 output columns"):
            self.convert_rows(wide)
        too_many = [self.rows[0]] + [self.rows[2]] * 501
        with self.assertRaisesRegex(ValueError, "at most 500 input rows"):
            self.convert_rows(too_many)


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
