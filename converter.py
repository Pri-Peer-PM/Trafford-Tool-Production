import io
import json
import re
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from typing import Dict, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.worksheet._reader import WorkSheetParser


@dataclass
class Clause:
    row_number: int
    section: str
    input_field: str
    output_field: str
    hubx_field: str
    sample_values: str
    note: str
    clause_text: str
    trigger_input: str = ""
    output_name: str = ""
    operation: str = "unparsed"  # direct, constant, default, unparsed
    source_field: str = ""
    constant_value: str = ""
    else_kind: str = "null"  # null or constant
    else_value: str = ""
    trim: Optional[int] = None
    clean: bool = False
    warning: str = ""


@dataclass
class RuleGroup:
    group_type: str
    clauses: List[Clause]


INPUT_CANONICAL = {
    "siteid": "Site ID",
    "site": "Site ID",
    "soldtopartyid": "Sold To Party ID",
    "shiptopartyid": "Ship To Party ID",
    "ponumber": "PO Number",
    "printerid": "Printer ID",
    "printerspecid": "Printer Spec ID",
    "printerspecification": "Printer Spec ID",
    "projectname": "Project Name",
    "category": "Category",
    "brand": "Brand",
    "variant": "Variant",
    "skudescription": "SKU Description",
    "materialnumber": "Material Number",
    "materialid": "Material ID",
    "packtype": "Pack Type",
    "packsize": "Pack Size",
    "diecutname": "Die Cut Name",
    "printspecfile": "Print Spec File",
    "designfile": "Design File",
    "deliverables": "Deliverables",
    "opalprojectnameandnumber": "OPAL PROJECT NAME AND NUMBER",
}

OUTPUT_PATHS = {
    "priority": "jobs.general.classification.priority",
    "jobtype": "jobs.general.classification.jobType",
    "deliverableartwork": "jobs.general.classification.deliverableArt",
    "deliverableart": "jobs.general.classification.deliverableArt",
    "deliverableretouching": "jobs.general.classification.deliverableRetouch",
    "deliverableretouch": "jobs.general.classification.deliverableRetouch",
    "site": "jobs.general.salesOrder.site",
    "soldtopartyid": "jobs.general.salesOrder.soldToPartyId",
    "shiptopartyid": "jobs.general.salesOrder.shipToPartyId",
    "projectname": "jobs.general.salesOrder.projectName",
    "ponumber": "jobs.general.salesOrder.poNumber",
    "printerid": "jobs.general.salesOrder.printerId",
    "ordertype": "jobs.general.salesOrder.orderType",
    "supplychainvisibilitysku": "jobs.general.salesOrder.supplyChainVisibilitySku",
    "category": "jobs.general.sku.category",
    "brand": "jobs.general.sku.brand",
    "subbrand": "jobs.general.sku.subbrand",
    "variant": "jobs.general.sku.variant",
    "skudescription": "jobs.general.sku.skuDescription",
    "materialdescription": "jobs.general.sku.materialDescription",
    "materialnumber": "jobs.general.sku.materialNumber",
    "productgroup": "jobs.general.sku.productGroup",
    "packtype": "jobs.general.sku.packType",
    "packype": "jobs.general.sku.packType",
    "packsize": "jobs.general.sku.packSize",
    "usagetype": "jobs.general.serviceOrder.usageType",
    "lineitem": "jobs.general.serviceOrder.lineItem",
    "releaseorder": "jobs.general.serviceOrder.releaseOrder",
    "printerspecification": "jobs.general.serviceOrder.printerSpecification",
    "process": "jobs.general.serviceOrder.process",
    "version": "jobs.general.serviceOrder.version",
    "diecutname": "jobs.general.serviceOrder.dieCutName",
}

SKIP_PATTERN = re.compile(r"^\s*no\s+(?:rule|action)\s+required\s*$", re.I)


def norm_space(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r"[ \t]+", " ", str(value)).strip()


def keyify(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", (value or "").lower())


def smart_title(value: str) -> str:
    acronyms = {"id", "sku", "po", "csf", "opal", "ww", "bc"}
    words = re.sub(r"[_\-/]+", " ", value).split()
    return " ".join(w.upper() if w.lower().strip("'s") in acronyms else w[:1].upper() + w[1:] for w in words)


def canonical_input(value: str) -> str:
    value = norm_space(value)
    return INPUT_CANONICAL.get(keyify(value), smart_title(value) if value else "")


def split_output_lines(value: str) -> List[str]:
    return [norm_space(x) for x in re.split(r"[\n\r]+", value or "") if norm_space(x)]


def split_numbered_notes(note: str) -> List[str]:
    note = (note or "").strip()
    if not note:
        return []
    markers = list(re.finditer(r"(?:^|\n)\s*\d+\)\s*", note))
    if not markers:
        return [norm_space(note)]
    parts = []
    if note[: markers[0].start()].strip():
        parts.append(norm_space(note[: markers[0].start()]))
    for i, marker in enumerate(markers):
        end = markers[i + 1].start() if i + 1 < len(markers) else len(note)
        part = norm_space(note[marker.end():end])
        if part:
            parts.append(part)
    return parts


def strip_quotes(value: str) -> str:
    value = norm_space(value).strip("`").strip()
    if len(value) >= 2 and value[0] == value[-1] and value[0] in ("'", '"'):
        value = value[1:-1]
    else:
        value = value.strip("'")
    if value.lower() in {"true", "false"}:
        return value.lower()
    return value


def parse_else(text: str) -> Tuple[str, str]:
    text = norm_space(text).rstrip(".")
    if not text or text.lower() == "null":
        return "null", ""
    return "constant", strip_quotes(text)


def canonical_output_name(value: str) -> str:
    value = norm_space(value).strip(".,")
    m = re.match(r"^(CSF)\s*0*(\d+)$", value, re.I)
    if m:
        return "CSF" + m.group(2).zfill(2)
    return value


def parse_conditional_clause(clause: Clause) -> None:
    text = clause.clause_text
    m = re.match(r"^if\s+(?:input\s+)?(.+?)\s+exists\s+assign\s+(.+)$", text, re.I)
    if not m:
        clause.warning = "Could not parse conditional rule syntax."
        return

    clause.trigger_input = canonical_input(m.group(1))
    body = norm_space(m.group(2))
    parts = re.split(r"\s+else\s+assign\s+", body, maxsplit=1, flags=re.I)
    main = parts[0].strip()
    if len(parts) > 1:
        clause.else_kind, clause.else_value = parse_else(parts[1])

    target_match = None
    for match in re.finditer(r"\s+to\s+(?:output|ouput)\s+", main, re.I):
        target_match = match
    if not target_match:
        clause.warning = "Could not find the OUTPUT target in the rule note."
        return

    expr = norm_space(main[: target_match.start()])
    expr = re.sub(r"\s+to\s*$", "", expr, flags=re.I).strip()
    target = norm_space(main[target_match.end():])
    target_token = re.split(r"[\s(]", target, 1)[0].strip()
    if not clause.output_name:
        clause.output_name = canonical_output_name(target_token)

    trim_match = re.search(r"trim(?:med)?\s+to\s+(\d+)\s+characters?", text, re.I)
    if trim_match:
        clause.trim = int(trim_match.group(1))
    clause.clean = "special characters removed" in text.lower() or "line breaks and tabs replaced" in text.lower()

    quoted = len(expr) >= 2 and expr[0] == expr[-1] and expr[0] in ("'", '"')
    if quoted:
        clause.operation = "constant"
        clause.constant_value = strip_quotes(expr)
        return

    force_direct = bool(re.match(r"^input\s+", expr, re.I))
    expr_no_input = re.sub(r"^input\s+", "", expr, flags=re.I).strip()
    source = re.split(
        r"\s+with\s+line\s+breaks|\s*\(trim|\s+trimmed\s+to",
        expr_no_input,
        maxsplit=1,
        flags=re.I,
    )[0].strip()
    source = re.sub(r"\s+to\s*$", "", source, flags=re.I).strip().rstrip(".")
    source = norm_space(source)

    numeric_literal = re.fullmatch(r"[-+]?\d+(?:\.\d+)?'?", expr_no_input or "")
    boolean_literal = (expr_no_input or "").lower() in {"true", "false"}
    if numeric_literal or boolean_literal:
        clause.operation = "constant"
        clause.constant_value = strip_quotes(expr_no_input)
        return

    same_as_trigger = keyify(source) == keyify(clause.trigger_input)
    same_as_row_input = clause.input_field and keyify(source) == keyify(clause.input_field)
    if force_direct or same_as_trigger or same_as_row_input:
        clause.operation = "direct"
        clause.source_field = canonical_input(source or clause.trigger_input)
        return

    # In this template dialect, literals are quoted; unquoted text is a source-field reference.
    if not source:
        clause.warning = "Could not determine the source field or literal value."
        return
    clause.operation = "direct"
    clause.source_field = canonical_input(source)


def parse_default_clause(clause: Clause) -> bool:
    m = re.match(r"^default\s+to\s+(.+?)\s*$", clause.clause_text, re.I)
    if not m:
        return False
    clause.operation = "default"
    clause.trigger_input = canonical_input(clause.input_field or "Site ID")
    clause.constant_value = strip_quotes(m.group(1))
    clause.output_name = canonical_output_name(clause.output_field)
    return True


def parse_workbook(file_bytes: bytes) -> Tuple[List[Clause], List[dict], List[str]]:
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb[wb.sheetnames[0]]
    clauses: List[Clause] = []
    row_summaries: List[dict] = []
    warnings: List[str] = []

    for row_idx in range(2, ws.max_row + 1):
        values = [norm_space(ws.cell(row_idx, col).value) for col in range(1, 7)]
        if not any(values):
            continue
        section, input_field, output_field, hubx_field, sample_values, note = values
        status = "actionable"
        if not note:
            status = "skipped"
            warnings.append(f"Row {row_idx}: no rule note; skipped.")
        elif SKIP_PATTERN.match(note):
            status = "skipped"
        else:
            note_parts = split_numbered_notes(note)
            output_lines = split_output_lines(output_field)
            for idx, part in enumerate(note_parts):
                output_override = ""
                if len(output_lines) == len(note_parts):
                    output_override = output_lines[idx]
                elif len(output_lines) == 1:
                    output_override = output_lines[0]
                clause = Clause(
                    row_number=row_idx,
                    section=section,
                    input_field=input_field,
                    output_field=output_override or output_field,
                    hubx_field=hubx_field,
                    sample_values=sample_values,
                    note=note,
                    clause_text=part,
                    output_name=canonical_output_name(output_override),
                )
                if not parse_default_clause(clause):
                    parse_conditional_clause(clause)
                    if not clause.output_name:
                        clause.output_name = canonical_output_name(output_override)
                if clause.operation == "unparsed" or not clause.output_name:
                    status = "warning"
                    msg = clause.warning or "Missing output field name."
                    warnings.append(f"Row {row_idx}: {msg} Note: {part[:120]}")
                    clause.warning = msg
                clauses.append(clause)
        row_summaries.append(
            {
                "row": row_idx,
                "section": section,
                "inputField": input_field,
                "outputField": output_field,
                "hubxField": hubx_field,
                "note": note,
                "status": status,
            }
        )
    return clauses, row_summaries, warnings


def is_actionable(clause: Clause) -> bool:
    return clause.operation in {"direct", "constant", "default"} and bool(clause.output_name)


def is_site_default(clause: Clause) -> bool:
    return keyify(clause.trigger_input) == "siteid" and clause.operation in {"constant", "default"}


def group_clauses(clauses: List[Clause]) -> List[RuleGroup]:
    buckets: Dict[str, List[Clause]] = {}
    order: List[str] = []
    for clause in clauses:
        if not is_actionable(clause):
            continue
        if is_site_default(clause):
            key = "site-defaults"
        elif clause.clean:
            key = "clean|" + keyify(clause.trigger_input) + "|" + keyify(clause.source_field) + "|" + str(clause.trim)
        else:
            key = "|".join(
                [
                    clause.operation,
                    keyify(clause.trigger_input),
                    keyify(clause.source_field),
                    str(clause.trim or ""),
                    clause.else_kind,
                    clause.else_value,
                ]
            )
        if key not in buckets:
            buckets[key] = []
            order.append(key)
        buckets[key].append(clause)

    groups: List[RuleGroup] = []
    for key in order:
        items = buckets[key]
        if key == "site-defaults" and len(items) > 1:
            groups.append(RuleGroup("defaults", items))
        elif len(items) > 1 and all(c.trigger_input == items[0].trigger_input for c in items):
            groups.append(RuleGroup("combined", items))
        else:
            groups.extend(RuleGroup("single", [item]) for item in items)
    return groups


def output_path(output_name: str) -> str:
    output_name = canonical_output_name(output_name)
    key = keyify(output_name)
    if key in OUTPUT_PATHS:
        return OUTPUT_PATHS[key]
    m = re.fullmatch(r"csf(\d+)", key)
    if m:
        return "jobs.general.customerSpecificFields.CSF" + m.group(1).zfill(2)
    if output_name.startswith("jobs."):
        return output_name
    return output_name


def snake_id(value: str, prefix: str) -> str:
    value = value.replace("jobs.general.", "").replace("jobs.technical.", "")
    parts = re.sub(r"([a-z0-9])([A-Z])", r"\1_\2", value)
    parts = re.sub(r"[^A-Za-z0-9]+", "_", parts).strip("_").lower()
    return prefix + "_" + (parts or "field")


def unique_ids(names: List[str], prefix: str) -> Dict[str, str]:
    result = {}
    used = set()
    for name in names:
        base = snake_id(name, prefix)
        candidate = base
        idx = 2
        while candidate in used:
            candidate = f"{base}_{idx}"
            idx += 1
        used.add(candidate)
        result[name] = candidate
    return result


def feel_string(value: str) -> str:
    return "FEEL:" + json.dumps(str(value), ensure_ascii=False)


def feel_null() -> str:
    return "FEEL:null"


MAX_TEMPLATE_ROWS = 2000
MAX_TEMPLATE_COLUMNS = 100


def read_first_sheet_rows(file_bytes: bytes, max_cols: int, max_rows: int = MAX_TEMPLATE_ROWS) -> List[list]:
    # Walk only the rows stored in the sheet XML; openpyxl's iter_rows pads every
    # missing row, which lets a tiny sparse upload force millions of iterations.
    wb = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows: List[list] = []
        with ws._get_source() as src:
            parser = WorkSheetParser(
                src,
                ws._shared_strings,
                data_only=True,
                epoch=wb.epoch,
                date_formats=wb._date_formats,
                timedelta_formats=wb._timedelta_formats,
            )
            for row_idx, cells in parser.parse():
                if row_idx > max_rows:
                    if any(cell["column"] <= max_cols and cell["value"] not in (None, "") for cell in cells):
                        raise ValueError("The workbook has more than " + str(max_rows) + " rows; split it into smaller files.")
                    continue
                while len(rows) < row_idx:
                    rows.append([None] * max_cols)
                values = rows[row_idx - 1]
                for cell in cells:
                    if 1 <= cell["column"] <= max_cols:
                        values[cell["column"] - 1] = cell["value"]
        return rows
    finally:
        wb.close()


def field_value_expr(field: str) -> str:
    return "get value(extracted_data.briefSummary, " + json.dumps(field, ensure_ascii=False) + ")"


def direct_expr(clause: Clause) -> str:
    field = clause.source_field or clause.trigger_input
    base = field_value_expr(field)
    if clause.clean:
        base = 'replace(replace(' + base + ', "[\\r\\n\\t]", " "), "[^a-zA-Z0-9 /\\-.,]", "")'
    if clause.trim:
        if clause.clean:
            return "FEEL:substring(" + base + ", 1, " + str(clause.trim) + ")"
        return (
            "FEEL:if string length("
            + base
            + ") > "
            + str(clause.trim)
            + " then substring("
            + base
            + ", 1, "
            + str(clause.trim)
            + ") else "
            + base
        )
    return "FEEL:" + base


def exists_condition() -> str:
    return 'FEEL:? != null and not(matches(?, "^\\\\s*$"))'


def null_condition() -> str:
    return "FEEL:? = null"


def blank_condition() -> str:
    return 'FEEL:? = ""'


def whitespace_condition() -> str:
    return 'FEEL:? != null and matches(?, "^\\\\s*$")'


def site_exists_condition(site_code: str) -> str:
    if site_code:
        return exists_condition() + ' and matches(?, ".*' + re.escape(site_code) + '.*")'
    return exists_condition()


def output_friendly_name(clause: Clause) -> str:
    return norm_space(clause.hubx_field) or canonical_output_name(clause.output_name)


def human_value_for_clause(clause: Clause, exists: bool) -> str:
    if exists:
        if clause.operation in {"constant", "default"}:
            return clause.constant_value
        value = clause.source_field or clause.trigger_input
        extras = []
        if clause.clean:
            extras.append("cleaned of unsupported special characters")
        if clause.trim:
            extras.append("trimmed to " + str(clause.trim) + " characters")
        return value + (" (" + ", ".join(extras) + ")" if extras else "")
    if clause.operation == "default":
        return clause.constant_value
    if clause.else_kind == "constant":
        return clause.else_value
    return "null"


def result_expression_for_clause(clause: Clause, exists: bool) -> str:
    if exists:
        if clause.operation in {"constant", "default"}:
            return feel_string(clause.constant_value)
        return direct_expr(clause)
    if clause.operation == "default":
        return feel_string(clause.constant_value)
    if clause.else_kind == "constant":
        return feel_string(clause.else_value)
    return feel_null()


def output_label_from_path(path: str, fallback: str) -> str:
    if fallback:
        return fallback
    last = path.split(".")[-1]
    return smart_title(re.sub(r"([a-z0-9])([A-Z])", r"\1 \2", last))


def make_rule_shell(rule_id: str, name: str, description: str, options: dict, stamp: datetime) -> dict:
    created = stamp.strftime("%Y-%m-%dT%H:%M:%S.%f")
    updated = (stamp + timedelta(milliseconds=25)).strftime("%Y-%m-%dT%H:%M:%S.%f")
    return {
        "ruleId": rule_id,
        "version": "1",
        "status": options.get("status") or "draft",
        "details": {
            "name": name,
            "category": "ai_generated",
            "ruleType": "mapping",
            "tags": ["ai_generated", "copilot"],
            "description": description,
        },
        "appliesTo": {
            "brands": "",
            "subBrand": "",
            "category": "",
            "clients": [options["client_key"]],
            "sites": [options["site_code"]],
        },
        "appliesWhen": [],
        "actions": [],
        "priority": 100,
        "createdBy": options["exported_by"],
        "active": True,
        "createdAt": created,
        "updatedAt": updated,
        "updatedBy": options["exported_by"],
        "editApproved": False,
        "revisionComments": None,
        "reworkComments": None,
    }


def action_config(decision_key: str, inputs: List[dict], outputs: List[dict], rows: List[dict], rule_rows: List[dict]) -> dict:
    return {
        "type": "EvaluateDMN",
        "config": {
            "decisionKey": decision_key,
            "hitPolicy": "FIRST",
            "decisionTable": {"inputs": inputs, "outputs": outputs, "rows": rows},
            "ruleTable": {
                "inputFields": [x["field"] for x in inputs],
                "outputFields": [x["field"] for x in outputs if x["field"] != "action_taken"],
                "rowValues": rule_rows,
            },
        },
    }


def rule_name_for_group(group: RuleGroup, options: dict) -> str:
    prefix = norm_space(options.get("rule_prefix")) or "TEST WW"
    first = group.clauses[0]
    if group.group_type == "defaults":
        return prefix + " " + (options.get("site_code") or "Site") + " Defaults"
    labels = []
    for clause in group.clauses:
        label = output_friendly_name(clause)
        if label and label not in labels:
            labels.append(label)
    if len(labels) == 1:
        label = labels[0]
    elif len(labels) == 2:
        label = labels[0] + ", " + labels[1]
    else:
        label = first.trigger_input or labels[0]
    if re.fullmatch(r"CSF\d+", canonical_output_name(first.output_name), re.I):
        label = (first.trigger_input + " " + canonical_output_name(first.output_name)).strip()
    return norm_space(prefix + " " + label)


def build_defaults_group(group: RuleGroup, options: dict, stamp: datetime, rule_id: str) -> dict:
    site_code = options.get("site_code", "")
    site_input = "Site ID"
    outputs = []
    paths = []
    for clause in group.clauses:
        path = output_path(clause.output_name)
        if path in paths:
            continue
        paths.append(path)
        outputs.append(
            {
                "id": snake_id(path, "out"),
                "label": output_label_from_path(path, output_friendly_name(clause)),
                "field": path,
                "type": "string",
            }
        )
    ids = unique_ids(paths, "out")
    for output in outputs:
        output["id"] = ids[output["field"]]

    first_results = {}
    fallback_results = {}
    first_human = []
    fallback_human = []
    for clause in group.clauses:
        path = output_path(clause.output_name)
        oid = ids[path]
        first_results[oid] = feel_string(clause.constant_value)
        first_human.append(clause.constant_value)
        if clause.operation == "default":
            fallback_results[oid] = feel_string(clause.constant_value)
            fallback_human.append(clause.constant_value)
        elif clause.else_kind == "constant":
            fallback_results[oid] = feel_string(clause.else_value)
            fallback_human.append(clause.else_value)
        else:
            fallback_results[oid] = feel_null()
            fallback_human.append("null")

    cond = site_exists_condition(site_code)
    rows = [
        {"id": "c1", "conditions": {"in_site_id": cond}, "results": first_results},
        {"id": "c2", "conditions": {"in_site_id": "-"}, "results": fallback_results},
    ]
    output_names = [output_label_from_path(output_path(c.output_name), output_friendly_name(c)) for c in group.clauses]
    rule_rows = [
        {
            "inputs": [site_input + " exists" + (" and contains " + site_code if site_code else "")],
            "outputs": first_human,
            "description": "When Site ID exists" + (" and contains " + site_code if site_code else "") + ", assign the configured default output values.",
        },
        {
            "inputs": ["any value"],
            "outputs": fallback_human,
            "description": "When no condition above matches, apply each rule note's fallback value.",
        },
    ]
    inputs = [{"id": "in_site_id", "label": site_input, "field": site_input, "type": "string"}]
    description = (
        "For client "
        + options["client_name"]
        + ", site "
        + options["site_name"]
        + ", this grouped rule evaluates Site ID and assigns the configured default values for "
        + ", ".join(output_names)
        + ". Outputs with explicit ELSE values use those fallbacks; default-to values remain applied in the catch-all row."
    )
    name = rule_name_for_group(group, options)
    shell = make_rule_shell(rule_id, name, description, options, stamp)
    decision_key = rule_id.lower().replace("-", "_")
    shell["actions"].append(action_config(decision_key, inputs, outputs, rows, rule_rows))
    return shell


def build_conditional_group(group: RuleGroup, options: dict, stamp: datetime, rule_id: str) -> dict:
    first = group.clauses[0]
    trigger = first.trigger_input or canonical_input(first.input_field)
    inputs = [{"id": snake_id(trigger, "in"), "label": trigger, "field": trigger, "type": "string"}]
    paths = []
    path_to_clause = {}
    for clause in group.clauses:
        path = output_path(clause.output_name)
        if path not in path_to_clause:
            path_to_clause[path] = clause
            paths.append(path)
    ids = unique_ids(paths, "out")
    outputs = [
        {
            "id": ids[path],
            "label": output_label_from_path(path, output_friendly_name(path_to_clause[path])),
            "field": path,
            "type": "string",
        }
        for path in paths
    ]
    outputs.append({"id": "out_action_taken", "label": "Action Taken", "field": "action_taken", "type": "string"})

    states = [
        ("empty", null_condition(), False),
        ("blank", blank_condition(), False),
        ("whitespace", whitespace_condition(), False),
        ("exists", exists_condition(), True),
        ("any value", "-", False),
    ]
    rows = []
    rule_rows = []
    for idx, (state_name, condition, exists) in enumerate(states, 1):
        results = {}
        human_outputs = []
        for path in paths:
            clause = path_to_clause[path]
            results[ids[path]] = result_expression_for_clause(clause, exists)
            human_outputs.append(human_value_for_clause(clause, exists))
        if state_name == "exists":
            action = trigger + " exists - mapped configured output values"
        elif state_name == "any value":
            action = "No condition matched - fallback values applied"
        else:
            action = trigger + " is " + state_name + " - fallback values applied"
        results["out_action_taken"] = feel_string(action)
        rows.append({"id": "c" + str(idx), "conditions": {inputs[0]["id"]: condition}, "results": results})
        input_desc = trigger + (" exists" if exists else " is " + state_name if state_name != "any value" else "any value")
        if state_name == "any value":
            description = "When no condition above matches, apply the configured fallback output values."
        elif exists:
            description = "When " + trigger + " exists, map it to the configured output fields using the rule-note transformations."
        else:
            description = "When " + trigger + " is " + state_name + ", apply the configured fallback output values."
        rule_rows.append({"inputs": [input_desc], "outputs": human_outputs, "description": description})

    output_names = [output_label_from_path(path, output_friendly_name(path_to_clause[path])) for path in paths]
    transformation_notes = []
    if any(c.trim for c in group.clauses):
        transformation_notes.append("trimmed values where requested")
    if any(c.clean for c in group.clauses):
        transformation_notes.append("line breaks, tabs, and unsupported special characters removed where requested")
    transform_text = " with " + " and ".join(transformation_notes) if transformation_notes else ""
    description = (
        "For client "
        + options["client_name"]
        + ", site "
        + options["site_name"]
        + ": when the input field '"
        + trigger
        + "' contains a non-null, non-empty, non-whitespace value, map it"
        + transform_text
        + " to "
        + ", ".join(output_names)
        + ". Null, empty, whitespace-only, and unmatched values use the fallback defined in the Excel rule notes."
    )
    name = rule_name_for_group(group, options)
    shell = make_rule_shell(rule_id, name, description, options, stamp)
    decision_key = rule_id.lower().replace("-", "_")
    shell["actions"].append(action_config(decision_key, inputs, outputs, rows, rule_rows))
    return shell


def normalize_options(options: dict) -> dict:
    client_name = norm_space(options.get("client_name")) or "Example Client"
    site_code = norm_space(options.get("site_code")) or "0001"
    site_name = norm_space(options.get("site_name")) or ("Example Site " + site_code)
    exported_by = norm_space(options.get("exported_by")) or "user@example.com"
    client_key = re.sub(r"[^a-z0-9]+", "", client_name.lower()) or "client"
    return {
        "client_name": client_name,
        "client_key": norm_space(options.get("client_key")) or client_key,
        "site_code": site_code,
        "site_name": site_name,
        "exported_by": exported_by,
        "rule_prefix": norm_space(options.get("rule_prefix")) or "TEST",
        "status": norm_space(options.get("status")) or "draft",
    }


def convert_workbook(file_bytes: bytes, raw_options: Optional[dict] = None) -> Tuple[dict, dict]:
    options = normalize_options(raw_options or {})
    clauses, input_rows, warnings = parse_workbook(file_bytes)
    actionable = [c for c in clauses if is_actionable(c)]
    groups = group_clauses(clauses)

    unknown_outputs = sorted({c.output_name for c in actionable if not keyify(c.output_name) in OUTPUT_PATHS and not re.fullmatch(r"csf\d+", keyify(c.output_name)) and not c.output_name.startswith("jobs.")})
    for output in unknown_outputs:
        warnings.append("No HubX path mapping is known for output '" + output + "'; the raw output field name is used.")

    base_stamp = datetime.now(timezone.utc).replace(microsecond=0)
    rules = []
    for idx, group in enumerate(groups):
        stamp = base_stamp + timedelta(seconds=idx)
        rule_id = "RULE-AI-" + stamp.strftime("%Y%m%d%H%M%S")
        if group.group_type == "defaults":
            rule = build_defaults_group(group, options, stamp, rule_id)
        else:
            rule = build_conditional_group(group, options, stamp, rule_id)
        rules.append(rule)

    exported_at = datetime.now(timezone.utc).isoformat()
    trf = {
        "formatVersion": "2",
        "exportedAt": exported_at,
        "exportedBy": options["exported_by"],
        "ruleCount": len(rules),
        "clientNames": {options["client_key"]: options["client_name"]},
        "siteNames": {options["site_code"]: options["site_name"]},
        "rules": rules,
    }

    rule_summaries = []
    for rule, group in zip(rules, groups):
        cfg = rule["actions"][0]["config"]
        rule_summaries.append(
            {
                "ruleId": rule["ruleId"],
                "name": rule["details"]["name"],
                "type": group.group_type,
                "inputs": cfg["ruleTable"]["inputFields"],
                "outputs": cfg["ruleTable"]["outputFields"],
                "decisionRows": len(cfg["decisionTable"]["rows"]),
                "sourceRows": [c.row_number for c in group.clauses],
                "description": rule["details"]["description"],
            }
        )
    preview = {
        "ruleCount": len(rules),
        "inputRows": len(input_rows),
        "actionableClauses": len(actionable),
        "skippedRows": sum(1 for row in input_rows if row["status"] == "skipped"),
        "warningCount": len(warnings),
        "warnings": warnings,
        "rows": input_rows,
        "rules": rule_summaries,
        "firstRulePreview": rules[0] if rules else None,
    }
    return trf, preview
