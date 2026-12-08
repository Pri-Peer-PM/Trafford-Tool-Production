import io
import re
from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import Dict, List, Optional, Tuple

from openpyxl import load_workbook

from converter import (
    action_config,
    blank_condition,
    check_sheet_bounds,
    exists_condition,
    MAX_SHEET_COLUMNS,
    feel_null,
    feel_string,
    make_rule_shell,
    norm_space,
    null_condition,
    snake_id,
    whitespace_condition,
)

NEGATIONS = {"not", "non"}
STATE_WORDS = {"empty", "blank", "whitespace", "exists"}


@dataclass
class SapTaskInputRow:
    row_number: int
    condition_text: str
    outputs: Dict[str, str]
    states: List[str] = field(default_factory=list)
    actionable: bool = True
    warnings: List[str] = field(default_factory=list)


def clean_text(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\xa0", " ")).strip()


def parse_input_header(value: str) -> str:
    text = clean_text(value)
    match = re.match(r"^input\s*:\s*(.+)$", text, re.I)
    if not match:
        raise ValueError("The SAP Tasks workbook must start with an INPUT column such as 'INPUT: Site ID'.")
    return clean_text(match.group(1))


def parse_output_header(value: str) -> str:
    text = clean_text(value)
    match = re.match(r"^output\s*\((.+)\)\s*$", text, re.I)
    if not match:
        raise ValueError("SAP Tasks output columns must use names such as 'OUTPUT (SAP Task 1)'.")
    name = clean_text(match.group(1))
    return re.sub(r"([A-Za-z])(\d+)$", r"\1 \2", name)


def states_for_condition(text: str) -> List[str]:
    value = clean_text(text).lower()
    if value.startswith("any other value") or value.startswith("any value"):
        return ["catchall"]
    words = []
    for part in re.split(r",|/|\bor\b", re.sub(r"n['\u2019]t\b", " not", value)):
        tokens = re.sub(r"[^a-z]+", " ", part).split()
        kept = [word for idx, word in enumerate(tokens) if idx == 0 or tokens[idx - 1] not in NEGATIONS]
        negated = set(tokens[idx] for idx in range(1, len(tokens)) if tokens[idx - 1] in NEGATIONS)
        if not set(kept) & STATE_WORDS and negated & {"empty", "blank", "whitespace"}:
            kept.append("exists")
        words.extend(kept)
    has_empty = "empty" in words
    has_blank = "blank" in words
    has_whitespace = "whitespace" in words
    states = []
    if has_empty:
        states.append("null")
    if has_blank:
        states.append("blank")
    if has_whitespace:
        states.append("whitespace")
    if "exists" in words:
        states.append("exists")
    return states


def parse_sap_tasks_workbook(file_bytes: bytes) -> Tuple[str, List[str], List[SapTaskInputRow], List[dict], List[str]]:
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb[wb.sheetnames[0]]
    check_sheet_bounds(ws, MAX_SHEET_COLUMNS)
    headers = [norm_space(ws.cell(1, col).value) for col in range(1, ws.max_column + 1)]
    while headers and not headers[-1]:
        headers.pop()
    column_count = len(headers)
    if column_count < 2:
        raise ValueError("The SAP Tasks workbook must contain one input column and at least one output column.")

    input_field = parse_input_header(headers[0])
    output_fields = [parse_output_header(value) for value in headers[1:]]
    rows: List[SapTaskInputRow] = []
    row_summaries: List[dict] = []
    warnings: List[str] = []

    for row_idx in range(2, ws.max_row + 1):
        unlabeled = [col for col in range(column_count + 1, ws.max_column + 1) if norm_space(ws.cell(row_idx, col).value)]
        if unlabeled:
            raise ValueError(
                "Row " + str(row_idx) + " has a value in column " + str(unlabeled[0]) + ", which has no 'OUTPUT (...)' header."
            )
        condition_text = clean_text(ws.cell(row_idx, 1).value)
        values = [norm_space(ws.cell(row_idx, col).value) for col in range(2, column_count + 1)]
        if not condition_text and not any(values):
            continue
        outputs = dict(zip(output_fields, values))
        row = SapTaskInputRow(row_idx, condition_text, outputs)
        row.states = states_for_condition(condition_text)
        if not row.states:
            row.actionable = False
            row.warnings.append("Row " + str(row_idx) + ": could not parse SAP Tasks input condition: " + condition_text[:140])
            warnings.extend(row.warnings)
        rows.append(row)
        row_summaries.append(
            {
                "row": row_idx,
                "inputCondition": condition_text,
                "states": row.states,
                "outputCount": len(output_fields),
                "status": "warning" if row.warnings else "actionable",
            }
        )
    if not rows:
        raise ValueError("No SAP Tasks input rows were found in the Excel file.")
    return input_field, output_fields, rows, row_summaries, warnings


def condition_for_state(state: str) -> str:
    if state == "null":
        return null_condition()
    if state == "blank":
        return blank_condition()
    if state == "whitespace":
        return whitespace_condition()
    if state == "exists":
        return exists_condition()
    return "-"


def state_label(input_field: str, state: str) -> str:
    if state == "null":
        return input_field + " is empty"
    if state == "blank":
        return input_field + " is blank"
    if state == "whitespace":
        return input_field + " is whitespace"
    if state == "exists":
        return input_field + " exists"
    return "any value"


def billable_value(outputs: Dict[str, str]) -> str:
    for name, value in outputs.items():
        if "billable" in name.lower() and value:
            return value
    return ""


def action_text(input_field: str, state: str, outputs: Dict[str, str]) -> str:
    material = billable_value(outputs)
    suffix = "SAP tasks and billable material " + material if material else "SAP task outputs"
    if state == "null":
        return input_field + " is null - assigned default " + suffix
    if state == "blank":
        return input_field + " is empty string - assigned default " + suffix
    if state == "whitespace":
        return input_field + " is whitespace only - assigned default " + suffix
    if state == "exists":
        return input_field + " exists with value - assigned default " + suffix
    return "Catch-all - assigned default " + suffix


def result_value(value: str) -> str:
    if value == "":
        return feel_null()
    return feel_string(value)


def build_sap_tasks_rule(input_field: str, output_fields: List[str], input_rows: List[SapTaskInputRow], options: dict, stamp: datetime, rule_id: str) -> dict:
    input_id = snake_id(input_field, "in")
    inputs = [{"id": input_id, "label": input_field, "field": input_field, "type": "string"}]
    output_ids = {name: snake_id(name, "out") for name in output_fields}
    outputs = [
        {"id": output_ids[name], "label": name, "field": name, "type": "string"}
        for name in output_fields
    ]
    outputs.append({"id": "out_action_taken", "label": "Action Taken", "field": "action_taken", "type": "string"})

    rows = []
    rule_rows = []
    row_index = 1
    usable_rows = [row for row in input_rows if row.actionable]
    task_count = sum(1 for name in output_fields if name.lower().startswith("sap task"))
    billable_count = len(output_fields) - task_count
    count_text = str(task_count) + " SAP tasks"
    if billable_count:
        count_text += " and " + str(billable_count) + " billable material" + ("s" if billable_count != 1 else "")

    def row_condition_text(state: str) -> str:
        if state == "catchall":
            return "For any other value of " + input_field
        phrases = {
            "null": input_field + " is empty",
            "blank": input_field + " is blank",
            "whitespace": input_field + " is whitespace only",
            "exists": input_field + " exists with a value",
        }
        return "When " + phrases.get(state, state_label(input_field, state))

    expanded = [(input_row, state) for input_row in usable_rows for state in input_row.states]
    expanded = [pair for pair in expanded if pair[1] != "catchall"] + [pair for pair in expanded if pair[1] == "catchall"]
    for input_row, state in expanded:
        results = {}
        human_outputs = []
        for name in output_fields:
            value = input_row.outputs.get(name, "")
            results[output_ids[name]] = result_value(value)
            human_outputs.append(value if value else "null")
        action = action_text(input_field, state, input_row.outputs)
        results["out_action_taken"] = feel_string(action)
        rows.append({"id": "c" + str(row_index), "conditions": {input_id: condition_for_state(state)}, "results": results})
        material = billable_value(input_row.outputs)
        row_count_text = str(task_count) + " SAP tasks"
        if material:
            row_count_text += " and billable material " + material
        elif billable_count:
            row_count_text += " and " + str(billable_count) + " billable material" + ("s" if billable_count != 1 else "")
        rule_rows.append(
            {
                "inputs": [state_label(input_field, state)],
                "outputs": human_outputs,
                "description": row_condition_text(state) + ", assign the standard set of " + row_count_text,
            }
        )
        row_index += 1

    output_lines = ["- " + name + ": " + (usable_rows[0].outputs.get(name, "") or "null") for name in output_fields]
    description = (
        "For client " + options["client_name"] + ", site " + options["site_name"] + ", this rule assigns a fixed set of outputs regardless of the " + input_field + " value. "
        "Whether " + input_field + " is null, empty, whitespace, or contains any value, the following outputs are always applied:\n\n"
        + "\n".join(output_lines)
        + "\n\nA catch-all condition ensures that every possible " + input_field + " input resolves to this same set of " + count_text + "."
    )

    prefix = norm_space(options.get("rule_prefix")) or "TEST"
    name = norm_space(prefix + " SAP Tasks, Billables")
    shell = make_rule_shell(rule_id, name, description, options, stamp)
    decision_key = rule_id.lower().replace("-", "_")
    shell["actions"].append(action_config(decision_key, inputs, outputs, rows, rule_rows))
    return shell


def convert_sap_tasks_workbook(file_bytes: bytes, raw_options: Optional[dict] = None) -> Tuple[dict, dict]:
    from converter import normalize_options

    options = normalize_options(raw_options or {})
    input_field, output_fields, input_rows, row_summaries, warnings = parse_sap_tasks_workbook(file_bytes)
    actionable_rows = [row for row in input_rows if row.actionable]
    if not actionable_rows:
        raise ValueError("No actionable SAP Tasks rows were found in the Excel file.")

    stamp = datetime.now(timezone.utc).replace(microsecond=0)
    rule_id = "RULE-AI-" + stamp.strftime("%Y%m%d%H%M%S")
    rule = build_sap_tasks_rule(input_field, output_fields, input_rows, options, stamp, rule_id)
    rules = [rule]
    trf = {
        "formatVersion": "2",
        "exportedAt": datetime.now(timezone.utc).isoformat(),
        "exportedBy": options["exported_by"],
        "ruleCount": 1,
        "clientNames": {options["client_key"]: options["client_name"]},
        "siteNames": {options["site_code"]: options["site_name"]},
        "rules": rules,
    }

    cfg = rule["actions"][0]["config"]
    expanded_count = sum(len(row.states) for row in actionable_rows)
    preview = {
        "ruleCount": 1,
        "inputRows": len(row_summaries),
        "actionableClauses": expanded_count,
        "skippedRows": sum(1 for row in input_rows if not row.actionable),
        "warningCount": len(warnings),
        "warnings": warnings,
        "rows": row_summaries,
        "rules": [
            {
                "ruleId": rule["ruleId"],
                "name": rule["details"]["name"],
                "type": "sap_tasks",
                "inputs": cfg["ruleTable"]["inputFields"],
                "outputs": cfg["ruleTable"]["outputFields"],
                "decisionRows": len(cfg["decisionTable"]["rows"]),
                "sourceRows": [row.row_number for row in input_rows],
                "sourceLabel": "Rows " + str(input_rows[0].row_number) + "–" + str(input_rows[-1].row_number),
                "description": rule["details"]["description"],
            }
        ],
        "firstRulePreview": rule,
    }
    return trf, preview
