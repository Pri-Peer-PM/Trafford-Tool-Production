import io
import json
import re
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from typing import List, Optional, Tuple

from openpyxl import load_workbook

from converter import action_config, feel_null, feel_string, field_value_expr, make_rule_shell, norm_space, snake_id


EMPTY_INPUT_CONDITION = r'FEEL:? = null or matches(string(?), "^\\s*$")'
TRIMMED_INPUT = r'upper case(replace(?, "^\\s+|\\s+$", ""))'
UPPER_INPUT = 'upper case(?)'
DOUBLE_BACKSLASH = r'\\'
MAX_WORKBOOK_ROWS = 2000
COLOR_COLUMNS = 5


@dataclass
class ColorClause:
    row_number: int
    color_input: str
    ink_input: str
    spot_input: str
    output_name_text: str
    output_book_text: str
    source: str = "none"
    mode: str = "unknown"
    values: List[str] = field(default_factory=list)
    prefix: str = ""
    suffix: str = ""
    exclusions: List[str] = field(default_factory=list)
    actionable: bool = True
    warnings: List[str] = field(default_factory=list)


def clean_text(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\xa0", " ")).strip()


def is_any_value(value: str) -> bool:
    return clean_text(value).lower() in {"any value", "any other value", "any other value (evaluate last)"} or clean_text(value).lower().startswith("any other value")


def is_empty_value(value: str) -> bool:
    return clean_text(value).lower() == "is empty"


def split_value_list(value: str) -> List[str]:
    value = clean_text(value)
    value = re.sub(r"\bor\s+equals\b", ",", value, flags=re.I)
    value = re.sub(r"^[\s,]+", "", value)
    parts = re.split(r"\s*,\s*|\s+or\s+", value, flags=re.I)
    return [clean_text(part).strip(".") for part in parts if clean_text(part).strip(".")]


def book_suffix(book: str) -> str:
    book = clean_text(book).upper()
    if book.endswith(" U"):
        return "U"
    if book.endswith(" C"):
        return "C"
    return ""


def mark_unparsed(clause: ColorClause, original: str) -> None:
    clause.mode = "unknown"
    clause.actionable = False
    clause.warnings.append("Row " + str(clause.row_number) + ": could not parse color condition: " + original[:140])


def parse_condition(clause: ColorClause, text: str) -> None:
    original = clean_text(text)
    core = re.sub(r"\s*\(case-insensitive\)\s*$", "", original, flags=re.I).strip()
    lower = core.lower()

    contains_equals = re.match(r"^contains\s+(.+?)\s+or\s+equals\s+(.+)$", core, re.I)
    if contains_equals:
        clause.mode = "contains_or_equals"
        clause.values = [clean_text(contains_equals.group(1)), clean_text(contains_equals.group(2))]
        return

    prefix_match = re.match(r"^starts\s+with\s+(.+?)\s+and\s+ends\s+with\s+(.+)$", core, re.I)
    if prefix_match:
        raw_prefix = prefix_match.group(1)
        exclusion = re.search(r"\(\s*excluding\s+([^)]*)\)", raw_prefix, re.I)
        prefix = re.sub(r"\s*\(\s*excluding[^)]*\)", "", raw_prefix, flags=re.I)
        clause.prefix = clean_text(prefix).upper()
        clause.suffix = clean_text(prefix_match.group(2)).upper().strip(".")
        clause.exclusions = [value.upper() for value in split_value_list(exclusion.group(1))] if exclusion else []
        if not clause.prefix or not clause.suffix or (exclusion and not clause.exclusions):
            mark_unparsed(clause, original)
            return
        clause.mode = "prefix_suffix"
        suffix = book_suffix(clause.output_book_text)
        if suffix and clause.suffix and suffix != clause.suffix:
            clause.warnings.append(
                "Row " + str(clause.row_number) + ": condition ends with " + clause.suffix + " but the output book is " + clause.output_book_text + "; using " + suffix + "."
            )
            clause.suffix = suffix
        return

    if lower.startswith("equals "):
        clause.values = split_value_list(core[7:])
        if not clause.values:
            mark_unparsed(clause, original)
            return
        clause.mode = "equals"
        return

    if lower.startswith("contains"):
        body = clean_text(core[len("contains"):])
        clause.values = split_value_list(body)
        if not clause.values:
            mark_unparsed(clause, original)
            return
        clause.mode = "contains"
        return

    mark_unparsed(clause, original)


def parse_color_workbook(file_bytes: bytes) -> Tuple[List[ColorClause], List[dict], List[str]]:
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        ws.reset_dimensions()
        return parse_color_sheet(ws)
    finally:
        wb.close()


def padded_row(values, width: int) -> List[str]:
    values = list(values or [])[:width]
    return [clean_text(value) for value in values + [None] * (width - len(values))]


def parse_color_sheet(ws) -> Tuple[List[ColorClause], List[dict], List[str]]:
    header_rows = list(ws.iter_rows(min_row=1, max_row=1, max_col=COLOR_COLUMNS, values_only=True))
    headers = padded_row(header_rows[0] if header_rows else [], COLOR_COLUMNS)
    if len(headers) < 5 or not headers[0].lower().startswith("input :") or not headers[3].lower().startswith("output :"):
        raise ValueError("The Color Tools workbook must use the COLOR TEMPLATE input/output column layout.")

    clauses: List[ColorClause] = []
    row_summaries: List[dict] = []
    warnings: List[str] = []
    sheet_rows = ws.iter_rows(min_row=2, max_col=COLOR_COLUMNS, values_only=True)
    for row_idx, raw_values in enumerate(sheet_rows, 2):
        if not any(value is not None for value in raw_values or ()):
            continue
        values = padded_row(raw_values, COLOR_COLUMNS)
        if not any(values):
            continue
        if row_idx > MAX_WORKBOOK_ROWS:
            raise ValueError("The Color Tools workbook can contain at most " + str(MAX_WORKBOOK_ROWS) + " rows; row " + str(row_idx) + " has data.")
        clause = ColorClause(row_idx, *values)
        active = []
        if not is_any_value(clause.color_input) and not is_empty_value(clause.color_input):
            active.append(("color", clause.color_input))
        if not is_any_value(clause.ink_input) and not is_empty_value(clause.ink_input):
            active.append(("ink", clause.ink_input))
        if not is_any_value(clause.spot_input) and not is_empty_value(clause.spot_input):
            active.append(("spot", clause.spot_input))

        if len(active) > 1:
            clause.warnings.append("Row " + str(row_idx) + ": multiple input conditions are active; the first condition is used.")
        if active:
            clause.source, condition_text = active[0]
            parse_condition(clause, condition_text)
        elif all(is_any_value(value) for value in [clause.color_input, clause.ink_input, clause.spot_input]):
            clause.source = "none"
            clause.mode = "catchall"
        else:
            clause.source = "none"
            clause.mode = "inactive"

        output_lower = clause.output_name_text.lower()
        if clause.source in {"ink", "spot"} and "middle content extracted from color" in output_lower:
            clause.warnings.append(
                "Row " + str(row_idx) + ": output extraction names Color01 but the active input is " + source_field(clause, 1) + "; using the active input."
            )
        if clause.mode == "unknown":
            clause.actionable = False
        warnings.extend(clause.warnings)
        row_summaries.append(
            {
                "row": row_idx,
                "colorInput": clause.color_input,
                "inkInput": clause.ink_input,
                "spotInput": clause.spot_input,
                "colorNameOutput": clause.output_name_text,
                "colorBookOutput": clause.output_book_text,
                "status": "warning" if clause.warnings else "actionable",
            }
        )
        clauses.append(clause)
    return clauses, row_summaries, warnings


def regex_literal(value: str) -> str:
    escaped = re.escape(clean_text(value).upper()).replace("\\ ", " ")
    return escaped.replace("\\", "\\\\")


def matcher(expression: str, pattern: str) -> str:
    return "matches(" + expression + ', "' + pattern + '")'


def nonnull_matcher(expression: str, pattern: str) -> str:
    return "FEEL:? != null and " + matcher(expression, pattern)


def exact_pattern(values: List[str]) -> str:
    return "^(" + "|".join(regex_literal(value) for value in values) + ")$"


def contains_pattern(values: List[str]) -> str:
    if len(values) == 1:
        return ".*" + regex_literal(values[0]) + ".*"
    return ".*(" + "|".join(regex_literal(value) for value in values) + ").*"


def condition_for_clause(clause: ColorClause) -> str:
    if clause.mode == "contains_or_equals" and len(clause.values) >= 2:
        contains = matcher(UPPER_INPUT, contains_pattern([clause.values[0]]))
        exact = matcher(TRIMMED_INPUT, exact_pattern([clause.values[1]]))
        return "FEEL:? != null and (" + contains + " or " + exact + ")"
    if clause.mode == "equals" and clause.values:
        return nonnull_matcher(TRIMMED_INPUT, exact_pattern(clause.values))
    if clause.mode == "contains" and clause.values:
        if output_kind(clause) == "cmyk_map":
            return nonnull_matcher(TRIMMED_INPUT, exact_pattern(clause.values))
        condition = matcher(UPPER_INPUT, contains_pattern(clause.values))
        if [value.upper() for value in clause.values] == ["BLACK"] and clean_text(clause.output_book_text).upper() != "PROCESS":
            condition += " and not(" + matcher(TRIMMED_INPUT, exact_pattern(["BLACK", "K"])) + ")"
        return "FEEL:? != null and " + condition
    if clause.mode == "prefix_suffix" and clause.prefix and clause.suffix:
        pattern = "^" + regex_literal(clause.prefix) + ".*" + regex_literal(clause.suffix) + "$"
        condition = matcher(TRIMMED_INPUT, pattern)
        for exclusion in clause.exclusions:
            condition += " and not(" + matcher(TRIMMED_INPUT, "^" + regex_literal(exclusion) + ".*") + ")"
        return "FEEL:? != null and " + condition
    return "-"


def slot_fields(slot: int) -> Tuple[str, str, str]:
    return "Color" + str(slot).zfill(2), "Ink " + str(slot), "Spot Color" + str(slot)


def source_field(clause: ColorClause, slot: int) -> str:
    color, ink, spot = slot_fields(slot)
    return {"color": color, "ink": ink, "spot": spot}.get(clause.source, color)


def output_kind(clause: ColorClause) -> str:
    text = clean_text(clause.output_name_text).lower()
    if text == "null":
        return "null"
    if text.startswith("assign cyan if c"):
        return "cmyk_map"
    if text.startswith("p + space + middle content"):
        return "pantone_extract"
    if "uppercase" in text:
        return "uppercase_source"
    if clean_text(clause.output_name_text).upper() in {"CYAN", "MAGENTA", "YELLOW", "BLACK", "WHITE"}:
        return "constant"
    return "constant"


def trimmed_upper_expression(value: str) -> str:
    return 'upper case(replace(' + value + ', "^' + DOUBLE_BACKSLASH + 's+|' + DOUBLE_BACKSLASH + 's+$", ""))'


def pantone_expression(field: str, prefix: str, suffix: str) -> str:
    prefix_regex = regex_literal(prefix)
    suffix_regex = regex_literal(suffix)
    return (
        'FEEL:"P " + replace(replace('
        + trimmed_upper_expression(field_value_expr(field))
        + ', "^'
        + prefix_regex
        + DOUBLE_BACKSLASH
        + 's*", ""), "'
        + DOUBLE_BACKSLASH
        + 's*'
        + suffix_regex
        + '$", "") + " '
        + suffix.upper()
        + '"'
    )


def cmyk_expression(field: str) -> str:
    trimmed = trimmed_upper_expression(field_value_expr(field))
    return (
        'FEEL:if matches(' + trimmed + ', "^C$") then "CYAN" else if matches(' + trimmed + ', "^M$") then "MAGENTA" else if matches(' + trimmed + ', "^Y$") then "YELLOW" else "BLACK"'
    )


def result_expression(clause: ColorClause, slot: int) -> str:
    kind = output_kind(clause)
    field = source_field(clause, slot)
    if kind == "null":
        return feel_null()
    if kind == "cmyk_map":
        return cmyk_expression(field)
    if kind == "pantone_extract":
        return pantone_expression(field, clause.prefix or "P", clause.suffix or book_suffix(clause.output_book_text) or "C")
    if kind == "uppercase_source":
        return "FEEL:upper case(" + field_value_expr(field) + ")"
    return feel_string(clean_text(clause.output_name_text).upper())


def book_expression(clause: ColorClause) -> str:
    value = clean_text(clause.output_book_text)
    if value.lower() == "null":
        return feel_null()
    return feel_string(value)


def condition_summary(clause: ColorClause) -> str:
    if clause.mode == "contains_or_equals" and len(clause.values) >= 2:
        return "contains " + clause.values[0] + " or equals " + clause.values[1]
    if clause.mode == "equals":
        return "equals " + "/".join(clause.values)
    if clause.mode == "contains":
        return "contains " + "/".join(clause.values)
    if clause.mode == "prefix_suffix":
        excluding = " (excluding " + "/".join(clause.exclusions) + ")" if clause.exclusions else ""
        return "starts with " + clause.prefix + excluding + " ends with " + clause.suffix
    return clean_text(clause.color_input or clause.ink_input or clause.spot_input)


def human_output_name(clause: ColorClause, slot: int) -> str:
    kind = output_kind(clause)
    field = source_field(clause, slot)
    if kind == "null":
        return "null"
    if kind == "cmyk_map":
        return "assign CYAN if C, MAGENTA if M, YELLOW if Y, BLACK if K"
    if kind == "pantone_extract":
        suffix = clause.suffix or book_suffix(clause.output_book_text) or "C"
        return "P + space + middle content extracted from " + field + " + space + " + suffix
    if kind == "uppercase_source":
        return field + " (uppercase)"
    return clean_text(clause.output_name_text).upper()


def action_text(clause: ColorClause, slot: int) -> str:
    color, ink, spot = slot_fields(slot)
    if clause.mode == "catchall":
        return "No matching condition found - set outputs to null"
    field = source_field(clause, slot)
    condition = condition_summary(clause)
    kind = output_kind(clause)
    book = clean_text(clause.output_book_text)
    if kind == "pantone_extract":
        result = "extract middle for " + book
    elif kind == "cmyk_map":
        result = "map to full color name/" + book
    elif kind == "uppercase_source":
        result = "set uppercase " + field + "/" + book
    elif kind == "constant":
        result = "set " + clean_text(clause.output_name_text).upper() + "/" + book
    else:
        result = "set outputs to null"
    if clause.source == "color":
        return field + " " + condition + " - " + result
    if clause.source == "ink":
        return color + " empty, " + field + " " + condition + " - " + result
    if clause.source == "spot":
        return color + " and " + ink + " empty, " + field + " " + condition + " - " + result
    return condition + " - " + result


def input_conditions_for_clause(clause: ColorClause, input_ids: dict) -> dict:
    conditions = {input_ids["color"]: "-", input_ids["ink"]: "-", input_ids["spot"]: "-"}
    if clause.mode == "catchall":
        return conditions
    if is_empty_value(clause.color_input):
        conditions[input_ids["color"]] = EMPTY_INPUT_CONDITION
    if is_empty_value(clause.ink_input):
        conditions[input_ids["ink"]] = EMPTY_INPUT_CONDITION
    if is_empty_value(clause.spot_input):
        conditions[input_ids["spot"]] = EMPTY_INPUT_CONDITION
    if clause.source in {"color", "ink", "spot"}:
        conditions[input_ids[clause.source]] = condition_for_clause(clause)
    return conditions


def build_color_rule(clauses: List[ColorClause], options: dict, stamp: datetime, rule_id: str, slot: int) -> dict:
    color, ink, spot = slot_fields(slot)
    inputs = [
        {"id": snake_id(color, "in"), "label": color, "field": color, "type": "string"},
        {"id": snake_id(ink, "in"), "label": ink, "field": ink, "type": "string"},
        {"id": snake_id(spot, "in"), "label": spot, "field": spot, "type": "string"},
    ]
    input_ids = {"color": inputs[0]["id"], "ink": inputs[1]["id"], "spot": inputs[2]["id"]}
    name_id = "out_color_name" + str(slot)
    book_id = "out_color_book" + str(slot)
    outputs = [
        {"id": name_id, "label": "Color Name " + str(slot), "field": "jobs.technical.colorRotation.colorName" + str(slot), "type": "string"},
        {"id": book_id, "label": "Color Book " + str(slot), "field": "jobs.technical.colorRotation.colorBook" + str(slot), "type": "string"},
        {"id": "out_action_taken", "label": "Action Taken", "field": "action_taken", "type": "string"},
    ]

    rows = []
    rule_rows = []
    usable = [(clause, input_conditions_for_clause(clause, input_ids)) for clause in clauses if clause.actionable]
    specific = [item for item in usable if any(condition != "-" for condition in item[1].values())]
    wildcards = [item for item in usable if all(condition == "-" for condition in item[1].values())]
    for idx, (clause, conditions) in enumerate(specific + wildcards, 1):
        results = {
            name_id: result_expression(clause, slot),
            book_id: book_expression(clause),
            "out_action_taken": feel_string(action_text(clause, slot)),
        }
        rows.append({"id": "c" + str(idx), "conditions": conditions, "results": results})
        human_name = human_output_name(clause, slot)
        human_book = clean_text(clause.output_book_text)
        rule_rows.append(
            {
                "inputs": [clause.color_input, clause.ink_input, clause.spot_input],
                "outputs": [human_name, human_book],
                "description": "When " + action_text(clause, slot).split(" - ", 1)[0] + ", set color name to " + human_name + " and color book to " + human_book + ".",
            }
        )

    rule_rows_source = "the uploaded color matrix"
    description = (
        "For client " + options["client_name"] + ", site " + options["site_name"] + ", this rule evaluates " + color + ", " + ink + ", and " + spot +
        " in priority order using " + rule_rows_source + ". It maps process colors, extracts Pantone-style values, applies special color-book mappings, " +
        "falls back from " + color + " to " + ink + " and then " + spot + ", and returns null outputs when no condition matches."
    )
    prefix = norm_space(options.get("rule_prefix")) or "TEST"
    name = norm_space(prefix + " Color" + str(slot).zfill(2))
    shell = make_rule_shell(rule_id, name, description, options, stamp)
    decision_key = rule_id.lower().replace("-", "_")
    shell["actions"].append(action_config(decision_key, inputs, outputs, rows, rule_rows))
    return shell


def normalize_color_options(options: dict) -> dict:
    from converter import normalize_options

    return normalize_options(options)


def convert_color_workbook(file_bytes: bytes, raw_options: Optional[dict] = None, color_count: int = 10) -> Tuple[dict, dict]:
    options = normalize_color_options(raw_options or {})
    clauses, input_rows, warnings = parse_color_workbook(file_bytes)
    actionable = [clause for clause in clauses if clause.actionable]
    if not actionable:
        raise ValueError("No actionable color rules were found in the Excel file.")

    base_stamp = datetime.now(timezone.utc).replace(microsecond=0)
    rules = []
    for idx, slot in enumerate(range(color_count, 0, -1)):
        stamp = base_stamp + timedelta(seconds=idx)
        rule_id = "RULE-AI-" + stamp.strftime("%Y%m%d%H%M%S")
        rules.append(build_color_rule(clauses, options, stamp, rule_id, slot))

    trf = {
        "formatVersion": "2",
        "exportedAt": datetime.now(timezone.utc).isoformat(),
        "exportedBy": options["exported_by"],
        "ruleCount": len(rules),
        "clientNames": {options["client_key"]: options["client_name"]},
        "siteNames": {options["site_code"]: options["site_name"]},
        "rules": rules,
    }

    rule_summaries = []
    source_rows = [clause.row_number for clause in actionable]
    for slot, rule in zip(range(color_count, 0, -1), rules):
        cfg = rule["actions"][0]["config"]
        rule_summaries.append(
            {
                "ruleId": rule["ruleId"],
                "name": rule["details"]["name"],
                "type": "color",
                "inputs": cfg["ruleTable"]["inputFields"],
                "outputs": cfg["ruleTable"]["outputFields"],
                "decisionRows": len(cfg["decisionTable"]["rows"]),
                "sourceRows": source_rows,
                "sourceLabel": "Rows " + str(source_rows[0]) + "–" + str(source_rows[-1]),
                "description": rule["details"]["description"],
                "slot": slot,
            }
        )
    preview = {
        "ruleCount": len(rules),
        "inputRows": len(input_rows),
        "actionableClauses": len(actionable),
        "skippedRows": 0,
        "warningCount": len(warnings),
        "warnings": warnings,
        "rows": input_rows,
        "rules": rule_summaries,
        "firstRulePreview": rules[0] if rules else None,
    }
    return trf, preview
