"""Validate a raw answers payload against the compiled schema, and resolve it
into a clean {question_id: value} dict.

This is the authoritative validation step (must always run server-side,
even though the PHP wizard does its own client-side pass first) -- per
docs/architecture.md section 5: never trust that a hidden/skipped question
was actually left blank by the client.
"""
from conditions import is_applicable


class ValidationError(Exception):
    def __init__(self, errors):
        super().__init__("; ".join(errors))
        self.errors = errors


def _validate_value(question, value):
    """Returns (cleaned_value, error_or_None)."""
    qtype = question["type"]
    qid = question["id"]

    if qtype == "boolean":
        if not isinstance(value, bool):
            return None, f"'{qid}': expected boolean, got {value!r}"
        return value, None

    if qtype == "number":
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return None, f"'{qid}': expected number, got {value!r}"
        return value, None

    if qtype == "text":
        if not isinstance(value, str):
            return None, f"'{qid}': expected text, got {value!r}"
        return value, None

    if qtype == "select":
        allowed = {opt["value"] for opt in question.get("options", [])}
        if value not in allowed:
            return None, f"'{qid}': value {value!r} not in allowed options {sorted(allowed)}"
        return value, None

    if qtype == "multiselect":
        allowed = {opt["value"] for opt in question.get("options", [])}
        if not isinstance(value, list) or not all(v in allowed for v in value):
            return None, f"'{qid}': expected a list of values from {sorted(allowed)}, got {value!r}"
        return value, None

    if qtype == "repeater":
        if not isinstance(value, list):
            return None, f"'{qid}': expected a list of rows, got {value!r}"
        min_items = question.get("min_items", 0)
        if len(value) < min_items:
            return None, f"'{qid}': expected at least {min_items} row(s), got {len(value)}"
        field_ids = {f["id"] for f in question.get("fields", [])}
        for i, row in enumerate(value):
            if not isinstance(row, dict):
                return None, f"'{qid}' row {i}: expected an object, got {row!r}"
            missing = field_ids - set(row.keys())
            if missing:
                return None, f"'{qid}' row {i}: missing fields {sorted(missing)}"
        return value, None

    return None, f"'{qid}': unknown question type '{qtype}'"


def resolve_answers(schema, raw_answers):
    """Walks the schema in order, checking applicability against answers
    resolved so far, validating each applicable question's value, and
    returning (resolved: dict, errors: list[str]).

    Questions found not applicable are set to None in `resolved` regardless
    of whatever value the client may have sent for them -- this is the
    server-side enforcement that a hidden/skipped question can't smuggle
    in an answer.
    """
    resolved = {}
    errors = []

    for question in schema:
        qid = question["id"]

        if question["type"] == "note":
            continue  # UI-only, never part of the answer set at all

        if not is_applicable(question, resolved):
            resolved[qid] = None
            continue

        if qid in raw_answers:
            value = raw_answers[qid]
        elif "default" in question:
            value = question["default"]
        elif question.get("required", False):
            errors.append(f"'{qid}': required but no answer or default provided")
            continue
        else:
            resolved[qid] = None
            continue

        cleaned, error = _validate_value(question, value)
        if error:
            errors.append(error)
            continue

        resolved[qid] = cleaned

    if errors:
        raise ValidationError(errors)

    return resolved
