"""Shared depends_on grammar evaluator.

This is the authoritative implementation (Python/server-side). The PHP
frontend (frontend/lib/ConditionEvaluator.php) mirrors this exact grammar for
live show/hide in the wizard, but this module is always re-run at generation
time -- the frontend's evaluation is never trusted on its own.

Grammar: a question's `depends_on` is a list of condition objects, ANDed
together. Each condition is:
    {"field": "<other question id>", "op": "<op>", "value": <value>}

Supported ops:
    eq / neq        -- field's answer equals / does not equal value
    in / not_in      -- field's answer is / is not one of value (a list)
    contains         -- value is present in the field's answer (a list, for multiselect)
    not_contains     -- value is absent from the field's answer
"""

VALID_OPS = {"eq", "neq", "in", "not_in", "contains", "not_contains"}


class ConditionError(ValueError):
    pass


def _get_answer(answers, field):
    if field not in answers:
        raise ConditionError(f"depends_on references field '{field}' with no answer provided")
    return answers[field]


def evaluate_condition(condition, answers):
    field = condition.get("field")
    op = condition.get("op")
    value = condition.get("value")

    if op not in VALID_OPS:
        raise ConditionError(f"unknown depends_on op '{op}'")

    actual = _get_answer(answers, field)

    if op == "eq":
        return actual == value
    if op == "neq":
        return actual != value
    if op == "in":
        return actual in value
    if op == "not_in":
        return actual not in value
    if op == "contains":
        return isinstance(actual, (list, tuple, set)) and value in actual
    if op == "not_contains":
        return not (isinstance(actual, (list, tuple, set)) and value in actual)

    raise ConditionError(f"unhandled depends_on op '{op}'")


def is_applicable(question, answers):
    """True if all of `question`'s depends_on conditions hold (or it has none)."""
    conditions = question.get("depends_on") or []
    return all(evaluate_condition(c, answers) for c in conditions)
