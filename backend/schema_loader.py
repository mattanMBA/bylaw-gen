"""Loads the compiled schema.json (see schema/build_schema.py)."""
import json
import os

DEFAULT_SCHEMA_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "..", "schema", "schema.json"
)


class Schema:
    def __init__(self, questions):
        self.questions = questions
        self.by_id = {q["id"]: q for q in questions}

    def get(self, question_id):
        return self.by_id.get(question_id)

    def __iter__(self):
        return iter(self.questions)

    def __len__(self):
        return len(self.questions)


def load_schema(path=None):
    path = path or DEFAULT_SCHEMA_PATH
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    return Schema(data["questions"])
