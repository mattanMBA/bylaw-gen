"""Compile schema/source/*.yaml into a single schema/schema.json.

Run from anywhere:  python schema/build_schema.py
"""
import glob
import json
import os
import sys

import yaml

THIS_DIR = os.path.dirname(os.path.abspath(__file__))
SOURCE_GLOB = os.path.join(THIS_DIR, "source", "*.yaml")
OUTPUT_PATH = os.path.join(THIS_DIR, "schema.json")

REQUIRED_FIELDS = ["id", "chapter", "type"]
VALID_TYPES = {"boolean", "select", "multiselect", "text", "number", "note", "repeater"}
VALID_OPS = {"eq", "neq", "in", "not_in", "contains", "not_contains"}


def load_entries():
    entries = []
    for path in sorted(glob.glob(SOURCE_GLOB)):
        with open(path, encoding="utf-8") as f:
            data = yaml.safe_load(f)
        if data is None:
            continue
        if not isinstance(data, list):
            raise ValueError(f"{path}: top-level YAML must be a list")
        for entry in data:
            entry["_source_file"] = os.path.basename(path)
            entries.append(entry)
    return entries


def validate(entries):
    errors = []
    ids = {}
    for e in entries:
        eid = e.get("id")
        src = e.get("_source_file")
        if not eid:
            errors.append(f"{src}: entry missing 'id'")
            continue
        if eid in ids:
            errors.append(f"Duplicate id '{eid}' in {src} (already defined in {ids[eid]})")
        else:
            ids[eid] = src
        for field in REQUIRED_FIELDS:
            if field not in e:
                errors.append(f"{src}: entry '{eid}' missing required field '{field}'")
        if e.get("type") not in VALID_TYPES:
            errors.append(f"{src}: entry '{eid}' has invalid type '{e.get('type')}'")

    for e in entries:
        eid = e.get("id")
        src = e.get("_source_file")
        for dep in e.get("depends_on") or []:
            if dep.get("op") not in VALID_OPS:
                errors.append(f"{src}: entry '{eid}' depends_on has invalid op '{dep.get('op')}'")
            if dep.get("field") not in ids:
                errors.append(f"{src}: entry '{eid}' depends_on references unknown field '{dep.get('field')}'")

    return errors


def main():
    entries = load_entries()
    errors = validate(entries)
    if errors:
        print(f"Schema validation failed with {len(errors)} error(s):", file=sys.stderr)
        for err in errors:
            print(f" - {err}", file=sys.stderr)
        sys.exit(1)

    # Sort by (chapter as best-effort numeric, order) for stable, predictable
    # question ordering in the wizard.
    def chapter_sort_key(e):
        ch = str(e.get("chapter", ""))
        if ch == "cover":
            return (0, 0.0)
        try:
            return (1, float(ch))
        except ValueError:
            return (2, ch)

    entries.sort(key=lambda e: (chapter_sort_key(e), e.get("order", 0)))

    for e in entries:
        e.pop("_source_file", None)

    with open(OUTPUT_PATH, "w", encoding="utf-8") as f:
        json.dump({"questions": entries}, f, ensure_ascii=False, indent=2)

    print(f"Wrote {len(entries)} questions to {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
